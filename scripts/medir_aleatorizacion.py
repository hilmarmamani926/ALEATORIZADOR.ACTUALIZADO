# -*- coding: utf-8 -*-
"""
Compara el algoritmo VIEJO de aleatorizacion (el que motivo el
rediseño: ver mejora-aletorizacion.md, seccion 2 "Diagnostico") contra
el NUEVO (modules.plan_examenes), sobre las 3 areas reales y cientos
de sorteos. Imprime la distribucion de similitud antes/despues, para
que el equipo vea el numero concreto.

El algoritmo viejo se reimplementa aqui tal cual estaba en
modules/examenes.py y modules/word_manager.py antes del rediseño (no
se puede importar de produccion: ya no existe ahi, fue reemplazado).

Uso:
    venv/Scripts/python.exe scripts/medir_aleatorizacion.py
"""
import random
import statistics
import sys
from itertools import combinations
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from modules.constantes import DISTRIBUCION_PREGUNTAS
from modules.plan_examenes import construir_plan_verificado, distancia_hamming

TIPOS = ['P', 'Q', 'R', 'S', 'T']
N_SORTEOS = 300
UMBRAL_PCT_ORDEN = 0.55


def _preguntas_por_curso(area: str) -> dict:
    preguntas_por_curso = {}
    numero_pregunta = 1
    for curso, cantidad in DISTRIBUCION_PREGUNTAS[area]:
        preguntas_por_curso[curso] = list(range(numero_pregunta, numero_pregunta + cantidad))
        numero_pregunta += cantidad
    return preguntas_por_curso


def algoritmo_viejo(preguntas_por_curso: dict, base_seed: int) -> dict:
    """
    Reimplementacion fiel del algoritmo pre-rediseño:
    - semillas por tipo espaciadas por 1000 (`base_seed + (i+1)*1000`)
    - orden de preguntas: shuffle solo dentro de cada bloque de curso
    - alternativas: `random.seed(seed*1000 + numero_original)` +
      shuffle de las 5 filas, sin forzar que las 5 versiones difieran
    """
    semillas = {tipo: base_seed + (i + 1) * 1000 for i, tipo in enumerate(TIPOS)}
    orden_preguntas = {}
    alternativas = {}

    for tipo in TIPOS:
        seed = semillas[tipo]
        random.seed(seed)

        orden = []
        for numeros in preguntas_por_curso.values():
            numeros_aleatorios = numeros.copy()
            random.shuffle(numeros_aleatorios)
            orden.extend(numeros_aleatorios)
        orden_preguntas[tipo] = orden

        for numero_original in orden:
            random.seed(seed * 1000 + numero_original)
            perm = [0, 1, 2, 3, 4]
            random.shuffle(perm)
            alternativas.setdefault(numero_original, {})[tipo] = perm

    return {'orden_preguntas': orden_preguntas, 'alternativas': alternativas}


def algoritmo_nuevo(preguntas_por_curso: dict, indice_sorteo: int) -> dict:
    semillas_candidatas = range(indice_sorteo * 1000, indice_sorteo * 1000 + 100)
    plan, _metricas, _semilla = construir_plan_verificado(preguntas_por_curso, TIPOS, semillas_candidatas)
    return plan


def medir(area: str, generador, n_sorteos: int):
    """Para `n_sorteos` planes de `area`, devuelve por sorteo: el peor
    (minimo) % de preguntas en distinta posicion entre cualquier par de
    versiones, y el N total de (pregunta, par) con alternativas en
    exactamente el mismo orden."""
    preguntas_por_curso = _preguntas_por_curso(area)
    peores_pct_orden = []
    colisiones_alternativas = []

    for i in range(n_sorteos):
        plan = generador(preguntas_por_curso, i)

        pcts_por_par = []
        colisiones = 0
        for tipo_a, tipo_b in combinations(TIPOS, 2):
            orden_a = plan['orden_preguntas'][tipo_a]
            orden_b = plan['orden_preguntas'][tipo_b]
            pcts_por_par.append(distancia_hamming(orden_a, orden_b) / len(orden_a))

            for permutaciones in plan['alternativas'].values():
                if permutaciones[tipo_a] == permutaciones[tipo_b]:
                    colisiones += 1

        peores_pct_orden.append(min(pcts_por_par))
        colisiones_alternativas.append(colisiones)

    return peores_pct_orden, colisiones_alternativas


def imprimir_resumen(nombre: str, peores_pct_orden, colisiones_alternativas, n_pares: int):
    bajo_umbral = sum(1 for p in peores_pct_orden if p < UMBRAL_PCT_ORDEN)
    print(
        f"  {nombre:6s} | orden de preguntas (peor par por sorteo): "
        f"min={min(peores_pct_orden):6.1%} media={statistics.mean(peores_pct_orden):6.1%} "
        f"max={max(peores_pct_orden):6.1%} | sorteos bajo {UMBRAL_PCT_ORDEN:.0%}: "
        f"{bajo_umbral}/{len(peores_pct_orden)}"
    )
    print(
        f"  {nombre:6s} | alternativas identicas entre pares (60 preguntas x {n_pares} pares): "
        f"min={min(colisiones_alternativas):3d} media={statistics.mean(colisiones_alternativas):5.1f} "
        f"max={max(colisiones_alternativas):3d}  (~{statistics.mean(colisiones_alternativas) / n_pares:.1f} "
        f"por par de versiones)"
    )


def main():
    n_pares = len(list(combinations(TIPOS, 2)))
    print(f"Comparando algoritmo VIEJO vs NUEVO sobre {N_SORTEOS} sorteos por area\n")

    for area in DISTRIBUCION_PREGUNTAS:
        print(f"=== {area} ===")
        peores_viejo, colisiones_viejo = medir(area, algoritmo_viejo, N_SORTEOS)
        peores_nuevo, colisiones_nuevo = medir(area, algoritmo_nuevo, N_SORTEOS)

        imprimir_resumen("VIEJO", peores_viejo, colisiones_viejo, n_pares)
        imprimir_resumen("NUEVO", peores_nuevo, colisiones_nuevo, n_pares)
        print()


if __name__ == '__main__':
    main()
