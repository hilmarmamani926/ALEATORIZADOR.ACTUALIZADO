# -*- coding: utf-8 -*-
"""
Construccion pura (sin Word/COM) del plan de aleatorizacion de las
versiones de examen: orden de preguntas por curso y permutacion de
alternativas por pregunta. Ver mejora-aletorizacion.md.
"""

import itertools
import random
from typing import Dict, List, Tuple

UMBRAL_HAMMING_ALTERNATIVAS = 4
MAX_INTENTOS_PLAN = 100

N_ALTERNATIVAS = 5


def distancia_hamming(a: List[int], b: List[int]) -> int:
    """Cuenta las posiciones en las que dos secuencias difieren."""
    return sum(1 for x, y in zip(a, b) if x != y)


def generar_permutaciones_alternativas(tipos: List[str], rng: random.Random) -> Dict[str, List[int]]:
    """
    Genera, para una pregunta, una permutacion de las 5 alternativas por
    cada tipo de examen, garantizando que cada par de tipos difiera en
    las 5 posiciones (distancia de Hamming maxima), por construccion.

    Usa las filas de un cuadrado latino ciclico de orden 5: una
    permutacion base aleatoria desplazada por un offset distinto (y
    tambien aleatorio) para cada tipo.
    """
    base = list(range(N_ALTERNATIVAS))
    rng.shuffle(base)

    desplazamientos = list(range(N_ALTERNATIVAS))
    rng.shuffle(desplazamientos)

    return {
        tipo: [base[(k + offset) % N_ALTERNATIVAS] for k in range(N_ALTERNATIVAS)]
        for tipo, offset in zip(tipos, desplazamientos)
    }


def generar_ordenes_bloque(numeros: List[int], tipos: List[str], rng: random.Random) -> Dict[str, List[int]]:
    """
    Genera el orden de las preguntas de un bloque de curso para cada
    tipo de examen (ver seccion "Orden de preguntas" del diseño).
    """
    if len(numeros) == 1:
        return {tipo: list(numeros) for tipo in tipos}

    if len(numeros) == 2:
        orden_directo = list(numeros)
        orden_invertido = list(reversed(numeros))
        # reparto lo mas parejo posible (3/2 para 5 tipos, generaliza a
        # cualquier cantidad: la GUI permite deseleccionar tipos para
        # regenerar solo algunos).
        tamano_mayoria = -(-len(tipos) // 2)  # ceil(len(tipos) / 2)
        tipos_mayoria = set(rng.sample(tipos, tamano_mayoria))
        return {
            tipo: list(orden_directo if tipo in tipos_mayoria else orden_invertido)
            for tipo in tipos
        }

    # len(numeros) >= 3: k! siempre >= len(tipos) para k >= 3 (3! = 6),
    # asi que sample sin reemplazo garantiza un orden distinto por tipo
    # en un solo paso, sin reintentos.
    todas_las_permutaciones = list(itertools.permutations(numeros))
    elegidas = rng.sample(todas_las_permutaciones, len(tipos))
    return {tipo: list(perm) for tipo, perm in zip(tipos, elegidas)}


def construir_plan(preguntas_por_curso: Dict[str, List[int]], tipos: List[str], master_seed: int) -> dict:
    """
    Construye en Python puro el plan completo de las 5 versiones: orden
    de preguntas (por curso, orden de cursos preservado) y permutacion
    de alternativas de cada pregunta. Un unico rng conduce todo el
    proceso porque ambas decisiones son conjuntas sobre las 5 versiones.
    """
    rng = random.Random(master_seed)

    orden_preguntas = {tipo: [] for tipo in tipos}
    alternativas = {}
    for numeros_curso in preguntas_por_curso.values():
        ordenes_bloque = generar_ordenes_bloque(numeros_curso, tipos, rng)
        for tipo in tipos:
            orden_preguntas[tipo].extend(ordenes_bloque[tipo])
        for numero_original in numeros_curso:
            alternativas[numero_original] = generar_permutaciones_alternativas(tipos, rng)

    return {
        'orden_preguntas': orden_preguntas,
        'alternativas': alternativas,
    }


def calcular_metricas_verificacion(
    plan: dict, tipos: List[str], umbral_hamming_alternativas: int = UMBRAL_HAMMING_ALTERNATIVAS
) -> Dict[Tuple[str, str], dict]:
    """
    Metricas por cada par de versiones (ver seccion "Verificacion" del
    diseño): % de preguntas en distinta posicion de orden de curso, y
    N° de pares pregunta-version con distancia de Hamming por debajo
    del umbral en alternativas (debe dar 0 siempre, por construccion).
    """
    resultado = {}
    for tipo_a, tipo_b in itertools.combinations(tipos, 2):
        orden_a = plan['orden_preguntas'][tipo_a]
        orden_b = plan['orden_preguntas'][tipo_b]
        distintas = distancia_hamming(orden_a, orden_b)
        pct_distinta_posicion = distintas / len(orden_a) if orden_a else 0.0

        pares_bajo_umbral = sum(
            1
            for permutaciones in plan['alternativas'].values()
            if distancia_hamming(permutaciones[tipo_a], permutaciones[tipo_b]) < umbral_hamming_alternativas
        )

        resultado[(tipo_a, tipo_b)] = {
            'pct_distinta_posicion': pct_distinta_posicion,
            'pares_alternativas_bajo_umbral': pares_bajo_umbral,
        }
    return resultado


def construir_plan_verificado(
    preguntas_por_curso: Dict[str, List[int]],
    tipos: List[str],
    semillas_candidatas,
    umbral_pct_orden: float = 0.55,
) -> Tuple[dict, dict, int]:
    """
    Construye el plan probando semillas maestras de `semillas_candidatas`
    en orden hasta que las metricas de todos los pares superen
    `umbral_pct_orden` (ver seccion "Verificacion" del diseño). Devuelve
    (plan, metricas, master_seed_usado). Lanza RuntimeError si se agotan
    los candidatos sin encontrar un plan que pase el umbral.
    """
    intentos = 0
    for master_seed in semillas_candidatas:
        intentos += 1
        plan = construir_plan(preguntas_por_curso, tipos, master_seed)
        metricas = calcular_metricas_verificacion(plan, tipos)
        if all(v['pct_distinta_posicion'] >= umbral_pct_orden for v in metricas.values()):
            return plan, metricas, master_seed

    raise RuntimeError(
        f"No se encontro un plan que supere el umbral de {umbral_pct_orden:.0%} "
        f"tras {intentos} intento(s)"
    )


def generar_semillas_candidatas_automaticas(cantidad: int = MAX_INTENTOS_PLAN) -> List[int]:
    """
    Semillas maestras candidatas para una generacion automatica (sin
    reproducibilidad, ver diseño): aleatoriedad del sistema, no del
    modulo random global.
    """
    rng_sistema = random.SystemRandom()
    return [rng_sistema.getrandbits(64) for _ in range(cantidad)]
