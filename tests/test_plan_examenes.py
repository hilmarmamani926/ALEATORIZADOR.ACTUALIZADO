# -*- coding: utf-8 -*-
import itertools
import random

import pytest

from modules.constantes import DISTRIBUCION_PREGUNTAS
from modules.plan_examenes import (
    distancia_hamming,
    generar_permutaciones_alternativas,
    generar_ordenes_bloque,
    construir_plan,
    calcular_metricas_verificacion,
    construir_plan_verificado,
    generar_semillas_candidatas_automaticas,
)


def _preguntas_por_curso(area: str) -> dict:
    """Replica modules.examenes.ModuloExamenes.obtener_distribucion_area
    sin depender de Word/COM, para probar plan_examenes con datos reales."""
    preguntas_por_curso = {}
    numero_pregunta = 1
    for curso, cantidad in DISTRIBUCION_PREGUNTAS[area]:
        preguntas_por_curso[curso] = list(range(numero_pregunta, numero_pregunta + cantidad))
        numero_pregunta += cantidad
    return preguntas_por_curso


def test_distancia_hamming_entre_permutaciones_identicas_es_cero():
    assert distancia_hamming([0, 1, 2, 3, 4], [0, 1, 2, 3, 4]) == 0


def test_distancia_hamming_cuenta_posiciones_distintas():
    # difieren en las posiciones 0 y 1 (swap de los dos primeros)
    assert distancia_hamming([1, 0, 2, 3, 4], [0, 1, 2, 3, 4]) == 2


def test_generar_permutaciones_alternativas_devuelve_una_por_tipo():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    rng = random.Random(42)

    permutaciones = generar_permutaciones_alternativas(tipos, rng)

    assert set(permutaciones.keys()) == set(tipos)
    for perm in permutaciones.values():
        assert sorted(perm) == [0, 1, 2, 3, 4]


def test_generar_permutaciones_alternativas_distancia_hamming_maxima_siempre():
    """
    Prueba de propiedad que codifica el bug original: 'cada par difiere
    en >=2 posiciones' no excluia un solo swap (todo par de permutaciones
    distintas ya difiere en >=2). El diseño corregido exige distancia de
    Hamming = 5 (maxima) en los 10 pares, para cualquier semilla.
    """
    tipos = ['P', 'Q', 'R', 'S', 'T']

    for seed in range(200):
        rng = random.Random(seed)
        permutaciones = generar_permutaciones_alternativas(tipos, rng)

        for tipo_a, tipo_b in itertools.combinations(tipos, 2):
            distancia = distancia_hamming(permutaciones[tipo_a], permutaciones[tipo_b])
            assert distancia == 5, (
                f"seed={seed}: {tipo_a} vs {tipo_b} distancia={distancia}, "
                f"esperado 5. {permutaciones[tipo_a]} vs {permutaciones[tipo_b]}"
            )


def test_generar_ordenes_bloque_de_tamano_1_da_el_mismo_orden_a_todos():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    rng = random.Random(1)

    ordenes = generar_ordenes_bloque([42], tipos, rng)

    assert ordenes == {tipo: [42] for tipo in tipos}


def test_generar_ordenes_bloque_de_tamano_2_funciona_con_menos_de_5_tipos():
    """
    La GUI permite deseleccionar tipos (checkboxes independientes por
    P/Q/R/S/T) para regenerar solo algunos, asi que menos de 5 tipos es
    una entrada real, no hipotetica. rng.sample(tipos, 3) reventaba con
    menos de 3 tipos.
    """
    rng = random.Random(1)
    for tipos in (['P'], ['P', 'Q'], ['P', 'Q', 'R']):
        ordenes = generar_ordenes_bloque([10, 20], tipos, rng)
        assert set(ordenes.keys()) == set(tipos)
        for orden in ordenes.values():
            assert sorted(orden) == [10, 20]


def test_generar_ordenes_bloque_de_tamano_2_reparte_3_contra_2():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    rng = random.Random(7)

    ordenes = generar_ordenes_bloque([10, 20], tipos, rng)

    assert set(ordenes.keys()) == set(tipos)
    for orden in ordenes.values():
        assert sorted(orden) == [10, 20]

    ordenes_como_tupla = [tuple(o) for o in ordenes.values()]
    conteo_directo = ordenes_como_tupla.count((10, 20))
    conteo_invertido = ordenes_como_tupla.count((20, 10))
    assert {conteo_directo, conteo_invertido} == {2, 3}


def test_generar_ordenes_bloque_de_tamano_3_da_5_ordenes_distintos():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    rng = random.Random(3)

    ordenes = generar_ordenes_bloque([1, 2, 3], tipos, rng)

    assert set(ordenes.keys()) == set(tipos)
    for orden in ordenes.values():
        assert sorted(orden) == [1, 2, 3]

    ordenes_como_tupla = [tuple(o) for o in ordenes.values()]
    assert len(set(ordenes_como_tupla)) == 5, "las 5 versiones deben recibir ordenes distintos"


def test_generar_ordenes_bloque_tamanos_reales_siempre_da_5_distintos():
    """Tamaños de bloque que realmente existen en las 3 areas: 3, 4 y 6."""
    tipos = ['P', 'Q', 'R', 'S', 'T']

    for tamano_bloque in (3, 4, 6):
        numeros = list(range(100, 100 + tamano_bloque))
        for seed in range(100):
            rng = random.Random(seed * 10 + tamano_bloque)
            ordenes = generar_ordenes_bloque(numeros, tipos, rng)

            for orden in ordenes.values():
                assert sorted(orden) == numeros

            ordenes_como_tupla = [tuple(o) for o in ordenes.values()]
            assert len(set(ordenes_como_tupla)) == 5


def test_construir_plan_cada_tipo_cubre_el_set_original_preservando_orden_de_curso():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    preguntas_por_curso = {
        'CursoA': [1, 2],
        'CursoB': [3, 4, 5],
    }

    plan = construir_plan(preguntas_por_curso, tipos, master_seed=123)

    for tipo in tipos:
        orden = plan['orden_preguntas'][tipo]
        assert sorted(orden) == [1, 2, 3, 4, 5]
        # el bloque de CursoA (preguntas 1-2) va antes que el de CursoB (3-5)
        assert sorted(orden[:2]) == [1, 2]
        assert sorted(orden[2:]) == [3, 4, 5]


def test_construir_plan_alternativas_cubre_todas_las_preguntas_con_distancia_maxima():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    preguntas_por_curso = {'CursoA': [1, 2], 'CursoB': [3, 4, 5]}

    plan = construir_plan(preguntas_por_curso, tipos, master_seed=123)

    assert set(plan['alternativas'].keys()) == {1, 2, 3, 4, 5}
    for numero_original, permutaciones in plan['alternativas'].items():
        assert set(permutaciones.keys()) == set(tipos)
        for tipo_a, tipo_b in itertools.combinations(tipos, 2):
            assert distancia_hamming(permutaciones[tipo_a], permutaciones[tipo_b]) == 5


def test_construir_plan_es_determinista_dada_la_misma_semilla():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    preguntas_por_curso = {'CursoA': [1, 2], 'CursoB': [3, 4, 5]}

    plan_1 = construir_plan(preguntas_por_curso, tipos, master_seed=999)
    plan_2 = construir_plan(preguntas_por_curso, tipos, master_seed=999)

    assert plan_1 == plan_2


def test_construir_plan_verificado_funciona_con_un_solo_tipo():
    """Regenerar un solo tipo (GUI con 4 checkboxes desmarcados) no debe
    fallar: sin pares que comparar, el umbral se cumple trivialmente."""
    preguntas_por_curso = {'CursoA': [1, 2], 'CursoB': [3, 4, 5]}

    plan, metricas, semilla_usada = construir_plan_verificado(
        preguntas_por_curso, ['P'], semillas_candidatas=[7]
    )

    assert metricas == {}
    assert sorted(plan['orden_preguntas']['P']) == [1, 2, 3, 4, 5]


def test_generar_semillas_candidatas_automaticas_da_la_cantidad_pedida_y_no_repite():
    semillas = generar_semillas_candidatas_automaticas(cantidad=20)

    assert len(semillas) == 20
    assert all(isinstance(s, int) for s in semillas)
    # 64 bits de aleatoriedad real: la probabilidad de choque es
    # despreciable, si esto falla es indicio de una fuente de
    # aleatoriedad rota (p.ej. seed fija por error)
    assert len(set(semillas)) == 20


def test_calcular_metricas_verificacion_pct_distinta_posicion():
    tipos = ['P', 'Q']
    plan = {
        'orden_preguntas': {
            'P': [1, 2, 3, 4],
            'Q': [1, 3, 2, 4],  # difiere en 2 de 4 posiciones (indices 1 y 2)
        },
        'alternativas': {},
    }

    metricas = calcular_metricas_verificacion(plan, tipos)

    assert metricas[('P', 'Q')]['pct_distinta_posicion'] == 0.5


def test_calcular_metricas_verificacion_alternativas_bajo_umbral_es_cero_por_diseno():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    preguntas_por_curso = {'CursoA': [1, 2], 'CursoB': [3, 4, 5]}
    plan = construir_plan(preguntas_por_curso, tipos, master_seed=55)

    metricas = calcular_metricas_verificacion(plan, tipos)

    for par, valores in metricas.items():
        assert valores['pares_alternativas_bajo_umbral'] == 0, par


def test_construir_plan_verificado_descarta_semillas_que_no_pasan_el_umbral():
    """
    Sobre datos reales (INGENIERIAS), ~1 de cada 3000 combinaciones
    semilla/par cae bajo el umbral de 55% (caso raro que el diseño
    preve con reintento). En vez de fijar un numero de semilla exacto
    (fragil: depende del orden interno en que la implementacion
    consume el rng), la prueba busca dinamicamente una semilla que
    falle con la implementacion actual y confirma que
    construir_plan_verificado la descarta y sigue buscando.
    """
    tipos = ['P', 'Q', 'R', 'S', 'T']
    preguntas_por_curso = _preguntas_por_curso('INGENIERIAS')
    umbral = 0.55

    semilla_que_falla = next(
        seed
        for seed in range(2000)
        if any(
            v['pct_distinta_posicion'] < umbral
            for v in calcular_metricas_verificacion(
                construir_plan(preguntas_por_curso, tipos, seed), tipos
            ).values()
        )
    )

    plan, metricas, semilla_usada = construir_plan_verificado(
        preguntas_por_curso,
        tipos,
        semillas_candidatas=itertools.chain([semilla_que_falla], range(2000)),
        umbral_pct_orden=umbral,
    )

    assert semilla_usada != semilla_que_falla, "debio descartar la semilla que no pasa el umbral"
    assert all(v['pct_distinta_posicion'] >= umbral for v in metricas.values())


def test_construir_plan_verificado_lanza_error_si_se_agotan_los_intentos():
    tipos = ['P', 'Q', 'R', 'S', 'T']
    preguntas_por_curso = _preguntas_por_curso('INGENIERIAS')

    with pytest.raises(RuntimeError):
        # umbral imposible de cumplir: fuerza a agotar los candidatos
        construir_plan_verificado(
            preguntas_por_curso, tipos, semillas_candidatas=[1, 2, 3], umbral_pct_orden=1.1
        )


def test_regresion_distribuciones_reales_nunca_salen_parecidas():
    """
    Regresion que codifica el objetivo original del rediseño ("ya no
    salen parecidas"): sobre las 3 areas reales y 50 grupos de semillas
    candidatas, construir_plan_verificado siempre entrega un plan que
    supera el umbral de diseño y cuyas alternativas nunca caen bajo el
    umbral de Hamming. Usa el mismo camino que production (con
    reintento), no construir_plan en crudo.
    """
    tipos = ['P', 'Q', 'R', 'S', 'T']
    umbral_pct_orden = 0.55

    for area in DISTRIBUCION_PREGUNTAS:
        preguntas_por_curso = _preguntas_por_curso(area)
        for grupo in range(50):
            candidatas = range(grupo * 10, grupo * 10 + 10)
            plan, metricas, _semilla = construir_plan_verificado(
                preguntas_por_curso, tipos, candidatas, umbral_pct_orden
            )

            for par, valores in metricas.items():
                assert valores['pct_distinta_posicion'] >= umbral_pct_orden, (area, grupo, par)
                assert valores['pares_alternativas_bajo_umbral'] == 0, (area, grupo, par)
