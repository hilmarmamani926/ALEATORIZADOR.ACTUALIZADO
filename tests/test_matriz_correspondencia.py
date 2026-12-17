# -*- coding: utf-8 -*-
import openpyxl

from modules.plan_examenes import construir_plan, calcular_metricas_verificacion
from modules.matriz_correspondencia import (
    generar_workbook_correspondencia,
    guardar_matriz_correspondencia,
)

TIPOS = ['P', 'Q', 'R', 'S', 'T']
PREGUNTAS_POR_CURSO = {'CursoA': [1, 2], 'CursoB': [3, 4, 5]}


def _plan_de_prueba():
    return construir_plan(PREGUNTAS_POR_CURSO, TIPOS, master_seed=123)


def test_workbook_tiene_las_5_hojas_en_orden():
    plan = _plan_de_prueba()
    metricas = calcular_metricas_verificacion(plan, TIPOS)

    wb = generar_workbook_correspondencia(
        plan=plan,
        metricas=metricas,
        tipos=TIPOS,
        master_seed=123,
        area='INGENIERIAS',
        fecha='20260904_120000',
        version='V1',
        umbral_pct_orden=0.55,
    )

    assert wb.sheetnames == ['Léeme', 'Resumen', 'Preguntas', 'Alternativas', 'Auditoría']


def test_hoja_preguntas_mapea_numero_nuevo_a_original_por_tipo():
    plan = _plan_de_prueba()
    metricas = calcular_metricas_verificacion(plan, TIPOS)

    wb = generar_workbook_correspondencia(
        plan=plan, metricas=metricas, tipos=TIPOS, master_seed=123,
        area='INGENIERIAS', fecha='20260904_120000', version='V1',
    )
    ws = wb['Preguntas']

    assert [c.value for c in ws[1]] == ['# Pregunta'] + TIPOS
    for fila in range(2, 7):  # 5 preguntas: filas 2..6
        nuevo_numero = fila - 1
        assert ws.cell(row=fila, column=1).value == nuevo_numero
        for col, tipo in enumerate(TIPOS, start=2):
            esperado = plan['orden_preguntas'][tipo][nuevo_numero - 1]
            assert ws.cell(row=fila, column=col).value == esperado


def test_hoja_preguntas_tiene_freeze_panes_y_autofiltro():
    plan = _plan_de_prueba()
    metricas = calcular_metricas_verificacion(plan, TIPOS)

    wb = generar_workbook_correspondencia(
        plan=plan, metricas=metricas, tipos=TIPOS, master_seed=123,
        area='INGENIERIAS', fecha='20260904_120000', version='V1',
    )
    ws = wb['Preguntas']

    assert ws.freeze_panes == 'B2'
    assert ws.auto_filter.ref is not None


def _mapeo_base_a_final_esperado(perm):
    """base->posicion final, calculado directo desde la definicion de perm
    (perm[k] = indice base ubicado en la posicion final k)."""
    letras = ['A', 'B', 'C', 'D', 'E']
    return {letras[b]: letras[perm.index(b)] for b in range(5)}


def test_hoja_alternativas_mapea_base_a_posicion_final():
    plan = _plan_de_prueba()
    metricas = calcular_metricas_verificacion(plan, TIPOS)

    wb = generar_workbook_correspondencia(
        plan=plan, metricas=metricas, tipos=TIPOS, master_seed=123,
        area='INGENIERIAS', fecha='20260904_120000', version='V1',
    )
    ws = wb['Alternativas']

    assert [c.value for c in ws[1]] == ['Tipo', 'Pregunta Original', 'A', 'B', 'C', 'D', 'E']

    perm_p_1 = plan['alternativas'][1]['P']
    esperado = _mapeo_base_a_final_esperado(perm_p_1)

    fila_encontrada = None
    for fila in range(2, ws.max_row + 1):
        if ws.cell(row=fila, column=1).value == 'P' and ws.cell(row=fila, column=2).value == 1:
            fila_encontrada = fila
            break

    assert fila_encontrada is not None, "no se encontro la fila Tipo=P, Pregunta Original=1"
    for col, letra_base in enumerate(['A', 'B', 'C', 'D', 'E'], start=3):
        assert ws.cell(row=fila_encontrada, column=col).value == esperado[letra_base]


def test_hoja_resumen_una_fila_por_tipo_con_diferencia_minima_y_relleno_verde():
    plan = _plan_de_prueba()
    metricas = calcular_metricas_verificacion(plan, TIPOS)
    umbral = 0.55

    wb = generar_workbook_correspondencia(
        plan=plan, metricas=metricas, tipos=TIPOS, master_seed=123,
        area='INGENIERIAS', fecha='20260904_120000', version='V1',
        umbral_pct_orden=umbral,
    )
    ws = wb['Resumen']

    assert [c.value for c in ws[1]] == [
        'Tipo', 'Semilla Maestra', '# Preguntas', 'Diferencia mínima vs otras (%)', 'Pasa umbral'
    ]

    filas_por_tipo = {ws.cell(row=f, column=1).value: f for f in range(2, 2 + len(TIPOS))}
    assert set(filas_por_tipo.keys()) == set(TIPOS)

    for tipo in TIPOS:
        fila = filas_por_tipo[tipo]
        diferencia_minima = min(
            v['pct_distinta_posicion']
            for par, v in metricas.items()
            if tipo in par
        )
        pasa = diferencia_minima >= umbral

        assert ws.cell(row=fila, column=2).value == 123
        assert ws.cell(row=fila, column=3).value == len(plan['orden_preguntas'][tipo])
        assert ws.cell(row=fila, column=4).value == round(diferencia_minima * 100, 1)
        assert ws.cell(row=fila, column=5).value == pasa

        relleno = ws.cell(row=fila, column=5).fill.start_color.rgb or ''
        if pasa:
            assert relleno.endswith('C6EFCE'), f"{tipo}: deberia tener relleno verde, tiene {relleno}"
        else:
            assert not relleno.endswith('C6EFCE'), f"{tipo}: no deberia tener relleno verde"


def test_hoja_auditoria_contiene_semilla_unica_fecha_area_version():
    plan = _plan_de_prueba()
    metricas = calcular_metricas_verificacion(plan, TIPOS)

    wb = generar_workbook_correspondencia(
        plan=plan, metricas=metricas, tipos=TIPOS, master_seed=123,
        area='INGENIERIAS', fecha='20260904_120000', version='V1',
    )
    ws = wb['Auditoría']

    valores = {ws.cell(row=f, column=1).value: ws.cell(row=f, column=2).value for f in range(1, ws.max_row + 1)}

    assert valores['Semilla Maestra'] == 123
    assert valores['Fecha de generación'] == '20260904_120000'
    assert valores['Área'] == 'INGENIERIAS'
    assert valores['Versión'] == 'V1'
    # no debe haber "sub-semillas por version": una sola semilla en toda la hoja
    assert list(valores.values()).count(123) == 1


def test_hoja_resumen_con_un_solo_tipo_no_revienta_y_marca_no_aplica():
    """Regenerar un solo tipo (GUI con 4 checkboxes desmarcados) deja
    `metricas` vacio: no hay 'otras versiones' con quien comparar."""
    plan = construir_plan(PREGUNTAS_POR_CURSO, ['P'], master_seed=123)
    metricas = calcular_metricas_verificacion(plan, ['P'])

    wb = generar_workbook_correspondencia(
        plan=plan, metricas=metricas, tipos=['P'], master_seed=123,
        area='INGENIERIAS', fecha='20260904_120000', version='V1',
    )
    ws = wb['Resumen']

    assert ws.cell(row=2, column=1).value == 'P'
    assert ws.cell(row=2, column=4).value == 'N/A'
    assert ws.cell(row=2, column=5).value == 'N/A'


def test_hoja_leeme_menciona_las_demas_hojas_y_la_clave():
    plan = _plan_de_prueba()
    metricas = calcular_metricas_verificacion(plan, TIPOS)

    wb = generar_workbook_correspondencia(
        plan=plan, metricas=metricas, tipos=TIPOS, master_seed=123,
        area='INGENIERIAS', fecha='20260904_120000', version='V1',
    )
    ws = wb['Léeme']

    texto = ' '.join(
        str(celda.value) for fila in ws.iter_rows() for celda in fila if celda.value
    )

    for hoja in ['Resumen', 'Preguntas', 'Alternativas', 'Auditoría']:
        assert hoja in texto, f"el Léeme no menciona la hoja '{hoja}'"
    assert 'clave' in texto.lower()


def test_guardar_matriz_correspondencia_escribe_un_archivo_leible(tmp_path):
    plan = _plan_de_prueba()
    metricas = calcular_metricas_verificacion(plan, TIPOS)
    ruta = tmp_path / "V1_MATRIZ_CORRESPONDENCIA_INGENIERIAS_20260904.xlsx"

    guardar_matriz_correspondencia(
        str(ruta),
        plan=plan, metricas=metricas, tipos=TIPOS, master_seed=123,
        area='INGENIERIAS', fecha='20260904_120000', version='V1',
    )

    assert ruta.exists()
    wb = openpyxl.load_workbook(str(ruta))
    assert wb.sheetnames == ['Léeme', 'Resumen', 'Preguntas', 'Alternativas', 'Auditoría']
    assert wb['Auditoría'].cell(row=1, column=2).value == 123
