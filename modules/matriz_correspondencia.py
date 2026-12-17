# -*- coding: utf-8 -*-
"""
Generador del Excel de correspondencia (hojas Leeme, Resumen, Preguntas,
Alternativas, Auditoria). Consume el plan puro de modules.plan_examenes
y las metricas de verificacion; no depende de Word/COM. Ver
mejora-aletorizacion.md, seccion "Excel de correspondencia - rehecho".
"""

from typing import Dict, List, Tuple

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

RELLENO_ENCABEZADO = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
RELLENO_PASA_UMBRAL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
LETRAS_ALTERNATIVAS = ['A', 'B', 'C', 'D', 'E']


def _escribir_encabezado(ws: Worksheet, encabezados: List[str], fila: int = 1) -> None:
    for col, texto in enumerate(encabezados, start=1):
        celda = ws.cell(row=fila, column=col, value=texto)
        celda.font = Font(bold=True)
        celda.fill = RELLENO_ENCABEZADO


def _llenar_hoja_preguntas(ws: Worksheet, plan: dict, tipos: List[str]) -> None:
    _escribir_encabezado(ws, ['# Pregunta'] + tipos)

    num_preguntas = len(plan['orden_preguntas'][tipos[0]])
    for i in range(num_preguntas):
        fila = i + 2
        ws.cell(row=fila, column=1, value=i + 1)
        for col, tipo in enumerate(tipos, start=2):
            ws.cell(row=fila, column=col, value=plan['orden_preguntas'][tipo][i])

    ws.freeze_panes = 'B2'
    ultima_fila = num_preguntas + 1
    ultima_columna = ws.cell(row=1, column=len(tipos) + 1).column_letter
    ws.auto_filter.ref = f"A1:{ultima_columna}{ultima_fila}"

    ws.column_dimensions['A'].width = 12
    for col in range(2, len(tipos) + 2):
        ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = 10


def _llenar_hoja_resumen(
    ws: Worksheet, plan: dict, metricas: Dict[Tuple[str, str], dict], tipos: List[str],
    master_seed: int, umbral_pct_orden: float,
) -> None:
    _escribir_encabezado(
        ws, ['Tipo', 'Semilla Maestra', '# Preguntas', 'Diferencia mínima vs otras (%)', 'Pasa umbral']
    )

    for i, tipo in enumerate(tipos):
        fila = i + 2
        # sin otras versiones con quien comparar (p.ej. se regenero un
        # solo tipo) no hay diferencia que medir
        valores = [v['pct_distinta_posicion'] for par, v in metricas.items() if tipo in par]
        diferencia_minima = min(valores) if valores else None
        pasa = diferencia_minima >= umbral_pct_orden if diferencia_minima is not None else 'N/A'

        ws.cell(row=fila, column=1, value=tipo)
        ws.cell(row=fila, column=2, value=master_seed)
        ws.cell(row=fila, column=3, value=len(plan['orden_preguntas'][tipo]))
        ws.cell(row=fila, column=4, value=round(diferencia_minima * 100, 1) if diferencia_minima is not None else 'N/A')
        celda_pasa = ws.cell(row=fila, column=5, value=pasa)
        if pasa is True:
            celda_pasa.fill = RELLENO_PASA_UMBRAL

    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['D'].width = 28
    ws.column_dimensions['E'].width = 12


def _llenar_hoja_leeme(ws: Worksheet) -> None:
    lineas = [
        ("Cómo usar este archivo", None),
        (
            "Resumen",
            "Una fila por versión (P, Q, R, S, T): semilla maestra, N° de "
            "preguntas y la diferencia mínima de orden de preguntas frente "
            "a las demás versiones. Relleno verde = esa versión superó el "
            "umbral de diseño; sin relleno = no lo superó, requiere revisión.",
        ),
        (
            "Preguntas",
            "Matriz de correspondencia: para cada número de pregunta nuevo "
            "(fila) y versión (columna), el número de pregunta original en "
            "la matriz base.",
        ),
        (
            "Alternativas",
            "Para cada versión y pregunta original, a qué posición final "
            "(A-E) quedó movida cada alternativa base (A-E). Sirve para "
            "ubicar la clave: si se sabe que la alternativa base 'C' es la "
            "correcta en la pregunta original 7, esta hoja dice en qué "
            "letra quedó esa alternativa en cada versión.",
        ),
        (
            "Auditoría",
            "Semilla maestra única, fecha de generación, área y versión "
            "detectada, para trazabilidad y respaldo.",
        ),
    ]

    fila = 1
    for titulo, descripcion in lineas:
        celda_titulo = ws.cell(row=fila, column=1, value=titulo)
        celda_titulo.font = Font(bold=True)
        if descripcion:
            ws.cell(row=fila, column=2, value=descripcion)
        fila += 1

    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 100


def _llenar_hoja_auditoria(ws: Worksheet, master_seed: int, fecha: str, area: str, version: str) -> None:
    filas = [
        ('Semilla Maestra', master_seed),
        ('Fecha de generación', fecha),
        ('Área', area),
        ('Versión', version),
    ]
    for i, (param, valor) in enumerate(filas):
        fila = i + 1
        celda_param = ws.cell(row=fila, column=1, value=param)
        celda_param.font = Font(bold=True)
        ws.cell(row=fila, column=2, value=valor)

    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 20


def _mapeo_base_a_final(perm: List[int]) -> Dict[str, str]:
    """base->posicion final: perm[k] es el indice base en la posicion
    final k, asi que la posicion final de un indice base b es su indice
    dentro de perm."""
    return {LETRAS_ALTERNATIVAS[b]: LETRAS_ALTERNATIVAS[perm.index(b)] for b in range(len(perm))}


def _llenar_hoja_alternativas(ws: Worksheet, plan: dict, tipos: List[str]) -> None:
    _escribir_encabezado(ws, ['Tipo', 'Pregunta Original'] + LETRAS_ALTERNATIVAS)

    fila = 2
    for numero_original in sorted(plan['alternativas'].keys()):
        for tipo in tipos:
            perm = plan['alternativas'][numero_original][tipo]
            mapeo = _mapeo_base_a_final(perm)
            ws.cell(row=fila, column=1, value=tipo)
            ws.cell(row=fila, column=2, value=numero_original)
            for col, letra_base in enumerate(LETRAS_ALTERNATIVAS, start=3):
                ws.cell(row=fila, column=col, value=mapeo[letra_base])
            fila += 1

    ws.freeze_panes = 'A2'
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 16


def generar_workbook_correspondencia(
    plan: dict,
    metricas: Dict[Tuple[str, str], dict],
    tipos: List[str],
    master_seed: int,
    area: str,
    fecha: str,
    version: str,
    umbral_pct_orden: float = 0.55,
) -> Workbook:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_leeme = wb.create_sheet('Léeme')
    ws_resumen = wb.create_sheet('Resumen')
    ws_preguntas = wb.create_sheet('Preguntas')
    ws_alternativas = wb.create_sheet('Alternativas')
    ws_auditoria = wb.create_sheet('Auditoría')

    _llenar_hoja_leeme(ws_leeme)
    _llenar_hoja_resumen(ws_resumen, plan, metricas, tipos, master_seed, umbral_pct_orden)
    _llenar_hoja_preguntas(ws_preguntas, plan, tipos)
    _llenar_hoja_alternativas(ws_alternativas, plan, tipos)
    _llenar_hoja_auditoria(ws_auditoria, master_seed, fecha, area, version)

    return wb


def guardar_matriz_correspondencia(
    ruta: str,
    plan: dict,
    metricas: Dict[Tuple[str, str], dict],
    tipos: List[str],
    master_seed: int,
    area: str,
    fecha: str,
    version: str,
    umbral_pct_orden: float = 0.55,
) -> None:
    wb = generar_workbook_correspondencia(
        plan=plan, metricas=metricas, tipos=tipos, master_seed=master_seed,
        area=area, fecha=fecha, version=version, umbral_pct_orden=umbral_pct_orden,
    )
    wb.save(ruta)
    wb.close()
