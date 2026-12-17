# -*- coding: utf-8 -*-
"""
Gestion de operaciones con Microsoft Word via COM (pywin32).
Incluye context manager y proteccion contra procesos zombie.
"""

import os
import re
import time
import atexit
import logging
from typing import List, Tuple

import win32com.client as win32
import pythoncom

from modules.config_manager import FormatoExamen
from modules.constantes import AREAS_ENCABEZADO

logger = logging.getLogger(__name__)

# Registro global de instancias activas para limpieza con atexit
_instancias_activas = []


def _limpiar_instancias_word():
    """Cierra todas las instancias de Word registradas al salir del proceso."""
    for instancia in _instancias_activas:
        try:
            if instancia.word_app:
                instancia.word_app.Quit()
                instancia.word_app = None
                logger.info("Word zombie cerrado por atexit")
        except Exception:
            pass


atexit.register(_limpiar_instancias_word)


class WordManager:
    """
    Gestiona todas las operaciones con Microsoft Word usando win32com.
    Implementa reintentos automaticos, context manager y limpieza atexit.
    """

    def __init__(self):
        self.word_app = None
        self.max_retries = 3
        self.retry_delay = 2
        _instancias_activas.append(self)

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.cerrar_word()
        return False

    def __del__(self):
        try:
            if self in _instancias_activas:
                _instancias_activas.remove(self)
        except Exception:
            pass

    def iniciar_word(self, visible: bool = False) -> bool:
        """Inicia una instancia de Microsoft Word"""
        for intento in range(self.max_retries):
            try:
                pythoncom.CoInitialize()
                self.word_app = win32.gencache.EnsureDispatch('Word.Application')
                self.word_app.Visible = visible
                self.word_app.DisplayAlerts = False
                logger.info("Microsoft Word iniciado correctamente")
                return True
            except Exception as e:
                logger.warning(f"Intento {intento + 1} fallido al iniciar Word: {e}")
                time.sleep(self.retry_delay)
                try:
                    self.word_app = win32.Dispatch('Word.Application')
                    self.word_app.Visible = visible
                    self.word_app.DisplayAlerts = False
                    return True
                except Exception as e2:
                    logger.warning(f"Intento alternativo fallido: {e2}")
        logger.error("No se pudo iniciar Microsoft Word después de varios intentos")
        return False

    def cerrar_word(self):
        """Cierra la instancia de Word de forma segura"""
        try:
            if self.word_app:
                self.word_app.Quit()
                self.word_app = None
                pythoncom.CoUninitialize()
                logger.info("Microsoft Word cerrado correctamente")
        except Exception as e:
            logger.error(f"Error al cerrar Word: {e}")
            self.word_app = None

    def abrir_documento(self, ruta: str, solo_lectura: bool = True):
        """Abre un documento de Word"""
        if not self.word_app:
            raise Exception("Word no está iniciado")

        ruta_absoluta = os.path.abspath(ruta)
        if not os.path.exists(ruta_absoluta):
            raise FileNotFoundError(f"Archivo no encontrado: {ruta_absoluta}")

        for intento in range(self.max_retries):
            try:
                doc = self.word_app.Documents.Open(
                    ruta_absoluta,
                    ReadOnly=solo_lectura,
                    AddToRecentFiles=False
                )
                logger.debug(f"Documento abierto: {ruta_absoluta}")
                return doc
            except Exception as e:
                logger.warning(f"Intento {intento + 1} fallido al abrir documento: {e}")
                time.sleep(self.retry_delay)

        raise Exception(f"No se pudo abrir el documento: {ruta_absoluta}")

    def crear_documento(self):
        """Crea un nuevo documento de Word"""
        if not self.word_app:
            raise Exception("Word no está iniciado")

        doc = self.word_app.Documents.Add()
        logger.debug("Nuevo documento creado")
        return doc

    def guardar_documento(self, doc, ruta: str):
        """Guarda el documento en la ruta especificada"""
        ruta_absoluta = os.path.abspath(ruta)
        directorio = os.path.dirname(ruta_absoluta)

        if not os.path.exists(directorio):
            os.makedirs(directorio)

        for intento in range(self.max_retries):
            try:
                doc.SaveAs2(ruta_absoluta, FileFormat=16)
                logger.info(f"Documento guardado: {ruta_absoluta}")
                return True
            except Exception as e:
                logger.warning(f"Intento {intento + 1} fallido al guardar: {e}")
                time.sleep(self.retry_delay)

        raise Exception(f"No se pudo guardar el documento: {ruta_absoluta}")

    def cerrar_documento(self, doc, guardar: bool = False):
        """Cierra un documento"""
        try:
            doc.Close(SaveChanges=guardar)
            logger.debug("Documento cerrado")
        except Exception as e:
            logger.error(f"Error al cerrar documento: {e}")

    def copiar_tabla(self, doc_origen, tabla_index: int, doc_destino):
        """Copia una tabla completa de un documento a otro."""
        try:
            if tabla_index > doc_origen.Tables.Count:
                raise IndexError(f"Índice de tabla {tabla_index} fuera de rango")

            tabla = doc_origen.Tables(tabla_index)
            tabla.Range.Copy()

            rango_destino = doc_destino.Content
            rango_destino.Collapse(Direction=0)
            rango_destino.Paste()

            rango_destino = doc_destino.Content
            rango_destino.Collapse(Direction=0)
            rango_destino.InsertParagraphAfter()

            # Las listas de alternativas de los documentos fuente comparten
            # identificadores al pegarlas. Usar una sola plantilla para las
            # cinco filas reinicia cada pregunta en A y continúa hasta E.
            tabla_destino = doc_destino.Tables(doc_destino.Tables.Count)
            primera_lista = tabla_destino.Cell(2, 1).Range.Paragraphs(1).Range.ListFormat
            plantilla = primera_lista.ListTemplate
            for indice in range(2, 7):
                lista = tabla_destino.Cell(indice, 1).Range.Paragraphs(1).Range.ListFormat
                lista.ApplyListTemplateWithLevel(
                    plantilla,
                    indice != 2,
                    2,
                    2,
                    1,
                )

            logger.debug(f"Tabla {tabla_index} copiada exitosamente")
            return True
        except Exception as e:
            logger.error(f"Error al copiar tabla {tabla_index}: {e}")
            raise

    def copiar_contenido_tabla(self, doc_origen, tabla_index: int, doc_destino,
                               revisar_fila=None):
        """
        Copia el contenido de una tabla (sin estructura) al documento destino.
        Usa FormattedText para preservar formato, MathType, imagenes y objetos OLE.
        No requiere ConvertToText, evita el bug de cursivas en viñetas.
        """
        try:
            if tabla_index > doc_origen.Tables.Count:
                raise IndexError(f"Índice de tabla {tabla_index} fuera de rango")

            tabla = doc_origen.Tables(tabla_index)
            filas = tabla.Rows
            selection = self.word_app.Selection

            # Mover cursor al final del documento
            selection.EndKey(Unit=6)

            # Copiar el enunciado y las alternativas en orden.
            for i in range(1, filas.Count + 1):
                rango_fila = filas(i).Cells(1).Range
                if revisar_fila is not None:
                    revisar_fila(tabla_index, i, rango_fila)
                selection.Range.FormattedText = rango_fila.FormattedText
                selection.EndKey(Unit=6)

            logger.debug(f"Contenido de tabla {tabla_index} copiado exitosamente")
            return True
        except Exception as e:
            logger.error(f"Error al copiar contenido de tabla {tabla_index}: {e}")
            raise

    def copiar_contenido_tabla_aleatorizado(self, doc_origen, tabla_index: int,
                                             doc_destino, nuevo_numero: int,
                                             orden_alternativas: List[int]):
        """
        Copia contenido de tabla al destino, con las alternativas en el
        orden explicito de `orden_alternativas` (ver modules.plan_examenes:
        orden_alternativas[k] es el indice base, 0-4, de la alternativa
        que va en la posicion final k). Usa FormattedText, sin
        ConvertToText ni intercambio de filas en Word.
        """
        try:
            if tabla_index > doc_origen.Tables.Count:
                raise IndexError(f"Índice de tabla {tabla_index} fuera de rango")

            tabla = doc_origen.Tables(tabla_index)
            filas = tabla.Rows
            selection = self.word_app.Selection

            # Mover cursor al final del documento
            selection.EndKey(Unit=6)

            # La numeración automática de Word se guarda aparte del texto.
            selection.Range.FormattedText = filas(1).Cells(1).Range.FormattedText
            selection.EndKey(Unit=6)

            # Filas 2-6 = alternativas base A-E; reordenar segun el plan
            alternativas = [filas(2 + indice_base) for indice_base in orden_alternativas]

            for alt_fila in alternativas:
                selection.Range.FormattedText = alt_fila.Cells(1).Range.FormattedText
                selection.EndKey(Unit=6)

            logger.debug("Tabla %s copiada como pregunta %s", tabla_index, nuevo_numero)
            return True
        except Exception as e:
            logger.error(f"Error al copiar contenido de tabla aleatorizado {tabla_index}: {e}")
            raise

    def validar_tabla_pregunta(self, tabla) -> Tuple[bool, str]:
        """Valida que una tabla tenga el formato correcto (6 filas, 1 columna)."""
        try:
            num_filas = tabla.Rows.Count
            if num_filas != 6:
                return False, f"La tabla debe tener 6 filas, tiene {num_filas}"

            num_columnas = tabla.Columns.Count
            if num_columnas != 1:
                return False, f"La tabla debe tener 1 columna, tiene {num_columnas}"

            texto_pregunta = tabla.Cell(1, 1).Range.Text.strip()
            if not re.match(r'^\d+\.', texto_pregunta):
                return False, f"Fila 1 debe iniciar con número y punto: '{texto_pregunta[:50]}...'"

            letras_esperadas = ['A)', 'B)', 'C)', 'D)', 'E)']
            for i, letra in enumerate(letras_esperadas, start=2):
                texto_celda = tabla.Cell(i, 1).Range.Text.strip()
                if not texto_celda.upper().startswith(letra):
                    return False, f"Fila {i} debe iniciar con '{letra}', encontrado: '{texto_celda[:30]}...'"

            return True, "Tabla válida"

        except Exception as e:
            return False, f"Error al validar tabla: {str(e)}"

    def configurar_formato_documento(self, doc, formato: FormatoExamen):
        """Configura margenes, columnas y formato general del documento"""
        try:
            cm_to_points = 28.35

            ANCHO_PAGINA = 21.59  # cm
            ALTO_PAGINA = 33.02   # cm

            for section in doc.Sections:
                setup = section.PageSetup

                setup.PageWidth = ANCHO_PAGINA * cm_to_points
                setup.PageHeight = ALTO_PAGINA * cm_to_points

                setup.TopMargin = formato.margen_superior * cm_to_points
                setup.BottomMargin = formato.margen_inferior * cm_to_points
                setup.LeftMargin = formato.margen_izquierdo * cm_to_points
                setup.RightMargin = formato.margen_derecho * cm_to_points

                if formato.columnas > 1:
                    setup.TextColumns.SetCount(formato.columnas)
                    setup.TextColumns.EvenlySpaced = True
                    setup.TextColumns.LineBetween = True
                    if hasattr(formato, 'espacio_columnas'):
                        setup.TextColumns.Spacing = formato.espacio_columnas * cm_to_points

            logger.info("Formato de documento configurado (21.59cm x 33.02cm)")
        except Exception as e:
            logger.error(f"Error al configurar formato: {e}")
            raise

    def configurar_pie_pagina(self, doc, texto_izquierda: str = "DIRECCIÓN DE ADMISIÓN",
                               formato: FormatoExamen = None):
        """Configura pie de pagina con texto izquierda, numero de pagina derecha y linea separadora."""
        try:
            if formato is None:
                formato = FormatoExamen()

            for section in doc.Sections:
                footer = section.Footers(1)
                footer_range = footer.Range

                page_width = section.PageSetup.PageWidth - section.PageSetup.LeftMargin - section.PageSetup.RightMargin

                footer_range.ParagraphFormat.TabStops.ClearAll()
                footer_range.ParagraphFormat.TabStops.Add(Position=page_width, Alignment=2)

                footer_range.Text = texto_izquierda + "\t"

                end_range = footer.Range
                end_range.Collapse(Direction=0)
                end_range.Fields.Add(Range=end_range, Type=33)

                footer_range = footer.Range
                footer_range.Font.Name = "Cambria"
                footer_range.Font.Size = 11
                footer_range.Font.Bold = True
                footer_range.ParagraphFormat.SpaceBefore = 0
                footer_range.ParagraphFormat.SpaceAfter = 0

                footer_range.ParagraphFormat.Borders(-1).LineStyle = 1
                footer_range.ParagraphFormat.Borders(-1).LineWidth = 4
                footer_range.ParagraphFormat.Borders(-1).Color = 0

            logger.info("Pie de página configurado")
        except Exception as e:
            logger.error(f"Error al configurar pie de página: {e}")
            raise

    def configurar_encabezado(self, doc, area: str, texto_derecha: str,
                               tipo_examen: str = "GENERAL", periodo: str = "2027-I",
                               formato: FormatoExamen = None, tamano_offset: int = 1):
        """
        Configura el encabezado del documento con linea negra debajo.
        Metodo unificado para machote y examenes tipo.

        Args:
            doc: Documento de Word
            area: Area academica
            texto_derecha: Texto a mostrar en la derecha (ej: "INGENIERIAS - MACHOTE")
            tipo_examen: Tipo de examen (GENERAL, CEPREUNA, etc.)
            periodo: Periodo (2027-I, 2027-II)
            formato: Formato del examen
            tamano_offset: Cuanto reducir el tamano de fuente respecto al cuerpo (1 para machote, 2 para examen)
        """
        try:
            if formato is None:
                formato = FormatoExamen()

            for section in doc.Sections:
                header = section.Headers(1)
                header_range = header.Range

                page_width = section.PageSetup.PageWidth - section.PageSetup.LeftMargin - section.PageSetup.RightMargin
                center_pos = page_width / 2
                right_pos = page_width

                header_range.ParagraphFormat.TabStops.ClearAll()
                header_range.ParagraphFormat.TabStops.Add(Position=center_pos, Alignment=1)
                header_range.ParagraphFormat.TabStops.Add(Position=right_pos, Alignment=2)

                texto_izquierda = "UNIVERSIDAD NACIONAL DEL ALTIPLANO"
                texto_centro = f"{tipo_examen.upper()} {periodo}"

                header_range.Text = f"{texto_izquierda}\t{texto_centro}\t{texto_derecha}"

                parrafo_texto = header.Range.Paragraphs(1).Range
                parrafo_texto.Font.Name = "Cambria"
                parrafo_texto.Font.Size = 10
                parrafo_texto.Font.Bold = True
                parrafo_texto.ParagraphFormat.SpaceBefore = 0
                parrafo_texto.ParagraphFormat.SpaceAfter = 0
                parrafo_texto.ParagraphFormat.Borders(-3).LineStyle = 1
                parrafo_texto.ParagraphFormat.Borders(-3).LineWidth = 4
                parrafo_texto.ParagraphFormat.Borders(-3).Color = 0

            logger.info("Encabezado configurado")
        except Exception as e:
            logger.error(f"Error al configurar encabezado: {e}")
            raise

    def configurar_encabezado_matriz(self, doc, area: str, tipo_examen: str = "GENERAL",
                                       periodo: str = "2027-I", version: str = "V1",
                                       formato: FormatoExamen = None):
        """Configura encabezado de matriz consolidada."""
        try:
            if formato is None:
                formato = FormatoExamen()

            area_mostrar = AREAS_ENCABEZADO.get(area.upper(), area.upper())

            for section in doc.Sections:
                header = section.Headers(1)
                header_range = header.Range

                page_width = section.PageSetup.PageWidth - section.PageSetup.LeftMargin - section.PageSetup.RightMargin
                center_pos = page_width / 2
                right_pos = page_width

                header_range.ParagraphFormat.TabStops.ClearAll()
                header_range.ParagraphFormat.TabStops.Add(Position=center_pos, Alignment=1)
                header_range.ParagraphFormat.TabStops.Add(Position=right_pos, Alignment=2)

                texto_izquierda = f"MATRIZ {area_mostrar}"
                texto_centro = f"{tipo_examen.upper()} {periodo}"
                texto_derecha = version.upper()

                header_range.Text = f"{texto_izquierda}\t{texto_centro}\t{texto_derecha}"

                parrafo_texto = header.Range.Paragraphs(1).Range
                parrafo_texto.Font.Name = "Cambria"
                parrafo_texto.Font.Size = 10
                parrafo_texto.Font.Bold = True
                parrafo_texto.ParagraphFormat.SpaceBefore = 0
                parrafo_texto.ParagraphFormat.SpaceAfter = 0
                parrafo_texto.ParagraphFormat.Borders(-3).LineStyle = 1
                parrafo_texto.ParagraphFormat.Borders(-3).LineWidth = 4
                parrafo_texto.ParagraphFormat.Borders(-3).Color = 0

            logger.info("Encabezado de matriz configurado")
        except Exception as e:
            logger.error(f"Error al configurar encabezado de matriz: {e}")
            raise

    def configurar_encabezado_machote(self, doc, area: str, tipo_examen: str = "GENERAL",
                                       periodo: str = "2027-I", version: str = "V1",
                                       formato: FormatoExamen = None):
        """Configura encabezado de machote: UNAP | PROCESO | ÁREA - MACHOTE - V#"""
        try:
            if formato is None:
                formato = FormatoExamen()

            area_mostrar = AREAS_ENCABEZADO.get(area.upper(), area.upper())

            for section in doc.Sections:
                header = section.Headers(1)
                header_range = header.Range

                page_width = section.PageSetup.PageWidth - section.PageSetup.LeftMargin - section.PageSetup.RightMargin
                center_pos = page_width / 2
                right_pos = page_width

                header_range.ParagraphFormat.TabStops.ClearAll()
                header_range.ParagraphFormat.TabStops.Add(Position=center_pos, Alignment=1)
                header_range.ParagraphFormat.TabStops.Add(Position=right_pos, Alignment=2)

                texto_izquierda = "UNIVERSIDAD NACIONAL DEL ALTIPLANO"
                texto_centro = f"{tipo_examen.upper()} {periodo}"
                texto_derecha = f"{area_mostrar} - MACHOTE - {version.upper()}"

                header_range.Text = f"{texto_izquierda}\t{texto_centro}\t{texto_derecha}"

                parrafo_texto = header.Range.Paragraphs(1).Range
                parrafo_texto.Font.Name = "Cambria"
                parrafo_texto.Font.Size = 10
                parrafo_texto.Font.Bold = True
                parrafo_texto.ParagraphFormat.SpaceBefore = 0
                parrafo_texto.ParagraphFormat.SpaceAfter = 0
                parrafo_texto.ParagraphFormat.Borders(-3).LineStyle = 1
                parrafo_texto.ParagraphFormat.Borders(-3).LineWidth = 4
                parrafo_texto.ParagraphFormat.Borders(-3).Color = 0

            logger.info("Encabezado de machote configurado")
        except Exception as e:
            logger.error(f"Error al configurar encabezado de machote: {e}")
            raise

    def configurar_encabezado_examen(self, doc, area: str, tipo: str, tipo_examen: str = "GENERAL",
                                      periodo: str = "2027-I", formato: FormatoExamen = None):
        """Configura encabezado de examen tipo (wrapper del metodo unificado)."""
        area_mostrar = AREAS_ENCABEZADO.get(area.upper(), area.upper())
        texto_derecha = f"{area_mostrar} – TIPO DE PRUEBA {tipo.upper()}"
        self.configurar_encabezado(doc, area, texto_derecha, tipo_examen, periodo, formato, tamano_offset=2)
