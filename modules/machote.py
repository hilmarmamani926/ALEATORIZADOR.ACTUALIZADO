# -*- coding: utf-8 -*-
"""
Modulo de machote: genera el examen plantilla base desde la matriz consolidada.
"""

import os
import logging
import re
import traceback
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from typing import Tuple

from pywintypes import com_error

from modules.word_manager import WordManager
from modules.config_manager import FormatoExamen
from modules.consolidacion import (
    _leer_xml_con_prefijos,
    _serializar_xml_con_prefijos_raiz,
)

logger = logging.getLogger(__name__)

_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS = {"w": _NS_W}
_W = f"{{{_NS_W}}}"
_CONTENIDO_PARRAFO = {_W + etiqueta for etiqueta in ("drawing", "pict", "object", "br", "sym")}
_CONTENIDO_PARRAFO.add("{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath")
_WD_ALIGN_PARAGRAPH_JUSTIFY = 3
_NUMERO = r"(?:\d+(?:[.,]\d+)*|[.,]\d+)"
_UNIDAD = r"(?:mm|cm|km|m|mg|kg|g|mL|L|ms|min|s|h|Hz|N|Pa|J|W|V|A|mol|°[CF]?)"
_ALTERNATIVA_NUMERICA = re.compile(
    rf"[+−-]?{_NUMERO}(?:\s*/\s*{_NUMERO})?"
    rf"(?:\s*(?:%|{_UNIDAD}[²³]?(?:\s*/\s*{_UNIDAD}[²³]?)?))?"
)
_DETERMINANTE = (
    r"el|la|los|las|un|una|unos|unas|mi|mis|tu|tus|su|sus|"
    r"nuestr[oa]s?|vuestr[oa]s?|este|esta|estos|estas|ese|esa|esos|esas|"
    r"aquel|aquella|aquellos|aquellas"
)
_ALTERNATIVA_BREVE = re.compile(
    rf"[^\w]*(?:(?i:{_DETERMINANTE})\s+)?[^\W\d_]+(?:[-‑'’][^\W\d_]+)*[^\w]*"
)


def _incidencias_justificacion_fila(fila, rango):
    """Devuelve los avisos de justificación del texto de una fila."""
    if fila == 1:
        ubicacion = "Enunciado"
    elif fila <= 6:
        ubicacion = f"Alternativa {'ABCDE'[fila - 2]}"
    else:
        ubicacion = f"Fila {fila}"

    parrafos = []
    for parrafo in rango.Paragraphs:
        contenido = parrafo.Range.Text
        texto = " ".join(
            contenido.replace("\x07", "").replace("\x01", "").replace("\x08", "").replace("\ufffc", "").split()
        )
        parrafos.append((parrafo, texto))

    texto_fila = " ".join(texto for _, texto in parrafos if texto)
    if 2 <= fila <= 6 and (
        _ALTERNATIVA_NUMERICA.fullmatch(texto_fila) or _ALTERNATIVA_BREVE.fullmatch(texto_fila)
    ):
        return

    for indice, (parrafo, texto) in enumerate(parrafos, start=1):
        posicion = f"{ubicacion} · Párrafo {indice}" if len(parrafos) > 1 else ubicacion
        if texto and parrafo.Alignment != _WD_ALIGN_PARAGRAPH_JUSTIFY:
            fragmento = texto if len(texto) <= 85 else texto[:82] + "…"
            yield f"{posicion} — {fragmento}"


def _agregar_keep_next(parrafo, *, mantener: bool | None = None) -> None:
    """Hace que Word mantenga este párrafo junto al bloque que le sigue."""
    propiedades = parrafo.find("./w:pPr", _NS)
    if propiedades is None:
        propiedades = ET.Element(_W + "pPr")
        parrafo.insert(0, propiedades)
    keep_next = propiedades.find("./w:keepNext", _NS)
    if keep_next is None:
        keep_next = ET.Element(_W + "keepNext")
        estilo = propiedades.find("./w:pStyle", _NS)
        posicion = list(propiedades).index(estilo) + 1 if estilo is not None else 0
        propiedades.insert(posicion, keep_next)
    if mantener is not None:
        keep_next.set(_W + "val", "1" if mantener else "0")


def _agregar_keep_lines(parrafo, *, activar: bool = False) -> None:
    """Evita que Word divida las líneas de un párrafo entre páginas o columnas."""
    propiedades = parrafo.find("./w:pPr", _NS)
    if propiedades is None:
        propiedades = ET.Element(_W + "pPr")
        parrafo.insert(0, propiedades)
    keep_lines = propiedades.find("./w:keepLines", _NS)
    if keep_lines is None:
        keep_lines = ET.Element(_W + "keepLines")
        estilo = propiedades.find("./w:pStyle", _NS)
        posicion = list(propiedades).index(estilo) + 1 if estilo is not None else 0
        if propiedades.find("./w:keepNext", _NS) is not None:
            posicion = max(posicion, list(propiedades).index(propiedades.find("./w:keepNext", _NS)) + 1)
        propiedades.insert(posicion, keep_lines)
    if activar:
        keep_lines.set(_W + "val", "1")


def _crear_lista_independiente(numeracion, num_id: int, abstract_id: str, nivel: str = "0"):
    """Crea una instancia de lista de Word que reinicia el nivel indicado en 1."""
    nueva_lista = ET.Element(_W + "num", {_W + "numId": str(num_id)})
    ET.SubElement(nueva_lista, _W + "abstractNumId", {_W + "val": abstract_id})
    override = ET.SubElement(nueva_lista, _W + "lvlOverride", {_W + "ilvl": nivel})
    ET.SubElement(override, _W + "startOverride", {_W + "val": "1"})
    limpieza = numeracion.find("./w:numIdMacAtCleanup", _NS)
    if limpieza is None:
        numeracion.append(nueva_lista)
    else:
        numeracion.insert(list(numeracion).index(limpieza), nueva_lista)
    return nueva_lista


def _agrupar_alternativas_documento(
    ruta_docx: str, *, total_preguntas: int | None = None, quitar_blanco_inicial: bool = False
) -> None:
    """Reinicia la lista A–E y mantiene juntos los párrafos de cada pregunta."""
    ruta_temporal = ruta_docx + ".tmp"
    try:
        with zipfile.ZipFile(ruta_docx, "r") as origen:
            datos_documento = origen.read("word/document.xml")
            datos_numeracion = origen.read("word/numbering.xml")
            documento = _leer_xml_con_prefijos(datos_documento)
            numeracion = _leer_xml_con_prefijos(datos_numeracion)

            nums = {
                n.get(_W + "numId"): n
                for n in numeracion.findall("./w:num", _NS)
            }
            abstractos = {
                a.get(_W + "abstractNumId"): a
                for a in numeracion.findall("./w:abstractNum", _NS)
            }
            cuerpo = documento.find("./w:body", _NS)
            elementos_cuerpo = list(cuerpo)
            indices_elementos = {id(elemento): indice for indice, elemento in enumerate(elementos_cuerpo)}
            parrafos_letra = []
            parrafos_numero = set()
            for parrafo in cuerpo.findall("./w:p", _NS):
                num_id = parrafo.find("./w:pPr/w:numPr/w:numId", _NS)
                nivel_el = parrafo.find("./w:pPr/w:numPr/w:ilvl", _NS)
                if num_id is None:
                    continue
                definicion = nums.get(num_id.get(_W + "val"))
                abstract_id = (
                    definicion.find("./w:abstractNumId", _NS)
                    if definicion is not None else None
                )
                abstracto = abstractos.get(abstract_id.get(_W + "val")) if abstract_id is not None else None
                nivel = nivel_el.get(_W + "val") if nivel_el is not None else "0"
                nivel_def = abstracto.find(f'./w:lvl[@w:ilvl="{nivel}"]', _NS) if abstracto is not None else None
                formato = nivel_def.find("./w:numFmt", _NS) if nivel_def is not None else None
                marcador = nivel_def.find("./w:lvlText", _NS) if nivel_def is not None else None
                texto_marcador = marcador.get(_W + "val", "") if marcador is not None else ""
                if (
                    formato is not None
                    and formato.get(_W + "val") == "upperLetter"
                    and texto_marcador.endswith(")")
                ):
                    parrafos_letra.append((parrafo, num_id, nivel, definicion, indices_elementos[id(parrafo)]))
                elif formato is not None and formato.get(_W + "val") == "decimal":
                    parrafos_numero.add(indices_elementos[id(parrafo)])

            es_examen_tipo = total_preguntas is not None
            if es_examen_tipo:
                enunciados = sorted(parrafos_numero)
                if len(enunciados) != total_preguntas:
                    raise ValueError(
                        f"Se esperaban {total_preguntas} enunciados con numeración automática; "
                        f"se encontraron {len(enunciados)}"
                    )
                alternativas_por_posicion = {alternativa[4]: alternativa for alternativa in parrafos_letra}
                grupos = []
                for numero, (inicio, fin) in enumerate(zip(enunciados, enunciados[1:] + [len(elementos_cuerpo)]), 1):
                    grupo = [
                        alternativas_por_posicion[indice]
                        for indice in range(inicio + 1, fin)
                        if indice in alternativas_por_posicion
                    ]
                    if len(grupo) != 5:
                        raise ValueError(
                            f"Pregunta {numero}: se esperaban cinco alternativas con numeración automática "
                            f"y se encontraron {len(grupo)}"
                        )
                    grupos.append((inicio, fin, grupo))
            elif not parrafos_letra or len(parrafos_letra) % 5:
                raise ValueError(
                    f"Se esperaban bloques completos de cinco alternativas; "
                    f"se encontraron {len(parrafos_letra)} párrafos con lista A-E"
                )
            else:
                grupos = []
                for inicio in range(0, len(parrafos_letra), 5):
                    grupo = parrafos_letra[inicio:inicio + 5]
                    indice_pregunta = next(
                        (indice for indice in range(grupo[0][4] - 1, -1, -1) if indice in parrafos_numero),
                        None,
                    )
                    if indice_pregunta is None:
                        raise ValueError(f"No se encontró el enunciado del bloque A-E {inicio // 5 + 1}")
                    grupos.append((indice_pregunta, grupo[-1][4] + 1, grupo))

            siguiente_id = max((int(num_id) for num_id in nums), default=0) + 1
            for indice_pregunta, limite_bloque, grupo in grupos:
                fin_bloque = grupo[-1][4]
                if es_examen_tipo:
                    # Word puede pegar más párrafos o tablas en la alternativa E.
                    for indice in range(fin_bloque + 1, limite_bloque):
                        elemento = elementos_cuerpo[indice]
                        if elemento.tag == _W + "sectPr":
                            break
                        tiene_contenido = elemento.tag == _W + "tbl" or any(
                            nodo.tag in _CONTENIDO_PARRAFO
                            or bool(nodo.tag == _W + "t" and (nodo.text or "").strip())
                            for nodo in elemento.iter()
                        )
                        if tiene_contenido:
                            fin_bloque = indice

                # Las tablas flotantes se devuelven al flujo del enunciado.
                # Solo se enlazan los párrafos principales de esta pregunta;
                # el método y el formato interno de copia permanecen intactos.
                ultimo_elemento = elementos_cuerpo[fin_bloque]
                for elemento in elementos_cuerpo[indice_pregunta:fin_bloque + 1]:
                    if elemento.tag == _W + "p":
                        _agregar_keep_lines(elemento, activar=es_examen_tipo)
                        if es_examen_tipo:
                            _agregar_keep_next(elemento, mantener=elemento is not ultimo_elemento)
                        elif elemento is not ultimo_elemento:
                            _agregar_keep_next(elemento)
                    elif elemento.tag == _W + "tbl":
                        propiedades_tabla = elemento.find("./w:tblPr", _NS)
                        if propiedades_tabla is not None:
                            posicion_tabla = propiedades_tabla.find("./w:tblpPr", _NS)
                            if posicion_tabla is not None:
                                propiedades_tabla.remove(posicion_tabla)

                        filas_tabla = elemento.findall("./w:tr", _NS)
                        # Mantiene las tablas y sus filas con el enunciado. Los
                        # identificadores de listas dentro de las celdas se
                        # conservan tal como llegan desde la matriz consolidada.
                        parrafos_tabla = elemento.findall("./w:tr/w:tc//w:p", _NS)
                        ultimo_parrafo = parrafos_tabla[-1] if parrafos_tabla else None
                        for fila in filas_tabla:
                            propiedades_fila = fila.find("./w:trPr", _NS)
                            if propiedades_fila is None:
                                propiedades_fila = ET.Element(_W + "trPr")
                                fila.insert(0, propiedades_fila)
                            cant_split = propiedades_fila.find("./w:cantSplit", _NS)
                            if cant_split is None:
                                cant_split = ET.SubElement(propiedades_fila, _W + "cantSplit")
                            if es_examen_tipo:
                                cant_split.set(_W + "val", "1")
                            parrafos_fila = fila.findall("./w:tc//w:p", _NS)
                            for parrafo_fila in parrafos_fila:
                                _agregar_keep_lines(parrafo_fila, activar=es_examen_tipo)
                                mantener = elemento is not ultimo_elemento or parrafo_fila is not ultimo_parrafo
                                _agregar_keep_next(parrafo_fila, mantener=mantener if es_examen_tipo else None)

                primera_definicion = grupo[0][3]
                abstract_id = primera_definicion.find("./w:abstractNumId", _NS).get(_W + "val")
                nuevo_num = _crear_lista_independiente(
                    numeracion, siguiente_id, abstract_id, "0"
                )
                nums[str(siguiente_id)] = nuevo_num

                for parrafo, num_id_el, nivel, _, _ in grupo:
                    num_id_el.set(_W + "val", str(siguiente_id))
                    nivel_el = parrafo.find("./w:pPr/w:numPr/w:ilvl", _NS)
                    if nivel_el is None:
                        nivel_el = ET.SubElement(parrafo.find("./w:pPr/w:numPr", _NS), _W + "ilvl")
                    nivel_el.set(_W + "val", "0")
                siguiente_id += 1

            # Quita únicamente el párrafo realmente vacío que precede a la
            # pregunta 1; conserva cualquier otro espacio del documento.
            if quitar_blanco_inicial and grupos:
                indice_primer_enunciado = grupos[0][0]
                if indice_primer_enunciado > 0:
                    anterior = elementos_cuerpo[indice_primer_enunciado - 1]
                    propiedades = anterior.find("./w:pPr", _NS)
                    conserva_separacion = propiedades is not None and any(
                        propiedades.find(f"./w:{etiqueta}", _NS) is not None
                        for etiqueta in ("sectPr", "pageBreakBefore", "numPr")
                    )
                    sin_contenido = all(
                        hijo.tag == _W + "pPr"
                        or hijo.tag == _W + "r" and all(
                            nodo.tag == _W + "rPr"
                            or nodo.tag == _W + "t" and not (nodo.text or "").strip()
                            for nodo in hijo
                        )
                        for hijo in anterior
                    )
                    if anterior.tag == _W + "p" and sin_contenido and not conserva_separacion:
                        cuerpo.remove(anterior)

            limpieza = numeracion.find("./w:numIdMacAtCleanup", _NS)
            if limpieza is not None:
                limpieza.set(_W + "val", str(siguiente_id - 1))

            datos_documento = _serializar_xml_con_prefijos_raiz(documento, datos_documento)
            datos_numeracion = _serializar_xml_con_prefijos_raiz(numeracion, datos_numeracion)
            with zipfile.ZipFile(ruta_temporal, "w", compression=zipfile.ZIP_DEFLATED) as destino:
                for elemento in origen.infolist():
                    contenido = origen.read(elemento.filename)
                    if elemento.filename == "word/document.xml":
                        contenido = datos_documento
                    elif elemento.filename == "word/numbering.xml":
                        contenido = datos_numeracion
                    destino.writestr(elemento, contenido)
        os.replace(ruta_temporal, ruta_docx)
    except Exception:
        if os.path.exists(ruta_temporal):
            os.remove(ruta_temporal)
        raise


class ModuloMachote:
    """
    Genera el machote de examen.
    Convierte tablas a formato de dos columnas.
    """

    def __init__(self, word_manager: WordManager, formato: FormatoExamen = None):
        self.word = word_manager
        self.formato = formato or FormatoExamen()

    def generar_machote(self, ruta_matriz: str, carpeta_salida: str,
                        area: str, tipo_examen: str = "GENERAL",
                        periodo: str = "2027-I", version: str = "V1",
                        callback_progreso=None, *, callback_aviso=None) -> Tuple[bool, str]:
        """Genera el machote a partir de la matriz consolidada."""
        try:
            fecha = datetime.now().strftime("%Y%m%d_%H%M%S")
            self.version = version

            if callback_progreso:
                callback_progreso("Iniciando Microsoft Word...", 5)

            if not self.word.iniciar_word(visible=True):
                return False, "No se pudo iniciar Microsoft Word"

            try:
                if callback_progreso:
                    callback_progreso("Abriendo matriz consolidada...", 10)

                doc_matriz = self.word.abrir_documento(ruta_matriz, solo_lectura=True)
                doc_matriz.ActiveWindow.Visible = False  # Ocultar matriz, solo mostrar machote
                total_tablas = doc_matriz.Tables.Count

                if total_tablas == 0:
                    self.word.cerrar_documento(doc_matriz)
                    return False, "La matriz no contiene tablas"

                doc_machote = self.word.crear_documento()

                if callback_progreso:
                    callback_progreso("Configurando formato...", 15)

                self.word.configurar_formato_documento(doc_machote, self.formato)
                self.word.configurar_encabezado_machote(doc_machote, area, tipo_examen, periodo, version, self.formato)
                self.word.configurar_pie_pagina(doc_machote, "DIRECCIÓN DE ADMISIÓN", self.formato)

                avisos_texto = {}

                def revisar_fila(pregunta, fila, rango):
                    try:
                        textos = list(_incidencias_justificacion_fila(fila, rango))
                    except com_error:
                        logger.warning("Error al revisar pregunta %s, fila %s", pregunta, fila, exc_info=True)
                        textos = [f"Fila {fila} — Word no pudo revisar la justificación."]
                    if textos:
                        avisos_texto.setdefault(pregunta, []).extend(textos)

                for i in range(1, total_tablas + 1):
                    porcentaje = 15 + int((i / total_tablas) * 80)
                    if callback_progreso and i % 5 == 0:
                        callback_progreso(f"Copiando pregunta {i} de {total_tablas}...", porcentaje)

                    if callback_aviso is None:
                        self.word.copiar_contenido_tabla(doc_matriz, i, doc_machote)
                    else:
                        self.word.copiar_contenido_tabla(doc_matriz, i, doc_machote, revisar_fila=revisar_fila)

                if avisos_texto:
                    callback_aviso(avisos_texto)

                if callback_progreso:
                    callback_progreso("Guardando machote...", 95)

                nombre_machote = f"{version.upper()}_MACHOTE_{area}_{fecha}.docx"
                ruta_machote = os.path.join(carpeta_salida, nombre_machote)
                self.word.guardar_documento(doc_machote, ruta_machote)

                self.word.cerrar_documento(doc_machote)
                self.word.cerrar_documento(doc_matriz)
                _agrupar_alternativas_documento(ruta_machote, quitar_blanco_inicial=True)

                if callback_progreso:
                    callback_progreso("Machote generado", 100)

                return True, f"Machote generado exitosamente:\n{nombre_machote}"

            finally:
                self.word.cerrar_word()

        except Exception as e:
            logger.error(f"Error generando machote: {e}")
            traceback.print_exc()
            return False, f"Error generando machote: {str(e)}"
