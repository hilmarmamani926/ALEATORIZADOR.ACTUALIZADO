# -*- coding: utf-8 -*-
"""
Modulo de consolidacion: une 18 archivos Word en una matriz unica.
Usa DISTRIBUCION_PREGUNTAS para validar cantidad exacta por curso.
"""

import os
import json
import logging
import traceback
import io
import tempfile
import zipfile
import re
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime
from typing import Tuple, List, Dict

from modules.word_manager import WordManager
from modules.config_manager import FormatoExamen
from modules.constantes import DISTRIBUCION_PREGUNTAS

logger = logging.getLogger(__name__)

_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS = {"w": _NS_W}
_W = f"{{{_NS_W}}}"


def _leer_xml_con_prefijos(datos: bytes):
    """Lee XML conservando los prefijos de namespace del archivo DOCX."""
    for _, (prefijo, uri) in ET.iterparse(io.BytesIO(datos), events=("start-ns",)):
        if prefijo != "xml":
            ET.register_namespace(prefijo, uri)
    return ET.fromstring(datos)


def _serializar_xml_con_prefijos_raiz(elemento, original: bytes) -> bytes:
    """Serializa XML manteniendo también xmlns usados en mc:Ignorable."""
    resultado = ET.tostring(elemento, encoding="UTF-8", xml_declaration=True)
    patron_tag = re.compile(rb"<[^!?][^>]*>")
    tag_original = patron_tag.search(original).group(0)
    tag_resultado_match = patron_tag.search(resultado)
    tag_resultado = tag_resultado_match.group(0)

    patron_xmlns = re.compile(rb"\sxmlns(?::([\w.-]+))?=(['\"])(.*?)\2")
    namespaces_originales = list(patron_xmlns.finditer(tag_original))
    namespaces_resultado = {
        coincidencia.group(1) or b"" for coincidencia in patron_xmlns.finditer(tag_resultado)
    }
    faltantes = [
        coincidencia.group(0)
        for coincidencia in namespaces_originales
        if (coincidencia.group(1) or b"") not in namespaces_resultado
    ]
    if faltantes:
        tag_resultado = tag_resultado[:-1] + b"".join(faltantes) + b">"
        inicio, fin = tag_resultado_match.span()
        resultado = resultado[:inicio] + tag_resultado + resultado[fin:]
    return resultado


def _asignar_listas_automaticas_por_pregunta(ruta_docx: str) -> None:
    """Asigna un único numId automático A-E a las alternativas de cada tabla."""
    descriptor, ruta_temporal = tempfile.mkstemp(
        suffix=".docx", dir=os.path.dirname(os.path.abspath(ruta_docx))
    )
    os.close(descriptor)

    try:
        with zipfile.ZipFile(ruta_docx, "r") as origen:
            datos_documento = origen.read("word/document.xml")
            datos_numeracion = origen.read("word/numbering.xml")
            documento = _leer_xml_con_prefijos(datos_documento)
            numeracion = _leer_xml_con_prefijos(datos_numeracion)

            mapa_numeros = {
                elemento.get(_W + "numId"): elemento
                for elemento in numeracion.findall("./w:num", _NS)
            }
            siguiente_num_id = max((int(n) for n in mapa_numeros), default=0) + 1
            cuerpo = documento.find("./w:body", _NS)
            tablas = cuerpo.findall("./w:tbl", _NS)

            # La numeración de preguntas es automática y normalmente usa el
            # mismo numId en todas las tablas. La pregunta 10 de este lote
            # perdió ese vínculo al copiarse; se lo restituimos.
            numeros_preguntas = []
            parrafos_por_tabla = []
            for tabla in tablas:
                filas = tabla.findall("./w:tr", _NS)
                parrafos = []
                if filas:
                    for celda in filas[0].findall("./w:tc", _NS):
                        parrafos.extend(celda.findall("./w:p", _NS))
                parrafos_por_tabla.append((filas, parrafos))
                for parrafo in parrafos:
                    num_id = parrafo.find("./w:pPr/w:numPr/w:numId", _NS)
                    if num_id is not None:
                        numeros_preguntas.append(num_id.get(_W + "val"))
                        break

            num_id_preguntas = Counter(numeros_preguntas).most_common(1)[0][0]
            for filas, parrafos in parrafos_por_tabla:
                if len(filas) != 6 or any(
                    parrafo.find("./w:pPr/w:numPr/w:numId", _NS) is not None
                    for parrafo in parrafos
                ):
                    continue
                parrafo_pregunta = next(
                    (p for p in parrafos if "".join(t.text or "" for t in p.findall(".//w:t", _NS)).strip()),
                    parrafos[0] if parrafos else None,
                )
                if parrafo_pregunta is None:
                    continue
                propiedades = parrafo_pregunta.find("./w:pPr", _NS)
                if propiedades is None:
                    propiedades = ET.Element(_W + "pPr")
                    parrafo_pregunta.insert(0, propiedades)
                num_pr = ET.Element(_W + "numPr")
                antes_de_num_pr = {
                    _W + nombre for nombre in (
                        "pStyle", "keepNext", "keepLines", "pageBreakBefore",
                        "framePr", "widowControl",
                    )
                }
                posicion_num_pr = next(
                    (i for i, hijo in enumerate(propiedades) if hijo.tag not in antes_de_num_pr),
                    len(propiedades),
                )
                propiedades.insert(posicion_num_pr, num_pr)
                ET.SubElement(num_pr, _W + "ilvl", {_W + "val": "0"})
                ET.SubElement(num_pr, _W + "numId", {_W + "val": num_id_preguntas})

            definiciones_abstractas = {
                elemento.get(_W + "abstractNumId"): elemento
                for elemento in numeracion.findall("./w:abstractNum", _NS)
            }
            # Dentro del enunciado de cada pregunta, reunir las listas romanas
            # que tengan el mismo formato. Así avanzan I, II, III... en esa
            # pregunta y empiezan de nuevo en la siguiente.
            for tabla in tablas:
                filas = tabla.findall("./w:tr", _NS)
                if not filas:
                    continue
                parrafos_enunciado = [
                    parrafo
                    for celda in filas[0].findall("./w:tc", _NS)
                    for parrafo in celda.findall(".//w:p", _NS)
                ]
                grupos_romanos = {}
                for parrafo in parrafos_enunciado:
                    num_id_elemento = parrafo.find("./w:pPr/w:numPr/w:numId", _NS)
                    nivel_elemento = parrafo.find("./w:pPr/w:numPr/w:ilvl", _NS)
                    if num_id_elemento is None:
                        continue
                    num_id = num_id_elemento.get(_W + "val")
                    definicion = mapa_numeros.get(num_id)
                    if definicion is None:
                        continue
                    abstract_id = definicion.find("./w:abstractNumId", _NS).get(_W + "val")
                    abstracto = definiciones_abstractas.get(abstract_id)
                    nivel = nivel_elemento.get(_W + "val") if nivel_elemento is not None else "0"
                    nivel_def = abstracto.find(f'./w:lvl[@w:ilvl="{nivel}"]', _NS) if abstracto is not None else None
                    formato = nivel_def.find("./w:numFmt", _NS) if nivel_def is not None else None
                    if formato is None or formato.get(_W + "val") not in ("upperRoman", "lowerRoman"):
                        continue
                    clave = (abstract_id, nivel, formato.get(_W + "val"))
                    grupos_romanos.setdefault(clave, []).append((parrafo, num_id_elemento))

                for (abstract_id, nivel, _), elementos in grupos_romanos.items():
                    if len({num_id.get(_W + "val") for _, num_id in elementos}) < 2:
                        continue
                    numero_nuevo = ET.Element(_W + "num", {_W + "numId": str(siguiente_num_id)})
                    ET.SubElement(numero_nuevo, _W + "abstractNumId", {_W + "val": abstract_id})
                    override = ET.SubElement(numero_nuevo, _W + "lvlOverride", {_W + "ilvl": nivel})
                    ET.SubElement(override, _W + "startOverride", {_W + "val": "1"})
                    posicion_limpieza = numeracion.find("./w:numIdMacAtCleanup", _NS)
                    if posicion_limpieza is None:
                        numeracion.append(numero_nuevo)
                    else:
                        numeracion.insert(list(numeracion).index(posicion_limpieza), numero_nuevo)
                    for _, num_id_elemento in elementos:
                        num_id_elemento.set(_W + "val", str(siguiente_num_id))
                    siguiente_num_id += 1

            # Solo se consideran tablas del cuerpo; no tablas anidadas dentro
            # del contenido de una pregunta.
            for tabla in tablas:
                filas = tabla.findall("./w:tr", _NS)
                if len(filas) != 6:
                    continue

                parrafos_alternativas = []
                for fila in filas[1:6]:
                    celda = fila.find("./w:tc", _NS)
                    parrafo = celda.find("./w:p", _NS) if celda is not None else None
                    num_id_elemento = (
                        parrafo.find("./w:pPr/w:numPr/w:numId", _NS)
                        if parrafo is not None else None
                    )
                    if num_id_elemento is not None:
                        parrafos_alternativas.append((parrafo, num_id_elemento))

                if len(parrafos_alternativas) != 5:
                    continue

                numero_original = mapa_numeros[parrafos_alternativas[0][1].get(_W + "val")]
                abstract_id = numero_original.find("./w:abstractNumId", _NS).get(_W + "val")

                # Nuevo identificador por pregunta, compartido por sus cinco
                # alternativas: Word mantiene la lista automática y reinicia A.
                numero_nuevo = ET.Element(_W + "num", {_W + "numId": str(siguiente_num_id)})
                ET.SubElement(numero_nuevo, _W + "abstractNumId", {_W + "val": abstract_id})
                override = ET.SubElement(numero_nuevo, _W + "lvlOverride", {_W + "ilvl": "0"})
                ET.SubElement(override, _W + "startOverride", {_W + "val": "1"})
                posicion_limpieza = numeracion.find("./w:numIdMacAtCleanup", _NS)
                if posicion_limpieza is None:
                    numeracion.append(numero_nuevo)
                else:
                    numeracion.insert(list(numeracion).index(posicion_limpieza), numero_nuevo)

                for parrafo, num_id_elemento in parrafos_alternativas:
                    num_id_elemento.set(_W + "val", str(siguiente_num_id))
                    nivel = parrafo.find("./w:pPr/w:numPr/w:ilvl", _NS)
                    if nivel is not None:
                        nivel.set(_W + "val", "0")

                siguiente_num_id += 1

            limpieza = numeracion.find("./w:numIdMacAtCleanup", _NS)
            if limpieza is not None:
                limpieza.set(_W + "val", str(siguiente_num_id - 1))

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


class ModuloConsolidacion:
    """
    Consolida archivos Word en una matriz unica.
    Preserva formato, MathType y objetos OLE.
    Valida contra DISTRIBUCION_PREGUNTAS del área seleccionada.
    """

    def __init__(self, word_manager: WordManager, formato: FormatoExamen = None):
        self.word = word_manager
        self.formato = formato or FormatoExamen()
        self.log_consolidacion = {
            'fecha': '',
            'area': '',
            'archivos_procesados': [],
            'preguntas': [],
            'errores': [],
            'total_preguntas': 0
        }

    def obtener_distribucion(self, area: str) -> List[Tuple[str, int]]:
        """Obtiene la distribución de preguntas para un área."""
        distribucion = DISTRIBUCION_PREGUNTAS.get(area.upper())
        if not distribucion:
            raise ValueError(f"Área no encontrada: {area}")
        return distribucion

    def escanear_archivos(self, carpeta: str) -> List[str]:
        """Escanea la carpeta y retorna archivos .docx ordenados alfabéticamente."""
        if not os.path.exists(carpeta):
            raise FileNotFoundError(f"Carpeta no encontrada: {carpeta}")

        archivos = [f for f in os.listdir(carpeta)
                    if f.lower().endswith('.docx') and not f.startswith('~$')]
        archivos.sort()
        return archivos

    def validar_archivos(self, carpeta: str, area: str) -> Tuple[bool, List[str], List[Dict]]:
        """
        Valida que los archivos cumplan con la distribución del área.

        Returns:
            (valido, errores, info_archivos)
        """
        errores = []
        info_archivos = []

        try:
            distribucion = self.obtener_distribucion(area)
            archivos = self.escanear_archivos(carpeta)

            # Validar cantidad de archivos
            if len(archivos) != len(distribucion):
                errores.append(
                    f"Se esperaban {len(distribucion)} archivos, se encontraron {len(archivos)}"
                )
                return False, errores, info_archivos

            # Iniciar Word para contar tablas
            if not self.word.iniciar_word(visible=False):
                errores.append("No se pudo iniciar Microsoft Word para validación")
                return False, errores, info_archivos

            try:
                total_preguntas = 0

                for idx, (curso, cantidad_esperada) in enumerate(distribucion):
                    archivo = archivos[idx]
                    ruta_completa = os.path.join(carpeta, archivo)

                    try:
                        doc = self.word.abrir_documento(ruta_completa, solo_lectura=True)
                        num_tablas = doc.Tables.Count
                        self.word.cerrar_documento(doc)

                        info_archivos.append({
                            'archivo': archivo,
                            'curso': curso,
                            'tablas_encontradas': num_tablas,
                            'tablas_esperadas': cantidad_esperada
                        })

                        if num_tablas != cantidad_esperada:
                            errores.append(
                                f"{archivo} ({curso}): tiene {num_tablas} preguntas, "
                                f"se esperaban exactamente {cantidad_esperada}"
                            )
                        else:
                            total_preguntas += num_tablas

                    except Exception as e:
                        errores.append(f"Error abriendo {archivo}: {str(e)}")

                if not errores:
                    logger.info(f"Validación exitosa: {total_preguntas} preguntas en {len(archivos)} archivos")

            finally:
                self.word.cerrar_word()

        except Exception as e:
            errores.append(f"Error en validación: {str(e)}")

        return len(errores) == 0, errores, info_archivos

    def consolidar(self, carpeta_archivos: str, carpeta_salida: str,
                   area: str, tipo_examen: str = "GENERAL", periodo: str = "2027-I",
                   version: str = "V1", callback_progreso=None) -> Tuple[bool, str]:
        """
        Ejecuta el proceso de consolidacion completo.

        Args:
            carpeta_archivos: Carpeta donde estan los archivos Word
            carpeta_salida: Carpeta donde guardar los resultados
            area: Nombre del area (ej: "INGENIERIAS")
            tipo_examen: Tipo de examen (GENERAL, CEPREUNA, EXTRAORDINARIO, SEDES)
            periodo: Periodo academico (ej: "2027-I")
            version: Version de la matriz (ej: "V1", "V2")
            callback_progreso: Funcion para reportar progreso (mensaje, porcentaje)

        Returns:
            (exito, mensaje)
        """
        try:
            fecha = datetime.now().strftime("%Y%m%d_%H%M%S")
            self.log_consolidacion = {
                'fecha': fecha,
                'area': area,
                'tipo_examen': tipo_examen,
                'periodo': periodo,
                'version': version,
                'archivos_procesados': [],
                'preguntas': [],
                'errores': [],
                'total_preguntas': 0
            }

            if callback_progreso:
                callback_progreso("Obteniendo distribución del área...", 5)

            distribucion = self.obtener_distribucion(area)
            archivos = self.escanear_archivos(carpeta_archivos)

            if len(archivos) != len(distribucion):
                return False, f"Se esperaban {len(distribucion)} archivos, se encontraron {len(archivos)}"

            if callback_progreso:
                callback_progreso("Iniciando Microsoft Word...", 10)

            if not self.word.iniciar_word(visible=False):
                return False, "No se pudo iniciar Microsoft Word"

            try:
                doc_matriz = self.word.crear_documento()

                self.word.configurar_formato_documento(doc_matriz, self.formato)
                self.word.configurar_encabezado_matriz(
                    doc_matriz, area, tipo_examen, periodo, version, self.formato
                )
                self.word.configurar_pie_pagina(doc_matriz, "DIRECCIÓN DE ADMISIÓN", self.formato)

                numero_pregunta = 0
                total_cursos = len(distribucion)

                for idx, (curso, cantidad) in enumerate(distribucion):
                    archivo = archivos[idx]
                    porcentaje = 10 + int((idx / total_cursos) * 80)

                    if callback_progreso:
                        callback_progreso(f"Procesando {curso}...", porcentaje)

                    ruta_archivo = os.path.join(carpeta_archivos, archivo)

                    try:
                        doc_origen = self.word.abrir_documento(ruta_archivo, solo_lectura=True)
                        num_tablas = doc_origen.Tables.Count

                        if num_tablas != cantidad:
                            self.log_consolidacion['errores'].append(
                                f"{archivo}: tiene {num_tablas} tablas, se esperaban {cantidad}"
                            )
                            self.word.cerrar_documento(doc_origen)
                            return False, f"Error en {archivo}: tiene {num_tablas} preguntas, se esperaban {cantidad}"

                        for tabla_idx in range(1, cantidad + 1):
                            numero_pregunta += 1
                            self.word.copiar_tabla(doc_origen, tabla_idx, doc_matriz)

                            self.log_consolidacion['preguntas'].append({
                                'numero': numero_pregunta,
                                'curso': curso,
                                'archivo_origen': archivo,
                                'tabla_origen': tabla_idx
                            })

                        self.log_consolidacion['archivos_procesados'].append({
                            'archivo': archivo,
                            'curso': curso,
                            'preguntas_procesadas': cantidad
                        })

                        self.word.cerrar_documento(doc_origen)

                    except Exception as e:
                        self.log_consolidacion['errores'].append(
                            f"Error procesando {archivo}: {str(e)}"
                        )
                        logger.error(f"Error procesando {archivo}: {e}")
                        return False, f"Error procesando {archivo}: {str(e)}"

                self.log_consolidacion['total_preguntas'] = numero_pregunta

                if callback_progreso:
                    callback_progreso("Guardando matriz consolidada...", 92)

                nombre_base = f"{version.upper()}_MATRIZ_{area}_{fecha}"
                ruta_matriz = os.path.join(carpeta_salida, f"{nombre_base}.docx")
                self.word.guardar_documento(doc_matriz, ruta_matriz)
                self.word.cerrar_documento(doc_matriz)
                _asignar_listas_automaticas_por_pregunta(ruta_matriz)

                if callback_progreso:
                    callback_progreso("Guardando log de consolidación...", 98)

                ruta_log = os.path.join(carpeta_salida, f"{nombre_base}_log.json")
                with open(ruta_log, 'w', encoding='utf-8') as f:
                    json.dump(self.log_consolidacion, f, ensure_ascii=False, indent=2)

                if callback_progreso:
                    callback_progreso("Consolidación completada", 100)

                mensaje = f"Consolidación exitosa:\n"
                mensaje += f"- {numero_pregunta} preguntas procesadas\n"
                mensaje += f"- Matriz: {nombre_base}.docx\n"
                mensaje += f"- Log: {nombre_base}_log.json"

                return True, mensaje

            finally:
                self.word.cerrar_word()

        except Exception as e:
            logger.error(f"Error en consolidación: {e}")
            traceback.print_exc()
            return False, f"Error en consolidación: {str(e)}"
