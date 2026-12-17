# -*- coding: utf-8 -*-
"""
Modulo de examenes: genera los 5 examenes aleatorizados (P, Q, R, S, T).
"""

import os
import re
import logging
import traceback
from datetime import datetime
from tempfile import TemporaryDirectory
from typing import Dict, List, Tuple

from modules.word_manager import WordManager
from modules.config_manager import FormatoExamen
from modules.constantes import DISTRIBUCION_PREGUNTAS
from modules.machote import _agrupar_alternativas_documento
from modules.plan_examenes import construir_plan_verificado, generar_semillas_candidatas_automaticas
from modules.matriz_correspondencia import guardar_matriz_correspondencia

logger = logging.getLogger(__name__)


class ModuloExamenes:
    """
    Genera los 5 examenes aleatorizados (P, Q, R, S, T).
    Aleatoriza preguntas por curso y alternativas por pregunta.
    """

    def __init__(self, word_manager: WordManager, formato: FormatoExamen = None):
        self.word = word_manager
        self.formato = formato or FormatoExamen()

    def _detectar_siguiente_version(self, carpeta: str, area: str) -> str:
        """Detecta la siguiente versión basándose en exámenes existentes."""
        if not os.path.exists(carpeta):
            return "V1"

        max_version = 0
        patron = re.compile(rf"V(\d+)_EXAMEN_{area}", re.IGNORECASE)

        for archivo in os.listdir(carpeta):
            match = patron.match(archivo)
            if match:
                version_num = int(match.group(1))
                if version_num > max_version:
                    max_version = version_num

        return f"V{max_version + 1}"

    def obtener_distribucion_area(self, area: str) -> Dict[str, List[int]]:
        """Obtiene la distribucion de preguntas por curso."""
        distribucion = DISTRIBUCION_PREGUNTAS.get(area.upper())
        if not distribucion:
            raise ValueError(f"Área no encontrada: {area}")

        preguntas_por_curso = {}
        numero_pregunta = 1

        for curso, cantidad in distribucion:
            preguntas_por_curso[curso] = list(range(numero_pregunta, numero_pregunta + cantidad))
            numero_pregunta += cantidad

        return preguntas_por_curso

    def generar_examenes(self, ruta_matriz: str,
                         carpeta_salida: str, area: str,
                         tipo_examen: str = "GENERAL", periodo: str = "2027-I",
                         tipos: List[str] = None,
                         callback_progreso=None,
                         master_seed: int = None) -> Tuple[bool, str]:
        """
        Genera los examenes aleatorizados. `master_seed` es opcional y
        solo para pruebas/reproducibilidad puntual: en uso normal se
        deja en None y se generan candidatas con aleatoriedad del
        sistema (ver modules.plan_examenes).
        """
        try:
            if tipos is None:
                tipos = ['P', 'Q', 'R', 'S', 'T']

            fecha = datetime.now().strftime("%Y%m%d_%H%M%S")

            if callback_progreso:
                callback_progreso("Cargando distribución de preguntas...", 5)

            preguntas_por_curso = self.obtener_distribucion_area(area)

            if callback_progreso:
                callback_progreso("Construyendo plan de aleatorización...", 8)

            semillas_candidatas = (
                [master_seed] if master_seed is not None else generar_semillas_candidatas_automaticas()
            )
            plan, metricas, master_seed_usado = construir_plan_verificado(
                preguntas_por_curso, tipos, semillas_candidatas
            )

            # Detectar siguiente versión
            version = self._detectar_siguiente_version(carpeta_salida, area)

            if callback_progreso:
                callback_progreso(f"Versión detectada: {version}. Iniciando Microsoft Word...", 10)

            if not self.word.iniciar_word(visible=True):
                return False, "No se pudo iniciar Microsoft Word"

            try:
                doc_matriz = self.word.abrir_documento(ruta_matriz, solo_lectura=True)
                doc_matriz.ActiveWindow.Visible = False  # Ocultar matriz, solo mostrar examenes
                total_tablas = doc_matriz.Tables.Count

                if total_tablas == 0:
                    self.word.cerrar_documento(doc_matriz)
                    return False, "La matriz no contiene tablas"

                total_tipos = len(tipos)
                for idx_tipo, tipo in enumerate(tipos):
                    porcentaje_base = 10 + int((idx_tipo / total_tipos) * 80)

                    if callback_progreso:
                        callback_progreso(f"Generando examen tipo {tipo}...", porcentaje_base)

                    exito, mensaje = self._generar_examen_tipo(
                        doc_matriz, tipo, plan,
                        carpeta_salida, area, tipo_examen, periodo, version, callback_progreso,
                        porcentaje_base, porcentaje_base + int(80 / total_tipos)
                    )

                    if not exito:
                        return False, f"Error generando examen tipo {tipo}: {mensaje}"

                self.word.cerrar_documento(doc_matriz)

                if callback_progreso:
                    callback_progreso("Guardando matriz de correspondencia...", 95)

                ruta_correspondencia = os.path.join(
                    carpeta_salida,
                    f"{version}_MATRIZ_CORRESPONDENCIA_{area}_{fecha}.xlsx"
                )
                guardar_matriz_correspondencia(
                    ruta_correspondencia, plan=plan, metricas=metricas, tipos=tipos,
                    master_seed=master_seed_usado, area=area, fecha=fecha, version=version,
                )

                if callback_progreso:
                    callback_progreso("Exámenes generados", 100)

                mensaje = f"Exámenes generados exitosamente ({version}):\n"
                for tipo in tipos:
                    mensaje += f"- {version}_EXAMEN_{area}_{tipo}.docx\n"
                mensaje += f"- {version}_MATRIZ_CORRESPONDENCIA_{area}_{fecha}.xlsx"

                return True, mensaje

            finally:
                self.word.cerrar_word()

        except Exception as e:
            logger.error(f"Error generando exámenes: {e}")
            traceback.print_exc()
            return False, f"Error generando exámenes: {str(e)}"

    def _generar_examen_tipo(self, doc_matriz, tipo: str, plan: dict,
                             carpeta_salida: str,
                             area: str, tipo_examen: str, periodo: str,
                             version: str, callback_progreso,
                             porcentaje_inicio: int, porcentaje_fin: int) -> Tuple[bool, str]:
        """Genera un examen de tipo especifico a partir del plan ya construido."""
        try:
            doc_examen = self.word.crear_documento()
            doc_examen.ActiveWindow.Visible = True  # Asegurar que sea visible
            doc_examen.Activate()  # Activar la ventana del examen

            self.word.configurar_formato_documento(doc_examen, self.formato)
            self.word.configurar_encabezado_examen(doc_examen, area, tipo, tipo_examen, periodo, self.formato)
            self.word.configurar_pie_pagina(doc_examen, "DIRECCIÓN DE ADMISIÓN", self.formato)

            orden_preguntas = plan['orden_preguntas'][tipo]
            total_preguntas = len(orden_preguntas)

            for nuevo_numero, numero_original in enumerate(orden_preguntas, 1):
                if callback_progreso and nuevo_numero % 10 == 0:
                    porcentaje = porcentaje_inicio + int(
                        (nuevo_numero / total_preguntas) * (porcentaje_fin - porcentaje_inicio)
                    )
                    callback_progreso(f"Examen {tipo}: pregunta {nuevo_numero}/{total_preguntas}", porcentaje)

                orden_alternativas = plan['alternativas'][numero_original][tipo]
                self.word.copiar_contenido_tabla_aleatorizado(
                    doc_matriz, numero_original, doc_examen, nuevo_numero, orden_alternativas
                )

            nombre_examen = f"{version}_EXAMEN_{area}_{tipo}.docx"
            directorio_salida = os.path.abspath(carpeta_salida)
            ruta_examen = os.path.join(directorio_salida, nombre_examen)
            os.makedirs(directorio_salida, exist_ok=True)
            with TemporaryDirectory(prefix=".examen-", dir=directorio_salida) as temporal:
                ruta_temporal = os.path.join(temporal, nombre_examen)
                try:
                    self.word.guardar_documento(doc_examen, ruta_temporal)
                finally:
                    self.word.cerrar_documento(doc_examen)
                _agrupar_alternativas_documento(
                    ruta_temporal, total_preguntas=total_preguntas, quitar_blanco_inicial=True
                )
                os.replace(ruta_temporal, ruta_examen)

            return True, f"Examen tipo {tipo} generado"

        except Exception as e:
            logger.error(f"Error generando examen tipo {tipo}: {e}")
            traceback.print_exc()
            return False, str(e)
