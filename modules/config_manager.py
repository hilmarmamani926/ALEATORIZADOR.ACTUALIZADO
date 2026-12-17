# -*- coding: utf-8 -*-
"""
Configuracion de formato para documentos Word.
"""

from dataclasses import dataclass


@dataclass
class FormatoExamen:
    """Configuracion de formato del examen"""
    margen_superior: float = 2.0
    margen_inferior: float = 2.0
    margen_izquierdo: float = 1.5
    margen_derecho: float = 1.5
    columnas: int = 2
    espacio_columnas: float = 1.25
