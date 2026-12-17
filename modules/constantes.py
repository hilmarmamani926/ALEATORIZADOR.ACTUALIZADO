# -*- coding: utf-8 -*-
"""
Constantes y configuracion global del Sistema de Examenes UNAP.
"""

VERSION = "1.1.0"
APP_NAME = "Sistema de Exámenes UNAP"

# Mapeo de areas para encabezados (con tildes)
AREAS_ENCABEZADO = {
    'INGENIERIAS': 'INGENIERÍAS',
    'BIOMEDICAS': 'BIOMÉDICAS',
    'SOCIALES': 'SOCIALES'
}

# Distribucion de preguntas por area y curso (curso, cantidad)
DISTRIBUCION_PREGUNTAS = {
    'INGENIERIAS': [
        ('Aritmética', 4),
        ('Álgebra', 4),
        ('Geometría', 4),
        ('Trigonometría', 4),
        ('Física', 4),
        ('Química', 4),
        ('Biología y Anatomía', 2),
        ('Psicología y Filosofía', 4),
        ('Geografía', 2),
        ('Historia', 2),
        ('Educación Cívica', 2),
        ('Economía', 2),
        ('Comunicación', 4),
        ('Literatura', 2),
        ('Razonamiento Matemático', 6),
        ('Razonamiento Verbal', 6),
        ('Inglés', 2),
        ('Quechua y Aimara', 2),
    ],  # Total: 60
    'BIOMEDICAS': [
        ('Aritmética', 3),
        ('Álgebra', 3),
        ('Geometría', 3),
        ('Trigonometría', 3),
        ('Física', 3),
        ('Química', 5),
        ('Biología y Anatomía', 6),
        ('Psicología y Filosofía', 4),
        ('Geografía', 2),
        ('Historia', 2),
        ('Educación Cívica', 2),
        ('Economía', 2),
        ('Comunicación', 4),
        ('Literatura', 2),
        ('Razonamiento Matemático', 6),
        ('Razonamiento Verbal', 6),
        ('Inglés', 2),
        ('Quechua y Aimara', 2),
    ],  # Total: 60
    'SOCIALES': [
        ('Aritmética', 3),
        ('Álgebra', 3),
        ('Geometría', 2),
        ('Trigonometría', 2),
        ('Física', 2),
        ('Química', 2),
        ('Biología y Anatomía', 2),
        ('Psicología y Filosofía', 4),
        ('Geografía', 4),
        ('Historia', 4),
        ('Educación Cívica', 4),
        ('Economía', 4),
        ('Comunicación', 4),
        ('Literatura', 4),
        ('Razonamiento Matemático', 6),
        ('Razonamiento Verbal', 6),
        ('Inglés', 2),
        ('Quechua y Aimara', 2),
    ],  # Total: 60
}
