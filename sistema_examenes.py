# -*- coding: utf-8 -*-
"""
Sistema de Gestión de Exámenes de Admisión
Universidad Nacional del Altiplano

Punto de entrada principal.
"""

import os
import sys
import logging
import traceback
from tkinter import messagebox

# Configurar logging junto al ejecutable (funciona tanto en dev como en PyInstaller onefile)
_base_dir = os.path.dirname(sys.executable if getattr(sys, 'frozen', False) else os.path.abspath(__file__))
_log_path = os.path.join(_base_dir, 'sistema_examenes.log')

logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(_log_path, encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# Importar modulos
from modules.constantes import *
from modules.word_manager import WordManager
from modules.config_manager import FormatoExamen
from modules.consolidacion import ModuloConsolidacion
from modules.machote import ModuloMachote
from modules.examenes import ModuloExamenes
from modules.gui import AplicacionExamenes


def main():
    """Funcion principal"""
    try:
        app = AplicacionExamenes()
        app.mainloop()
    except Exception as e:
        logger.error(f"Error fatal: {e}")
        traceback.print_exc()
        messagebox.showerror("Error Fatal", str(e))
        sys.exit(1)


if __name__ == "__main__":
    main()
