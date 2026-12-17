# -*- coding: utf-8 -*-
"""
Interfaz grafica (GUI) del Sistema de Examenes UNAP.
Tema: Dark con Azul Pepsi. Operaciones pesadas en hilos separados.
"""

import os
import sys
import threading
import logging
import traceback
from datetime import datetime

import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk

from modules.constantes import APP_NAME, VERSION
from modules.word_manager import WordManager
from modules.config_manager import FormatoExamen
from modules.consolidacion import ModuloConsolidacion
from modules.machote import ModuloMachote
from modules.examenes import ModuloExamenes

logger = logging.getLogger(__name__)

AÑO_PREDETERMINADO = "2027"
PROCESOS_SOLO_AÑO = {
    "GENERAL PRIMERA OPORTUNIDAD",
    "CEPREUNA PRIMERA OPORTUNIDAD",
    "EXTRAORDINARIO",
}


class VentanaConfiguracionInicial(ctk.CTkToplevel):
    """
    Ventana inicial para configurar el proceso de exámenes.
    Aparece ANTES de la ventana principal.
    """

    def __init__(self, parent, callback_continuar):
        super().__init__(parent)

        self.callback_continuar = callback_continuar
        self.resultado = None

        # Configuración de ventana
        self.title("Configuración del Proceso")
        self.geometry("450x420")
        self.resizable(False, False)
        self.configure(fg_color="#0D1117")

        # Centrar ventana
        self.update_idletasks()
        x = (self.winfo_screenwidth() - 450) // 2
        y = (self.winfo_screenheight() - 420) // 2
        self.geometry(f"450x420+{x}+{y}")

        # Modal: bloquear ventana padre
        self.transient(parent)
        self.grab_set()

        # Variables
        año_actual = int(AÑO_PREDETERMINADO)
        self.proceso_var = tk.StringVar(value="GENERAL")
        self.año_var = tk.StringVar(value=str(año_actual))
        self.semestre_var = tk.StringVar(value="I")

        # Crear interfaz
        self._crear_interfaz(año_actual)

        # Manejar cierre
        self.protocol("WM_DELETE_WINDOW", self._cancelar)

    def _crear_interfaz(self, año_actual):
        """Crea la interfaz de configuración"""

        # Título
        ctk.CTkLabel(
            self,
            text="🎓 SISTEMA DE EXÁMENES",
            font=ctk.CTkFont(family="Segoe UI", size=22, weight="bold"),
            text_color="#E6EDF3"
        ).pack(pady=(30, 5))

        ctk.CTkLabel(
            self,
            text="Universidad Nacional del Altiplano - Puno",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="#8B949E"
        ).pack(pady=(0, 25))

        # Frame de configuración
        frame_config = ctk.CTkFrame(self, fg_color="#161B22", corner_radius=12)
        frame_config.pack(fill=tk.X, padx=30, pady=10)

        # Proceso
        ctk.CTkLabel(
            frame_config, text="Proceso:",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#E6EDF3"
        ).grid(row=0, column=0, sticky=tk.W, padx=20, pady=(20, 10))

        self.combo_proceso = ctk.CTkComboBox(
            frame_config, variable=self.proceso_var,
            values=[
                "GENERAL",
                "GENERAL PRIMERA OPORTUNIDAD",
                "CEPREUNA",
                "CEPREUNA PRIMERA OPORTUNIDAD",
                "EXTRAORDINARIO",
                "SEDES",
            ],
            width=250, height=35,
            fg_color="#0D1117", border_color="#30363D",
            button_color="#004B93", button_hover_color="#0058AB",
            dropdown_fg_color="#21262D", dropdown_hover_color="#1F2937",
            font=ctk.CTkFont(size=13),
            state="readonly", command=self._on_proceso_change
        )
        self.combo_proceso.grid(row=0, column=1, padx=(10, 20), pady=(20, 10))

        # Año
        ctk.CTkLabel(
            frame_config, text="Año:",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#E6EDF3"
        ).grid(row=1, column=0, sticky=tk.W, padx=20, pady=10)

        self.entry_año = ctk.CTkEntry(
            frame_config, textvariable=self.año_var,
            width=200, height=35,
            fg_color="#0D1117", border_color="#30363D",
            font=ctk.CTkFont(size=13),
            justify="center"
        )
        self.entry_año.grid(row=1, column=1, padx=(10, 20), pady=10)

        # Semestre
        self.label_semestre = ctk.CTkLabel(
            frame_config, text="Semestre:",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#E6EDF3"
        )
        self.label_semestre.grid(row=2, column=0, sticky=tk.W, padx=20, pady=(10, 20))

        self.frame_semestre = ctk.CTkFrame(frame_config, fg_color="transparent")
        self.frame_semestre.grid(row=2, column=1, padx=(10, 20), pady=(10, 20), sticky=tk.W)

        self.radio_sem_1 = ctk.CTkRadioButton(
            self.frame_semestre, text="I", variable=self.semestre_var, value="I",
            font=ctk.CTkFont(size=13), fg_color="#004B93", hover_color="#0058AB"
        )
        self.radio_sem_1.pack(side=tk.LEFT, padx=(0, 20))

        self.radio_sem_2 = ctk.CTkRadioButton(
            self.frame_semestre, text="II", variable=self.semestre_var, value="II",
            font=ctk.CTkFont(size=13), fg_color="#004B93", hover_color="#0058AB"
        )
        self.radio_sem_2.pack(side=tk.LEFT)

        # Botón continuar
        ctk.CTkButton(
            self,
            text="▶  CONTINUAR",
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#004B93", hover_color="#0058AB",
            height=45, width=200,
            command=self._continuar
        ).pack(pady=30)

    def _on_proceso_change(self, choice):
        """Desactiva el semestre para procesos que usan solo el año."""
        if choice in PROCESOS_SOLO_AÑO:
            self.label_semestre.configure(text_color="#555555")
            self.radio_sem_1.configure(state="disabled", text_color="#555555")
            self.radio_sem_2.configure(state="disabled", text_color="#555555")
            self.semestre_var.set("")
        else:
            self.label_semestre.configure(text_color="#E6EDF3")
            self.radio_sem_1.configure(state="normal", text_color="#E6EDF3")
            self.radio_sem_2.configure(state="normal", text_color="#E6EDF3")
            if not self.semestre_var.get():
                self.semestre_var.set("I")

    def _continuar(self):
        """Guarda configuración y continúa"""
        proceso = self.proceso_var.get()
        año = self.año_var.get().strip()
        semestre = self.semestre_var.get()

        # Validar año: debe ser exactamente 4 dígitos numéricos
        if not año.isdigit() or len(año) != 4:
            messagebox.showerror(
                "Año inválido",
                "El año debe ser exactamente 4 dígitos numéricos.\nEjemplo: 2027",
                parent=self
            )
            self.entry_año.focus_set()
            return

        # Construir periodo
        if proceso in PROCESOS_SOLO_AÑO:
            periodo = año
        else:
            periodo = f"{año}-{semestre}"

        self.resultado = {
            'proceso': proceso,
            'año': año,
            'semestre': semestre,
            'periodo': periodo
        }

        self.grab_release()
        self.destroy()
        self.callback_continuar(self.resultado)

    def _cancelar(self):
        """Cancela y cierra la aplicación"""
        self.grab_release()
        self.destroy()
        self.callback_continuar(None)


class AplicacionExamenes(ctk.CTk):
    """
    Aplicacion principal con interfaz grafica moderna usando CustomTkinter.
    Tema: Dark con Azul Pepsi
    """

    # =========================================================================
    # PALETA DE COLORES - DARK THEME + AZUL PEPSI
    # =========================================================================
    COLOR_FONDO = "#0D1117"
    COLOR_FONDO_CLARO = "#161B22"
    COLOR_FONDO_CARD = "#21262D"
    COLOR_PEPSI_BLUE = "#004B93"
    COLOR_PEPSI_HOVER = "#0058AB"
    COLOR_PEPSI_LIGHT = "#1976D2"
    COLOR_SECUNDARIO = "#58A6FF"
    COLOR_TEXTO = "#E6EDF3"
    COLOR_TEXTO_SEC = "#8B949E"
    COLOR_EXITO = "#238636"
    COLOR_EXITO_HOVER = "#2EA043"
    COLOR_ERROR = "#F85149"
    COLOR_ENTRADA = "#0D1117"
    COLOR_BORDE = "#30363D"
    COLOR_HOVER = "#1F2937"

    def __init__(self):
        super().__init__()

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title(f"{APP_NAME} v{VERSION}")

        ancho_ventana = 1050
        alto_ventana = 980
        self.geometry(f"{ancho_ventana}x{alto_ventana}")
        self.minsize(1000, 900)

        self.update_idletasks()
        ancho_pantalla = self.winfo_screenwidth()
        alto_pantalla = self.winfo_screenheight()
        x = (ancho_pantalla - ancho_ventana) // 2
        y = (alto_pantalla - alto_ventana) // 2
        self.geometry(f"{ancho_ventana}x{alto_ventana}+{x}+{y}")

        self.configure(fg_color=self.COLOR_FONDO)

        # Configuración global del proceso (se establece en ventana inicial)
        self.config_global = {
            'proceso': 'GENERAL',
            'año': AÑO_PREDETERMINADO,
            'semestre': 'I',
            'periodo': f'{AÑO_PREDETERMINADO}-I'
        }

        # Variables de estado
        self.word_manager = WordManager()
        self.ruta_archivos = tk.StringVar()
        self.ruta_salida = tk.StringVar()
        self.area = tk.StringVar(value="INGENIERIAS")
        self.tipo_examen_consolidacion = tk.StringVar(value="GENERAL")
        self.periodo_consolidacion = tk.StringVar(value=f"{AÑO_PREDETERMINADO}-I")
        self._operacion_en_curso = False

        # Ocultar ventana principal hasta configurar
        self.withdraw()

        # Crear interfaz
        self._crear_header()
        self._crear_notebook()
        self._crear_barra_estado()

        # Sincronizar valores entre módulos
        self._configurar_sincronizacion()

        # Configurar cierre
        self.protocol("WM_DELETE_WINDOW", self._cerrar_aplicacion)

        # Mostrar ventana de configuración inicial
        self.after(100, self._mostrar_configuracion_inicial)

    def _mostrar_configuracion_inicial(self):
        """Muestra la ventana de configuración inicial"""
        VentanaConfiguracionInicial(self, self._aplicar_configuracion_inicial)

    def _aplicar_configuracion_inicial(self, config):
        """Aplica la configuración inicial a todos los módulos"""
        if config is None:
            # Usuario canceló
            self.destroy()
            return

        self.config_global = config

        # Aplicar a todos los módulos
        self.tipo_examen_consolidacion.set(config['proceso'])
        self.periodo_consolidacion.set(config['periodo'])

        # Los traces propagarán a machote y exámenes
        self.tipo_examen_machote.set(config['proceso'])
        self.periodo_machote.set(config['periodo'])
        self.tipo_examen_examenes.set(config['proceso'])
        self.periodo_examenes.set(config['periodo'])

        # Mostrar ventana principal
        self.deiconify()
        self.lift()
        self.focus_force()

    # =========================================================================
    # THREADING: Ejecutar operaciones pesadas sin congelar la GUI
    # =========================================================================

    def _ejecutar_en_hilo(self, funcion_trabajo, callback_fin=None):
        """
        Ejecuta una funcion pesada en un hilo separado.
        Deshabilita botones durante la ejecucion y los rehabilita al terminar.
        """
        if self._operacion_en_curso:
            messagebox.showwarning("En proceso", "Ya hay una operación en curso. Espere a que termine.")
            return

        self._operacion_en_curso = True
        self._set_botones_estado(False)

        def _wrapper():
            try:
                funcion_trabajo()
            except Exception as e:
                logger.error(f"Error en hilo de trabajo: {e}")
                traceback.print_exc()
                self.after(0, lambda: messagebox.showerror("Error", str(e)))
            finally:
                self.after(0, self._finalizar_operacion)
                if callback_fin:
                    self.after(0, callback_fin)

        hilo = threading.Thread(target=_wrapper, daemon=True)
        hilo.start()

    def _finalizar_operacion(self):
        """Rehabilita la interfaz despues de una operacion."""
        self._operacion_en_curso = False
        self._set_botones_estado(True)
        self._actualizar_estado("Listo")

    def _set_botones_estado(self, habilitado: bool):
        """Habilita o deshabilita los botones principales de accion."""
        estado = "normal" if habilitado else "disabled"
        for btn in getattr(self, '_botones_accion', []):
            try:
                btn.configure(state=estado)
            except Exception:
                pass

    # =========================================================================
    # HEADER
    # =========================================================================

    def _crear_header(self):
        """Crea el encabezado de la aplicacion"""
        header_frame = ctk.CTkFrame(self, fg_color=self.COLOR_FONDO, corner_radius=0)
        header_frame.pack(fill=tk.X, padx=30, pady=(25, 15))

        ctk.CTkLabel(
            header_frame,
            text="Sistema de Exámenes Aleatorios",
            font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"),
            text_color=self.COLOR_PEPSI_BLUE
        ).pack(anchor=tk.W)

        ctk.CTkLabel(
            header_frame,
            text="Dirección de Admisión - Universidad Nacional del Altiplano",
            font=ctk.CTkFont(family="Segoe UI", size=13),
            text_color=self.COLOR_TEXTO_SEC
        ).pack(anchor=tk.W, pady=(5, 0))

        linea = ctk.CTkFrame(header_frame, fg_color=self.COLOR_PEPSI_BLUE, height=3, corner_radius=2)
        linea.pack(fill=tk.X, pady=(15, 0))

    # =========================================================================
    # NOTEBOOK / TABS
    # =========================================================================

    def _crear_notebook(self):
        """Crea el sistema de pestanas"""

        # Barra de información: Proceso y Periodo
        info_frame = ctk.CTkFrame(self, fg_color=self.COLOR_FONDO_CLARO, corner_radius=10)
        info_frame.pack(fill=tk.X, padx=30, pady=(10, 5))

        info_inner = ctk.CTkFrame(info_frame, fg_color="transparent")
        info_inner.pack(fill=tk.X, padx=20, pady=12)

        # Proceso
        ctk.CTkLabel(
            info_inner, text="PROCESO:",
            font=ctk.CTkFont(size=13),
            text_color=self.COLOR_TEXTO_SEC
        ).pack(side=tk.LEFT)

        self.label_proceso_global = ctk.CTkLabel(
            info_inner, textvariable=self.tipo_examen_consolidacion,
            font=ctk.CTkFont(size=15, weight="bold"),
            text_color=self.COLOR_PEPSI_LIGHT
        )
        self.label_proceso_global.pack(side=tk.LEFT, padx=(8, 40))

        # Periodo
        ctk.CTkLabel(
            info_inner, text="PERIODO:",
            font=ctk.CTkFont(size=13),
            text_color=self.COLOR_TEXTO_SEC
        ).pack(side=tk.LEFT)

        self.label_periodo_global = ctk.CTkLabel(
            info_inner, textvariable=self.periodo_consolidacion,
            font=ctk.CTkFont(size=15, weight="bold"),
            text_color=self.COLOR_PEPSI_LIGHT
        )
        self.label_periodo_global.pack(side=tk.LEFT, padx=(8, 0))

        tab_container = ctk.CTkFrame(self, fg_color="transparent")
        tab_container.pack(fill=tk.BOTH, expand=True, padx=25, pady=(10, 20))

        nav_frame = ctk.CTkFrame(tab_container, fg_color=self.COLOR_FONDO_CLARO, corner_radius=12, height=60)
        nav_frame.pack(fill=tk.X, pady=(0, 15))
        nav_frame.pack_propagate(False)

        nav_inner = ctk.CTkFrame(nav_frame, fg_color="transparent")
        nav_inner.pack(expand=True, fill=tk.BOTH, padx=10, pady=8)

        self.tab_actual = tk.StringVar(value="consolidacion")

        self.tab_buttons = {}
        tabs_info = [
            ("consolidacion", "1: CONSOLIDACIÓN", "Unificar archivos Word"),
            ("machote", "2: MACHOTE", "Generar plantilla base"),
            ("examenes", "3: EXÁMENES", "Crear exámenes aleatorios")
        ]

        for tab_id, titulo, subtitulo in tabs_info:
            btn_frame = ctk.CTkFrame(nav_inner, fg_color="transparent")
            btn_frame.pack(side=tk.LEFT, expand=True, fill=tk.BOTH, padx=5)

            btn = ctk.CTkButton(
                btn_frame,
                text=f"{titulo}\n{subtitulo}",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                fg_color=self.COLOR_PEPSI_BLUE if tab_id == "consolidacion" else "transparent",
                hover_color=self.COLOR_PEPSI_HOVER,
                text_color=self.COLOR_TEXTO,
                text_color_disabled=self.COLOR_TEXTO_SEC,
                corner_radius=10,
                height=44,
                border_width=2,
                border_color=self.COLOR_PEPSI_BLUE if tab_id == "consolidacion" else self.COLOR_BORDE,
                command=lambda t=tab_id: self._cambiar_tab(t)
            )
            btn.pack(expand=True, fill=tk.BOTH)
            self.tab_buttons[tab_id] = btn

        self.content_frame = ctk.CTkFrame(tab_container, fg_color=self.COLOR_FONDO_CARD, corner_radius=15)
        self.content_frame.pack(fill=tk.BOTH, expand=True)

        self.tab_frames = {}
        for tab_id, _, _ in tabs_info:
            frame = ctk.CTkFrame(self.content_frame, fg_color=self.COLOR_FONDO_CARD, corner_radius=15)
            self.tab_frames[tab_id] = frame

        self.tab_frames["consolidacion"].pack(fill=tk.BOTH, expand=True)

        # Lista de botones de accion para habilitar/deshabilitar
        self._botones_accion = []

        self._crear_tab_consolidacion()
        self._crear_tab_machote()
        self._crear_tab_examenes()

    def _cambiar_tab(self, tab_id: str):
        """Cambia la pestana activa"""
        for frame in self.tab_frames.values():
            frame.pack_forget()

        self.tab_frames[tab_id].pack(fill=tk.BOTH, expand=True)

        for btn_id, btn in self.tab_buttons.items():
            if btn_id == tab_id:
                btn.configure(fg_color=self.COLOR_PEPSI_BLUE, border_color=self.COLOR_PEPSI_BLUE)
            else:
                btn.configure(fg_color="transparent", border_color=self.COLOR_BORDE)

        self.tab_actual.set(tab_id)

    # =========================================================================
    # TAB 1: CONSOLIDACION
    # =========================================================================

    def _crear_tab_consolidacion(self):
        """Crea la interfaz de la pestana de consolidacion"""
        frame = self.tab_frames["consolidacion"]

        frame_config = ctk.CTkFrame(frame, fg_color=self.COLOR_FONDO_CLARO, corner_radius=12)
        frame_config.pack(fill=tk.X, padx=15, pady=15)

        ctk.CTkLabel(
            frame_config,
            text="⚙️  Configuración",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color=self.COLOR_PEPSI_BLUE
        ).grid(row=0, column=0, columnspan=3, sticky=tk.W, padx=20, pady=(15, 10))

        # Área primero (para validación)
        ctk.CTkLabel(frame_config, text="Área:",
                    text_color=self.COLOR_TEXTO).grid(row=1, column=0, sticky=tk.W, padx=20, pady=10)
        self.combo_area_consolidacion = ctk.CTkComboBox(
            frame_config, variable=self.area,
            values=["INGENIERIAS", "BIOMEDICAS", "SOCIALES"], width=200,
            fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
            button_color=self.COLOR_PEPSI_BLUE, button_hover_color=self.COLOR_PEPSI_HOVER,
            dropdown_fg_color=self.COLOR_FONDO_CARD, dropdown_hover_color=self.COLOR_HOVER,
            text_color=self.COLOR_TEXTO, state="readonly"
        )
        self.combo_area_consolidacion.grid(row=1, column=1, sticky=tk.W, padx=10, pady=10)

        ctk.CTkLabel(frame_config, text="Carpeta archivos Word:",
                    text_color=self.COLOR_TEXTO).grid(row=2, column=0, sticky=tk.W, padx=20, pady=(10, 0))
        ctk.CTkEntry(frame_config, textvariable=self.ruta_archivos, width=450,
                    fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
                    text_color=self.COLOR_TEXTO).grid(row=2, column=1, padx=10, pady=(10, 0))
        ctk.CTkButton(frame_config, text="📁 Buscar", width=100,
                     fg_color=self.COLOR_FONDO_CARD, hover_color=self.COLOR_HOVER,
                     border_width=1, border_color=self.COLOR_BORDE,
                     command=lambda: self._buscar_carpeta(self.ruta_archivos)).grid(row=2, column=2, padx=(5, 20), pady=(10, 0))

        # Hint sutil sobre orden de archivos
        ctk.CTkLabel(frame_config, text="💡 Nombrar archivos: 01_Curso.docx, 02_Curso.docx... para orden correcto",
                    text_color=self.COLOR_TEXTO_SEC,
                    font=ctk.CTkFont(size=11)).grid(row=3, column=1, sticky=tk.W, padx=10, pady=(2, 10))

        ctk.CTkLabel(frame_config, text="Carpeta de salida:",
                    text_color=self.COLOR_TEXTO).grid(row=4, column=0, sticky=tk.W, padx=20, pady=(10, 20))
        ctk.CTkEntry(frame_config, textvariable=self.ruta_salida, width=450,
                    fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
                    text_color=self.COLOR_TEXTO).grid(row=4, column=1, padx=10, pady=(10, 20))
        ctk.CTkButton(frame_config, text="📁 Buscar", width=100,
                     fg_color=self.COLOR_FONDO_CARD, hover_color=self.COLOR_HOVER,
                     border_width=1, border_color=self.COLOR_BORDE,
                     command=lambda: self._buscar_carpeta(self.ruta_salida)).grid(row=4, column=2, padx=(5, 20), pady=(10, 20))

        frame_botones = ctk.CTkFrame(frame, fg_color="transparent")
        frame_botones.pack(fill=tk.X, padx=15, pady=10)

        self.btn_validar_consolidacion = ctk.CTkButton(
            frame_botones, text="✓  Validar Archivos", width=180,
            fg_color=self.COLOR_PEPSI_BLUE, hover_color=self.COLOR_PEPSI_HOVER,
            font=ctk.CTkFont(weight="bold"),
            command=self._validar_archivos_consolidacion
        )
        self.btn_validar_consolidacion.pack(side=tk.LEFT, padx=5)
        self._botones_accion.append(self.btn_validar_consolidacion)

        self.btn_consolidar = ctk.CTkButton(
            frame_botones, text="▶  Iniciar Consolidación", width=220,
            fg_color=self.COLOR_EXITO, hover_color=self.COLOR_EXITO_HOVER,
            font=ctk.CTkFont(weight="bold"),
            command=self._iniciar_consolidacion,
            state="disabled"
        )
        self.btn_consolidar.pack(side=tk.LEFT, padx=15)
        self._botones_accion.append(self.btn_consolidar)

        self.progreso_consolidacion = ctk.CTkProgressBar(
            frame, width=400, height=8,
            fg_color=self.COLOR_FONDO_CLARO, progress_color=self.COLOR_PEPSI_BLUE
        )
        self.progreso_consolidacion.pack(fill=tk.X, padx=15, pady=15)
        self.progreso_consolidacion.set(0)

        ctk.CTkLabel(frame, text="📜  Log de proceso:",
                    text_color=self.COLOR_TEXTO_SEC).pack(anchor=tk.W, padx=15, pady=(5, 5))
        self.log_consolidacion = ctk.CTkTextbox(
            frame, height=200,
            fg_color=self.COLOR_FONDO_CLARO, text_color=self.COLOR_TEXTO,
            font=ctk.CTkFont(family="Consolas", size=11),
            border_width=1, border_color=self.COLOR_BORDE, corner_radius=8
        )
        self.log_consolidacion.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 20))
        self.log_consolidacion.configure(state="disabled")

    # =========================================================================
    # TAB 2: MACHOTE
    # =========================================================================

    def _crear_tab_machote(self):
        """Crea la interfaz de la pestana de machote"""
        frame = self.tab_frames["machote"]

        frame_config = ctk.CTkFrame(frame, fg_color=self.COLOR_FONDO_CLARO, corner_radius=12)
        frame_config.pack(fill=tk.X, padx=15, pady=15)

        ctk.CTkLabel(
            frame_config,
            text="⚙️  Configuración",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color=self.COLOR_PEPSI_BLUE
        ).grid(row=0, column=0, columnspan=4, sticky=tk.W, padx=20, pady=(15, 10))

        self.ruta_matriz_machote = tk.StringVar()
        ctk.CTkLabel(frame_config, text="Matriz consolidada:",
                    text_color=self.COLOR_TEXTO).grid(row=1, column=0, sticky=tk.W, padx=20, pady=10)
        ctk.CTkEntry(frame_config, textvariable=self.ruta_matriz_machote, width=450,
                    fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
                    text_color=self.COLOR_TEXTO).grid(row=1, column=1, columnspan=2, padx=10)
        ctk.CTkButton(frame_config, text="📁 Buscar", width=100,
                     fg_color=self.COLOR_FONDO_CARD, hover_color=self.COLOR_HOVER,
                     border_width=1, border_color=self.COLOR_BORDE,
                     command=self._buscar_matriz_machote).grid(row=1, column=3, padx=(5, 20))

        self.ruta_salida_machote = tk.StringVar()
        ctk.CTkLabel(frame_config, text="Carpeta de salida:",
                    text_color=self.COLOR_TEXTO).grid(row=2, column=0, sticky=tk.W, padx=20, pady=10)
        ctk.CTkEntry(frame_config, textvariable=self.ruta_salida_machote, width=450,
                    fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
                    text_color=self.COLOR_TEXTO).grid(row=2, column=1, columnspan=2, padx=10)
        ctk.CTkButton(frame_config, text="📁 Buscar", width=100,
                     fg_color=self.COLOR_FONDO_CARD, hover_color=self.COLOR_HOVER,
                     border_width=1, border_color=self.COLOR_BORDE,
                     command=lambda: self._buscar_carpeta(self.ruta_salida_machote)).grid(row=2, column=3, padx=(5, 20))

        self.area_machote = tk.StringVar(value="INGENIERIAS")
        ctk.CTkLabel(frame_config, text="Área:",
                    text_color=self.COLOR_TEXTO).grid(row=3, column=0, sticky=tk.W, padx=20, pady=10)
        ctk.CTkComboBox(
            frame_config, variable=self.area_machote,
            values=["INGENIERIAS", "BIOMEDICAS", "SOCIALES"], width=200,
            fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
            button_color=self.COLOR_PEPSI_BLUE, button_hover_color=self.COLOR_PEPSI_HOVER,
            dropdown_fg_color=self.COLOR_FONDO_CARD, dropdown_hover_color=self.COLOR_HOVER,
            text_color=self.COLOR_TEXTO, state="readonly"
        ).grid(row=3, column=1, sticky=tk.W, padx=10, pady=(10, 20))

        # Variables para sincronización (sin UI, se muestran en barra global)
        self.tipo_examen_machote = tk.StringVar(value="GENERAL")
        self.periodo_machote = tk.StringVar(value=f"{AÑO_PREDETERMINADO}-I")

        frame_botones = ctk.CTkFrame(frame, fg_color="transparent")
        frame_botones.pack(fill=tk.X, padx=15, pady=10)

        btn_machote = ctk.CTkButton(
            frame_botones, text="📄  Generar Machote", width=220,
            fg_color=self.COLOR_EXITO, hover_color=self.COLOR_EXITO_HOVER,
            font=ctk.CTkFont(weight="bold"),
            command=self._generar_machote
        )
        btn_machote.pack(side=tk.LEFT, padx=5)
        self._botones_accion.append(btn_machote)

        self.progreso_machote = ctk.CTkProgressBar(
            frame, width=400, height=8,
            fg_color=self.COLOR_FONDO_CLARO, progress_color=self.COLOR_PEPSI_BLUE
        )
        self.progreso_machote.pack(fill=tk.X, padx=15, pady=15)
        self.progreso_machote.set(0)

        ctk.CTkLabel(frame, text="📜  Log de proceso:",
                    text_color=self.COLOR_TEXTO_SEC).pack(anchor=tk.W, padx=15, pady=(5, 5))
        self.log_machote = ctk.CTkTextbox(
            frame, height=180,
            fg_color=self.COLOR_FONDO_CLARO, text_color=self.COLOR_TEXTO,
            font=ctk.CTkFont(family="Consolas", size=11),
            border_width=1, border_color=self.COLOR_BORDE, corner_radius=8
        )
        self.log_machote.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        self.log_machote.configure(state="disabled")

    # =========================================================================
    # TAB 3: EXAMENES
    # =========================================================================

    def _crear_tab_examenes(self):
        """Crea la interfaz de la pestana de examenes"""
        frame = self.tab_frames["examenes"]

        frame_config = ctk.CTkFrame(frame, fg_color=self.COLOR_FONDO_CLARO, corner_radius=12)
        frame_config.pack(fill=tk.X, padx=15, pady=15)

        ctk.CTkLabel(
            frame_config,
            text="⚙️  Configuración",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color=self.COLOR_PEPSI_BLUE
        ).grid(row=0, column=0, columnspan=6, sticky=tk.W, padx=20, pady=(15, 10))

        self.ruta_matriz_examenes = tk.StringVar()
        ctk.CTkLabel(frame_config, text="Matriz:",
                    text_color=self.COLOR_TEXTO).grid(row=1, column=0, sticky=tk.W, padx=(20, 5), pady=6)
        ctk.CTkEntry(frame_config, textvariable=self.ruta_matriz_examenes, width=220,
                    fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
                    text_color=self.COLOR_TEXTO).grid(row=1, column=1, padx=2)
        ctk.CTkButton(frame_config, text="📁", width=35,
                     fg_color=self.COLOR_FONDO_CARD, hover_color=self.COLOR_HOVER,
                     border_width=1, border_color=self.COLOR_BORDE,
                     command=self._buscar_matriz_examenes).grid(row=1, column=2, padx=(2, 15))

        self.ruta_salida_examenes = tk.StringVar()
        ctk.CTkLabel(frame_config, text="Salida:",
                    text_color=self.COLOR_TEXTO).grid(row=1, column=3, sticky=tk.W, padx=(15, 5), pady=6)
        ctk.CTkEntry(frame_config, textvariable=self.ruta_salida_examenes, width=220,
                    fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
                    text_color=self.COLOR_TEXTO).grid(row=1, column=4, padx=2)
        ctk.CTkButton(frame_config, text="📁", width=35,
                     fg_color=self.COLOR_FONDO_CARD, hover_color=self.COLOR_HOVER,
                     border_width=1, border_color=self.COLOR_BORDE,
                     command=lambda: self._buscar_carpeta(self.ruta_salida_examenes)).grid(row=1, column=5, padx=(2, 20))

        self.area_examenes = tk.StringVar(value="INGENIERIAS")
        ctk.CTkLabel(frame_config, text="Área:",
                    text_color=self.COLOR_TEXTO).grid(row=2, column=0, sticky=tk.W, padx=(20, 5), pady=(6, 15))
        ctk.CTkComboBox(
            frame_config, variable=self.area_examenes,
            values=["INGENIERIAS", "BIOMEDICAS", "SOCIALES"], width=140,
            fg_color=self.COLOR_ENTRADA, border_color=self.COLOR_BORDE,
            button_color=self.COLOR_PEPSI_BLUE, button_hover_color=self.COLOR_PEPSI_HOVER,
            dropdown_fg_color=self.COLOR_FONDO_CARD, dropdown_hover_color=self.COLOR_HOVER,
            text_color=self.COLOR_TEXTO, state="readonly"
        ).grid(row=2, column=1, sticky=tk.W, padx=2, pady=(6, 15))

        # Variables para sincronización (sin UI, se muestran en barra global)
        self.tipo_examen_examenes = tk.StringVar(value="GENERAL")
        self.periodo_examenes = tk.StringVar(value=f"{AÑO_PREDETERMINADO}-I")

        # Frame para tipos de examen
        frame_tipos = ctk.CTkFrame(frame, fg_color=self.COLOR_FONDO_CLARO, corner_radius=12)
        frame_tipos.pack(fill=tk.X, padx=15, pady=10)

        ctk.CTkLabel(
            frame_tipos,
            text="📋  Tipos de Examen a Generar",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color=self.COLOR_PEPSI_BLUE
        ).pack(anchor=tk.W, padx=20, pady=(15, 10))

        # Checkboxes para tipos de examen (una sola fila)
        self.tipos_examen = {}
        frame_checks = ctk.CTkFrame(frame_tipos, fg_color="transparent")
        frame_checks.pack(fill=tk.X, padx=20, pady=(0, 5))

        for tipo in ['P', 'Q', 'R', 'S', 'T']:
            var = tk.BooleanVar(value=True)
            self.tipos_examen[tipo] = var
            cb = ctk.CTkCheckBox(
                frame_checks, text=f"Tipo {tipo}", variable=var,
                fg_color=self.COLOR_PEPSI_BLUE, hover_color=self.COLOR_PEPSI_HOVER,
                border_color=self.COLOR_BORDE, text_color=self.COLOR_TEXTO,
                font=ctk.CTkFont(size=13, weight="bold"), width=90
            )
            cb.pack(side=tk.LEFT, padx=8)

        # Nota informativa
        ctk.CTkLabel(
            frame_tipos,
            text="💡 Las semillas se generan automáticamente y se guardan en la matriz de correspondencia",
            text_color=self.COLOR_TEXTO_SEC,
            font=ctk.CTkFont(size=11)
        ).pack(anchor=tk.W, padx=20, pady=(5, 15))

        # Boton de accion y barra de progreso
        frame_botones = ctk.CTkFrame(frame, fg_color="transparent")
        frame_botones.pack(fill=tk.X, padx=15, pady=10)

        btn_generar = ctk.CTkButton(
            frame_botones, text="🚀  Generar Exámenes", width=200,
            fg_color=self.COLOR_EXITO, hover_color=self.COLOR_EXITO_HOVER,
            font=ctk.CTkFont(weight="bold"),
            command=self._generar_examenes
        )
        btn_generar.pack(side=tk.LEFT, padx=5)
        self._botones_accion.append(btn_generar)

        frame_progreso = ctk.CTkFrame(frame_botones, fg_color="transparent")
        frame_progreso.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(15, 5))

        self.label_estado_examenes = ctk.CTkLabel(
            frame_progreso, text="Listo para generar",
            text_color=self.COLOR_TEXTO_SEC,
            font=ctk.CTkFont(size=11), anchor="w"
        )
        self.label_estado_examenes.pack(fill=tk.X, pady=(0, 3))

        self.progreso_examenes = ctk.CTkProgressBar(
            frame_progreso, height=8,
            fg_color=self.COLOR_FONDO_CLARO, progress_color=self.COLOR_EXITO
        )
        self.progreso_examenes.pack(fill=tk.X)
        self.progreso_examenes.set(0)

        ctk.CTkLabel(frame, text="📜  Log de proceso:",
                    text_color=self.COLOR_TEXTO_SEC).pack(anchor=tk.W, padx=15, pady=(5, 5))
        self.log_examenes = ctk.CTkTextbox(
            frame, height=140,
            fg_color=self.COLOR_FONDO_CLARO, text_color=self.COLOR_TEXTO,
            font=ctk.CTkFont(family="Consolas", size=11),
            border_width=1, border_color=self.COLOR_BORDE, corner_radius=8
        )
        self.log_examenes.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        self.log_examenes.configure(state="disabled")

    # =========================================================================
    # BARRA DE ESTADO
    # =========================================================================

    def _crear_barra_estado(self):
        """Crea la barra de estado inferior"""
        frame_estado = ctk.CTkFrame(self, fg_color=self.COLOR_FONDO_CLARO, height=45, corner_radius=0)
        frame_estado.pack(fill=tk.X, side=tk.BOTTOM)
        frame_estado.pack_propagate(False)

        linea = ctk.CTkFrame(frame_estado, fg_color=self.COLOR_PEPSI_BLUE, height=2, corner_radius=0)
        linea.pack(fill=tk.X, side=tk.TOP)

        self.barra_estado = ctk.CTkLabel(
            frame_estado, text="Listo",
            text_color=self.COLOR_TEXTO_SEC,
            font=ctk.CTkFont(family="Segoe UI", size=11), anchor="w"
        )
        self.barra_estado.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

    # =========================================================================
    # SINCRONIZACIÓN Y AUTO-DETECCIÓN
    # =========================================================================

    def _configurar_sincronizacion(self):
        """Configura la sincronización de valores entre módulos"""
        # Sincronizar área
        self.area.trace_add("write", self._sincronizar_area)

        # Sincronizar tipo de examen desde consolidación
        self.tipo_examen_consolidacion.trace_add("write", self._sincronizar_tipo_examen)

        # Sincronizar periodo desde consolidación
        self.periodo_consolidacion.trace_add("write", self._sincronizar_periodo)

        # Deshabilitar consolidar cuando cambie área o carpeta (requiere re-validación)
        self.area.trace_add("write", self._invalidar_consolidacion)
        self.ruta_archivos.trace_add("write", self._invalidar_consolidacion)

    def _invalidar_consolidacion(self, *args):
        """Deshabilita el botón consolidar cuando cambian área o carpeta"""
        try:
            self.btn_consolidar.configure(state="disabled")
        except:
            pass

    def _sincronizar_area(self, *args):
        """Sincroniza el área seleccionada a todos los módulos"""
        area = self.area.get()
        self.area_machote.set(area)
        self.area_examenes.set(area)

    def _sincronizar_tipo_examen(self, *args):
        """Propaga el tipo de examen de consolidación a machote y exámenes"""
        tipo = self.tipo_examen_consolidacion.get()
        self.tipo_examen_machote.set(tipo)
        self.tipo_examen_examenes.set(tipo)

    def _sincronizar_periodo(self, *args):
        """Propaga el periodo de consolidación a machote y exámenes"""
        periodo = self.periodo_consolidacion.get()
        self.periodo_machote.set(periodo)
        self.periodo_examenes.set(periodo)

    def _detectar_siguiente_version(self, carpeta: str, prefijo: str) -> str:
        """
        Detecta la siguiente versión basándose en archivos existentes.

        Args:
            carpeta: Carpeta donde buscar archivos
            prefijo: Prefijo del archivo (ej: "MATRIZ_INGENIERIAS", "MACHOTE_INGENIERIAS")

        Returns:
            Siguiente versión (ej: "V1", "V2", "V3")
        """
        import re

        if not os.path.exists(carpeta):
            return "V1"

        max_version = 0
        patron = re.compile(rf"V(\d+)_{prefijo}", re.IGNORECASE)

        for archivo in os.listdir(carpeta):
            match = patron.match(archivo)
            if match:
                version_num = int(match.group(1))
                if version_num > max_version:
                    max_version = version_num

        return f"V{max_version + 1}"

    # =========================================================================
    # UTILIDADES
    # =========================================================================

    def _buscar_archivo(self, variable: tk.StringVar, tipos: list):
        """Abre dialogo para seleccionar archivo"""
        ruta = filedialog.askopenfilename(filetypes=tipos)
        if ruta:
            variable.set(ruta)

    def _buscar_carpeta(self, variable: tk.StringVar):
        """Abre dialogo para seleccionar carpeta"""
        ruta = filedialog.askdirectory()
        if ruta:
            variable.set(ruta)

    def _detectar_area_de_archivo(self, nombre_archivo: str) -> str:
        """Detecta el área del nombre del archivo de matriz."""
        nombre = nombre_archivo.upper()
        if "INGENIERIAS" in nombre:
            return "INGENIERIAS"
        elif "BIOMEDICAS" in nombre:
            return "BIOMEDICAS"
        elif "SOCIALES" in nombre:
            return "SOCIALES"
        return None

    def _buscar_matriz_machote(self):
        """Busca matriz para machote y auto-detecta el área."""
        ruta = filedialog.askopenfilename(filetypes=[("Documentos Word", "*.docx")])
        if ruta:
            self.ruta_matriz_machote.set(ruta)
            nombre = os.path.basename(ruta)
            area_detectada = self._detectar_area_de_archivo(nombre)
            if area_detectada:
                self.area_machote.set(area_detectada)
                self._escribir_log(self.log_machote, f"Área auto-detectada: {area_detectada}")
            else:
                self._escribir_log(self.log_machote, "⚠️ No se detectó área del archivo. Verifique selección.")

    def _buscar_matriz_examenes(self):
        """Busca matriz para exámenes y auto-detecta el área."""
        ruta = filedialog.askopenfilename(filetypes=[("Documentos Word", "*.docx")])
        if ruta:
            self.ruta_matriz_examenes.set(ruta)
            nombre = os.path.basename(ruta)
            area_detectada = self._detectar_area_de_archivo(nombre)
            if area_detectada:
                self.area_examenes.set(area_detectada)
                self._escribir_log(self.log_examenes, f"Área auto-detectada: {area_detectada}")
            else:
                self._escribir_log(self.log_examenes, "⚠️ No se detectó área del archivo. Verifique selección.")

    def _escribir_log(self, widget: ctk.CTkTextbox, mensaje: str):
        """Escribe mensaje en un widget de log (thread-safe via self.after)."""
        def _escribir():
            widget.configure(state="normal")
            widget.insert(tk.END, f"{datetime.now().strftime('%H:%M:%S')} - {mensaje}\n")
            widget.see(tk.END)
            widget.configure(state="disabled")
        # Si estamos en el hilo principal, ejecutar directo; si no, programar
        try:
            self.after(0, _escribir)
        except Exception:
            pass

    def _actualizar_estado(self, mensaje: str):
        """Actualiza la barra de estado (thread-safe)."""
        try:
            self.after(0, lambda: self.barra_estado.configure(text=mensaje))
        except Exception:
            pass

    def _actualizar_progreso(self, barra, porcentaje):
        """Actualiza una barra de progreso (thread-safe)."""
        try:
            self.after(0, lambda: barra.set(porcentaje / 100))
        except Exception:
            pass

    # =========================================================================
    # ACCIONES PRINCIPALES (con threading)
    # =========================================================================

    def _validar_archivos_consolidacion(self):
        """Valida los archivos antes de consolidar usando DISTRIBUCION_PREGUNTAS"""
        if not self.ruta_archivos.get():
            messagebox.showerror("Error", "Seleccione la carpeta de archivos Word")
            return

        area = self.area.get()
        if not area:
            messagebox.showerror("Error", "Seleccione un área")
            return

        self._escribir_log(self.log_consolidacion, f"Validando archivos para área: {area}")
        self._actualizar_estado("Validando archivos...")

        def trabajo():
            try:
                modulo = ModuloConsolidacion(WordManager())
                valido, errores, info = modulo.validar_archivos(self.ruta_archivos.get(), area)

                def mostrar_resultado():
                    if valido:
                        total = sum(i['tablas_encontradas'] for i in info)
                        mensaje = f"Validación exitosa:\n"
                        mensaje += f"- {len(info)} archivos validados\n"
                        mensaje += f"- {total} preguntas encontradas\n"
                        mensaje += f"- Todos los archivos cumplen con la distribución"
                        messagebox.showinfo("Validación", mensaje)
                        self._escribir_log(self.log_consolidacion, mensaje.replace("\n", " | "))
                        # Habilitar botón de consolidación
                        self.btn_consolidar.configure(state="normal")
                    else:
                        messagebox.showerror("Errores de validación", "\n".join(errores[:10]))
                        for error in errores:
                            self._escribir_log(self.log_consolidacion, f"ERROR: {error}")
                        # Mantener deshabilitado
                        self.btn_consolidar.configure(state="disabled")

                    self._actualizar_estado("Listo")

                self.after(0, mostrar_resultado)

            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Error", str(e)))
                self.after(0, lambda: self._escribir_log(self.log_consolidacion, f"ERROR: {str(e)}"))
                self.after(0, lambda: self._actualizar_estado("Error en validación"))

        threading.Thread(target=trabajo, daemon=True).start()

    def _iniciar_consolidacion(self):
        """Inicia el proceso de consolidacion en un hilo separado"""
        if not self.ruta_archivos.get() or not self.ruta_salida.get():
            messagebox.showerror("Error", "Complete todos los campos de configuración")
            return

        def trabajo():
            def callback_progreso(mensaje, porcentaje):
                self._actualizar_progreso(self.progreso_consolidacion, porcentaje)
                self._escribir_log(self.log_consolidacion, mensaje)
                self._actualizar_estado(mensaje)

            # Auto-detectar siguiente versión
            version = self._detectar_siguiente_version(
                self.ruta_salida.get(),
                f"MATRIZ_{self.area.get()}"
            )
            self._escribir_log(self.log_consolidacion, f"Versión auto-detectada: {version}")

            modulo = ModuloConsolidacion(WordManager())

            exito, mensaje = modulo.consolidar(
                self.ruta_archivos.get(),
                self.ruta_salida.get(),
                self.area.get(),
                self.tipo_examen_consolidacion.get(),
                self.periodo_consolidacion.get(),
                version,
                callback_progreso
            )

            def mostrar_resultado():
                if exito:
                    messagebox.showinfo("Éxito", mensaje)
                else:
                    messagebox.showerror("Error", mensaje)
                self._escribir_log(self.log_consolidacion, mensaje.replace("\n", " | "))

            self.after(0, mostrar_resultado)

        self._ejecutar_en_hilo(trabajo)

    def _mostrar_aviso_justificacion(self, incidencias):
        """Espera la confirmación del usuario en el hilo de la interfaz."""
        aviso = ctk.CTkToplevel(self)
        aviso.title("Revisión de justificación")
        aviso.geometry("660x390")
        aviso.minsize(440, 260)
        aviso.transient(self)

        ctk.CTkLabel(
            aviso, text="Párrafos de la matriz que requieren justificación.",
            wraplength=390, justify="left",
        ).pack(anchor="w", padx=20, pady=(16, 8))

        boton = ctk.CTkButton(aviso, text="Continuar", command=aviso.destroy)
        boton.pack(side=tk.BOTTOM, pady=14)

        detalle = ctk.CTkTextbox(aviso, wrap="word", activate_scrollbars=True)
        detalle.pack(fill=tk.BOTH, expand=True, padx=20)
        detalle.tag_config("pregunta", foreground="#7CB7FF" if ctk.get_appearance_mode() == "Dark" else "#174C8F")
        for pregunta, detalles in incidencias.items():
            detalle.insert(tk.END, f"Pregunta {pregunta}\n", "pregunta")
            for linea in detalles:
                detalle.insert(tk.END, f"  • {linea}\n")
            detalle.insert(tk.END, "\n")
        detalle.configure(state="disabled")

        aviso.protocol("WM_DELETE_WINDOW", aviso.destroy)
        aviso.bind("<Return>", lambda _evento: aviso.destroy())
        aviso.grab_set()
        aviso.focus_set()
        self.wait_window(aviso)

    def _generar_machote(self):
        """Genera el machote en un hilo separado"""
        if not self.ruta_matriz_machote.get() or not self.ruta_salida_machote.get():
            messagebox.showerror("Error", "Complete todos los campos")
            return

        def trabajo():
            def callback_progreso(mensaje, porcentaje):
                self._actualizar_progreso(self.progreso_machote, porcentaje)
                self._escribir_log(self.log_machote, mensaje)
                self._actualizar_estado(mensaje)

            def callback_aviso(textos):
                continuar = threading.Event()

                def mostrar_aviso():
                    try:
                        self._mostrar_aviso_justificacion(textos)
                    finally:
                        continuar.set()

                self._actualizar_estado("Esperando confirmación para guardar el machote")
                self.after(0, mostrar_aviso)
                continuar.wait()

            # Auto-detectar siguiente versión
            version = self._detectar_siguiente_version(
                self.ruta_salida_machote.get(),
                f"MACHOTE_{self.area_machote.get()}"
            )
            self._escribir_log(self.log_machote, f"Versión auto-detectada: {version}")

            modulo = ModuloMachote(WordManager())

            exito, mensaje = modulo.generar_machote(
                self.ruta_matriz_machote.get(),
                self.ruta_salida_machote.get(),
                self.area_machote.get(),
                self.tipo_examen_machote.get(),
                self.periodo_machote.get(),
                version,
                callback_progreso,
                callback_aviso=callback_aviso
            )

            def mostrar_resultado():
                if exito:
                    messagebox.showinfo("Éxito", mensaje)
                else:
                    messagebox.showerror("Error", mensaje)
                self._escribir_log(self.log_machote, mensaje)

            self.after(0, mostrar_resultado)

        self._ejecutar_en_hilo(trabajo)

    def _generar_examenes(self):
        """Genera los examenes aleatorizados en un hilo separado"""
        if not self.ruta_matriz_examenes.get() or not self.ruta_salida_examenes.get():
            messagebox.showerror("Error", "Complete todos los campos")
            return

        tipos_seleccionados = [tipo for tipo, var in self.tipos_examen.items() if var.get()]
        if not tipos_seleccionados:
            messagebox.showerror("Error", "Seleccione al menos un tipo de examen")
            return

        # Capturar valores de la UI antes de entrar al hilo
        ruta_matriz = self.ruta_matriz_examenes.get()
        ruta_salida = self.ruta_salida_examenes.get()
        area = self.area_examenes.get()
        tipo_examen = self.tipo_examen_examenes.get()
        periodo = self.periodo_examenes.get()

        self._escribir_log(self.log_examenes, f"Área: {area} | Tipos: {', '.join(tipos_seleccionados)}")
        self._escribir_log(self.log_examenes, "Generando semillas automáticas...")

        def trabajo():
            def callback_progreso(mensaje, porcentaje):
                self._actualizar_progreso(self.progreso_examenes, porcentaje)
                self.after(0, lambda m=mensaje: self.label_estado_examenes.configure(text=m))
                self._escribir_log(self.log_examenes, mensaje)
                self._actualizar_estado(mensaje)

            modulo = ModuloExamenes(WordManager())

            # master_seed automático (None = aleatoriedad del sistema)
            exito, mensaje = modulo.generar_examenes(
                ruta_matriz, ruta_salida, area,
                tipo_examen, periodo,
                tipos_seleccionados,
                callback_progreso,
                None  # master_seed automático
            )

            def mostrar_resultado():
                if exito:
                    messagebox.showinfo("Éxito", mensaje)
                else:
                    messagebox.showerror("Error", mensaje)
                self._escribir_log(self.log_examenes, mensaje.replace("\n", " | "))
                self.label_estado_examenes.configure(text="Listo para generar")

            self.after(0, mostrar_resultado)

        self._ejecutar_en_hilo(trabajo)

    # =========================================================================
    # CIERRE
    # =========================================================================

    def _mostrar_acerca_de(self):
        """Muestra informacion sobre la aplicacion"""
        mensaje = f"{APP_NAME}\n"
        mensaje += f"Versión: {VERSION}\n\n"
        mensaje += "Sistema de gestión de exámenes de admisión\n"
        mensaje += "Universidad Nacional del Altiplano - CEPREUNA\n\n"
        mensaje += "Funcionalidades:\n"
        mensaje += "- Consolidación de archivos Word\n"
        mensaje += "- Generación de machote\n"
        mensaje += "- Generación de exámenes aleatorizados"

        messagebox.showinfo("Acerca de", mensaje)

    def _cerrar_aplicacion(self):
        """Cierra la aplicacion de forma segura"""
        if self._operacion_en_curso:
            if not messagebox.askokcancel("En proceso",
                    "Hay una operación en curso. ¿Desea cerrar de todos modos?"):
                return

        if messagebox.askokcancel("Salir", "¿Desea cerrar la aplicación?"):
            try:
                self.word_manager.cerrar_word()
            except Exception:
                pass
            self.destroy()
