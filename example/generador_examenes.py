import tkinter as tk
from tkinter import filedialog, messagebox
import os
import random
import win32com.client as win32


def generar_indices(area_structure, aleatorizar_preguntas=True):
    """
    Genera índices de preguntas según la estructura del área.
    aleatorizar_preguntas: True para exámenes finales, False para machote
    """
    indices = []
    start = 1
    for cantidad in area_structure:
        if aleatorizar_preguntas:
            # Aleatorizar preguntas dentro de cada bloque
            indices.extend(random.sample(range(start, start + cantidad), cantidad))
        else:
            # Tomar preguntas en orden secuencial para machote
            indices.extend(range(start, start + cantidad))
        start += cantidad
    return indices


def copiar_contenido(doc_machote, idx, selection, aleatorizar_alternativas=True):
    """
    Copia contenido de una tabla del machote al nuevo documento.
    aleatorizar_alternativas: True para exámenes finales, False para machote
    """
    tabla = doc_machote.Tables(idx)
    filas = tabla.Rows

    # PEGAR PREGUNTA
    selection.Range.FormattedText = filas(1).Cells(1).Range.FormattedText
    selection.EndKey(Unit=6)  # mover cursor al final

    # OBTENER ALTERNATIVAS
    alternativas = [filas(i) for i in range(2, filas.Count + 1)]
    
    # Aleatorizar alternativas si corresponde
    if aleatorizar_alternativas:
        random.shuffle(alternativas)

    # PEGAR ALTERNATIVAS
    for alt_fila in alternativas:
        selection.Range.FormattedText = alt_fila.Cells(1).Range.FormattedText
        selection.EndKey(Unit=6)  # mover cursor al final


def generar_machote(archivo_machote, output_dir, area, tipo_examen, periodo):
    """
    Genera un solo examen MACHOTE sin aleatorización
    """
    # Todas las áreas usan la misma estructura simple para el machote
    area_structures = {
        'INGENIERÍAS': [60],
        'BIOMÉDICAS': [60],
        'SOCIALES': [60]
    }
    
    estructura = area_structures.get(area)
    if not estructura:
        raise ValueError("Área no válida")

    # Inicializar Word
    word = win32.gencache.EnsureDispatch('Word.Application')
    word.Visible = True  # No mostrar la aplicación de Word
    
    # ABRIR EL DOCUMENTO MACHOTE
    doc_machote = word.Documents.Open(archivo_machote)
    total_tablas = doc_machote.Tables.Count
    if total_tablas < 60:
        raise ValueError("El machote debe contener al menos 60 tablas.")
    
    # NUEVO DOCUMENTO
    nuevo_doc = word.Documents.Add()

    # CONFIGURACIÓN DE PÁGINA
    configurar_pagina(nuevo_doc)
    
    # ENCABEZADO (con la nueva distribución)
    configurar_encabezado_nuevo(nuevo_doc, area, tipo_examen, periodo)
    
    # PIE DE PÁGINA CORREGIDO
    configurar_pie_pagina_corregido(nuevo_doc)
    
    # GENERAR PREGUNTAS (sin aleatorización)
    sel = word.Selection
    sel.HomeKey(Unit=6)  # mover al inicio
    
    # Generar índices secuenciales
    indices = generar_indices(estructura, aleatorizar_preguntas=False)
    
    for i, idx in enumerate(indices[:60]):
        if idx <= total_tablas:
            # Sin aleatorización de alternativas
            copiar_contenido(doc_machote, idx, sel, aleatorizar_alternativas=False)

    # GUARDAR EL DOCUMENTO
    ruta_final = os.path.join(output_dir, f"{area}_MACHOTE.docx")
    nuevo_doc.SaveAs(ruta_final)
    nuevo_doc.Close()
    
    doc_machote.Close()
    word.Quit()
    
    return ruta_final


def generar_tipos_examen(archivo_machote, output_dir, area, tipo_examen, periodo):
    """
    Genera los 5 tipos de examen (P, Q, R, S, T) con aleatorización
    """
    area_structures = {
        'INGENIERÍAS': [4, 4, 4, 4, 4, 4, 2, 4, 2, 2, 2, 2, 4, 2, 6, 6, 2, 2],
        'BIOMÉDICAS': [3, 3, 3, 3, 3, 5, 6, 4, 2, 2, 2, 2, 4, 2, 6, 6, 2, 2],
        'SOCIALES': [3, 3, 2, 2, 2, 2, 2, 4, 4, 4, 4, 4, 4, 4, 6, 6, 2, 2]
    }
    
    estructura = area_structures.get(area)
    if not estructura:
        raise ValueError("Área no válida")

    tipos = ['P', 'Q', 'R', 'S', 'T']
    
    # Inicializar Word
    word = win32.gencache.EnsureDispatch('Word.Application')
    word.Visible = True
    
    # ABRIR EL DOCUMENTO MACHOTE
    doc_machote = word.Documents.Open(archivo_machote)
    total_tablas = doc_machote.Tables.Count
    if total_tablas < 60:
        raise ValueError("El machote debe contener al menos 60 tablas.")
    
    rutas_generadas = []
    
    # GENERAR CADA TIPO DE EXAMEN
    for tipo in tipos:
        # Generar índices aleatorios para este tipo
        indices = generar_indices(estructura, aleatorizar_preguntas=True)
        
        # NUEVO DOCUMENTO
        nuevo_doc = word.Documents.Add()
        
        # CONFIGURACIÓN DE PÁGINA
        configurar_pagina(nuevo_doc)
        
        # ENCABEZADO (con la nueva distribución)
        configurar_encabezado_nuevo(nuevo_doc, area, tipo_examen, periodo)
        
        # PIE DE PÁGINA CORREGIDO
        configurar_pie_pagina_corregido(nuevo_doc)
        
        # GENERAR PREGUNTAS (con aleatorización)
        sel = word.Selection
        sel.HomeKey(Unit=6)
        
        for i, idx in enumerate(indices[:60]):
            if idx <= total_tablas:
                # Con aleatorización de alternativas
                copiar_contenido(doc_machote, idx, sel, aleatorizar_alternativas=True)
        
        # GUARDAR EL DOCUMENTO
        ruta_final = os.path.join(output_dir, f"{area}_Tipo_{tipo}.docx")
        nuevo_doc.SaveAs(ruta_final)
        nuevo_doc.Close()
        
        rutas_generadas.append(ruta_final)
        print(f"Documento generado: {ruta_final}")
    
    doc_machote.Close()
    word.Quit()
    
    return rutas_generadas


def configurar_pagina(documento):
    """Configuración común de página para ambos tipos de documento"""
    documento.PageSetup.PageWidth = 612  # 21.59 cm
    documento.PageSetup.PageHeight = 936  # 33.02 cm
    documento.PageSetup.LeftMargin = 28.35  # 1 cm
    documento.PageSetup.RightMargin = 28.35  # 1 cm
    documento.PageSetup.TopMargin = 56.69  # 2 cm
    documento.PageSetup.BottomMargin = 56.69  # 2 cm
    documento.PageSetup.TextColumns.SetCount(2)
    documento.PageSetup.TextColumns.LineBetween = True


def configurar_encabezado_nuevo(documento, area, tipo_examen, periodo):
    """
    NUEVA CONFIGURACIÓN DE ENCABEZADO con distribución mejorada:
    - Izquierda: UNIVERSIDAD NACIONAL DEL ALTIPLANO
    - Centro: [TIPO] [AÑO]
    - Derecha: [ÁREA] - MACHOTE
    """
    header_section = documento.Sections(1)
    header_section.PageSetup.HeaderDistance = 28.35
    header_range = header_section.Headers(win32.constants.wdHeaderFooterPrimary).Range
    
    # Determinar texto central según tipo de examen
    if tipo_examen == "SEDES":
        texto_central = f"{tipo_examen} {periodo}"
    else:
        texto_central = f"{tipo_examen} {periodo}"
    
    # Crear texto con tabulaciones para la distribución
    # 3 columnas: izquierda - centro - derecha
    header_text = f"UNIVERSIDAD NACIONAL DEL ALTIPLANO\t{texto_central}\t{area} - MACHOTE"
    
    header_range.Text = header_text
    
    # Formato de fuente Cambria 10 negrita
    header_range.Font.Name = "Cambria"
    header_range.Font.Size = 10
    header_range.Font.Bold = True
    
    # Configurar tabulaciones para las 3 columnas
    paragraph_format = header_range.ParagraphFormat
    paragraph_format.TabStops.ClearAll()
    
    # Ancho total disponible (página - márgenes)
    ancho_total = documento.PageSetup.PageWidth - documento.PageSetup.LeftMargin - documento.PageSetup.RightMargin
    
    # 1. Primera tabulación: para el texto izquierdo (posición media para centrar visualmente)
    tab_izquierda = 100  # Puntos desde la izquierda
    paragraph_format.TabStops.Add(Position=tab_izquierda, Alignment=win32.constants.wdAlignTabLeft)
    
    # 2. Segunda tabulación: para el texto central (centrado)
    tab_centro = ancho_total / 2 + documento.PageSetup.LeftMargin
    paragraph_format.TabStops.Add(Position=tab_centro, Alignment=win32.constants.wdAlignTabCenter)
    
    # 3. Tercera tabulación: para el texto derecho (alineado a la derecha)
    tab_derecha = documento.PageSetup.PageWidth - documento.PageSetup.RightMargin - 20
    paragraph_format.TabStops.Add(Position=tab_derecha, Alignment=win32.constants.wdAlignTabRight)
    
    # Línea inferior del encabezado
    header_range.ParagraphFormat.Borders(win32.constants.wdBorderBottom).LineStyle = win32.constants.wdLineStyleSingle
    header_range.ParagraphFormat.Borders(win32.constants.wdBorderBottom).LineWidth = win32.constants.wdLineWidth050pt
    header_range.ParagraphFormat.Borders(win32.constants.wdBorderBottom).Color = 0


def configurar_pie_pagina_corregido(documento):
    """
    PIE DE PÁGINA CORREGIDO - Todo en Cambria 10 negrita
    """
    # Obtener el rango del pie de página
    footer_range = documento.Sections(1).Footers(win32.constants.wdHeaderFooterPrimary).Range
    
    # Limpiar cualquier contenido previo
    footer_range.Text = ""
    
    # Insertar "DIRECCIÓN DE ADMISIÓN" seguido de tabulación
    footer_range.Text = "DIRECCIÓN DE ADMISIÓN\t"
    
    # Insertar el número de página
    footer_range.Collapse(win32.constants.wdCollapseEnd)
    documento.Fields.Add(footer_range, win32.constants.wdFieldPage)
    
    # Obtener TODO el rango del pie de página nuevamente
    full_footer_range = documento.Sections(1).Footers(win32.constants.wdHeaderFooterPrimary).Range
    
    # Aplicar formato Cambria 10 negrita a TODO el contenido
    full_footer_range.Font.Name = "Cambria"
    full_footer_range.Font.Size = 10
    full_footer_range.Font.Bold = True
    
    # Configurar tabulación derecha para el número de página
    paragraph_format = full_footer_range.ParagraphFormat
    paragraph_format.TabStops.ClearAll()
    
    # Posición para alinear a la derecha (dentro del margen derecho)
    right_tab_pos = documento.PageSetup.PageWidth - documento.PageSetup.RightMargin - 20
    paragraph_format.TabStops.Add(Position=right_tab_pos, Alignment=win32.constants.wdAlignTabRight)
    
    # Alineación izquierda para "DIRECCIÓN DE ADMISIÓN"
    paragraph_format.Alignment = win32.constants.wdAlignParagraphLeft
    
    # Línea superior del pie de página
    paragraph_format.Borders(win32.constants.wdBorderTop).LineStyle = win32.constants.wdLineStyleSingle
    paragraph_format.Borders(win32.constants.wdBorderTop).LineWidth = win32.constants.wdLineWidth050pt
    paragraph_format.Borders(win32.constants.wdBorderTop).Color = 0


# FUNCIONES DE LA INTERFAZ
def seleccionar_archivo_machote():
    archivo = filedialog.askopenfilename(
        title="Selecciona el archivo de machote",
        filetypes=[("Archivos de Word", "*.docx")]
    )
    if archivo:
        entry_machote.delete(0, tk.END)
        entry_machote.insert(0, archivo)


def seleccionar_directorio_salida():
    directorio = filedialog.askdirectory(title="Selecciona el directorio de salida")
    if directorio:
        entry_salida.delete(0, tk.END)
        entry_salida.insert(0, directorio)


def generar():
    # Obtener valores de la interfaz
    archivo_machote = os.path.normpath(entry_machote.get())
    output_dir = os.path.normpath(entry_salida.get())
    area = area_var.get()
    modo = modo_var.get()
    tipo_examen = tipo_examen_var.get()
    periodo = periodo_var.get()
    
    # Validaciones
    if not archivo_machote or not output_dir:
        messagebox.showerror("Error", "Debes seleccionar el archivo de machote y el directorio de salida.")
        return
    
    if not area:
        messagebox.showerror("Error", "Debes seleccionar el área.")
        return
    
    if not modo:
        messagebox.showerror("Error", "Debes seleccionar el modo de generación.")
        return
    
    if not tipo_examen:
        messagebox.showerror("Error", "Debes seleccionar el tipo de examen.")
        return
    
    if not periodo:
        messagebox.showerror("Error", "Debes seleccionar el período.")
        return
    
    if not os.path.exists(archivo_machote):
        messagebox.showerror("Error", f"El archivo no se encuentra en la ruta: {archivo_machote}")
        return
    
    if not os.path.exists(output_dir):
        messagebox.showerror("Error", f"El directorio de salida no existe: {output_dir}")
        return
    
    try:
        if modo == "MACHOTE":
            # Generar solo el machote
            ruta = generar_machote(archivo_machote, output_dir, area, tipo_examen, periodo)
            messagebox.showinfo("Éxito", f"Machote generado correctamente:\n{ruta}")
        
        elif modo == "TIPOS DE EXAMEN":
            # Generar los 5 tipos de examen
            rutas = generar_tipos_examen(archivo_machote, output_dir, area, tipo_examen, periodo)
            mensaje = "5 Tipos de examen generados correctamente:\n"
            mensaje += "\n".join(rutas)
            messagebox.showinfo("Éxito", mensaje)
        
        else:
            messagebox.showerror("Error", "Modo no válido seleccionado.")
            
    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un error al generar los documentos: {str(e)}")
        print(f"Error detallado: {e}")


# CREAR INTERFAZ GRÁFICA
ventana = tk.Tk()
ventana.title("Generador de Exámenes - UNAP")
ventana.geometry("850x600")

# Variables de control
area_var = tk.StringVar(value="INGENIERÍAS")
modo_var = tk.StringVar(value="MACHOTE")
tipo_examen_var = tk.StringVar(value="GENERAL")  # Variable para tipo de examen
periodo_var = tk.StringVar(value="2026")         # Variable para período

# Estilos comunes para los botones desplegables
menu_style = {
    'width': 35,
    'font': ('Arial', 10),
    'anchor': 'w'
}

# Marco principal
frame_principal = tk.Frame(ventana, padx=20, pady=20)
frame_principal.pack(fill=tk.BOTH, expand=True)

# Configuración de columnas
frame_principal.columnconfigure(1, weight=1)

# 1. Archivo de machote
tk.Label(frame_principal, text="Archivo de Machote:", font=('Arial', 10, 'bold')).grid(
    row=0, column=0, sticky='w', padx=10, pady=10
)
entry_machote = tk.Entry(frame_principal, width=45)
entry_machote.grid(row=0, column=1, padx=10, pady=10, sticky='ew')
tk.Button(frame_principal, text="Seleccionar...", command=seleccionar_archivo_machote).grid(
    row=0, column=2, padx=10, pady=10
)

# 2. Directorio de salida
tk.Label(frame_principal, text="Directorio de Salida:", font=('Arial', 10, 'bold')).grid(
    row=1, column=0, sticky='w', padx=10, pady=10
)
entry_salida = tk.Entry(frame_principal, width=45)
entry_salida.grid(row=1, column=1, padx=10, pady=10, sticky='ew')
tk.Button(frame_principal, text="Seleccionar...", command=seleccionar_directorio_salida).grid(
    row=1, column=2, padx=10, pady=10
)

# 3. Tipo de Examen
tk.Label(frame_principal, text="Tipo de Examen:", font=('Arial', 10, 'bold')).grid(
    row=2, column=0, sticky='w', padx=10, pady=12
)

# Botón desplegable para Tipo de Examen
tipo_examen_menu = tk.OptionMenu(frame_principal, tipo_examen_var, "GENERAL", "CEPRE", "EXTRAORDINARIO", "SEDES")
tipo_examen_menu.grid(row=2, column=1, sticky='ew', padx=10, pady=12)
tipo_examen_menu.config(**menu_style)

# 4. Período
tk.Label(frame_principal, text="Período:", font=('Arial', 10, 'bold')).grid(
    row=3, column=0, sticky='w', padx=10, pady=12
)

# Botón desplegable para Período
periodo_menu = tk.OptionMenu(frame_principal, periodo_var, 
                           "2026", "2026 - I", "2026 - II", 
                           "2027", "2027 - I", "2027 - II", 
                           "2028", "2028 - I", "2028 - II")
periodo_menu.grid(row=3, column=1, sticky='ew', padx=10, pady=12)
periodo_menu.config(**menu_style)

# 5. Selección de Área
tk.Label(frame_principal, text="Área:", font=('Arial', 10, 'bold')).grid(
    row=4, column=0, sticky='w', padx=10, pady=12
)

# Botón desplegable para Área
area_menu = tk.OptionMenu(frame_principal, area_var, "INGENIERÍAS", "BIOMÉDICAS", "SOCIALES")
area_menu.grid(row=4, column=1, sticky='ew', padx=10, pady=12)
area_menu.config(**menu_style)

# 6. Selección de Modo de Generación
tk.Label(frame_principal, text="Tipo de Generación:", font=('Arial', 10, 'bold')).grid(
    row=5, column=0, sticky='w', padx=10, pady=12
)

# Botón desplegable para Modo
modo_menu = tk.OptionMenu(frame_principal, modo_var, "MACHOTE", "TIPOS DE EXAMEN")
modo_menu.grid(row=5, column=1, sticky='ew', padx=10, pady=12)
modo_menu.config(**menu_style)

# 7. Marco para información de los modos
frame_info_modos = tk.Frame(frame_principal, relief=tk.GROOVE, borderwidth=1, bg='#f0f8ff')
frame_info_modos.grid(row=6, column=0, columnspan=3, pady=15, padx=10, sticky='ew')

# Información actualizada con la nueva distribución
info_text = """📄 MACHOTE: Genera 1 documento de referencia SIN aleatorización
📚 TIPOS DE EXAMEN: Genera 5 documentos (P, Q, R, S, T) CON aleatorización
🎓 TIPO DE EXAMEN: Selecciona GENERAL, CEPRE, EXTRAORDINARIO o SEDES
📅 PERÍODO: Selecciona el año completo o con semestre (I, II)"""

info_modos = tk.Label(
    frame_info_modos,
    text=info_text,
    font=('Arial', 9),
    justify=tk.LEFT,
    fg='#333',
    bg='#f0f8ff',
    padx=12,
    pady=8
)
info_modos.pack()

# 8. Botón de generación principal
frame_boton_generar = tk.Frame(frame_principal)
frame_boton_generar.grid(row=7, column=0, columnspan=3, pady=25)

btn_generar = tk.Button(
    frame_boton_generar, 
    text="GENERAR EXAMENES", 
    command=generar,
    bg='#4CAF50',
    fg='white',
    font=('Arial', 12, 'bold'),
    padx=40,
    pady=12,
    relief=tk.RAISED,
    borderwidth=2
)
btn_generar.pack()

# 9. Estado actual (feedback visual)
def actualizar_estado(*args):
    """Actualiza la etiqueta de estado según la selección"""
    area = area_var.get()
    modo = modo_var.get()
    tipo_examen = tipo_examen_var.get()
    periodo = periodo_var.get()
    
    # Formatear para mostrar
    if tipo_examen == "SEDES":
        texto_periodo = periodo
    else:
        texto_periodo = f"{tipo_examen} {periodo}"
    
    if modo == "MACHOTE":
        estado = f"📄 Se generará: 1 documento MACHOTE para {area} | Encabezado: {texto_periodo}"
    else:
        estado = f"📚 Se generará: 5 tipos de examen (P, Q, R, S, T) para {area} | Encabezado: {texto_periodo}"
    
    label_estado.config(text=estado)

frame_estado = tk.Frame(frame_principal)
frame_estado.grid(row=8, column=0, columnspan=3, pady=5)

label_estado = tk.Label(
    frame_estado,
    font=('Arial', 9, 'italic'),
    fg='#006400',
    wraplength=600
)
label_estado.pack()

# Configurar para actualizar el estado cuando cambien las selecciones
area_var.trace('w', actualizar_estado)
modo_var.trace('w', actualizar_estado)
tipo_examen_var.trace('w', actualizar_estado)
periodo_var.trace('w', actualizar_estado)

# Estado inicial
actualizar_estado()

# 10. Ajustar el tamaño de las columnas
frame_principal.columnconfigure(1, minsize=350)

# Ejecutar la aplicación
ventana.mainloop()