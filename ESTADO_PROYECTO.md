# Estado del Proyecto - Sistema Examenes UNAP

**Fecha:** 2025-02-07

---

## Nota de continuidad del 7 de diciembre de 2026

La matriz original es la fuente de los enunciados y las alternativas. Ambos se copian con su formato, cifras, imágenes y fórmulas. El número de pregunta y las letras A–E se manejan mediante las listas automáticas de Word. La aleatorización conserva su lógica y el Excel registra cómo cambia la posición de cada pregunta y alternativa.

| Pestaña | Qué se hizo y dónde retomarlo |
| --- | --- |
| **1. Consolidación** | Se retiró la búsqueda y el reemplazo de números en el enunciado. La copia sigue trabajando con tablas y el ajuste de numeración usa las propiedades de lista de Word. El flujo está en [modules/consolidacion.py](modules/consolidacion.py). |
| **2. Machote** | Se agregó el aviso de párrafos sin justificar y el botón **Continuar**. Las alternativas numéricas reconocidas, las de una palabra y las de un artículo, posesivo o demostrativo más una palabra quedan exentas. El aviso de gráficos se retiró. Se conserva la copia de las imágenes. Ver [Justificación del machote](JUSTIFICACION_MACHOTE.md). |
| **3. Exámenes** | Se retiró el reemplazo de números dentro del enunciado. Cada pregunta recibe su propia lista automática A–E, se mantiene el bloque unido en la medida que permite Word y se elimina el párrafo vacío anterior a la pregunta 1. Ver [Generación de exámenes tipo](GENERACION_EXAMENES_TIPO.md). |

**Pruebas disponibles.** Pasaron 33 pruebas automatizadas. Los cinco machotes de Sociales coincidieron con el texto de la matriz V2, ignorando diferencias de espacios y saltos de línea. En copias temporales de los tipos Q y S se verificaron 60 listas independientes de cinco alternativas por tipo y la eliminación del párrafo vacío inicial.

**Pendiente en Word.** Generar tipos nuevos desde la matriz original y revisar el inicio de la primera página y los saltos de columna en preguntas largas. Los DOCX V1 de Sociales Q y S son muestras previas a la corrección. En esos archivos, la expresión «7 a 3» había cambiado dentro del enunciado original 3. Ese caso sirve para verificar que los tipos nuevos conservan la cifra.

---

## Resumen de cambios realizados

### UI y Flujo
- Ventana inicial más alta, botón "Comenzar" visible
- Año como input de texto (4 dígitos) en vez de dropdown
- Barra de info global arriba de las pestañas mostrando PROCESO y PERIODO
- Proceso/Periodo como labels (no editables) en cada módulo
- Barra de estado visible en todos los módulos

### Consolidación
- Eliminada dependencia de archivo CONFIG Excel
- Usa `DISTRIBUCION_PREGUNTAS` de constantes.py directamente
- Auto-escanea archivos .docx en carpeta (orden alfabético)
- Validación exacta de cantidad de preguntas por curso
- Flujo: Validar → habilita botón Consolidar
- Agrega pie de página a la matriz

### Machote
- Auto-detecta área del nombre del archivo matriz
- Encabezado formato: "UNAP | PROCESO PERIODO | ÁREA - MACHOTE - V#"

### Exámenes
- Auto-detecta versión siguiente (V1, V2, V3...)
- Semillas automáticas basadas en timestamp (únicas por generación)
- Versión incluida en nombre de archivos
- Matriz de correspondencia Excel incluye semillas usadas

---

## Archivos eliminados

### Scripts obsoletos
- `crear_plantilla_biomedicas.py`
- `crear_plantilla_config.py`
- `crear_plantilla_sociales.py`
- `test_machote.py`
- `test.txt`

### Archivos .bat (instrucciones ahora en README)
- `ejecutar.bat`
- `install.bat`
- `crear_ejecutable.bat`
- `crear_zip_distribucion.bat`

### Otros
- `SistemaExamenesUNAP.spec` (duplicado, queda SisExaUNAP.spec)
- `sistema_examenes.log` (se regenera)

---

## Código limpiado

### config_manager.py
Solo queda `FormatoExamen` con campos usados:
- margen_superior: 2.0
- margen_inferior: 2.0
- margen_izquierdo: 1.5
- margen_derecho: 1.5
- columnas: 2
- espacio_columnas: 1.25

Eliminados: ConfigManager, CursoConfig, Pregunta, titulo_universidad, subtitulo, nombre_fuente, tamano_fuente, espaciado

### word_manager.py
Eliminadas funciones muertas:
- `extraer_pregunta_de_tabla()`
- `agregar_encabezado()`
- `tabla_a_parrafos()`

### constantes.py
Eliminadas constantes de Word no usadas:
- WD_ORIENTATION_PORTRAIT/LANDSCAPE
- WD_ALIGN_PARAGRAPH_*
- WD_LINE_SPACING_*

---

## PENDIENTE - Carpetas por borrar

```bash
# Ejecutar para limpiar:
rm -rf CONFIG dist example __pycache__
```

| Carpeta | Razón |
|---------|-------|
| `CONFIG/` | Excel configs obsoletos |
| `dist/` | Builds viejos (.exe) |
| `example/` | Archivos de prueba |
| `__pycache__/` | Cache Python |

---

## Estructura final del proyecto

```
aletorizadorDAD/
├── sistema_examenes.py
├── requirements.txt
├── README.md
├── SisExaUNAP.spec
├── plan-dev.md
├── ESTADO_PROYECTO.md  (este archivo)
└── modules/
    ├── __init__.py
    ├── gui.py
    ├── consolidacion.py
    ├── machote.py
    ├── examenes.py
    ├── word_manager.py
    ├── config_manager.py
    └── constantes.py
```

---

## Comandos útiles

```bash
# Ejecutar aplicación
python sistema_examenes.py

# Verificar sintaxis
python -m py_compile sistema_examenes.py modules/*.py

# Generar ejecutable
pip install pyinstaller
pyinstaller --onefile --windowed --name "SisExaUNAP" sistema_examenes.py

# Retomar conversación Claude
claude --resume
```

---

## Para continuar

1. Borrar carpetas pendientes (CONFIG, dist, example, __pycache__)
2. Probar el sistema completo
3. Generar nuevo ejecutable si todo funciona
