# Plan de Desarrollo - Sistema de Examenes UNAP

## Descripcion del Proyecto

Sistema de gestion de examenes de admision para la Universidad Nacional del Altiplano (UNAP) / CEPREUNA.
Permite procesar preguntas desde archivos Word y generar examenes aleatorizados para 3 areas academicas.

### Flujo de trabajo
1. **Consolidacion**: 18 archivos Word (uno por curso) → matriz unica .docx
2. **Machote**: Matriz → examen plantilla base formateado a 2 columnas en papel oficio
3. **Examenes Aleatorizados**: Matriz → 5 versiones (P,Q,R,S,T) con preguntas y alternativas mezcladas + matriz de correspondencia Excel

### Tecnologias
- Python 3.10+, pywin32 (COM/Word), openpyxl (Excel), customtkinter (GUI), PyInstaller (.exe)
- Solo Windows con Microsoft Word instalado

---

## Estado Actual de la Refactorizacion

### COMPLETADO

#### 1. Modularizacion (era monolitico: 2,579 lineas)
Creada carpeta `modules/` con:
- `modules/__init__.py` - Re-exporta clases principales
- `modules/constantes.py` - VERSION, EXAM_SEEDS, DISTRIBUCION_PREGUNTAS, constantes Word
- `modules/word_manager.py` - Clase WordManager (COM/pywin32)
- `modules/config_manager.py` - CursoConfig, Pregunta, FormatoExamen, ConfigManager
- `modules/consolidacion.py` - ModuloConsolidacion
- `modules/machote.py` - ModuloMachote
- `modules/examenes.py` - ModuloExamenes
- `modules/gui.py` - AplicacionExamenes (GUI completa)

`sistema_examenes.py` quedo como punto de entrada delgado (~53 lineas) que re-exporta clases para compatibilidad con `test_machote.py`.

#### 2. Threading en GUI (Alta prioridad)
Las 3 operaciones pesadas (consolidar, machote, examenes) ahora corren en `threading.Thread`:
- Metodo `_ejecutar_en_hilo()` en gui.py
- `self.after(0, ...)` para actualizar UI thread-safe
- Botones se deshabilitan durante operacion (`_set_botones_estado()`)
- `_operacion_en_curso` flag previene doble ejecucion
- Cada operacion crea su propio `WordManager()` dentro del hilo

#### 3. Word zombie cleanup (Alta prioridad)
En `word_manager.py`:
- `atexit.register(_limpiar_instancias_word)` - limpia al salir del proceso
- `__enter__`/`__exit__` - context manager
- `_instancias_activas` - registro global de instancias
- `__del__` - limpia registro al destruir instancia

#### 4. Eliminacion de `except: pass` (Media prioridad)
Reemplazados por `logger.warning(f"Error ...: {e}")` en word_manager.py (lineas de tabla_a_parrafos)

#### 5. Log path fijo (Baja prioridad)
En sistema_examenes.py: `os.path.join(os.path.dirname(os.path.abspath(__file__)), 'sistema_examenes.log')`

#### 6. Encabezados refactorizados (Baja prioridad)
En word_manager.py:
- Metodo unificado `configurar_encabezado()` con parametro `texto_derecha` y `tamano_offset`
- Wrappers: `configurar_encabezado_machote()` y `configurar_encabezado_examen()`

---

### PENDIENTE

#### 7. Unificar scripts de plantilla en uno solo
**Archivos actuales (a eliminar despues):**
- `crear_plantilla_biomedicas.py` (189 lineas)
- `crear_plantilla_config.py` (172 lineas) - para Ingenierias
- `crear_plantilla_sociales.py` (199 lineas)

**Accion:** Crear `crear_plantilla.py` unico parametrizado:
```
python crear_plantilla.py BIOMEDICAS
python crear_plantilla.py INGENIERIAS
python crear_plantilla.py SOCIALES
python crear_plantilla.py --todas
```
Los datos de cursos por area ya estan en `modules/constantes.py` (DISTRIBUCION_PREGUNTAS).

**NOTA:** En `crear_plantilla_biomedicas.py` linea 182 hay un bug: usa `c[3]` pero deberia ser `c[2]`. El script de sociales lo hace bien. Corregir al unificar.

#### 8. Limpiar archivos obsoletos
**Archivos a ELIMINAR de la raiz:**
- `crear_plantilla_biomedicas.py` (reemplazado por crear_plantilla.py unificado)
- `crear_plantilla_config.py` (reemplazado)
- `crear_plantilla_sociales.py` (reemplazado)
- `SisExaUNAP.spec` (duplicado de SistemaExamenesUNAP.spec, mismo contenido)

**Archivos a ACTUALIZAR:**
- `install.bat` linea 57: cambiar `python crear_plantilla_config.py` → `python crear_plantilla.py INGENIERIAS`
- `crear_ejecutable.bat`: verificar que siga funcionando con la nueva estructura (PyInstaller necesita `--hidden-import modules` o agregar datas)
- `SistemaExamenesUNAP.spec`: agregar `datas` para incluir carpeta `modules/`
- `test_machote.py`: ya deberia funcionar porque sistema_examenes.py re-exporta las clases

#### 9. Actualizar PyInstaller spec para nueva estructura
El spec actual apunta a `sistema_examenes.py` como entry point (correcto).
Pero ahora que usa `modules/`, PyInstaller necesita:
```python
a = Analysis(
    ['sistema_examenes.py'],
    pathex=[],
    datas=[],
    hiddenimports=['modules', 'modules.constantes', 'modules.word_manager',
                   'modules.config_manager', 'modules.consolidacion',
                   'modules.machote', 'modules.examenes', 'modules.gui'],
    ...
)
```
O usar `--collect-submodules modules` en el .bat

---

## Estructura de Archivos (objetivo final)

```
aletorizadordad/
├── modules/                    # [NUEVO] Paquete principal
│   ├── __init__.py
│   ├── constantes.py
│   ├── word_manager.py
│   ├── config_manager.py
│   ├── consolidacion.py
│   ├── machote.py
│   ├── examenes.py
│   └── gui.py
├── CONFIG/                     # Plantillas Excel (sin cambios)
│   ├── CONFIG_BIOMEDICAS.xlsx
│   ├── CONFIG_INGENIERIAS.xlsx
│   └── CONFIG_SOCIALES.xlsx
├── example/                    # Archivos de ejemplo (sin cambios)
├── sistema_examenes.py         # [MODIFICADO] Punto de entrada delgado
├── crear_plantilla.py          # [NUEVO] Unificado (reemplaza 3 scripts)
├── test_machote.py             # Sin cambios (imports compatibles)
├── requirements.txt            # Sin cambios
├── ejecutar.bat                # Sin cambios
├── install.bat                 # [PENDIENTE ACTUALIZAR]
├── crear_ejecutable.bat        # [PENDIENTE ACTUALIZAR]
├── SistemaExamenesUNAP.spec    # [PENDIENTE ACTUALIZAR]
├── plan-dev.md                 # Este archivo
└── sistema_examenes.log        # Log (ahora en ruta fija)
```

**Archivos a ELIMINAR:**
- `crear_plantilla_biomedicas.py`
- `crear_plantilla_config.py`
- `crear_plantilla_sociales.py`
- `SisExaUNAP.spec`

---

## Notas Importantes

- La version se actualizo de 1.0.0 a 1.1.0 en `modules/constantes.py`
- `test_machote.py` importa `from sistema_examenes import WordManager, ModuloMachote, FormatoExamen` - sigue funcionando gracias a los re-exports
- Las operaciones COM (pywin32) requieren `pythoncom.CoInitialize()` por hilo - cada operacion threaded crea su propio `WordManager()`
- El threading usa `daemon=True` para que no bloquee el cierre de la app
