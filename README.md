# Sistema de Examenes Aleatorios

## Universidad Nacional del Altiplano - Direccion de Admision

Sistema para Windows que automatiza la generacion de examenes de admision aleatorizados.

---

## Requisitos

- Windows 10 o superior
- Microsoft Word 2016 o superior
- Python 3.10 o superior

---

## Instalacion

### 1. Clonar o descargar el proyecto

### 2. Crear entorno virtual (recomendado)

```bash
python -m venv venv
venv\Scripts\activate
```

### 3. Instalar dependencias

```bash
pip install -r requirements.txt
```

### 4. Ejecutar

```bash
python sistema_examenes.py
```

---

## Estructura del Proyecto

```
aletorizadorDAD/
├── sistema_examenes.py      # Punto de entrada
├── requirements.txt         # Dependencias
├── SisExaUNAP.spec          # Config PyInstaller
└── modules/
    ├── gui.py               # Interfaz grafica
    ├── consolidacion.py     # Modulo consolidacion
    ├── machote.py           # Modulo machote
    ├── examenes.py          # Modulo examenes
    ├── word_manager.py      # Operaciones Word
    ├── config_manager.py    # Configuracion formato
    └── constantes.py        # Constantes y distribucion
```

---

## Modulos

### 1. Consolidacion
Une 18 archivos Word en una matriz unica de 60 preguntas.

### 2. Machote
Genera documento de revision con formato de 2 columnas.

### 3. Examenes
Genera 5 versiones aleatorizadas (P, Q, R, S, T) con matriz de correspondencia.

---

## Formato de Archivos Word

Cada archivo debe contener tablas con 6 filas y 1 columna:

| Fila | Contenido |
|------|-----------|
| 1 | Numero y pregunta |
| 2 | Alternativa A |
| 3 | Alternativa B |
| 4 | Alternativa C |
| 5 | Alternativa D |
| 6 | Alternativa E |

**Importante:** Los archivos deben estar ordenados alfabeticamente en la carpeta segun el orden de cursos del area.

---

## Distribucion de Preguntas por Area

### INGENIERIAS (60 preguntas)
Aritmetica(4), Algebra(4), Geometria(4), Trigonometria(4), Fisica(4), Quimica(4), Biologia(2), Psicologia(4), Geografia(2), Historia(2), Civica(2), Economia(2), Comunicacion(4), Literatura(2), RM(6), RV(6), Ingles(2), Quechua(2)

### BIOMEDICAS (60 preguntas)
Aritmetica(3), Algebra(3), Geometria(3), Trigonometria(3), Fisica(3), Quimica(5), Biologia(6), Psicologia(4), Geografia(2), Historia(2), Civica(2), Economia(2), Comunicacion(4), Literatura(2), RM(6), RV(6), Ingles(2), Quechua(2)

### SOCIALES (60 preguntas)
Aritmetica(3), Algebra(3), Geometria(2), Trigonometria(2), Fisica(2), Quimica(2), Biologia(2), Psicologia(4), Geografia(4), Historia(4), Civica(4), Economia(4), Comunicacion(4), Literatura(4), RM(6), RV(6), Ingles(2), Quechua(2)

---

## Generar Ejecutable (.exe)

### 1. Instalar PyInstaller

```bash
pip install pyinstaller
```

### 2. Limpiar builds anteriores (si existen)

```bash
rmdir /s /q dist build
del *.spec
```

### 3. Generar ejecutable

```bash
pyinstaller --onefile --windowed --name "SisAleUnap" sistema_examenes.py
```

### 4. Resultado

El ejecutable estara en `dist\SisAleUnap.exe`

---

## Crear ZIP para Distribucion

Despues de generar el ejecutable:

```powershell
# Crear carpeta de distribucion
mkdir dist\SisAleUnap_Portable

# Copiar ejecutable
copy dist\SisExaUNAP.exe dist\SisAleUnap_Portable\

# Crear ZIP
Compress-Archive -Path dist\SisAleUnap_Portable\* -DestinationPath dist\SisAleUnap.zip
```

---

## Solucion de Problemas

| Error | Solucion |
|-------|----------|
| No se pudo iniciar Word | Cerrar instancias de Word abiertas |
| Archivo no encontrado | Verificar nombres y extension .docx |
| Tabla debe tener 6 filas | Revisar formato de tablas |
| Ecuaciones no se copian | Usar MathType, no editor integrado |

---

## Notas Tecnicas

- Usa `win32com.client` para automatizacion de Word
- Preserva objetos OLE (MathType, imagenes)
- Interfaz con CustomTkinter (tema oscuro)
- Logs en `sistema_examenes.log`

---

## Licencia

Uso interno - Universidad Nacional del Altiplano
