# Mejora de la aleatorización de exámenes (P, Q, R, S, T)

**Fecha:** 2026-09-02 (revisado 2026-09-04)
**Estado:** diseño corregido y acordado. PENDIENTE implementar.
**Ruta de implementación (skill):** bounded → implementar con TDD. Falta el "OK, dale" final del usuario antes de tocar código.

---

## Revisión de diseño (2026-09-04)

Antes de implementar se contrastó este documento contra el código real
(`examenes.py`, `word_manager.py`, `constantes.py`): el diagnóstico
(sección 2), incluida la matemática de la paradoja del cumpleaños, se
confirmó exacto. Se corrigieron dos fallas del diseño original
(sección 4):

1. **RNG conjunto, no "por versión".** El diseño original pedía "5
   sub-semillas independientes, una por versión" y a la vez pedía
   calcular las alternativas "las 5 juntas" — son incompatibles: una
   decisión conjunta sobre 5 versiones no puede tomarse con 5 RNG que
   no se ven entre sí. Ahora hay un único `random.Random(master_seed)`
   que conduce toda la construcción del plan.
2. **Criterio de alternativas roto.** "Cada par difiere en ≥2
   posiciones" no excluye el caso que motivó la regla ("un solo
   swap"): dos permutaciones *distintas* de 5 elementos siempre
   difieren en ≥2 posiciones (una transposición — intercambiar 2 y
   dejar el resto igual — ya da distancia 2; distancia 1 es imposible
   entre permutaciones). El umbral de ≥2 era equivalente a pedir solo
   "las 5 distintas", que ya se pedía antes por separado. Se reemplazó
   el rejection-sampling ("re-sortear lo que no cumpla") por una
   construcción determinista (cuadrado latino cíclico) que **garantiza
   por álgebra** distancia de Hamming = 5 entre las 5 versiones, para
   toda pregunta, sin reintentos ni casos límite sin cubrir.

Detalle en las secciones "RNG", "Alternativas" y "Verificación" más
abajo.

---

## 1. Motivo

Reclamo recurrente del equipo: las 5 versiones de cada examen **salen muy
parecidas entre sí**, y "las alternativas salían mucho AAA / CCC / BBB"
(la respuesta correcta cae repetida en la misma letra o en rachas).

---

## 2. Diagnóstico del código actual

Archivos revisados: `modules/examenes.py`, `modules/word_manager.py`
(`copiar_contenido_tabla_aleatorizado`), `modules/constantes.py`.

### Cómo funciona hoy
1. `base_seed = int(time.time())`, luego `semilla[tipo] = base_seed + (i+1)*1000`
   → las 5 semillas son `T+1000, T+2000, … T+5000` (progresión aritmética).
2. Orden de preguntas: se baraja **solo dentro de cada bloque de curso**.
   El orden de los cursos es fijo y nunca cambia.
3. Alternativas: por pregunta original N se hace
   `random.seed(semilla_tipo*1000 + N)` + `random.shuffle` de las 5 filas.
4. No hay ninguna verificación de cuán distintas quedaron las 5 versiones.

### Causas de la similitud (en orden de impacto)

1. **Estructural — barajado confinado a bloques diminutos.**
   Las preguntas solo se mezclan dentro de cada curso, y muchos cursos
   tienen 2 preguntas:
   - INGENIERÍAS: 8 bloques de 2, 8 de 4, 2 de 6.
   - BIOMÉDICAS / SOCIALES: 7 bloques de 2.
   Un bloque de 2 tiene solo 2 órdenes posibles → 50% de probabilidad de
   quedar idéntico entre dos versiones. Con 8 bloques de 2 se esperan ~4
   bloques idénticos entre cualquier par. Además Q1–Q4 son siempre
   Aritmética, etc. → a simple vista nunca se ven muy diferentes.

2. **Alternativas — 120 permutaciones, 5 versiones, sin de-duplicación.**
   `shuffle` de 5 elementos = 120 resultados. Que al menos dos de las 5
   versiones coincidan ≈ 8,1% por pregunta (paradoja del cumpleaños).
   Sobre 60 preguntas → ~5 preguntas por examen con alternativas en el
   mismo orden entre dos versiones. Pasa aunque el RNG sea perfecto: nadie
   fuerza que las 5 sean distintas.

3. **Semillas espaciadas por constante.** `T+1000, T+2000…` y luego
   `semilla*1000` (diferencias de exactamente 1 000 000). MT las
   decorrelaciona en la práctica, pero es diseño frágil: cada pregunta
   depende de un único entero de una progresión aritmética.

4. **Sin métrica de diferencia ni evidencia** de cuán distintas quedaron.

5. **Menor:** `random.seed()` global llamado 60+ veces a mitad de
   generación. Funciona solo porque `orden_preguntas` se calcula antes del
   bucle de copiado. Frágil ante cualquier refactor. Debería usarse una
   instancia `random.Random` por versión.

6. **Código muerto:** fallback `EXAM_SEEDS = {P:100 … T:500}` (espaciado
   por 100). Nunca se usa hoy; si se usara, las versiones saldrían casi
   calcadas.

---

## 3. Decisiones tomadas con el usuario

- **Opción B (barajar el orden de los cursos) DESCARTADA.** El orden de
  materias queda fijo por reglamento.
- **No se balancea la clave.** El equipo NO tiene marcada la respuesta
  correcta en la matriz base ni sabe su posición. Objetivo suficiente:
  preguntas y alternativas bien aleatorizadas y realmente distintas entre
  las 5 versiones. Queda como residuo aceptado: sin saber la correcta, no
  se puede garantizar que no haya rachas de la misma letra en la clave;
  la aleatorización buena lo vuelve poco frecuente.
- **Sin reproducibilidad.** No hace falta regenerar un examen viejo desde
  su semilla. Se usa aleatoriedad del sistema; la semilla maestra se
  guarda solo como registro/auditoría.
- **El Excel de correspondencia se usa para las 4 cosas:** rastrear
  pregunta→original, verificar que sí se mezcló, apoyar el armado de la
  clave, y auditoría/respaldo. → El rediseño debe servir a las 4.
- **Tiempo:** los cambios NO deben aumentar el tiempo de generación (todo
  lo nuevo es Python puro sobre listas de 60 números; los minutos se los
  lleva Word y no se toca).

---

## 4. Diseño acordado (pendiente OK final)

### Arquitectura: "plan primero, Word después"
Separar la aleatorización de las llamadas COM. Primero se construye en
Python puro el plan completo de las 5 versiones (orden de preguntas +
permutación de alternativas de cada pregunta), se valida, y recién ahí
Word lo ejecuta.

### RNG
- Una semilla maestra aleatoria del sistema por generación:
  `master_seed = random.SystemRandom().getrandbits(64)`.
- **Un único `rng = random.Random(master_seed)` conduce toda la
  construcción del plan.** Se elimina el concepto de "5 sub-semillas
  independientes, una por versión": el reparto 3/2 de bloques de 2 y
  las permutaciones de alternativas son decisiones **conjuntas sobre
  las 5 versiones a la vez** (no decisiones aisladas por versión), y
  para eso hace falta un generador compartido, no 5 que no se ven
  entre sí.
- Se elimina todo `random.seed()` global (el de `examenes.py` y el de
  `word_manager.py`) — nada de estado global mutable de `random`.
- `master_seed` → registrada en el Excel (auditoría). No hay
  sub-semillas por versión: ya no existen como concepto.

### Orden de preguntas (orden de cursos sigue fijo)
- **Bloques de tamaño k ≥ 3** (k ≤ 6 en las 3 áreas, o sea k! ≤ 720):
  enumerar las k! permutaciones con `itertools.permutations` y elegir 5
  **distintas sin reemplazo** con `rng.sample(lista_perms, 5)`.
  Garantiza 5 órdenes distintos por construcción en un solo paso —
  nada de "re-sortear si sale repetido" (ese patrón es un bucle de
  reintento sin cota clara de terminación; con `sample` sin reemplazo
  no hace falta, y k! nunca es tan grande como para que enumerar sea un
  problema: 720 permutaciones como máximo, para los bloques de 6).
- **Bloques de tamaño 2:** solo hay 2 órdenes posibles → no se puede
  cumplir "5 distintos". Reparto 3/2: por cada bloque,
  `rng.sample(tipos, 3)` decide qué 3 versiones reciben el orden
  `[a, b]` y las 2 restantes reciben `[b, a]`. Se sortea
  independientemente por bloque con el mismo `rng` compartido, así que
  cambia qué versiones caen en el grupo de 3 de un bloque a otro.
- **Bloques de tamaño 1:** nada que hacer.

### Alternativas (5 opciones A–E por pregunta)

Para cada pregunta se calculan las 5 permutaciones juntas, con el `rng`
compartido, mediante una **construcción determinista** (cuadrado latino
cíclico de orden 5) en vez de sortear-y-reintentar:

1. `base = rng.sample(range(5), 5)` — una permutación base aleatoria de
   las 5 posiciones.
2. `desplazamientos = rng.sample(range(5), 5)` — biyección aleatoria
   versión → desplazamiento, asignada en orden a `['P','Q','R','S','T']`.
3. Para la versión `v` con desplazamiento `o_v`, la permutación final:
   `perm_v[k] = base[(k + o_v) % 5]` para `k = 0..4`.

Esto son las filas de un cuadrado latino: si `o_v ≠ o_w`, entonces
`(k + o_v) % 5 ≠ (k + o_w) % 5` para **todo** k (porque `base` es
inyectiva), así que `perm_v` y `perm_w` difieren en **las 5
posiciones**, siempre — no "≥2", no "probablemente": las 5, por
construcción, sin verificación posterior ni caso de reintento. Es más
simple de implementar que rejection-sampling (sin bucle, sin rama
"no convergió tras N intentos") y se prueba con una property-based
test: para cualquier semilla, la distancia de Hamming entre cualquier
par de las 5 permutaciones de cada pregunta es siempre 5.

- Guardar, por (versión, pregunta original), la permutación como mapa
  base→posición final (igual que en el diseño original).
- Regla de negocio para el Léeme del Excel: "ninguna pregunta tiene el
  mismo orden de alternativas entre dos versiones, ni siquiera
  parcialmente" — ya no es un umbral estadístico a verificar, es una
  garantía estructural del algoritmo.

### Verificación (antes de abrir Word)
- Métricas por cada par de versiones: % de preguntas en distinta
  posición de orden de curso, y para alternativas: N° de pares
  pregunta-versión con distancia de Hamming < 4 (debe dar 0 siempre,
  por construcción del cuadrado latino — esta métrica es una aserción
  de sanity-check, no un filtro que dispare reintentos).
- Umbral real, el único que puede fallar en la práctica: ≥55–60% de
  preguntas en distinta posición de orden de curso (el orden de cursos
  fijo limita el máximo alcanzable). Las alternativas ya no necesitan
  umbral: el algoritmo las garantiza; se miden solo para confirmar que
  la implementación no se desvió del diseño.
- Si el % de orden de preguntas no pasa tras N reintentos del muestreo
  de bloques → re-construir el plan en Python (sin re-abrir Word). En
  la práctica no debería dispararse: los bloques ≥3 usan `sample` sin
  reemplazo (distinción garantizada) y los de 2 están acotados por el
  reparto 3/2.

### Excel de correspondencia — rehecho
Hojas:
- **Léeme** — explica en español qué es cada hoja y cómo usarla (incl.
  cómo ubicar la clave con la hoja "Alternativas"), y qué significan las
  métricas.
- **Resumen** — una fila por versión: semilla, N° de preguntas, métricas
  de diferencia mínima vs las otras versiones. Relleno verde si pasa el
  umbral.
- **Preguntas** — matriz: filas = pregunta 1..60, columnas = P/Q/R/S/T,
  celda = N° de pregunta original. Encabezados con formato, `freeze_panes`
  (fila 1 + columna 1), autofiltro, anchos ajustados.
- **Alternativas** — por versión: pregunta original + mapeo base→posición
  final (A→C, B→A, …). Sirve para armar la clave aunque el sistema no
  sepa cuál es la correcta.
- **Auditoría** — semilla maestra (única), fecha/hora, área, versión
  detectada (V1, V2…). No hay sub-semillas por versión — ver "RNG": la
  construcción del plan es conjunta, con un solo generador.
- Formato: negritas en encabezados, anchos, congelado, autofiltro,
  relleno gris/verde. Nada exótico, solo legible.

### Archivos a tocar
- `modules/examenes.py` — usar el plan; quitar el `random.seed` global.
- `modules/word_manager.py` — `copiar_contenido_tabla_aleatorizado`
  recibe el orden de alternativas explícito (deja de usar `random`).
- `modules/plan_examenes.py` — **NUEVO**: lógica pura de construcción del
  plan + verificación.
- `modules/matriz_correspondencia.py` — **NUEVO**: generador del Excel
  (hoy ~70 líneas dentro de `examenes.py`, en `_guardar_matriz_correspondencia`).
- `modules/constantes.py` — eliminar `EXAM_SEEDS` (código muerto).
- `tests/` — **NUEVO**: pruebas de la lógica pura + script de medición
  antes/después.
- `requirements-dev.txt` — **NUEVO**: `pytest`.

### Pruebas (TDD)
Correr con `venv/Scripts/python.exe -m pytest`.
Primero las pruebas de `plan_examenes`, luego la implementación:
- cada versión cubre exactamente el set de preguntas original, agrupado
  por curso, con el orden de cursos preservado;
- alternativas: propiedad algebraica — para cualquier semilla, las 5
  permutaciones de cada pregunta tienen distancia de Hamming == 5 en
  cada uno de los 10 pares posibles (property-based test sobre muchas
  semillas, no un solo caso fijo);
- órdenes de preguntas: bloques de tamaño ≥3 producen 5 permutaciones
  distintas (vía `sample` sin reemplazo, no vía reintento);
- bloques de 2: reparto exactamente 3/2 en cada bloque, y varía qué
  versiones caen en el grupo de 3 entre bloques distintos;
- métricas de verificación calculadas correctamente (incluida la
  aserción de que "Hamming < 4 en alternativas" nunca ocurre);
- correr sobre cientos de semillas maestras aleatorias → el % de orden
  de preguntas siempre sobre el umbral (regresión que codifica "ya no
  salen parecidas") y la distancia de alternativas siempre en 5.
- Script de medición: algoritmo viejo vs nuevo sobre cientos de sorteos,
  imprime la distribución de similitud (número antes/después para el
  equipo).

---

## 5. Próximo paso

1. ~~Confirmar con el usuario el "OK, dale" final sobre este diseño.~~ HECHO 2026-09-04.
2. ~~Invocar TDD: escribir primero las pruebas de `modules/plan_examenes.py`.~~
   HECHO 2026-09-04: `modules/plan_examenes.py` implementado con TDD
   (16 tests en `tests/test_plan_examenes.py`, todos en verde):
   `distancia_hamming`, `generar_permutaciones_alternativas` (cuadrado
   latino), `generar_ordenes_bloque` (tamaños 1/2/≥3), `construir_plan`,
   `calcular_metricas_verificacion`, `construir_plan_verificado` (con
   reintento). Incluye regresión sobre las 3 distribuciones reales
   (`DISTRIBUCION_PREGUNTAS`) y confirmación empírica de que el umbral
   de 55% falla en ~1 de cada 3000 combinaciones semilla/par — por eso
   hace falta `construir_plan_verificado`, no alcanza con `construir_plan`
   a secas.
3. ~~`matriz_correspondencia.py` (Excel rehecho: Léeme, Resumen,
   Preguntas, Alternativas, Auditoría).~~ HECHO 2026-09-04: implementado
   con TDD (8 tests en `tests/test_matriz_correspondencia.py`, incluido
   un round-trip real de guardar+releer el .xlsx con `tmp_path`).
   `generar_workbook_correspondencia(...)` construye el Workbook en
   memoria (testeable sin tocar disco) y `guardar_matriz_correspondencia(
   ruta, ...)` lo guarda.
3.5. ~~Integrar en `examenes.py` y `word_manager.py`.~~ HECHO 2026-09-04:
   - `word_manager.copiar_contenido_tabla_aleatorizado` ya no usa
     `random.seed()`: recibe `orden_alternativas` explícito del plan.
     Se eliminaron dos métodos muertos con el mismo antipatrón
     (`aleatorizar_alternativas`, `aleatorizar_alternativas_optimizado`,
     nunca llamados desde ningún lado) y el `import random` del archivo.
   - `examenes.py`: `generar_examenes` construye el plan una sola vez
     con `construir_plan_verificado` (parámetro `master_seed: int =
     None`, reemplaza al viejo `semillas_personalizadas` — la GUI lo
     llama posicionalmente así que no hubo que tocarla) y usa
     `guardar_matriz_correspondencia` en vez del método viejo de ~70
     líneas (eliminado junto con `self.matriz_correspondencia`).
   - `EXAM_SEEDS` eliminado de `constantes.py` (código muerto).
   - Bug real encontrado al integrar: la GUI permite deseleccionar
     tipos (checkboxes independientes P/Q/R/S/T) para regenerar solo
     algunos — con menos de 3 tipos seleccionados, el reparto 3/2 de
     bloques de 2 preguntas (`rng.sample(tipos, 3)`) reventaba. Se
     generalizó a `tamano_mayoria = ceil(len(tipos)/2)` (da 3/2 exacto
     para 5 tipos, se ajusta solo para menos). También se corrigió un
     `min()` sobre secuencia vacía en la hoja Resumen del Excel cuando
     se genera un solo tipo (no hay "otras versiones" con quien
     comparar) — ahora muestra "N/A".
   - Pruebas: `tests/test_examenes.py`, con un `WordManager` falso (sin
     COM real) que verifica que el plan llega correctamente a Word y
     que el Excel generado es consistente con lo que recibió Word.
     30 tests en total, todos en verde (`venv/Scripts/python.exe -m
     pytest`).
4. ~~Script de medición (algoritmo viejo vs nuevo) y reporte
   antes/después para el equipo.~~ HECHO 2026-09-04:
   `scripts/medir_aleatorizacion.py` (reimplementa fielmente el
   algoritmo viejo — ya no existe en producción — y lo corre junto al
   nuevo sobre las 3 áreas reales, 300 sorteos cada uno). Resultado:

   | Métrica (peor caso entre 300 sorteos) | VIEJO | NUEVO |
   |---|---|---|
   | Sorteos con algún par < 55% distinto en orden de preguntas | 37-46 / 300 (12-15%) | 0 / 300 |
   | Alternativas idénticas entre pares, promedio por sorteo | 4.7 (confirma la estimación de ~5 del diagnóstico) | 0.0 |
   | Alternativas idénticas entre pares, máximo observado | 11 | 0 |

   Confirma el diagnóstico original casi exacto (la estimación teórica
   de ~5 preguntas con alternativas repetidas por examen dio 4.7
   medido) y que el rediseño lo elimina: cero colisiones de
   alternativas en 900 sorteos (300 × 3 áreas), umbral de orden de
   preguntas nunca violado (antes fallaba en ~1 de cada 7-8 exámenes).
5. ~~Probar la generación real completa (con Word) para una de las 3
   áreas.~~ HECHO 2026-09-04:
   - Primero con `example/Matriz.docx` (tipo P, INGENIERIAS) — funcionó,
     pero ese archivo resultó ser un leftover viejo (carpeta `example/`
     ya marcada para borrar en ESTADO_PROYECTO.md) sin numeración de
     preguntas. Investigado y descartado como falsa alarma: se comparó
     contra un MACHOTE real de un proceso ya ejecutado
     (`aleatrorizador-2026.exe`, enero 2026) y tampoco tiene números
     "1.", "2." al inicio de cada pregunta — así trabajó el sistema
     siempre, no es un defecto de esta mejora.
   - Repetido con una matriz real de un proceso (`SOCIALES`, tipos P y
     Q). Resultado: 51/60 preguntas en distinta posición entre P y Q
     (85%, sobre el umbral de 55%), Resumen del Excel marca ambos tipos
     "Pasa umbral" = True, semilla maestra única real (64 bits),
     contenido del `.docx` legible con 5 alternativas por pregunta en
     orden claramente barajado. Confirma que el pipeline completo
     (`plan_examenes` → `word_manager` → `matriz_correspondencia`)
     funciona igual con Word real que con el `WordManager` falso de
     los tests.

**Plan completo.** Diagnóstico verificado, diseño corregido, 30 tests
automáticos en verde, medición antes/después con números concretos, y
prueba real con Word y con una matriz real de un proceso ya ejecutado.

### Verificación adicional post-plan: tiempo de generación (2026-09-04)

El usuario corrió manualmente (vía GUI, `dev.bat`) los 5 tipos con
`MatrizSOCIALES.docx` real (mismo archivo en ambas corridas) y luego
corrió `aleatrorizador-2026.exe` (el ejecutable viejo, pre-rediseño,
usado en el proceso real de enero 2026) con el mismo archivo, para
comparar tiempos en la misma máquina:

| Versión | Tiempo total (5 tipos) | Por examen |
|---|---|---|
| VIEJA (`aleatrorizador-2026.exe`) | 10 min (600s) | ~120s |
| NUEVA (medido desde `sistema_examenes.log`) | 7 min 40s (460s) | ~92s |

Confirma con datos reales la restricción de diseño de la sección 3
("los cambios no deben aumentar el tiempo de generación"): la versión
nueva es ~23% más rápida, no más lenta — el cuello de botella siempre
fue Word por COM, no el código de aleatorización (que corre en
milisegundos, sin tocar). Se descarta la percepción inicial de "esto
tarda más" como sesgo de observación, no como regresión real.

También durante esta sesión de pruebas: se encontró y se descartó un
posible bug de "tabs más grandes con viñetas" reportado por el usuario
— revisado a fondo (viñetas/tabs en las 3 matrices reales, posición de
tab antes/después de copiar, las 60 preguntas × 5 tipos del examen real
generado) sin lograr reproducirlo; queda pendiente que el usuario
mande una captura de la pregunta puntual si vuelve a aparecer. Y se
detectó que `matriz_correspondencia.py` no deja registro en el log al
guardar el Excel (antes sí lo hacía) — el archivo se guarda bien, es
solo una omisión de logging, pendiente de agregar si se pide.
