# Generación de exámenes tipo

La pestaña **3. Exámenes** genera los tipos P, Q, R, S y T que se seleccionen. Usa la matriz de Word como fuente y registra el orden de las preguntas y las alternativas en el Excel de correspondencia.

## Formato de la matriz

Cada pregunta ocupa una tabla de seis filas. La primera fila contiene el enunciado. Las cinco siguientes contienen una alternativa cada una, con las etiquetas A), B), C), D) y E) creadas con la opción **Numeración** de Word. Una alternativa puede ocupar varias líneas.

Las letras escritas con el teclado forman parte del texto. El programa cuenta las entradas de la lista automática. Si una pregunta tiene una cantidad distinta de cinco, muestra qué pregunta falló y evita publicar ese tipo.

## Reglas al generar

- Copiar el enunciado y las alternativas con su formato, incluidas las cifras, imágenes, tablas y fórmulas. La aleatorización cambia su posición según el plan.
- Crear una lista automática A)–E) independiente para cada pregunta. La siguiente pregunta empieza de nuevo en A).
- Mantener juntos el enunciado y sus cinco alternativas. Word puede dividir el bloque si supera el espacio de una columna completa.
- Quitar el párrafo vacío inmediatamente anterior a la pregunta 1.

El número de pregunta y las letras de las alternativas pertenecen a las listas de Word. Por ejemplo, si la pregunta original 3 pasa a la posición 1, una expresión del enunciado como «7 a 3» conserva su valor.

## Código y comprobación

- [modules/examenes.py](modules/examenes.py) coordina la generación y el guardado.
- [modules/word_manager.py](modules/word_manager.py) copia el contenido desde la matriz.
- [modules/machote.py](modules/machote.py) contiene el ajuste compartido de listas y paginación.
- [tests/test_examenes.py](tests/test_examenes.py) verifica el orden de las alternativas, el reinicio de cada lista y la conservación de las cifras del enunciado.

Pasaron las 33 pruebas del proyecto. En copias de los tipos Q y S se comprobaron las 60 listas independientes y la eliminación del párrafo vacío inicial. La paginación visual de las preguntas largas se comprueba al abrir los tipos nuevos en Word.
