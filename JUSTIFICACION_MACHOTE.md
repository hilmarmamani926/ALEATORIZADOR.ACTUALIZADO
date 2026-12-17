# Aviso de justificación de 2. Machote

Al generar el machote, el programa revisa la alineación del texto de la matriz mientras copia cada pregunta. Si encuentra observaciones, muestra una ventana agrupada por pregunta. Cada aviso identifica el enunciado o la alternativa y muestra un fragmento del texto.

El botón **Continuar** cierra el aviso y permite guardar el machote con el formato del contenido copiado. Cuando la revisión termina sin observaciones, el guardado sigue directamente.

## Reglas actuales

| Contenido | Revisión |
| --- | --- |
| Enunciados | Se revisan los párrafos con texto. |
| Alternativas como «Memoria virtual» o «El marxismo clásico» | Se revisa la justificación. |
| Alternativas de una sola palabra, como «MEMORIA» o «(MEMORIA)» | Se omiten del aviso. |
| Alternativas con un artículo, posesivo o demostrativo seguido de una palabra, como «El marxismo», «Su padre» o «Esa idea» | Se omiten del aviso. |
| Alternativas con valores numéricos reconocidos, como `25`, `1/2`, `40 %` o `12 kg` | Se omiten del aviso. |

La excepción se aplica a la alternativa completa. Las imágenes siguen formando parte del machote. La revisión de centrado y espaciado de gráficos se retiró.

## Código y verificación

- [modules/machote.py](modules/machote.py) contiene las reglas de justificación y reúne los avisos antes de guardar.
- [modules/gui.py](modules/gui.py) muestra el aviso y el botón **Continuar**.
- [modules/word_manager.py](modules/word_manager.py) aplica la revisión durante la copia del contenido.

Pasaron las 30 pruebas del proyecto. Los ejemplos de las excepciones se verificaron con una simulación. Queda pendiente la comprobación visual en Word con la matriz del usuario.
