# -*- coding: utf-8 -*-
"""
Pruebas de orquestacion de modules.examenes con un WordManager falso
(sin COM real): verifican que el plan (modules.plan_examenes) y el
Excel (modules.matriz_correspondencia) quedan bien conectados, sin
necesitar Word instalado.
"""
from types import SimpleNamespace
import xml.etree.ElementTree as ET
from zipfile import ZipFile

import openpyxl

from modules.constantes import DISTRIBUCION_PREGUNTAS
from modules.examenes import ModuloExamenes
from modules.word_manager import WordManager

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _agregar_parrafo(cuerpo, texto, num_id=None):
    parrafo = ET.SubElement(cuerpo, W + "p")
    if num_id is not None:
        propiedades = ET.SubElement(parrafo, W + "pPr")
        numeracion = ET.SubElement(propiedades, W + "numPr")
        ET.SubElement(numeracion, W + "numId", {W + "val": num_id})
    ET.SubElement(ET.SubElement(parrafo, W + "r"), W + "t").text = texto


class FakeDoc:
    def __init__(self):
        self.ActiveWindow = SimpleNamespace(Visible=True)
        self.Tables = SimpleNamespace(Count=60)
        self.activado = False

    def Activate(self):
        self.activado = True


class FakeWordManager:
    def __init__(self):
        self.documentos_creados = []
        self.documentos_guardados = []  # (doc, ruta)
        self.llamadas_copiar = []  # (doc_examen, numero_original, nuevo_numero, orden_alternativas)
        self.word_iniciado = False
        self.word_cerrado = False

    def iniciar_word(self, visible=True):
        self.word_iniciado = True
        return True

    def abrir_documento(self, ruta, solo_lectura=True):
        return FakeDoc()

    def cerrar_documento(self, doc):
        pass

    def crear_documento(self):
        doc = FakeDoc()
        self.documentos_creados.append(doc)
        return doc

    def configurar_formato_documento(self, doc, formato):
        pass

    def configurar_encabezado_examen(self, doc, area, tipo, tipo_examen, periodo, formato):
        pass

    def configurar_pie_pagina(self, doc, texto, formato):
        pass

    def copiar_contenido_tabla_aleatorizado(self, doc_matriz, numero_original, doc_examen, nuevo_numero, orden_alternativas):
        self.llamadas_copiar.append((doc_examen, numero_original, nuevo_numero, list(orden_alternativas)))

    def guardar_documento(self, doc, ruta):
        self.documentos_guardados.append((doc, ruta))
        documento = ET.Element(W + "document")
        cuerpo = ET.SubElement(documento, W + "body")
        _agregar_parrafo(cuerpo, "")
        for destino, original, _, orden in self.llamadas_copiar:
            if destino is doc:
                _agregar_parrafo(cuerpo, str(original), "1")
                for alternativa in orden:
                    _agregar_parrafo(cuerpo, f"Alternativa {alternativa}", "2")
                _agregar_parrafo(cuerpo, "Continuación de la alternativa final")
        ET.SubElement(cuerpo, W + "sectPr")

        numeracion = ET.Element(W + "numbering")
        for num_id, formato in (("1", "decimal"), ("2", "upperLetter")):
            abstracto = ET.SubElement(numeracion, W + "abstractNum", {W + "abstractNumId": num_id})
            nivel = ET.SubElement(abstracto, W + "lvl", {W + "ilvl": "0"})
            ET.SubElement(nivel, W + "numFmt", {W + "val": formato})
            lista = ET.SubElement(numeracion, W + "num", {W + "numId": num_id})
            ET.SubElement(lista, W + "abstractNumId", {W + "val": num_id})
        ET.register_namespace("w", W[1:-1])
        with ZipFile(ruta, "w") as docx:
            docx.writestr("word/document.xml", ET.tostring(documento))
            docx.writestr("word/numbering.xml", ET.tostring(numeracion))

    def cerrar_word(self):
        self.word_cerrado = True


def _preguntas_por_tipo(fake: FakeWordManager, tipos):
    """Reconstruye, a partir de las llamadas al fake, el orden de
    preguntas que realmente le llego a Word para cada tipo."""
    resultado = {}
    for tipo, doc in zip(tipos, fake.documentos_creados):
        llamadas_doc = sorted(
            ((nuevo, orig, orden) for d, orig, nuevo, orden in fake.llamadas_copiar if d is doc),
            key=lambda t: t[0],
        )
        resultado[tipo] = llamadas_doc
    return resultado


def test_generar_examenes_orquesta_word_y_excel_sin_com(tmp_path):
    tipos = ['P', 'Q']
    fake = FakeWordManager()
    modulo = ModuloExamenes(fake)

    exito, mensaje = modulo.generar_examenes(
        ruta_matriz='matriz_falsa.docx',
        carpeta_salida=str(tmp_path),
        area='INGENIERIAS',
        tipos=tipos,
        master_seed=123,
    )

    assert exito, mensaje
    assert fake.word_iniciado
    assert fake.word_cerrado
    assert len(fake.documentos_creados) == 2

    total_preguntas = sum(cantidad for _, cantidad in DISTRIBUCION_PREGUNTAS['INGENIERIAS'])
    llamadas_por_tipo = _preguntas_por_tipo(fake, tipos)

    for tipo in tipos:
        llamadas = llamadas_por_tipo[tipo]
        assert len(llamadas) == total_preguntas
        # cada pregunta original 1..N aparece exactamente una vez
        assert sorted(orig for _, orig, _ in llamadas) == list(range(1, total_preguntas + 1))
        # las alternativas siempre son una permutacion valida de 0..4
        for _, _, orden in llamadas:
            assert sorted(orden) == [0, 1, 2, 3, 4]

    # el .xlsx generado debe ser consistente con lo que recibio Word
    archivos_xlsx = list(tmp_path.glob('*.xlsx'))
    assert len(archivos_xlsx) == 1
    wb = openpyxl.load_workbook(str(archivos_xlsx[0]))
    ws = wb['Preguntas']
    columna_p = ['P', 'Q'].index('P') + 2
    original_en_excel = [ws.cell(row=f, column=columna_p).value for f in range(2, total_preguntas + 2)]
    original_en_word = [orig for _, orig, _ in llamadas_por_tipo['P']]
    assert original_en_excel == original_en_word


def test_generar_examenes_funciona_con_un_solo_tipo(tmp_path):
    fake = FakeWordManager()
    modulo = ModuloExamenes(fake)

    exito, mensaje = modulo.generar_examenes(
        ruta_matriz='matriz_falsa.docx',
        carpeta_salida=str(tmp_path),
        area='SOCIALES',
        tipos=['P'],
        master_seed=999,
    )

    assert exito, mensaje
    assert len(fake.documentos_creados) == 1


def test_examen_reinicia_alternativas_y_mantiene_el_bloque(tmp_path):
    fake = FakeWordManager()
    exito, mensaje = ModuloExamenes(fake).generar_examenes(
        "matriz_falsa.docx", str(tmp_path), "INGENIERIAS", tipos=["P"], master_seed=123
    )

    assert exito, mensaje
    with ZipFile(tmp_path / "V1_EXAMEN_INGENIERIAS_P.docx") as docx:
        documento = ET.fromstring(docx.read("word/document.xml"))
        numeracion = ET.fromstring(docx.read("word/numbering.xml"))

    reinicios = {
        num.get(W + "numId")
        for num in numeracion.findall(W + "num")
        if num.find(f"{W}lvlOverride/{W}startOverride[@{W}val='1']") is not None
    }
    parrafos = documento.findall(f"{W}body/{W}p")
    listas_usadas = set()
    llamadas = _preguntas_por_tipo(fake, ["P"])["P"]
    assert len(parrafos) == len(llamadas) * 7
    for indice, (_, original, orden) in enumerate(llamadas):
        bloque = parrafos[indice * 7:indice * 7 + 7]
        assert [p.findtext(f".//{W}t") for p in bloque] == [
            str(original), *(f"Alternativa {alternativa}" for alternativa in orden),
            "Continuación de la alternativa final",
        ]
        listas = {p.find(f"{W}pPr/{W}numPr/{W}numId").get(W + "val") for p in bloque[1:6]}
        assert len(listas) == 1
        listas_usadas.update(listas)
        for parrafo in bloque[:-1]:
            assert parrafo.find(f"{W}pPr/{W}keepNext").get(W + "val") == "1"
        assert bloque[-1].find(f"{W}pPr/{W}keepNext").get(W + "val") == "0"
        assert all(p.find(f"{W}pPr/{W}keepLines").get(W + "val") == "1" for p in bloque)
    assert len(listas_usadas) == len(llamadas)
    assert listas_usadas == reinicios


def test_examen_no_publica_grupos_incompletos_aunque_el_total_sea_correcto(tmp_path):
    class WordConGruposDesiguales(FakeWordManager):
        def copiar_contenido_tabla_aleatorizado(self, matriz, original, destino, nuevo, orden):
            if nuevo == 1:
                orden = orden[:-1]
            elif nuevo == 2:
                orden = [*orden, orden[0]]
            super().copiar_contenido_tabla_aleatorizado(matriz, original, destino, nuevo, orden)

    exito, mensaje = ModuloExamenes(WordConGruposDesiguales()).generar_examenes(
        "matriz_falsa.docx", str(tmp_path), "INGENIERIAS", tipos=["P"], master_seed=123
    )

    assert not exito
    assert "Pregunta 1" in mensaje
    assert "se encontraron 4" in mensaje
    assert list(tmp_path.iterdir()) == []


def test_pegado_aleatorizado_conserva_cifras_del_enunciado_y_alternativas():
    class Seleccion:
        def __init__(self):
            self.Range = SimpleNamespace()
            self.pegados = []

        def EndKey(self, *, Unit):
            if hasattr(self.Range, "FormattedText"):
                self.pegados.append(self.Range.FormattedText)
                del self.Range.FormattedText

    enunciado = "La diferencia de 2 números es 84 y están en relación de 7 a 3."
    alternativas = ["3.14", "61", "116", "138", "147"]
    contenido = [enunciado, *alternativas]

    def fila(indice):
        celda = SimpleNamespace(Range=SimpleNamespace(FormattedText=contenido[indice - 1]))
        return SimpleNamespace(Cells=lambda _: celda)

    class Tablas:
        Count = 3

        def __call__(self, indice):
            assert indice == 3
            return SimpleNamespace(Rows=fila)

    seleccion = Seleccion()
    gestor = SimpleNamespace(word_app=SimpleNamespace(Selection=seleccion))
    matriz = SimpleNamespace(Tables=Tablas())
    orden = [4, 2, 0, 3, 1]
    WordManager.copiar_contenido_tabla_aleatorizado(gestor, matriz, 3, object(), 1, orden)

    assert seleccion.pegados == [enunciado, *(alternativas[indice] for indice in orden)]
