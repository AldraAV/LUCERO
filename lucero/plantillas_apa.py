"""
plantillas_apa.py — Plantillas XML para estructuras APA 7a edicion.
Cada funcion devuelve un fragmento OOXML listo para inyectar con lxml.
"""

from __future__ import annotations

from lxml import etree

from .utilidades import NS, obtener_registro

registro = obtener_registro("lucero.apa")

# ─────────────────────────────────────────────────────────────────────────────
# AUXILIARES INTERNOS
# ─────────────────────────────────────────────────────────────────────────────


def _w(etiqueta: str) -> str:
    return f"{{{NS['w']}}}{etiqueta}"


def _crear_run(
    texto: str,
    negrita: bool = False,
    cursiva: bool = False,
    tamano_medios_puntos: int = 24,
) -> etree._Element:
    """Crea un <w:r> con formato basico APA 7 (Times New Roman 12pt) y orden canonico OOXML."""
    run = etree.Element(_w("r"))
    rpr = etree.SubElement(run, _w("rPr"))

    # 1. rFonts DEBE ir antes de b, i, sz en el esquema OOXML
    fuentes = etree.SubElement(rpr, _w("rFonts"))
    fuentes.set(_w("ascii"), "Times New Roman")
    fuentes.set(_w("hAnsi"), "Times New Roman")
    fuentes.set(_w("cs"), "Times New Roman")

    # 2. b e i
    if negrita:
        etree.SubElement(rpr, _w("b"))
    if cursiva:
        etree.SubElement(rpr, _w("i"))

    # 3. sz y szCs
    tamano = etree.SubElement(rpr, _w("sz"))
    tamano.set(_w("val"), str(tamano_medios_puntos))
    tamano_cs = etree.SubElement(rpr, _w("szCs"))
    tamano_cs.set(_w("val"), str(tamano_medios_puntos))

    elemento_t = etree.SubElement(run, _w("t"))
    elemento_t.text = texto
    if texto.startswith(" ") or texto.endswith(" "):
        elemento_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return run


def _crear_parrafo(
    id_estilo: str,
    sangria_izquierda: int = 0,
    sangria_francesa: int = 0,
) -> etree._Element:
    """Crea un <w:p> con estilo y sangria configurados."""
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), id_estilo)
    if sangria_izquierda or sangria_francesa:
        ind = etree.SubElement(ppr, _w("ind"))
        if sangria_izquierda:
            ind.set(_w("left"), str(sangria_izquierda))
        if sangria_francesa:
            ind.set(_w("hanging"), str(sangria_francesa))
    return parrafo


# ─────────────────────────────────────────────────────────────────────────────
# PLANTILLAS APA 7a
# ─────────────────────────────────────────────────────────────────────────────


def apa_encabezado1(texto: str) -> etree._Element:
    """
    Encabezado Nivel 1 APA 7a:
    Centrado, negrita, sin cursiva.
    """
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), "Heading1")
    alineacion = etree.SubElement(ppr, _w("jc"))
    alineacion.set(_w("val"), "center")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")
    parrafo.append(_crear_run(texto, negrita=True))
    registro.debug("apa_encabezado1 generado: %r", texto)
    return parrafo


def apa_encabezado2(texto: str) -> etree._Element:
    """
    Encabezado Nivel 2 APA 7a:
    Alineado a la izquierda, negrita, sin cursiva.
    """
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), "Heading2")
    alineacion = etree.SubElement(ppr, _w("jc"))
    alineacion.set(_w("val"), "left")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")
    parrafo.append(_crear_run(texto, negrita=True))
    registro.debug("apa_encabezado2 generado: %r", texto)
    return parrafo


def apa_encabezado3(texto: str) -> etree._Element:
    """
    Encabezado Nivel 3 APA 7a:
    Alineado a la izquierda, negrita, cursiva.
    """
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), "Heading3")
    alineacion = etree.SubElement(ppr, _w("jc"))
    alineacion.set(_w("val"), "left")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")
    parrafo.append(_crear_run(texto, negrita=True, cursiva=True))
    registro.debug("apa_encabezado3 generado: %r", texto)
    return parrafo


def apa_encabezado4(texto: str) -> etree._Element:
    """
    Encabezado Nivel 4 APA 7a:
    Alineado con sangria de 1.27 cm (0.5 pulg = 720 twips), negrita,
    finaliza con punto.
    """
    txt = texto.strip()
    if not txt.endswith("."):
        txt += "."
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), "Heading4")
    sangria = etree.SubElement(ppr, _w("ind"))
    sangria.set(_w("firstLine"), "720")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")
    parrafo.append(_crear_run(txt, negrita=True))
    registro.debug("apa_encabezado4 generado: %r", txt)
    return parrafo


def apa_encabezado5(texto: str) -> etree._Element:
    """
    Encabezado Nivel 5 APA 7a:
    Alineado con sangria de 1.27 cm (0.5 pulg = 720 twips), negrita y cursiva,
    finaliza con punto.
    """
    txt = texto.strip()
    if not txt.endswith("."):
        txt += "."
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), "Heading5")
    sangria = etree.SubElement(ppr, _w("ind"))
    sangria.set(_w("firstLine"), "720")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")
    parrafo.append(_crear_run(txt, negrita=True, cursiva=True))
    registro.debug("apa_encabezado5 generado: %r", txt)
    return parrafo


def apa_texto_centrado(
    texto: str, negrita: bool = False, cursiva: bool = False
) -> etree._Element:
    """
    Parrafo de texto centrado (portadas y titulos iniciales APA):
    Centrado, doble espacio, Times New Roman 12pt.
    """
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    alineacion = etree.SubElement(ppr, _w("jc"))
    alineacion.set(_w("val"), "center")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")
    parrafo.append(_crear_run(texto, negrita=negrita, cursiva=cursiva))
    registro.debug("apa_texto_centrado generado: %r", texto)
    return parrafo


def apa_salto_pagina() -> etree._Element:
    """Inserta un salto de pagina formal OOXML."""
    parrafo = etree.Element(_w("p"))
    run = etree.SubElement(parrafo, _w("r"))
    salto = etree.SubElement(run, _w("br"))
    salto.set(_w("type"), "page")
    registro.debug("apa_salto_pagina generado")
    return parrafo


def apa_parrafo_cuerpo(texto: str, sangria_primera_linea: int = 720) -> etree._Element:
    """
    Parrafo de cuerpo APA 7a:
    Sangria de primera linea 1.27 cm (720 twips), alineado a la izquierda, Times New Roman 12pt.
    """
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), "Normal")
    sangria = etree.SubElement(ppr, _w("ind"))
    sangria.set(_w("firstLine"), str(sangria_primera_linea))
    alineacion = etree.SubElement(ppr, _w("jc"))
    alineacion.set(_w("val"), "left")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")  # Doble espacio = 24pt = 480 twips
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")
    parrafo.append(_crear_run(texto))
    registro.debug("apa_parrafo_cuerpo generado (%d caracteres)", len(texto))
    return parrafo


def apa_etiqueta_figura(numero: int, titulo: str) -> list[etree._Element]:
    """
    Bloque APA 7a para etiqueta de figura:
    Linea 1: 'Figura N' (negrita)
    Linea 2: titulo en cursiva
    Ambas sin sangria de primera linea.
    """
    p_num = etree.Element(_w("p"))
    ppr1 = etree.SubElement(p_num, _w("pPr"))
    ind1 = etree.SubElement(ppr1, _w("ind"))
    ind1.set(_w("firstLine"), "0")
    espaciado1 = etree.SubElement(ppr1, _w("spacing"))
    espaciado1.set(_w("line"), "480")
    espaciado1.set(_w("lineRule"), "auto")
    espaciado1.set(_w("after"), "0")
    p_num.append(_crear_run(f"Figura {numero}", negrita=True))

    p_titulo = etree.Element(_w("p"))
    ppr2 = etree.SubElement(p_titulo, _w("pPr"))
    ind2 = etree.SubElement(ppr2, _w("ind"))
    ind2.set(_w("firstLine"), "0")
    espaciado2 = etree.SubElement(ppr2, _w("spacing"))
    espaciado2.set(_w("line"), "480")
    espaciado2.set(_w("lineRule"), "auto")
    espaciado2.set(_w("after"), "0")
    p_titulo.append(_crear_run(titulo, cursiva=True))

    registro.debug("apa_etiqueta_figura Figura %d generado", numero)
    return [p_num, p_titulo]


def apa_nota_figura(texto_nota: str) -> etree._Element:
    """
    Nota de figura APA 7a:
    'Nota.' en cursiva seguido del texto de la nota, sin sangria.
    """
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    sangria = etree.SubElement(ppr, _w("ind"))
    sangria.set(_w("firstLine"), "0")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")
    parrafo.append(_crear_run("Nota. ", cursiva=True))
    parrafo.append(_crear_run(texto_nota))
    registro.debug("apa_nota_figura generado")
    return parrafo


def apa_entrada_referencia(texto: str, cursiva: str | None = None) -> etree._Element:
    """
    Entrada de referencia APA 7a:
    Sangria francesa (hanging indent) de 1.27 cm = 720 twips, doble espacio.
    Si se especifica 'cursiva', esa subcadena se formatea en cursiva.
    """
    parrafo = etree.Element(_w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), "Normal")
    sangria = etree.SubElement(ppr, _w("ind"))
    sangria.set(_w("left"), "720")
    sangria.set(_w("hanging"), "720")
    espaciado = etree.SubElement(ppr, _w("spacing"))
    espaciado.set(_w("line"), "480")
    espaciado.set(_w("lineRule"), "auto")
    espaciado.set(_w("after"), "0")

    if cursiva and cursiva in texto:
        partes = texto.split(cursiva, 1)
        if partes[0]:
            parrafo.append(_crear_run(partes[0]))
        parrafo.append(_crear_run(cursiva, cursiva=True))
        if partes[1]:
            parrafo.append(_crear_run(partes[1]))
    else:
        parrafo.append(_crear_run(texto))

    registro.debug("apa_entrada_referencia generado: %r", texto[:60])
    return parrafo


def apa_cita_en_texto(autor: str, anio: int, pagina: str | None = None) -> str:
    """
    Retorna el texto de cita en linea APA 7a.
    Ej: (Garcia, 2022) o (Garcia, 2022, p. 45)
    """
    base = f"({autor}, {anio}"
    if pagina:
        base += f", p. {pagina}"
    return base + ")"


def apa_numero_pagina_encabezado() -> etree._Element:
    """
    Genera el bloque OOXML de encabezado APA 7:
    Alineado a la derecha, Times New Roman 12pt, campo PAGE dinamico.
    """
    hdr = etree.Element(_w("hdr"))
    parrafo = etree.SubElement(hdr, _w("p"))
    ppr = etree.SubElement(parrafo, _w("pPr"))
    estilo = etree.SubElement(ppr, _w("pStyle"))
    estilo.set(_w("val"), "Header")
    alineacion = etree.SubElement(ppr, _w("jc"))
    alineacion.set(_w("val"), "right")

    campo = etree.SubElement(parrafo, _w("fldSimple"))
    campo.set(_w("instr"), "PAGE")
    run = etree.SubElement(campo, _w("r"))
    rpr = etree.SubElement(run, _w("rPr"))
    fuentes = etree.SubElement(rpr, _w("rFonts"))
    fuentes.set(_w("ascii"), "Times New Roman")
    fuentes.set(_w("hAnsi"), "Times New Roman")
    tamano = etree.SubElement(rpr, _w("sz"))
    tamano.set(_w("val"), "24")
    texto = etree.SubElement(run, _w("t"))
    texto.text = "1"
    return hdr


# ─────────────────────────────────────────────────────────────────────────────
# CATALOGO DE PLANTILLAS
# ─────────────────────────────────────────────────────────────────────────────
CATALOGO_PLANTILLAS: dict[str, str] = {
    "heading1": "Encabezado Nivel 1 — centrado, negrita",
    "heading2": "Encabezado Nivel 2 — izquierda, negrita",
    "heading3": "Encabezado Nivel 3 — izquierda, negrita cursiva",
    "heading4": "Encabezado Nivel 4 — sangria 1.27cm, negrita, punto final",
    "heading5": "Encabezado Nivel 5 — sangria 1.27cm, negrita cursiva, punto final",
    "body_paragraph": "Parrafo cuerpo — sangria 1.27cm, doble espacio",
    "figure_label": "Etiqueta de figura — numero negrita + titulo cursiva",
    "figure_note": "Nota de figura — 'Nota.' cursiva + texto",
    "reference": "Referencia — sangria francesa 1.27cm, soporte cursiva",
    "centered_text": "Texto centrado — util para portada, doble espacio",
    "page_break": "Salto de pagina formal OOXML",
    "header_page": "Encabezado APA 7 — numero de pagina alineado a la derecha",
}
