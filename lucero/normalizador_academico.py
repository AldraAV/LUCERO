"""
normalizador_academico.py — Motor de Normalización Institucional TecNM e Índice APA 7.
Alineado estrictamente al formato oficial 'Formato Evidencias.docx' y a la presentación
de 'Indice para Desarrolo emprendedores A y B_LTHDA_V02.docx':
- Tipografía académica uniforme: Times New Roman (14 pt carrera/título índice, 12 pt cuerpo y portada).
- Portada institucional centrada en cuadro de texto, con la información en el renglón debajo del enunciado.
- Índice general idempotente (nunca se duplica) con tabuladores punteados.
- Limpieza de párrafos vacíos residuales y normalización de estilos APA 7 nativos (Titulo1APA, ParrafoAPA).
"""

from __future__ import annotations

import copy

from lxml import etree

from .motor_docx import MotorDocx
from .utilidades import NS, obtener_registro, qn

registro = obtener_registro("lucero.normalizador")

ESTILOS_ENCABEZADO_1 = {"Titulo1APA", "Titulo1_APA", "Heading1", "Ttulo1"}
ESTILOS_ENCABEZADO_2 = {"Heading2", "Ttulo2", "Titulo2APA"}


def estructurar_portada_institucional(
    motor: MotorDocx,
    materia: str,
    evidencia: str,
    alumnos: list[str],
    unidad: str,
    docente: str,
    fecha: str,
    carrera: str = "INGENIERÍA EN TECNOLOGÍAS DE LA INFORMACIÓN Y COMUNICACIONES",
) -> bool:
    """
    Reestructura todos los cuadros de texto (w:txbxContent) de la portada institucional del TecNM.
    Respeta fielmente la alineación centrada y tipografía Times New Roman de 'Formato Evidencias.docx',
    colocando cada enunciado en negrita y su información debajo en texto normal.
    """
    body = motor.tree.find(qn("w", "body"))
    if body is None:
        registro.error("No se encontró <w:body>")
        return False

    txbx_list = body.xpath("//w:txbxContent", namespaces=NS)
    if not txbx_list:
        registro.warning("No se encontró ningún <w:txbxContent> para la portada")
        return False

    w_ns = NS["w"]

    def crear_parrafo(
        texto: str,
        negrita: bool = False,
        espaciado_despues: int = 0,
        espaciado_antes: int = 0,
        tamano_medio_pt: int = 24,
    ) -> etree._Element:
        p = etree.Element(f"{{{w_ns}}}p")
        pPr = etree.SubElement(p, f"{{{w_ns}}}pPr")
        jc = etree.SubElement(pPr, f"{{{w_ns}}}jc")
        jc.set(f"{{{w_ns}}}val", "center")

        sp = etree.SubElement(pPr, f"{{{w_ns}}}spacing")
        sp.set(f"{{{w_ns}}}before", str(espaciado_antes))
        sp.set(f"{{{w_ns}}}after", str(espaciado_despues))
        sp.set(f"{{{w_ns}}}line", "276")  # 1.15 interlineado limpio para portada
        sp.set(f"{{{w_ns}}}lineRule", "auto")

        r = etree.SubElement(p, f"{{{w_ns}}}r")
        rPr = etree.SubElement(r, f"{{{w_ns}}}rPr")
        rFonts = etree.SubElement(rPr, f"{{{w_ns}}}rFonts")
        rFonts.set(f"{{{w_ns}}}ascii", "Times New Roman")
        rFonts.set(f"{{{w_ns}}}hAnsi", "Times New Roman")
        rFonts.set(f"{{{w_ns}}}cs", "Times New Roman")
        if negrita:
            etree.SubElement(rPr, f"{{{w_ns}}}b")
        sz = etree.SubElement(rPr, f"{{{w_ns}}}sz")
        sz.set(f"{{{w_ns}}}val", str(tamano_medio_pt))
        szCs = etree.SubElement(rPr, f"{{{w_ns}}}szCs")
        szCs.set(f"{{{w_ns}}}val", str(tamano_medio_pt))

        t = etree.SubElement(r, f"{{{w_ns}}}t")
        t.text = texto
        return p

    def crear_espaciador() -> etree._Element:
        p = etree.Element(f"{{{w_ns}}}p")
        pPr = etree.SubElement(p, f"{{{w_ns}}}pPr")
        jc = etree.SubElement(pPr, f"{{{w_ns}}}jc")
        jc.set(f"{{{w_ns}}}val", "center")
        sp = etree.SubElement(pPr, f"{{{w_ns}}}spacing")
        sp.set(f"{{{w_ns}}}before", "0")
        sp.set(f"{{{w_ns}}}after", "0")
        sp.set(f"{{{w_ns}}}line", "240")
        sp.set(f"{{{w_ns}}}lineRule", "auto")
        return p

    nuevos_parrafos: list[etree._Element] = []

    # 1. Encabezado de Carrera (14 pt negrita centrado, igual a Formato Evidencias.docx)
    nuevos_parrafos.append(
        crear_parrafo(carrera, negrita=True, espaciado_antes=120, espaciado_despues=160, tamano_medio_pt=28)
    )
    nuevos_parrafos.append(crear_espaciador())

    # 2. Nombre de la Materia
    nuevos_parrafos.append(crear_parrafo("NOMBRE MATERIA:", negrita=True, espaciado_despues=40))
    nuevos_parrafos.append(crear_parrafo(materia, negrita=False, espaciado_despues=160))

    # 3. Nombre de la Evidencia
    nuevos_parrafos.append(crear_parrafo("NOMBRE DE LA EVIDENCIA:", negrita=True, espaciado_despues=40))
    nuevos_parrafos.append(crear_parrafo(evidencia, negrita=False, espaciado_despues=160))

    # 4. Presenta - Número de Control (estilo limpio de Indice emprendedores + Formato Evidencias)
    nuevos_parrafos.append(crear_parrafo("PRESENTA - NÚMERO DE CONTROL:", negrita=True, espaciado_despues=40))
    for idx_al, alumno in enumerate(alumnos):
        esp_desp = 160 if idx_al == len(alumnos) - 1 else 20
        nuevos_parrafos.append(crear_parrafo(alumno, negrita=False, espaciado_despues=esp_desp))

    # 5. Unidad
    nuevos_parrafos.append(crear_parrafo("UNIDAD:", negrita=True, espaciado_despues=40))
    nuevos_parrafos.append(crear_parrafo(unidad, negrita=False, espaciado_despues=160))

    # 6. Docente (limpio, sin espacios artificiales al inicio)
    nuevos_parrafos.append(crear_parrafo("DOCENTE:", negrita=True, espaciado_despues=40))
    nuevos_parrafos.append(crear_parrafo(docente, negrita=False, espaciado_despues=240))

    # 7. Ciudad y Fecha al pie de la hoja de presentación
    nuevos_parrafos.append(crear_espaciador())
    nuevos_parrafos.append(crear_parrafo("CIUDAD Y FECHA:", negrita=True, espaciado_despues=40))
    nuevos_parrafos.append(crear_parrafo(fecha, negrita=False, espaciado_despues=0))

    # Reemplazo atómico en TODOS los txbxContent (DrawingML Choice + VML Fallback)
    for txbx in txbx_list:
        for child in list(txbx):
            txbx.remove(child)
        for p in copy.deepcopy(nuevos_parrafos):
            txbx.append(p)

    motor._dirty = True
    registro.info("Portada institucional centrada Times New Roman estructurada (%d párrafos)", len(nuevos_parrafos))
    return True


def estructurar_indice_general(
    motor: MotorDocx,
    entradas: list[tuple[str, int, int]],  # (texto, nivel, pagina)
    ancla_fin_indice: str = "Introducción",
    titulo_indice: str = "ÍNDICE",
) -> bool:
    """
    Inyecta de forma IDEMPOTENTE el Índice General entre la portada (párrafo 0) y el
    encabezado real de inicio del cuerpo (con estilo Heading1 / Titulo1APA).
    Usa Times New Roman 12 pt y tabuladores punteados a 9360 twips.
    """
    body = motor.tree.find(qn("w", "body"))
    if body is None:
        return False

    w_ns = NS["w"]
    children = list(body)

    # Localizar el ENCABEZADO REAL de inicio del cuerpo (no una entrada de índice ni un párrafo con hyperlink)
    idx_introduccion = -1
    for i, child in enumerate(children):
        if i == 0 or child.tag != qn("w", "p"):
            continue
        if child.find(f".//{{{w_ns}}}hyperlink") is not None:
            continue
        pPr = child.find(qn("w", "pPr"))
        estilo = ""
        if pPr is not None:
            pStyle = pPr.find(qn("w", "pStyle"))
            if pStyle is not None:
                estilo = pStyle.get(qn("w", "val")) or ""
        texto = "".join((t.text or "") for t in child.iter(qn("w", "t"))).strip()
        if estilo in ESTILOS_ENCABEZADO_1 and texto.lower() == ancla_fin_indice.lower():
            idx_introduccion = i
            break

    # Respaldo: si no tenía estilo Heading, buscar la ÚLTIMA coincidencia exacta del ancla antes del párrafo 80
    if idx_introduccion == -1:
        for i in range(min(len(children) - 1, 80), 0, -1):
            child = children[i]
            if child.tag == qn("w", "p"):
                texto = "".join((t.text or "") for t in child.iter(qn("w", "t"))).strip()
                if texto.lower() == ancla_fin_indice.lower():
                    idx_introduccion = i
                    break

    if idx_introduccion == -1:
        registro.error("No se encontró el encabezado real de inicio del cuerpo: %r", ancla_fin_indice)
        return False

    # Eliminar TODO entre la portada (índice 0) y el encabezado real de Introducción
    for p in children[1:idx_introduccion]:
        body.remove(p)

    bloque_indice: list[etree._Element] = []

    # 1. Salto de página tras la portada (Página 1 -> Página 2)
    p_salto_portada = etree.Element(f"{{{w_ns}}}p")
    r_salto = etree.SubElement(p_salto_portada, f"{{{w_ns}}}r")
    br_p1 = etree.SubElement(r_salto, f"{{{w_ns}}}br")
    br_p1.set(f"{{{w_ns}}}type", "page")
    bloque_indice.append(p_salto_portada)

    # 2. Título del Índice (Centrado, Negrita, Times New Roman 14 pt, sin estilo Heading para no autorreferenciarse)
    p_titulo = etree.Element(f"{{{w_ns}}}p")
    pPr_t = etree.SubElement(p_titulo, f"{{{w_ns}}}pPr")
    jc_t = etree.SubElement(pPr_t, f"{{{w_ns}}}jc")
    jc_t.set(f"{{{w_ns}}}val", "center")
    sp_t = etree.SubElement(pPr_t, f"{{{w_ns}}}spacing")
    sp_t.set(f"{{{w_ns}}}before", "120")
    sp_t.set(f"{{{w_ns}}}after", "240")
    sp_t.set(f"{{{w_ns}}}line", "360")
    sp_t.set(f"{{{w_ns}}}lineRule", "auto")

    r_t = etree.SubElement(p_titulo, f"{{{w_ns}}}r")
    rPr_t = etree.SubElement(r_t, f"{{{w_ns}}}rPr")
    rFonts_t = etree.SubElement(rPr_t, f"{{{w_ns}}}rFonts")
    rFonts_t.set(f"{{{w_ns}}}ascii", "Times New Roman")
    rFonts_t.set(f"{{{w_ns}}}hAnsi", "Times New Roman")
    rFonts_t.set(f"{{{w_ns}}}cs", "Times New Roman")
    etree.SubElement(rPr_t, f"{{{w_ns}}}b")
    sz_t = etree.SubElement(rPr_t, f"{{{w_ns}}}sz")
    sz_t.set(f"{{{w_ns}}}val", "28")  # 14 pt
    szCs_t = etree.SubElement(rPr_t, f"{{{w_ns}}}szCs")
    szCs_t.set(f"{{{w_ns}}}val", "28")
    t_t = etree.SubElement(r_t, f"{{{w_ns}}}t")
    t_t.text = titulo_indice
    bloque_indice.append(p_titulo)

    # 3. Entradas del Índice en Times New Roman 12 pt con puntos líderes
    for texto_item, nivel, num_pag in entradas:
        p_item = etree.Element(f"{{{w_ns}}}p")
        pPr = etree.SubElement(p_item, f"{{{w_ns}}}pPr")
        pStyle = etree.SubElement(pPr, f"{{{w_ns}}}pStyle")
        pStyle.set(f"{{{w_ns}}}val", "Normal")

        tabs = etree.SubElement(pPr, f"{{{w_ns}}}tabs")
        tab = etree.SubElement(tabs, f"{{{w_ns}}}tab")
        tab.set(f"{{{w_ns}}}val", "right")
        tab.set(f"{{{w_ns}}}leader", "dot")
        tab.set(f"{{{w_ns}}}pos", "9360")

        sp = etree.SubElement(pPr, f"{{{w_ns}}}spacing")
        sp.set(f"{{{w_ns}}}before", "60" if nivel == 1 else "20")
        sp.set(f"{{{w_ns}}}after", "80")
        sp.set(f"{{{w_ns}}}line", "360")
        sp.set(f"{{{w_ns}}}lineRule", "auto")

        if nivel > 1:
            ind = etree.SubElement(pPr, f"{{{w_ns}}}ind")
            ind.set(f"{{{w_ns}}}left", str((nivel - 1) * 360))

        def agregar_rPr_tnr(parent_r: etree._Element, es_negrita: bool) -> None:
            rPr = etree.SubElement(parent_r, f"{{{w_ns}}}rPr")
            rf = etree.SubElement(rPr, f"{{{w_ns}}}rFonts")
            rf.set(f"{{{w_ns}}}ascii", "Times New Roman")
            rf.set(f"{{{w_ns}}}hAnsi", "Times New Roman")
            rf.set(f"{{{w_ns}}}cs", "Times New Roman")
            if es_negrita:
                etree.SubElement(rPr, f"{{{w_ns}}}b")
            s = etree.SubElement(rPr, f"{{{w_ns}}}sz")
            s.set(f"{{{w_ns}}}val", "24")  # 12 pt APA 7
            sc = etree.SubElement(rPr, f"{{{w_ns}}}szCs")
            sc.set(f"{{{w_ns}}}val", "24")

        r_item = etree.SubElement(p_item, f"{{{w_ns}}}r")
        agregar_rPr_tnr(r_item, nivel == 1)
        t_item = etree.SubElement(r_item, f"{{{w_ns}}}t")
        t_item.text = texto_item

        r_tab = etree.SubElement(p_item, f"{{{w_ns}}}r")
        agregar_rPr_tnr(r_tab, False)
        etree.SubElement(r_tab, f"{{{w_ns}}}tab")

        r_pag = etree.SubElement(p_item, f"{{{w_ns}}}r")
        agregar_rPr_tnr(r_pag, nivel == 1)
        t_pag = etree.SubElement(r_pag, f"{{{w_ns}}}t")
        t_pag.text = str(num_pag)

        bloque_indice.append(p_item)

    # 4. Salto de página tras el Índice (Página 2 -> Página 3)
    p_salto_cuerpo = etree.Element(f"{{{w_ns}}}p")
    r_salto_c = etree.SubElement(p_salto_cuerpo, f"{{{w_ns}}}r")
    br_p2 = etree.SubElement(r_salto_c, f"{{{w_ns}}}br")
    br_p2.set(f"{{{w_ns}}}type", "page")
    bloque_indice.append(p_salto_cuerpo)

    for offset, p_nuevo in enumerate(bloque_indice):
        body.insert(1 + offset, p_nuevo)

    motor._dirty = True
    registro.info("Índice general idempotente inyectado (%d entradas)", len(entradas))
    return True


def limpiar_cuerpo_y_titulos_apa(motor: MotorDocx) -> dict[str, int]:
    """
    Limpia el cuerpo a partir de Introducción:
    1. Elimina párrafos vacíos residuales de plantilla (sin texto, sin imágenes y sin saltos de página).
    2. Normaliza estilos rotos: Titulo1_APA -> Titulo1APA, Parrafo_APA -> ParrafoAPA.
    3. Asegura formato APA 7 en encabezados Nivel 1 (centrado, negrita, Times New Roman 12 pt)
       y Nivel 2 (izquierda, negrita, Times New Roman 12 pt).
    """
    body = motor.tree.find(qn("w", "body"))
    if body is None:
        return {"vacios_eliminados": 0, "titulos_normalizados": 0}

    w_ns = NS["w"]
    vacios_eliminados = 0
    titulos_normalizados = 0

    # Encontrar el inicio del cuerpo (después del segundo salto de página)
    en_cuerpo = False
    saltos_vistos = 0

    for child in list(body):
        if child.tag != qn("w", "p"):
            continue

        tiene_salto = child.find(f".//{{{w_ns}}}br[@{{{w_ns}}}type='page']") is not None
        if tiene_salto:
            saltos_vistos += 1
            if saltos_vistos >= 2:
                en_cuerpo = True
            continue

        if not en_cuerpo:
            continue

        # Verificar si es párrafo vacío residual (sin texto, sin dibujo, sin pict, sin objeto)
        texto = "".join((t.text or "") for t in child.iter(qn("w", "t"))).strip()
        tiene_grafico = (
            child.find(f".//{{{w_ns}}}drawing") is not None
            or child.find(f".//{{{w_ns}}}pict") is not None
            or child.find(f".//{{{w_ns}}}object") is not None
        )

        if not texto and not tiene_grafico:
            body.remove(child)
            vacios_eliminados += 1
            continue

        # Normalizar estilos de párrafo
        pPr = child.find(qn("w", "pPr"))
        if pPr is not None:
            pStyle = pPr.find(qn("w", "pStyle"))
            if pStyle is not None:
                val = pStyle.get(qn("w", "val")) or ""
                if val == "Titulo1_APA":
                    pStyle.set(qn("w", "val"), "Titulo1APA")
                    val = "Titulo1APA"
                elif val == "Parrafo_APA":
                    pStyle.set(qn("w", "val"), "ParrafoAPA")
                    val = "ParrafoAPA"

                # Reforzar formato APA 7 en Nivel 1
                if val in ESTILOS_ENCABEZADO_1:
                    jc = pPr.find(qn("w", "jc"))
                    if jc is None:
                        jc = etree.SubElement(pPr, f"{{{w_ns}}}jc")
                    jc.set(f"{{{w_ns}}}val", "center")
                    for r in child.findall(qn("w", "r")):
                        rPr = r.find(qn("w", "rPr"))
                        if rPr is None:
                            rPr = etree.Element(f"{{{w_ns}}}rPr")
                            r.insert(0, rPr)
                        rf = rPr.find(qn("w", "rFonts"))
                        if rf is None:
                            rf = etree.SubElement(rPr, f"{{{w_ns}}}rFonts")
                        rf.set(f"{{{w_ns}}}ascii", "Times New Roman")
                        rf.set(f"{{{w_ns}}}hAnsi", "Times New Roman")
                        rf.set(f"{{{w_ns}}}cs", "Times New Roman")
                        if rPr.find(qn("w", "b")) is None:
                            etree.SubElement(rPr, f"{{{w_ns}}}b")
                        sz = rPr.find(qn("w", "sz"))
                        if sz is None:
                            sz = etree.SubElement(rPr, f"{{{w_ns}}}sz")
                        sz.set(f"{{{w_ns}}}val", "24")
                    titulos_normalizados += 1

                # Reforzar formato APA 7 en Nivel 2
                elif val in ESTILOS_ENCABEZADO_2:
                    jc = pPr.find(qn("w", "jc"))
                    if jc is None:
                        jc = etree.SubElement(pPr, f"{{{w_ns}}}jc")
                    jc.set(f"{{{w_ns}}}val", "left")
                    for r in child.findall(qn("w", "r")):
                        rPr = r.find(qn("w", "rPr"))
                        if rPr is None:
                            rPr = etree.Element(f"{{{w_ns}}}rPr")
                            r.insert(0, rPr)
                        rf = rPr.find(qn("w", "rFonts"))
                        if rf is None:
                            rf = etree.SubElement(rPr, f"{{{w_ns}}}rFonts")
                        rf.set(f"{{{w_ns}}}ascii", "Times New Roman")
                        rf.set(f"{{{w_ns}}}hAnsi", "Times New Roman")
                        rf.set(f"{{{w_ns}}}cs", "Times New Roman")
                        if rPr.find(qn("w", "b")) is None:
                            etree.SubElement(rPr, f"{{{w_ns}}}b")
                        sz = rPr.find(qn("w", "sz"))
                        if sz is None:
                            sz = etree.SubElement(rPr, f"{{{w_ns}}}sz")
                        sz.set(f"{{{w_ns}}}val", "24")
                    titulos_normalizados += 1

    motor._dirty = True
    registro.info(
        "Cuerpo limpiado: %d párrafos vacíos eliminados, %d encabezados normalizados a APA 7",
        vacios_eliminados,
        titulos_normalizados,
    )
    return {
        "vacios_eliminados": vacios_eliminados,
        "titulos_normalizados": titulos_normalizados,
    }


def reordenar_figuras_apa_y_ajustar_aspecto(
    motor: MotorDocx,
    ancho_max_emu: int = 5580000,   # 15.5 cm
    alto_max_emu: int = 4400000,    # 12.2 cm
) -> dict[str, int]:
    """
    Reordena bloques de figuras al canon estricto APA 7:
      1. Figura X (negrita, keepNext)
      2. Titulo descriptivo (cursiva, keepNext)
      3. Imagen centrada con proporcion exacta (cx/cy recalculados desde el PNG real, keepNext)
      4. Nota. Descripcion
    """
    import io
    import zipfile

    from PIL import Image

    body = motor.tree.find(qn("w", "body"))
    if body is None:
        return {"figuras_reordenadas": 0, "imagenes_escaladas": 0}

    w_ns = NS["w"]
    r_ns = NS["r"]
    a_ns = NS["a"]
    wp_ns = NS["wp"]

    # Mapear rId -> ruta target dentro del ZIP
    mapa_rels: dict[str, str] = {}
    for rel in motor.rels_tree:
        rid = rel.get("Id")
        target = rel.get("Target")
        if rid and target:
            ruta_zip = target if target.startswith("word/") else f"word/{target.lstrip('/')}"
            mapa_rels[rid] = ruta_zip

    figuras_reordenadas = 0
    imagenes_escaladas = 0

    # 1. Reordenar patrones [P_IMAGEN, P_FIGURA_X, P_TITULO] -> [P_FIGURA_X, P_TITULO, P_IMAGEN]
    hijos = list(body)
    i = 0
    while i < len(hijos) - 2:
        p0, p1, p2 = hijos[i], hijos[i + 1], hijos[i + 2]
        if p0.tag == qn("w", "p") and p1.tag == qn("w", "p") and p2.tag == qn("w", "p"):
            tiene_img = p0.find(f".//{{{a_ns}}}blip") is not None
            txt1 = "".join((t.text or "") for t in p1.iter(qn("w", "t"))).strip()
            if tiene_img and txt1.startswith("Figura ") and len(txt1) <= 15:
                # Mover p0 justo despues de p2
                body.remove(p0)
                idx_p2 = list(body).index(p2)
                body.insert(idx_p2 + 1, p0)

                # Asegurar keepNext en p1 (Figura X), p2 (Titulo) y p0 (Imagen) + centrar p0
                for p_kn, centrar in [(p1, False), (p2, False), (p0, True)]:
                    pPr = p_kn.find(qn("w", "pPr"))
                    if pPr is None:
                        pPr = etree.Element(f"{{{w_ns}}}pPr")
                        p_kn.insert(0, pPr)
                    if pPr.find(qn("w", "keepNext")) is None:
                        etree.SubElement(pPr, f"{{{w_ns}}}keepNext")
                    if centrar:
                        jc = pPr.find(qn("w", "jc"))
                        if jc is None:
                            jc = etree.SubElement(pPr, f"{{{w_ns}}}jc")
                        jc.set(f"{{{w_ns}}}val", "center")

                figuras_reordenadas += 1
                hijos = list(body)
                i += 3
                continue
        i += 1

    # 2. Recalcular cx y cy de cada imagen inyectada segun su resolucion real (sin deformacion)
    with zipfile.ZipFile(io.BytesIO(motor._zip_bytes)) as zf:
        for blip in body.findall(f".//{{{a_ns}}}blip"):
            rid = blip.get(f"{{{r_ns}}}embed")
            if not rid or rid not in mapa_rels:
                continue
            ruta_zip = mapa_rels[rid]
            if "image_injected_" not in ruta_zip:
                continue

            raw_bytes = motor.pending_writes.get(ruta_zip)
            if raw_bytes is None and ruta_zip in zf.namelist():
                raw_bytes = zf.read(ruta_zip)
            if not raw_bytes:
                continue

            with Image.open(io.BytesIO(raw_bytes)) as im:
                w_px, h_px = im.size
            if w_px <= 0 or h_px <= 0:
                continue

            ratio = h_px / w_px
            cx = ancho_max_emu
            cy = int(cx * ratio)
            if cy > alto_max_emu:
                cy = alto_max_emu
                cx = int(cy / ratio)

            # Subir al nodo drawing para actualizar wp:extent y a:ext
            drawing = blip.xpath("ancestor::w:drawing[1]", namespaces=NS)
            if drawing:
                d_node = drawing[0]
                for ext_wp in d_node.findall(f".//{{{wp_ns}}}extent"):
                    ext_wp.set("cx", str(cx))
                    ext_wp.set("cy", str(cy))
                for ext_a in d_node.findall(f".//{{{a_ns}}}xfrm/{{{a_ns}}}ext"):
                    ext_a.set("cx", str(cx))
                    ext_a.set("cy", str(cy))
                imagenes_escaladas += 1

    motor._dirty = True
    registro.info(
        "Figuras APA 7 ajustadas: %d reordenadas, %d imagenes escaladas proporcionalmente",
        figuras_reordenadas,
        imagenes_escaladas,
    )
    return {
        "figuras_reordenadas": figuras_reordenadas,
        "imagenes_escaladas": imagenes_escaladas,
    }
