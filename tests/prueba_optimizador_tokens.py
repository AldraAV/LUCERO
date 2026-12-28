"""
tests/test_optimizador_tokens.py — Pruebas de ahorro de tokens, paginacion,
navegacion por rangos, busqueda acotada y diffs compactos en LUCERO.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import openpyxl
import pytest
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).parent.parent))

from lucero.optimizador_tokens import (
    LIMITE_CARACTERES_RESPUESTA,
    buscar_con_contexto,
    extraer_rango_lineas,
    generar_diff_compacto,
    paginar_lista,
    serializar_respuesta_compacta,
    serializar_toon,
)
from lucero.servidor import (
    buscar_en_documento,
    editar_diseno_seccion,
    inspeccionar_arbol_xml,
    leer_documento,
    normalizar_estilos_lote,
    obtener_esquema_documento,
    pptx_inspeccionar_diapositivas,
    pptx_reemplazar_texto,
    reemplazar_texto,
)
from tests.prueba_motor_docx import _crear_docx_sintetico


def prueba_serializar_respuesta_compacta_trunca_a_8000() -> None:
    datos_grandes = {"texto": "A" * 12000}
    salida = serializar_respuesta_compacta(datos_grandes)
    assert len(salida) <= LIMITE_CARACTERES_RESPUESTA
    parsed = json.loads(salida)
    assert parsed["truncado"] is True
    assert parsed["limite_caracteres"] == LIMITE_CARACTERES_RESPUESTA
    assert "nota_paginacion" in parsed


def prueba_serializar_respuesta_compacta_sin_indentacion() -> None:
    salida = serializar_respuesta_compacta({"a": 1, "b": [2, 3]})
    assert "\n" not in salida
    assert salida == '{"a":1,"b":[2,3]}'


def prueba_paginar_lista_y_errores() -> None:
    res = paginar_lista([10, 20, 30, 40, 50], inicio=1, limite=2)
    assert res["elementos"] == [20, 30]
    assert res["hay_mas"] is True
    assert res["siguiente_inicio"] == 3

    with pytest.raises(ValueError):
        paginar_lista([1], inicio=-1, limite=5)
    with pytest.raises(ValueError):
        paginar_lista([1], inicio=0, limite=0)


def prueba_extraer_rango_y_buscar_contexto() -> None:
    texto = "\n".join(f"Linea numero {i}" for i in range(1, 21))
    rango = extraer_rango_lineas(texto, linea_inicio=5, linea_fin=7)
    assert "5: Linea numero 5" in rango["contenido"]
    assert "7: Linea numero 7" in rango["contenido"]
    assert "8: Linea numero 8" not in rango["contenido"]

    busq = buscar_con_contexto(texto, consulta="numero 10", lineas_contexto=1)
    assert busq["total_coincidencias_mostradas"] == 1
    frag = busq["coincidencias"][0]["fragmento"]
    assert "9: Linea numero 9" in frag
    assert "10: Linea numero 10" in frag
    assert "11: Linea numero 11" in frag


def prueba_generar_diff_compacto() -> None:
    diff = generar_diff_compacto("valor antiguo", "valor nuevo", etiqueta="doc.docx")
    assert "-valor antiguo" in diff
    assert "+valor nuevo" in diff


def prueba_serializar_toon_ahorro_y_truncamiento() -> None:
    filas = [
        {"index": i, "paraId": f"P{i:03d}", "style": "Normal", "text": f"Parrafo {i}"}
        for i in range(30)
    ]
    datos = {"archivo": "doc.docx", "paragraphs": filas}
    toon = serializar_toon(datos)
    json_compacto = json.dumps(datos, ensure_ascii=False, separators=(",", ":"))
    assert "paragraphs[30]{index,paraId,style,text}:" in toon
    assert len(toon) < len(json_compacto)

    largo = {"items": [{"id": i, "valor": "X" * 300} for i in range(50)]}
    toon_trunc = serializar_toon(largo)
    assert len(toon_trunc) <= LIMITE_CARACTERES_RESPUESTA
    assert "truncado: true" in toon_trunc


def prueba_outline_y_search_en_txt(tmp_path: Path) -> None:
    archivo = tmp_path / "notas.txt"
    archivo.write_text(
        "# Introduccion\nTexto inicial.\nDetalle extra.\n# Metodologia\nUso de agua pura.\nCierre.\n",
        encoding="utf-8",
    )
    res_outline = obtener_esquema_documento(str(archivo))
    assert "formato: .txt" in res_outline
    assert "elementos[2]{linea,titulo}:" in res_outline

    res_search = json.loads(buscar_en_documento(str(archivo), consulta="agua pura", lineas_contexto=1))
    assert res_search["total_coincidencias_mostradas"] == 1
    assert "5: Uso de agua pura." in res_search["coincidencias"][0]["fragmento"]


def prueba_outline_y_search_en_docx(tmp_path: Path) -> None:
    docx_path = tmp_path / "prueba.docx"
    _crear_docx_sintetico(docx_path)

    res_light = inspeccionar_arbol_xml(str(docx_path), max_parrafos=2, desplazamiento=0, es_ligero=True)
    assert "offset: 0" in res_light
    assert "paragraphs[2]{index,paraId,style,text}:" in res_light
    assert "runs" not in res_light

    res_rep = json.loads(
        reemplazar_texto(
            ruta_docx=str(docx_path),
            texto_objetivo="Etiqueta en negrita:",
            texto_reemplazo="Etiqueta Editada:",
        )
    )
    assert res_rep["success"] is True
    assert "-Etiqueta en negrita:" in res_rep["diff"]
    assert "+Etiqueta Editada:" in res_rep["diff"]


def prueba_outline_y_cirugia_en_pptx(tmp_path: Path) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Titulo Diapositiva 1"
    slide.placeholders[1].text = "Contenido original"
    pptx_path = tmp_path / "demo.pptx"
    prs.save(str(pptx_path))

    res_outline = obtener_esquema_documento(str(pptx_path))
    assert "total_diapositivas: 1" in res_outline
    assert "Titulo Diapositiva 1" in res_outline

    res_insp = pptx_inspeccionar_diapositivas(str(pptx_path), desplazamiento=0, limite=1)
    assert "total_diapositivas: 1" in res_insp

    res_rep = json.loads(
        pptx_reemplazar_texto(
            ruta_pptx=str(pptx_path),
            texto_busqueda="Contenido original",
            texto_reemplazo="Contenido optimizado",
        )
    )
    assert res_rep["exito"] is True
    assert "+Contenido optimizado" in res_rep["diff"]


def prueba_outline_en_xlsx(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ws["A1"] = "Indicador"
    ws["B1"] = "Valor"
    ws["A2"] = "Eficiencia"
    ws["B2"] = 99
    xlsx_path = tmp_path / "tabla.xlsx"
    wb.save(str(xlsx_path))
    wb.close()

    res_outline = obtener_esquema_documento(str(xlsx_path))
    assert "formato: .xlsx" in res_outline

    res_search = json.loads(buscar_en_documento(str(xlsx_path), consulta="Eficiencia"))
    assert res_search["total_coincidencias_mostradas"] == 1


@pytest.mark.asyncio
async def prueba_pro_read_document_rangos_y_busqueda(tmp_path: Path) -> None:
    txt_path = tmp_path / "largo.txt"
    txt_path.write_text("\n".join(f"Linea {i}" for i in range(1, 51)), encoding="utf-8")

    res_rango = json.loads(
        await leer_documento(str(txt_path), linea_inicio=10, linea_fin=12)
    )
    assert res_rango["success"] is True
    assert "10: Linea 10" in res_rango["data"]["contenido"]
    assert "13: Linea 13" not in res_rango["data"]["contenido"]

    res_busq = json.loads(
        await leer_documento(str(txt_path), consulta_busqueda="Linea 25")
    )
    assert res_busq["success"] is True
    assert res_busq["data"]["total_coincidencias_mostradas"] == 1


def prueba_edit_section_layout_y_batch_normalize_styles(tmp_path: Path) -> None:
    import zipfile

    from docx import Document as DocxDoc
    from lxml import etree

    from lucero.utilidades import NS

    docx_path = tmp_path / "apa_prueba.docx"
    doc = DocxDoc()
    doc.add_paragraph("Primer parrafo de prueba.")
    doc.add_paragraph("Segundo parrafo de prueba.")
    doc.save(str(docx_path))

    res_layout = editar_diseno_seccion(
        ruta_archivo=str(docx_path),
        margenes_twips={"top": 1440, "bottom": 1440, "left": 1440, "right": 1440},
        tamano_pagina_twips={"w": 12240, "h": 15840},
        es_numeracion_apa=True,
    )
    assert res_layout.startswith("OK:")
    assert "1 secciones" in res_layout
    assert "1 encabezados" in res_layout

    res_styles = normalizar_estilos_lote(
        ruta_archivo=str(docx_path),
        xpath_objetivo="//w:body/w:p",
        es_actualizar_predeterminados=True,
        nombre_fuente="Times New Roman",
        tamano_medios_puntos=24,
        alineacion="left",
        interlineado=480,
        espacio_posterior=0,
    )
    assert res_styles.startswith("OK:")
    assert "nodos actualizados" in res_styles

    with zipfile.ZipFile(docx_path) as z:
        doc_xml = etree.fromstring(z.read("word/document.xml"))
        pg_mar = doc_xml.find(f".//{{{NS['w']}}}sectPr/{{{NS['w']}}}pgMar")
        assert pg_mar is not None
        assert pg_mar.get(f"{{{NS['w']}}}top") == "1440"
        pg_num = doc_xml.find(f".//{{{NS['w']}}}sectPr/{{{NS['w']}}}pgNumType")
        assert pg_num is not None
        assert pg_num.get(f"{{{NS['w']}}}start") == "1"

        headers = [n for n in z.namelist() if n.startswith("word/header") and n.endswith(".xml")]
        assert len(headers) >= 1
        hdr_xml = etree.fromstring(z.read(headers[0]))
        fld = hdr_xml.find(f".//{{{NS['w']}}}fldSimple")
        assert fld is not None
        assert fld.get(f"{{{NS['w']}}}instr") == "PAGE"

        styles_xml = etree.fromstring(z.read("word/styles.xml"))
        rfonts_def = styles_xml.find(f".//{{{NS['w']}}}docDefaults//{{{NS['w']}}}rFonts")
        assert rfonts_def is not None
        assert rfonts_def.get(f"{{{NS['w']}}}ascii") == "Times New Roman"
