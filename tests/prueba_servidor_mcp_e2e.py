"""
tests/test_server_mcp_e2e.py — Pruebas de extremo a extremo para las herramientas MCP de server.py.
Valida la ejecución real de las tools registradas en FastMCP.
"""

from __future__ import annotations

import csv
import io
import json
import re
import sys
from pathlib import Path
from typing import Any

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

from lucero.servidor import (
    commit_changes,
    inject_apa_structure,
    inspect_excel_cells,
    inspect_excel_sheets,
    inspect_xml_tree,
    list_apa_templates,
    pro_read_document,
    pro_write_document,
    run_xpath,
    surgical_inject_excel_table,
    surgical_inject_image,
    surgical_replace,
    surgical_replace_excel_cell,
    surgical_search_replace_excel,
    surgical_style_edit,
)
from tests.prueba_motor_docx import _crear_docx_sintetico


@pytest.fixture
def docx_mcp(tmp_path: Path) -> Path:
    dest = tmp_path / "documento_mcp.docx"
    _crear_docx_sintetico(dest)
    return dest


@pytest.fixture
def xlsx_mcp(tmp_path: Path) -> Path:
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Datos"
    ws["A1"] = "Clave"
    ws["B1"] = "Total"
    ws["A2"] = "Alfa"
    ws["B2"] = 100
    ruta = tmp_path / "libro_mcp.xlsx"
    wb.save(str(ruta))
    wb.close()
    return ruta


# ─────────────────────────────────────────────────────────────────────────────
# PRUEBAS E2E DE HERRAMIENTAS DOCX MCP
# ─────────────────────────────────────────────────────────────────────────────

def test_e2e_inspect_xml_tree(docx_mcp: Path) -> None:
    res = inspect_xml_tree(str(docx_mcp), max_parrafos=5)
    assert "error:" not in res.lower()
    assert "Etiqueta en negrita:" in res


def test_e2e_list_apa_templates() -> None:
    res = list_apa_templates()
    assert "heading1" in res
    assert "body_paragraph" in res
    assert "reference" in res


def _parsear_toon_xpath(texto: str) -> dict[str, Any]:
    """Parsea la respuesta TOON de run_xpath a un diccionario estructurado."""
    datos: dict[str, Any] = {}
    lineas = [linea for linea in texto.splitlines() if linea.strip()]
    idx = 0
    while idx < len(lineas):
        linea = lineas[idx]
        m_tabla = re.match(r"^(\w+)\[(\d+)\]\{([^}]+)\}:$", linea)
        if m_tabla:
            clave, total_str, cols_str = m_tabla.groups()
            columnas = [c.strip() for c in cols_str.split(",")]
            filas: list[dict[str, str]] = []
            idx += 1
            while idx < len(lineas) and lineas[idx].startswith("  "):
                fila_cruda = lineas[idx].strip()
                valores = next(csv.reader(io.StringIO(fila_cruda)))
                filas.append(dict(zip(columnas, valores, strict=False)))
                idx += 1
            datos[clave] = filas
            datos[f"_{clave}_esperados"] = int(total_str)
            continue

        m_lista = re.match(r"^(\w+)\[(\d+)\]:$", linea)
        if m_lista:
            clave, total_str = m_lista.groups()
            elementos: list[dict[str, str]] = []
            actual: dict[str, str] | None = None
            idx += 1
            while idx < len(lineas) and lineas[idx].startswith("  "):
                contenido = lineas[idx].strip()
                if contenido.startswith("- "):
                    if actual is not None:
                        elementos.append(actual)
                    actual = {}
                    contenido = contenido[2:]
                if ":" in contenido and actual is not None:
                    k, v = contenido.split(":", 1)
                    actual[k.strip()] = v.strip().strip('"')
                idx += 1
            if actual is not None:
                elementos.append(actual)
            datos[clave] = elementos
            datos[f"_{clave}_esperados"] = int(total_str)
            continue

        if ":" in linea:
            clave, valor_raw = linea.split(":", 1)
            valor = valor_raw.strip().strip('"')
            datos[clave.strip()] = int(valor) if valor.isdigit() else valor
        idx += 1
    return datos


def test_e2e_run_xpath(docx_mcp: Path) -> None:
    res = run_xpath(str(docx_mcp), "//w:body//w:p")
    datos = _parsear_toon_xpath(res)
    assert "error" not in datos
    assert datos["xpath"] == "//w:body//w:p"
    assert isinstance(datos["total_found"], int) and datos["total_found"] >= 1
    assert datos["shown"] == datos["total_found"]
    resultados = datos["results"]
    assert isinstance(resultados, list)
    assert len(resultados) == datos["shown"]
    assert all("tag" in nodo and "text" in nodo and "attrs" in nodo for nodo in resultados)


def test_e2e_surgical_replace_and_commit(docx_mcp: Path, tmp_path: Path) -> None:
    res_rep = surgical_replace(
        ruta_docx=str(docx_mcp),
        texto_objetivo="Etiqueta en negrita:",
        texto_reemplazo="Etiqueta Actualizada:",
    )
    assert "error:" not in res_rep.lower()
    assert "1" in res_rep

    salida = tmp_path / "comprobado.docx"
    res_com = commit_changes(ruta_docx=str(docx_mcp), ruta_salida=str(salida))
    assert "error:" not in res_com.lower()
    assert salida.exists()
    assert salida.stat().st_size > 0


def test_e2e_surgical_style_edit(docx_mcp: Path) -> None:
    res = surgical_style_edit(
        ruta_docx=str(docx_mcp),
        expresion_xpath="(//w:body//w:p)[1]",
        propiedades={"align": "center", "bold": True},
    )
    assert "error:" not in res.lower()


def test_e2e_inject_apa_structure(docx_mcp: Path) -> None:
    res = inject_apa_structure(
        ruta_docx=str(docx_mcp),
        texto_ancla="Etiqueta en negrita:",
        tipo_plantilla="heading1",
        contenido="Sección Uno",
        posicion="after",
    )
    assert "error:" not in res.lower()
    assert "true" in res.lower() or "success" in res.lower() or "inyectados" in res.lower()


@pytest.mark.anyio
async def test_e2e_pro_write_and_read_document(tmp_path: Path) -> None:
    archivo_nuevo = tmp_path / "apa_generado.docx"
    contenido_md = "# Título Principal\n\n## Subtítulo Metodológico\n\nEste es un párrafo en formato APA 7."
    res_write = await pro_write_document(
        ruta_archivo=str(archivo_nuevo),
        contenido=contenido_md,
        formato="docx",
    )
    assert "error" not in res_write.lower() or '"success": true' in res_write.lower()
    assert archivo_nuevo.exists()

    res_read = await pro_read_document(
        ruta_archivo=str(archivo_nuevo),
        tipo_extraccion="text",
    )
    assert "Título Principal" in res_read


# ─────────────────────────────────────────────────────────────────────────────
# PRUEBAS E2E DE HERRAMIENTAS XLSX MCP
# ─────────────────────────────────────────────────────────────────────────────

def test_e2e_inspect_excel_sheets(xlsx_mcp: Path) -> None:
    res = inspect_excel_sheets(str(xlsx_mcp))
    assert "error:" not in res.lower()
    assert "Datos" in res
    assert "total_hojas: 1" in res


def test_e2e_inspect_excel_cells(xlsx_mcp: Path) -> None:
    res = inspect_excel_cells(str(xlsx_mcp), nombre_hoja="Datos", rango_celdas="A1:B2")
    assert "error:" not in res.lower()
    assert "Clave" in res
    assert "100" in res


def test_e2e_surgical_replace_excel_cell(xlsx_mcp: Path, tmp_path: Path) -> None:
    salida = tmp_path / "libro_editado.xlsx"
    res = surgical_replace_excel_cell(
        ruta_excel=str(xlsx_mcp),
        coordenada="B2",
        valor_nuevo="500",
        nombre_hoja="Datos",
        ruta_salida=str(salida),
    )
    assert "error:" not in res.lower()
    assert "500" in res
    assert salida.exists()


def test_e2e_surgical_inject_excel_table(xlsx_mcp: Path, tmp_path: Path) -> None:
    salida = tmp_path / "libro_tabla.xlsx"
    res = surgical_inject_excel_table(
        ruta_excel=str(xlsx_mcp),
        celda_inicio="A5",
        encabezados=["Métrica", "Puntaje"],
        filas=[["Velocidad", 95], ["Precisión", 99]],
        nombre_hoja="Datos",
        nombre_tabla="MetricasRendimiento",
        ruta_salida=str(salida),
    )
    datos = json.loads(res)
    assert "error" not in datos
    assert datos["exito"] is True
    assert datos["hoja"] == "Datos"
    assert datos["celda_inicio"] == "A5"
    assert datos["total_encabezados"] == 2
    assert datos["total_filas_inyectadas"] == 2
    assert Path(datos["archivo_salida"]) == salida
    assert salida.exists()


def test_e2e_surgical_search_replace_excel(xlsx_mcp: Path, tmp_path: Path) -> None:
    salida = tmp_path / "libro_reemplazado.xlsx"
    res = surgical_search_replace_excel(
        ruta_excel=str(xlsx_mcp),
        texto_busqueda="Alfa",
        texto_reemplazo="Omega",
        ruta_salida=str(salida),
    )
    datos = json.loads(res)
    assert "error" not in datos
    assert datos["exito"] is True
    assert datos["total_reemplazos"] == 1
    assert len(datos["detalles"]) == 1
    assert datos["detalles"][0]["antes"] == "Alfa"
    assert datos["detalles"][0]["despues"] == "Omega"
    assert Path(datos["archivo_salida"]) == salida
    assert salida.exists()


def test_e2e_surgical_inject_image(docx_mcp: Path, tmp_path: Path) -> None:
    """Valida la herramienta MCP surgical_inject_image con cálculo automático de aspecto."""
    from PIL import Image as PILImage
    img_path = tmp_path / "foto.png"
    img = PILImage.new("RGBA", (300, 150), color=(225, 29, 72, 255))
    img.save(str(img_path), "PNG")

    salida = tmp_path / "docx_inyectado.docx"
    res = surgical_inject_image(
        ruta_docx=str(docx_mcp),
        expresion_xpath="//w:body//w:p[1]",
        ruta_imagen_nueva=str(img_path),
        ruta_salida=str(salida),
    )
    assert "error:" not in res.lower()
    assert "success: true" in res.lower() or '"success": true' in res.lower()
    assert salida.exists()
    assert salida.stat().st_size > 0


def test_herramientas_espanol_y_alias_obsoletos_registrados(docx_mcp: Path) -> None:
    """Verifica que las 61 herramientas principales en espanol y sus alias legados esten registrados."""
    from lucero.servidor import (
        ALIAS_HERRAMIENTAS_OBSOLETAS,
        inspeccionar_arbol_xml,
        mcp,
    )

    registradas = mcp._tool_manager._tools  # noqa: SLF001
    principales = [n for n in registradas if n not in ALIAS_HERRAMIENTAS_OBSOLETAS]
    assert len(principales) == 61
    assert len(ALIAS_HERRAMIENTAS_OBSOLETAS) == 51

    for legado, (nuevo, _fn) in ALIAS_HERRAMIENTAS_OBSOLETAS.items():
        assert nuevo in registradas, f"Falta herramienta principal en espanol: {nuevo}"
        assert legado in registradas, f"Falta alias de compatibilidad: {legado}"
        desc_legado = registradas[legado].description or ""
        assert desc_legado.startswith("[OBSOLETO]")

    # Mismo resultado llamando por nombre nuevo en espanol y por alias legado
    res_nuevo = inspeccionar_arbol_xml(str(docx_mcp), max_parrafos=5)
    res_viejo = inspect_xml_tree(str(docx_mcp), max_parrafos=5)
    assert res_nuevo == res_viejo
