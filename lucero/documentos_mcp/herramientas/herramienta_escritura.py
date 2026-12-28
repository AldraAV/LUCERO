"""Herramienta interna de escritura de documentos DOCX, MD y TXT."""

from pathlib import Path
from typing import Any

import aiofiles
import structlog
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor

from ..integraciones.cifrado import CifradorAES256
from ..nucleo.registro_herramientas import HerramientaBase

registro = structlog.get_logger()


class HerramientaEscritura(HerramientaBase):
    def __init__(self) -> None:
        super().__init__(
            nombre="escritura",
            descripcion="Escribe y modifica documentos con soporte de formato APA 7a edicion",
        )
        self.cifrador = CifradorAES256()

    async def ejecutar(self, parametros: dict[str, Any]) -> dict[str, Any]:
        ruta_cruda = parametros.get("ruta_archivo") or parametros.get("file_path")
        contenido_crudo = (
            parametros["contenido"]
            if "contenido" in parametros
            else parametros.get("content")
        )
        if not isinstance(ruta_cruda, str) or not ruta_cruda.strip():
            return {"success": False, "error": "Parametro requerido faltante: ruta_archivo"}
        if contenido_crudo is None:
            return {"success": False, "error": "Parametro requerido faltante: contenido"}
        ruta_archivo: str = ruta_cruda
        contenido: str = str(contenido_crudo)
        formato = parametros.get("formato") or parametros.get("format", "docx")
        anexar = parametros.get("anexar", parametros.get("append", False))
        cifrar = parametros.get("cifrar", parametros.get("encrypt", False))
        contrasena = parametros.get("contrasena", parametros.get("password", ""))

        try:
            ruta = Path(ruta_archivo)
            ruta.parent.mkdir(parents=True, exist_ok=True)

            if formato == "docx":
                await self._escribir_docx(ruta_archivo, contenido, bool(anexar))
            elif formato in ("md", "txt"):
                modo = "a" if anexar else "w"
                async with aiofiles.open(ruta_archivo, modo, encoding="utf-8") as archivo:
                    await archivo.write(contenido)
            else:
                return {"success": False, "error": f"Formato no soportado: {formato}"}

            if not ruta.exists():
                return {
                    "success": False,
                    "error": f"Archivo no se creo en {ruta_archivo}",
                    "debug": {"attempted_path": ruta_archivo},
                }

            tamano_archivo = ruta.stat().st_size
            if tamano_archivo == 0:
                return {
                    "success": False,
                    "error": "Archivo creado pero vacio (0 bytes)",
                }

            if cifrar and contrasena:
                ruta_cifrada = await self.cifrador.cifrar_archivo(ruta_archivo, contrasena)
                return {
                    "success": True,
                    "data": {
                        "path": ruta_cifrada,
                        "encrypted": True,
                        "original_size": ruta.stat().st_size,
                    },
                }

            return {
                "success": True,
                "data": {
                    "path": str(ruta),
                    "format": formato,
                    "size_bytes": ruta.stat().st_size,
                },
            }

        except Exception as error:
            registro.error("error_escritura", error=str(error), ruta_archivo=ruta_archivo)
            return {"success": False, "error": str(error)}

    async def _escribir_docx(self, ruta_archivo: str, contenido: str, anexar: bool) -> None:
        if anexar and Path(ruta_archivo).exists():
            documento = Document(ruta_archivo)
        else:
            documento = Document()
            # Configurar margenes de 1 pulgada (2.54 cm) para APA 7
            for seccion in documento.sections:
                seccion.top_margin = Inches(1)
                seccion.bottom_margin = Inches(1)
                seccion.left_margin = Inches(1)
                seccion.right_margin = Inches(1)

                # Numero de pagina en el encabezado alineado a la derecha (hijo directo de w:p)
                encabezado = seccion.header
                parrafo_enc = (
                    encabezado.paragraphs[0]
                    if encabezado.paragraphs
                    else encabezado.add_paragraph()
                )
                parrafo_enc.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                campo_pagina = parse_xml(
                    r'<w:fldSimple %s w:instr="PAGE">'
                    r"<w:r>"
                    r"<w:rPr>"
                    r'<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
                    r'<w:sz w:val="24"/>'
                    r'<w:szCs w:val="24"/>'
                    r"</w:rPr>"
                    r"<w:t>1</w:t>"
                    r"</w:r>"
                    r"</w:fldSimple>" % nsdecls("w")
                )
                parrafo_enc._p.append(campo_pagina)

            # Estilo Normal base APA 7
            estilo_normal = documento.styles["Normal"]
            estilo_normal.font.name = "Times New Roman"
            estilo_normal.font.size = Pt(12)
            estilo_normal.font.color.rgb = RGBColor(0, 0, 0)

        for texto_parrafo in contenido.split("\n\n"):
            p_limpio = texto_parrafo.strip()
            if not p_limpio:
                continue

            # Mapeo de niveles APA 7 estricto
            if p_limpio.startswith("# "):
                p = documento.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.line_spacing = 2.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(p_limpio[2:].strip())
                r.bold = True
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)

            elif p_limpio.startswith("## "):
                p = documento.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.line_spacing = 2.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(p_limpio[3:].strip())
                r.bold = True
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)

            elif p_limpio.startswith("### "):
                p = documento.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.line_spacing = 2.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(p_limpio[4:].strip())
                r.bold = True
                r.italic = True
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)

            elif p_limpio.startswith("#### "):
                txt = p_limpio[5:].strip()
                if not txt.endswith("."):
                    txt += "."
                p = documento.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.first_line_indent = Inches(0.5)
                p.paragraph_format.line_spacing = 2.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(txt)
                r.bold = True
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)

            elif p_limpio.startswith("##### "):
                txt = p_limpio[6:].strip()
                if not txt.endswith("."):
                    txt += "."
                p = documento.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.first_line_indent = Inches(0.5)
                p.paragraph_format.line_spacing = 2.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(txt)
                r.bold = True
                r.italic = True
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)

            else:
                p = documento.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.first_line_indent = Inches(0.5)
                p.paragraph_format.line_spacing = 2.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(texto_parrafo)
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)

        documento.save(ruta_archivo)
