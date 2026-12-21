"""Herramienta interna de lectura de documentos DOCX, PDF, PPTX, MD y TXT."""

from pathlib import Path
from typing import Any

import aiofiles
import structlog
from docx import Document
from pypdf import PdfReader

from ..nucleo.registro_herramientas import HerramientaBase

registro = structlog.get_logger()


class HerramientaLectura(HerramientaBase):
    def __init__(self) -> None:
        super().__init__(
            nombre="lectura",
            descripcion="Lee documentos (DOCX, PDF, PPTX, MD, TXT) y extrae su contenido",
        )

    async def ejecutar(self, parametros: dict[str, Any]) -> dict[str, Any]:
        ruta_cruda = parametros.get("ruta_archivo") or parametros.get("file_path")
        if not isinstance(ruta_cruda, str) or not ruta_cruda.strip():
            return {"success": False, "error": "Parametro requerido faltante: ruta_archivo"}
        ruta_archivo: str = ruta_cruda
        tipo_extraccion = parametros.get(
            "tipo_extraccion", parametros.get("extract_type", "full_text")
        )
        linea_inicio = parametros.get("linea_inicio", parametros.get("start_line"))
        linea_fin = parametros.get("linea_fin", parametros.get("end_line"))
        consulta_busqueda = parametros.get(
            "consulta_busqueda", parametros.get("search_query")
        )
        solo_esquema = bool(
            parametros.get("solo_esquema", parametros.get("outline_only", False))
        )
        desplazamiento = int(
            parametros.get("desplazamiento", parametros.get("offset", 0)) or 0
        )
        limite = int(
            parametros.get("limite", parametros.get("limit", 8000)) or 8000
        )

        try:
            ruta = Path(ruta_archivo)
            extension = ruta.suffix.lower()

            if solo_esquema:
                from ...navegador_documentos import obtener_esquema_documento

                esquema = obtener_esquema_documento(ruta_archivo)
                return {"success": True, "data": esquema}

            if consulta_busqueda:
                from ...navegador_documentos import buscar_en_documento

                busqueda = buscar_en_documento(ruta_archivo, consulta=consulta_busqueda)
                return {"success": True, "data": busqueda}

            if linea_inicio is not None or linea_fin is not None:
                from ...navegador_documentos import leer_rango_documento

                rango = leer_rango_documento(
                    ruta_archivo,
                    linea_inicio=int(linea_inicio) if linea_inicio is not None else None,
                    linea_fin=int(linea_fin) if linea_fin is not None else None,
                )
                return {"success": True, "data": rango}

            if extension == ".docx":
                contenido = await self._leer_docx(ruta_archivo, tipo_extraccion)
            elif extension == ".pdf":
                contenido = await self._leer_pdf(ruta_archivo, tipo_extraccion)
            elif extension == ".pptx":
                contenido = await self._leer_pptx(ruta_archivo, tipo_extraccion)
            elif extension in [".md", ".txt"]:
                async with aiofiles.open(ruta_archivo, "r", encoding="utf-8") as archivo:
                    contenido = await archivo.read()
            else:
                return {
                    "success": False,
                    "error": f"Formato no soportado: {extension}",
                }

            total_caracteres = len(contenido)
            if desplazamiento > 0 or total_caracteres > limite:
                fragmento = contenido[desplazamiento : desplazamiento + limite]
                hay_mas = (desplazamiento + limite) < total_caracteres
                return {
                    "success": True,
                    "data": {
                        "format": extension,
                        "path": str(ruta),
                        "content": fragmento,
                        "offset": desplazamiento,
                        "limit": limite,
                        "total_chars": total_caracteres,
                        "has_more": hay_mas,
                        "next_offset": (desplazamiento + limite) if hay_mas else None,
                    },
                }

            return {
                "success": True,
                "data": {
                    "format": extension,
                    "path": str(ruta),
                    "content": contenido,
                    "size_bytes": ruta.stat().st_size,
                    "encoding": "utf-8",
                },
            }

        except Exception as error:
            registro.error("error_lectura", error=str(error), ruta_archivo=ruta_archivo)
            return {"success": False, "error": str(error)}

    async def _leer_docx(self, ruta_archivo: str, tipo_extraccion: str) -> str:
        """Extrae contenido DOCX mediante python-docx."""
        documento = Document(ruta_archivo)

        if tipo_extraccion == "full_text":
            return "\n".join([p.text for p in documento.paragraphs])

        if tipo_extraccion == "tables":
            texto_tablas = []
            for tabla in documento.tables:
                for fila in tabla.rows:
                    texto_fila = " | ".join([celda.text for celda in fila.cells])
                    texto_tablas.append(texto_fila)
            return "\n".join(texto_tablas)

        if tipo_extraccion == "metadata":
            propiedades = documento.core_properties
            return (
                f"Title: {propiedades.title}\n"
                f"Author: {propiedades.author}\n"
                f"Created: {propiedades.created}"
            )

        return "\n".join([p.text for p in documento.paragraphs])

    async def _leer_pdf(self, ruta_archivo: str, tipo_extraccion: str) -> str:
        """Extrae contenido PDF mediante pypdf."""
        lector = PdfReader(ruta_archivo)

        if tipo_extraccion == "full_text":
            paginas = [pagina.extract_text() for pagina in lector.pages]
            return "\n".join(paginas)
        if tipo_extraccion == "metadata":
            metadatos: Any = lector.metadata or {}
            return (
                f"Title: {metadatos.get('/Title', 'N/A')}\n"
                f"Author: {metadatos.get('/Author', 'N/A')}"
            )
        return await self._leer_pdf(ruta_archivo, "full_text")

    async def _leer_pptx(self, ruta_archivo: str, tipo_extraccion: str) -> str:
        """Extrae el contenido de un archivo PPTX utilizando MotorPptx y python-pptx."""
        import json as _json

        from ...motor_pptx import MotorPptx

        cirujano = MotorPptx(ruta_archivo)
        if tipo_extraccion in ("metadata", "all"):
            diapositivas = cirujano.inspeccionar_diapositivas()
            return _json.dumps(diapositivas, ensure_ascii=False, indent=2)
        try:
            texto_md = MotorPptx.extraer_a_markdown(ruta_archivo)
            if texto_md:
                return texto_md
        except Exception:
            pass
        diapositivas = cirujano.inspeccionar_diapositivas()
        bloques: list[str] = []
        for diap in diapositivas:
            lineas = [f"=== Diapositiva {diap['indice']} ==="]
            for forma in diap.get("formas", []):
                if "texto_completo" in forma and forma["texto_completo"].strip():
                    lineas.append(
                        f"[{forma['nombre']}] "
                        f"({forma['posicion']['izquierda_cm']}cm, {forma['posicion']['arriba_cm']}cm): "
                        f"{forma['texto_completo']}"
                    )
                if "tabla" in forma:
                    for fila in forma["tabla"]:
                        lineas.append(" | ".join(fila))
            if diap.get("notas_orador"):
                lineas.append(f"Notas: {diap['notas_orador']}")
            bloques.append("\n".join(lineas))
        return "\n\n".join(bloques)

    def _esquema_mcp(self) -> dict[str, Any]:
        return {
            "name": "lectura",
            "description": "Lee y extrae contenido de documentos",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "ruta_archivo": {"type": "string", "description": "Ruta del archivo"},
                    "tipo_extraccion": {
                        "type": "string",
                        "enum": ["full_text", "metadata", "tables", "images", "all"],
                        "default": "full_text",
                    },
                },
                "required": ["ruta_archivo"],
            },
        }
