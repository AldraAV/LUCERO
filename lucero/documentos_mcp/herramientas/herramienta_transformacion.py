"""Herramienta interna de transformacion entre formatos de documentos."""

import asyncio
import subprocess
from pathlib import Path
from typing import Any

import structlog

from ..nucleo.registro_herramientas import HerramientaBase

registro = structlog.get_logger()


class HerramientaTransformacion(HerramientaBase):
    def __init__(self) -> None:
        super().__init__(
            nombre="transformacion",
            descripcion="Convierte documentos entre formatos (DOCX, PDF y Markdown)",
        )

    async def ejecutar(self, parametros: dict[str, Any]) -> dict[str, Any]:
        ruta_cruda = parametros.get("ruta_origen") or parametros.get("source_path")
        formato_destino = parametros.get("formato_destino") or parametros.get("target_format")
        if not isinstance(ruta_cruda, str) or not ruta_cruda.strip():
            return {"success": False, "error": "Parametro requerido faltante: ruta_origen"}
        ruta_origen: str = ruta_cruda

        try:
            ruta_salida = parametros.get("ruta_salida") or parametros.get("output_path")
            origen = Path(ruta_origen)
            ruta_destino = (
                Path(ruta_salida) if ruta_salida else origen.with_suffix(f".{formato_destino}")
            )
            formato_origen = origen.suffix.lower()

            if formato_origen == ".docx" and formato_destino == "pdf":
                await self._docx_a_pdf(ruta_origen, str(ruta_destino))
            elif formato_destino in ("md", "markdown"):
                await self._a_markdown(ruta_origen, str(ruta_destino))
            else:
                return {
                    "success": False,
                    "error": f"Conversion {formato_origen} -> {formato_destino} no soportada",
                }

            datos_respuesta: dict[str, Any] = {
                "source": str(origen),
                "target": str(ruta_destino),
                "format": formato_destino,
                "size_bytes": ruta_destino.stat().st_size,
                "motor": (
                    "Microsoft MarkItDown"
                    if formato_destino in ("md", "markdown")
                    else "LibreOffice"
                ),
            }
            if formato_destino in ("md", "markdown") and ruta_destino.exists():
                with open(ruta_destino, "r", encoding="utf-8") as archivo:
                    contenido_md = archivo.read()
                datos_respuesta["resumen"] = contenido_md[:400]
                datos_respuesta["longitud_caracteres"] = len(contenido_md)

            return {
                "success": True,
                "data": datos_respuesta,
            }

        except Exception as error:
            registro.error("error_transformacion", error=str(error))
            return {"success": False, "error": str(error)}

    async def _docx_a_pdf(self, ruta_docx: str, ruta_pdf: str) -> None:
        comando = [
            "libreoffice",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(Path(ruta_pdf).parent),
            ruta_docx,
        ]
        await asyncio.to_thread(subprocess.run, comando, check=True)

    async def _a_markdown(self, ruta_origen: str, ruta_md: str) -> None:
        try:
            from markitdown import MarkItDown

            cliente_markitdown = MarkItDown()
            resultado = await asyncio.to_thread(cliente_markitdown.convert, ruta_origen)
            with open(ruta_md, "w", encoding="utf-8") as archivo:
                archivo.write(resultado.text_content)
            registro.info("markitdown_conversion_exitosa", origen=ruta_origen, destino=ruta_md)
        except Exception as error_markitdown:
            registro.warning(
                "markitdown_fallo_intentando_pandoc", error=str(error_markitdown)
            )
            comando = ["pandoc", ruta_origen, "-o", ruta_md]
            await asyncio.to_thread(subprocess.run, comando, check=True)
