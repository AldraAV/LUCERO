"""Herramienta interna de conversion a Markdown con Microsoft MarkItDown."""

from pathlib import Path
from typing import Any

import structlog

from ..nucleo.registro_herramientas import HerramientaBase

registro = structlog.get_logger()


class HerramientaMarkitdown(HerramientaBase):
    def __init__(self) -> None:
        super().__init__(
            nombre="analizar_documento_markitdown",
            descripcion=(
                "Convierte documentos complejos (PDF, PPTX, XLSX, Word, ZIP, Audio) "
                "a Markdown nativo utilizando Microsoft MarkItDown. Extrae texto, tablas y metadatos."
            ),
        )

    async def ejecutar(self, parametros: dict[str, Any]) -> dict[str, Any]:
        ruta_archivo = parametros.get("ruta_archivo") or parametros.get("file_path")

        if not ruta_archivo:
            return {"success": False, "error": "El parametro 'ruta_archivo' es requerido."}

        archivo_objetivo = Path(ruta_archivo)
        if not archivo_objetivo.exists():
            return {"success": False, "error": f"El archivo '{ruta_archivo}' no existe."}

        try:
            from markitdown import MarkItDown

            registro.info("markitdown.iniciando_conversion", archivo=str(archivo_objetivo))

            cliente_md = MarkItDown()
            resultado = cliente_md.convert(str(archivo_objetivo))

            return {
                "success": True,
                "data": {
                    "markdown_content": resultado.text_content,
                    "credits": "Powered by Microsoft MarkItDown",
                },
            }

        except Exception as error:
            registro.error("error_markitdown", error=str(error), archivo=str(archivo_objetivo))
            return {"success": False, "error": f"Error al procesar el archivo: {error!s}"}
