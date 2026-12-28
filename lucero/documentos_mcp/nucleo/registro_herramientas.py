"""Clase base para herramientas de documentos en documentos_mcp."""

import sys
import time
from abc import ABC, abstractmethod
from typing import Any

import structlog

structlog.configure(
    logger_factory=structlog.PrintLoggerFactory(file=sys.stderr),
)

registro = structlog.get_logger()


class HerramientaBase(ABC):
    """Clase base para todas las herramientas de documentos."""

    def __init__(self, nombre: str, descripcion: str) -> None:
        self.nombre = nombre
        self.descripcion = descripcion

    @abstractmethod
    async def ejecutar(self, parametros: dict[str, Any]) -> dict[str, Any]:
        """Ejecuta la herramienta y devuelve un diccionario con success, data y error."""

    async def ejecutar_con_medicion(self, parametros: dict[str, Any]) -> dict[str, Any]:
        """Ejecuta la herramienta midiendo tiempo y registrando resultado."""
        inicio = time.time()
        try:
            resultado = await self.ejecutar(parametros)
            transcurrido_ms = (time.time() - inicio) * 1000

            registro.info(
                "herramienta_ejecutada",
                herramienta=self.nombre,
                duracion_ms=transcurrido_ms,
                exito=resultado.get("success", False),
            )

            return {
                **resultado,
                "elapsed_ms": transcurrido_ms,
            }
        except Exception as error:
            transcurrido_ms = (time.time() - inicio) * 1000
            registro.error(
                "error_herramienta",
                herramienta=self.nombre,
                error=str(error),
                duracion_ms=transcurrido_ms,
            )
            raise

    def a_esquema(self, plataforma: str) -> dict[str, Any]:
        """Convierte la herramienta al esquema especifico de cada plataforma."""
        if plataforma == "mcp":
            return self._esquema_mcp()
        if plataforma == "groq":
            return self._esquema_groq()
        if plataforma == "gemini":
            return self._esquema_gemini()
        raise ValueError(f"Plataforma desconocida: {plataforma}")

    def _esquema_mcp(self) -> dict[str, Any]:
        return {
            "name": self.nombre,
            "description": self.descripcion,
        }

    def _esquema_groq(self) -> dict[str, Any]:
        return {
            "type": "function",
            "function": {
                "name": self.nombre,
                "description": self.descripcion,
            },
        }

    def _esquema_gemini(self) -> dict[str, Any]:
        return {
            "type": "FUNCTION_DECLARATION",
            "name": self.nombre,
            "description": self.descripcion,
        }
