"""Ejecutor central de herramientas del submodulo documentos_mcp."""

import sys
from typing import Any

import structlog

from ..herramientas.herramienta_cifrado import HerramientaCifrado
from ..herramientas.herramienta_escritura import HerramientaEscritura
from ..herramientas.herramienta_lectura import HerramientaLectura
from ..herramientas.herramienta_markitdown import HerramientaMarkitdown
from ..herramientas.herramienta_ppt_master import HerramientaPptMaster
from ..herramientas.herramienta_transformacion import HerramientaTransformacion
from .registro_herramientas import HerramientaBase

structlog.configure(
    logger_factory=structlog.PrintLoggerFactory(file=sys.stderr),
)

registro = structlog.get_logger()


class EjecutorHerramientas:
    """Registro y despachador de herramientas internas de documentos."""

    def __init__(self) -> None:
        self._herramientas: dict[str, HerramientaBase] = {}
        self._registrar_herramientas_predeterminadas()

    def _registrar_herramientas_predeterminadas(self) -> None:
        self.registrar_herramienta(HerramientaLectura())
        self.registrar_herramienta(HerramientaEscritura())
        self.registrar_herramienta(HerramientaTransformacion())
        self.registrar_herramienta(HerramientaCifrado())
        self.registrar_herramienta(HerramientaPptMaster())
        self.registrar_herramienta(HerramientaMarkitdown())

    def registrar_herramienta(self, herramienta: HerramientaBase) -> None:
        self._herramientas[herramienta.nombre] = herramienta
        registro.info("herramienta_registrada", herramienta=herramienta.nombre)

    async def ejecutar(
        self,
        plataforma_o_herramienta: str,
        nombre_herramienta: str | None = None,
        parametros: dict[str, Any] | None = None,
        **kwargs: Any,
    ) -> dict[str, Any]:
        if nombre_herramienta is None:
            herramienta_objetivo = plataforma_o_herramienta
            parametros_objetivo = parametros or kwargs or {}
        else:
            herramienta_objetivo = nombre_herramienta
            parametros_objetivo = parametros or kwargs or {}

        if herramienta_objetivo not in self._herramientas:
            return {
                "success": False,
                "error": f"Herramienta '{herramienta_objetivo}' no encontrada.",
            }

        herramienta = self._herramientas[herramienta_objetivo]
        return await herramienta.ejecutar_con_medicion(parametros_objetivo)

    def obtener_esquemas(self, plataforma: str) -> list[dict[str, Any]]:
        return [
            herramienta.a_esquema(plataforma)
            for herramienta in self._herramientas.values()
        ]
