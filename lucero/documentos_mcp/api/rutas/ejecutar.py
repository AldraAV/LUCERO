"""Ruta HTTP de ejecucion de herramientas de documentos_mcp."""

from typing import Annotated, Any

import structlog
from fastapi import APIRouter, Body, HTTPException

from ...esquemas import RespuestaHerramienta
from ...nucleo.ejecutor import EjecutorHerramientas

enrutador = APIRouter()
ejecutor = EjecutorHerramientas()

registro = structlog.get_logger()


@enrutador.post("/ejecutar", response_model=RespuestaHerramienta)
async def ejecutar_herramienta(
    plataforma: str,
    nombre_herramienta: str,
    parametros: Annotated[dict[str, Any], Body(...)],
) -> RespuestaHerramienta:
    """Ejecuta una herramienta en la plataforma especificada."""
    try:
        resultado = await ejecutor.ejecutar(
            plataforma,
            nombre_herramienta=nombre_herramienta,
            parametros=parametros,
        )

        return RespuestaHerramienta(
            success=resultado.get("success", False),
            data=resultado.get("data", {}),
            error=resultado.get("error"),
            elapsed_ms=resultado.get("elapsed_ms", 0.0),
        )

    except Exception as error:
        registro.error("error_ejecucion", error=str(error), herramienta=nombre_herramienta)
        raise HTTPException(status_code=500, detail=str(error)) from error
