"""Aplicacion FastAPI principal del submodulo documentos_mcp."""

from collections.abc import AsyncIterator
from contextlib import asynccontextmanager

import structlog
from fastapi import FastAPI

from ..configuracion import configuracion
from .rutas import ejecutar

registro = structlog.get_logger()


@asynccontextmanager
async def ciclo_vida(_aplicacion: FastAPI) -> AsyncIterator[None]:
    registro.info("servidor_iniciando", host=configuracion.HOST, puerto=configuracion.PORT)
    configuracion.STORAGE_PATH.mkdir(exist_ok=True)
    configuracion.TEMP_PATH.mkdir(exist_ok=True)
    yield
    registro.info("servidor_deteniendo")


aplicacion = FastAPI(
    title="MCP Documentos Pro (LUCERO)",
    description="Servidor MCP universal para procesamiento de documentos",
    version="2.0.0",
    lifespan=ciclo_vida,
)

aplicacion.include_router(ejecutar.enrutador)


@aplicacion.get("/")
async def raiz() -> dict[str, str]:
    return {
        "nombre": "MCP Documentos Pro (LUCERO)",
        "version": "2.0.0",
        "estado": "en_ejecucion",
    }


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(
        aplicacion,
        host=configuracion.HOST,
        port=configuracion.PORT,
        log_config=None,
    )
