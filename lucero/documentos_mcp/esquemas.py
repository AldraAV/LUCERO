"""Esquemas Pydantic del submodulo documentos_mcp."""

from enum import Enum
from typing import Any, Literal

from pydantic import BaseModel, Field, field_validator


class FormatoDocumento(str, Enum):
    DOCX = "docx"
    PDF = "pdf"
    MD = "md"
    TXT = "txt"
    PPTX = "pptx"


class TipoExtraccion(str, Enum):
    TEXTO_COMPLETO = "full_text"
    METADATOS = "metadata"
    TABLAS = "tables"
    IMAGENES = "images"
    TODO = "all"


class SolicitudLecturaDocumento(BaseModel):
    ruta_archivo: str = Field(..., description="Ruta al archivo de documento")
    formato: FormatoDocumento | None = Field(None, description="Deteccion automatica si es None")
    tipo_extraccion: TipoExtraccion = Field(TipoExtraccion.TEXTO_COMPLETO)
    incluir_metadatos: bool = True

    @field_validator("ruta_archivo")
    @classmethod
    def validar_ruta(cls, valor: str) -> str:
        from pathlib import Path

        if not Path(valor).exists():
            raise ValueError(f"Archivo no encontrado: {valor}")
        return valor


class SolicitudEscrituraDocumento(BaseModel):
    ruta_archivo: str
    contenido: str
    formato: FormatoDocumento
    anexar: bool = False
    cifrar: bool = False
    plantilla_estilo: str | None = None


class SolicitudTransformacionDocumento(BaseModel):
    ruta_origen: str
    formato_destino: FormatoDocumento
    cifrar: bool = False
    comprimir: bool = False
    opciones: dict[str, Any] = Field(default_factory=dict)


class SolicitudProcesamientoAgente(BaseModel):
    ruta_archivo: str
    tamano_bloque: int = 2000
    incluir_vectores: bool = False
    incluir_metadatos: bool = True
    formato_salida: Literal["json", "msgpack"] = "json"


class RespuestaHerramienta(BaseModel):
    success: bool
    data: dict[str, Any] = Field(default_factory=dict)
    error: str | None = None
    elapsed_ms: float = 0.0


class RespuestaEsquema(BaseModel):
    plataforma: str
    herramientas: list[dict[str, Any]]
    version: str = "2.0.0"
