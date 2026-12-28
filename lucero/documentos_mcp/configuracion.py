"""Configuracion general del submodulo documentos_mcp."""

from pathlib import Path

from pydantic_settings import BaseSettings


class Configuracion(BaseSettings):
    # Servidor
    HOST: str = "127.0.0.1"
    PORT: int = 8000
    DEBUG: bool = False

    # Seguridad
    API_KEY: str = "mcp-secret-key-12345"  # Sobrescribir mediante .env
    ENABLE_ENCRYPTION: bool = True
    ENCRYPTION_KEY: str = ""  # Se genera si queda vacia

    # Almacenamiento
    STORAGE_PATH: Path = Path("./storage")
    TEMP_PATH: Path = Path("/tmp/mcp-documents")
    MAX_FILE_SIZE: int = 100 * 1024 * 1024  # 100 MB

    # Funcionalidades
    ENABLE_CACHING: bool = True
    ENABLE_RAG_EMBEDDINGS: bool = True
    BATCH_SIZE: int = 5
    TIMEOUT_SECONDS: int = 30

    # Registro
    LOG_LEVEL: str = "INFO"
    LOG_FORMAT: str = "json"  # "json" o "text"

    class Config:
        env_file = ".env"
        env_file_encoding = "utf-8"


configuracion = Configuracion()
