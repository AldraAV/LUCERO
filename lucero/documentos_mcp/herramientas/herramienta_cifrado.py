"""Herramienta interna de cifrado AES-256-GCM."""

from pathlib import Path
from typing import Any

import structlog

from ..integraciones.cifrado import CifradorAES256
from ..nucleo.registro_herramientas import HerramientaBase

registro = structlog.get_logger()


class HerramientaCifrado(HerramientaBase):
    def __init__(self) -> None:
        super().__init__(
            nombre="cifrado",
            descripcion="Cifra documentos con AES-256-GCM y derivacion PBKDF2",
        )
        self.cifrador = CifradorAES256()

    async def ejecutar(self, parametros: dict[str, Any]) -> dict[str, Any]:
        ruta_cruda = parametros.get("ruta_archivo") or parametros.get("file_path")
        contrasena_cruda = parametros.get("contrasena") or parametros.get("password")
        ruta_salida = parametros.get("ruta_salida") or parametros.get("output_path")
        if not isinstance(ruta_cruda, str) or not ruta_cruda.strip():
            return {"success": False, "error": "Parametro requerido faltante: ruta_archivo"}
        if not isinstance(contrasena_cruda, str) or not contrasena_cruda:
            return {"success": False, "error": "Parametro requerido faltante: contrasena"}
        ruta_archivo: str = ruta_cruda
        contrasena: str = contrasena_cruda

        try:
            ruta_cifrada = await self.cifrador.cifrar_archivo(
                ruta_archivo=ruta_archivo,
                contrasena=contrasena,
                ruta_salida=ruta_salida,
            )

            return {
                "success": True,
                "data": {
                    "encrypted_path": ruta_cifrada,
                    "algorithm": "AES-256-GCM",
                    "key_derivation": "PBKDF2",
                    "original_size": Path(ruta_archivo).stat().st_size,
                    "encrypted_size": Path(ruta_cifrada).stat().st_size,
                },
            }

        except Exception as error:
            registro.error("error_cifrado", error=str(error))
            return {"success": False, "error": str(error)}
