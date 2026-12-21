from pathlib import Path
from typing import Any

import structlog

from ..integraciones.cifrado import AES256Crypto
from ..nucleo.registro_herramientas import Tool

log = structlog.get_logger()

class EncryptTool(Tool):
    def __init__(self):
        super().__init__(
            name="encrypt_document",
            description="Encrypt documents with AES-256 and PBKDF2"
        )
        self.crypto = AES256Crypto()
    
    async def execute(self, params: dict[str, Any]) -> dict[str, Any]:
        file_path_raw = params.get("file_path")
        password_raw = params.get("password")
        output_path = params.get("output_path")
        if not isinstance(file_path_raw, str) or not file_path_raw.strip():
            return {"success": False, "error": "Parametro requerido faltante: file_path"}
        if not isinstance(password_raw, str) or not password_raw:
            return {"success": False, "error": "Parametro requerido faltante: password"}
        file_path: str = file_path_raw
        password: str = password_raw
        
        try:
            encrypted_path = await self.crypto.encrypt_file(
                file_path=file_path,
                password=password,
                output_path=output_path
            )
            
            return {
                "success": True,
                "data": {
                    "encrypted_path": encrypted_path,
                    "algorithm": "AES-256-GCM",
                    "key_derivation": "PBKDF2",
                    "original_size": Path(file_path).stat().st_size,
                    "encrypted_size": Path(encrypted_path).stat().st_size
                }
            }
        
        except Exception as e:
            log.error("encrypt_error", error=str(e))
            return {"success": False, "error": str(e)}
