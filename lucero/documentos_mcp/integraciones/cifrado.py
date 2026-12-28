"""Cifrado AES-256-GCM con derivacion de clave PBKDF2."""

import os
from pathlib import Path

import structlog
from Crypto.Cipher import AES
from Crypto.Hash import SHA256
from Crypto.Protocol.KDF import PBKDF2
from Crypto.Random import get_random_bytes

registro = structlog.get_logger()


class CifradorAES256:
    """Cifrado AES-256-GCM con derivacion de clave PBKDF2."""

    TAMANO_SAL = 16
    TAMANO_IV = 12  # Vector de inicializacion GCM
    TAMANO_ETIQUETA = 16
    TAMANO_CLAVE = 32  # 256 bits
    ITERACIONES = 100_000  # PBKDF2
    TAMANO_BLOQUE = 8192

    async def cifrar_archivo(
        self,
        ruta_archivo: str,
        contrasena: str,
        ruta_salida: str | None = None,
    ) -> str:
        """Cifra un archivo con AES-256-GCM."""
        archivo_entrada = Path(ruta_archivo)
        if not archivo_entrada.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {ruta_archivo}")

        if not ruta_salida:
            ruta_salida = str(archivo_entrada.with_suffix(archivo_entrada.suffix + ".enc"))

        archivo_salida = Path(ruta_salida)
        archivo_salida.parent.mkdir(parents=True, exist_ok=True)

        try:
            sal = get_random_bytes(self.TAMANO_SAL)
            clave = PBKDF2(
                contrasena,
                sal,
                dkLen=self.TAMANO_CLAVE,
                count=self.ITERACIONES,
                hmac_hash_module=SHA256,
            )

            cifrador = AES.new(clave, AES.MODE_GCM)
            iv = cifrador.nonce

            with open(archivo_entrada, "rb") as entrada, open(archivo_salida, "wb") as salida:
                salida.write(sal)
                salida.write(iv)

                while bloque := entrada.read(self.TAMANO_BLOQUE):
                    texto_cifrado = cifrador.encrypt(bloque)
                    salida.write(texto_cifrado)

                etiqueta = cifrador.digest()
                salida.write(etiqueta)

            registro.info(
                "archivo_cifrado",
                entrada=str(archivo_entrada),
                salida=str(archivo_salida),
                tamano_bytes=archivo_entrada.stat().st_size,
            )

            return str(archivo_salida)

        except Exception:
            if archivo_salida.exists():
                archivo_salida.unlink()
            raise

    async def descifrar_archivo(
        self,
        ruta_cifrada: str,
        contrasena: str,
        ruta_salida: str | None = None,
    ) -> str:
        """Descifra un archivo protegido con AES-256-GCM."""
        archivo_cifrado = Path(ruta_cifrada)
        if not archivo_cifrado.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {ruta_cifrada}")

        if not ruta_salida:
            ruta_salida = str(archivo_cifrado.with_suffix(""))

        archivo_salida = Path(ruta_salida)

        try:
            with open(archivo_cifrado, "rb") as archivo:
                sal = archivo.read(self.TAMANO_SAL)
                iv = archivo.read(self.TAMANO_IV)

                clave = PBKDF2(
                    contrasena,
                    sal,
                    dkLen=self.TAMANO_CLAVE,
                    count=self.ITERACIONES,
                    hmac_hash_module=SHA256,
                )

                cifrador = AES.new(clave, AES.MODE_GCM, nonce=iv)

                texto_cifrado = archivo.read()[: -self.TAMANO_ETIQUETA]
                archivo.seek(-self.TAMANO_ETIQUETA, os.SEEK_END)
                etiqueta = archivo.read(self.TAMANO_ETIQUETA)

                texto_plano = cifrador.decrypt(texto_cifrado)
                cifrador.verify(etiqueta)

            with open(archivo_salida, "wb") as archivo:
                archivo.write(texto_plano)

            registro.info(
                "archivo_descifrado",
                entrada=str(archivo_cifrado),
                salida=str(archivo_salida),
            )
            return str(archivo_salida)

        except ValueError as error:
            registro.error("error_autenticacion_descifrado", error=str(error))
            raise ValueError(
                "Error al descifrar: contrasena invalida o archivo danado"
            ) from error
