"""
utilidades.py — Utilidades transversales: espacios de nombres ECMA-376, registro y tipos comunes.
"""

from __future__ import annotations

import logging
import sys
from pathlib import Path
from typing import Any

import yaml

# ─────────────────────────────────────────────────────────────────────────────
# ESPACIOS DE NOMBRES COMPLETOS DE OFFICE OPEN XML (ECMA-376)
# ─────────────────────────────────────────────────────────────────────────────
NS: dict[str, str] = {
    "w":   "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "r":   "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a":   "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc":  "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "ct":  "http://schemas.openxmlformats.org/package/2006/content-types",
    "cp":  "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "v":   "urn:schemas-microsoft-com:vml",
    "wp":  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "s":   "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
}

NS_INV: dict[str, str] = {v: k for k, v in NS.items()}


def qn(prefijo: str, local: str) -> str:
    """Retorna el nombre calificado en notacion Clark: {uri}local."""
    return f"{{{NS[prefijo]}}}{local}"


FORMATO_REGISTRO = "%(asctime)s  %(levelname)-8s  [%(name)s]  %(message)s"


def obtener_registro(nombre: str = "lucero") -> logging.Logger:
    """Retorna un logger configurado con salida a stderr para no romper MCP."""
    registro = logging.getLogger(nombre)
    if registro.handlers:
        return registro

    registro.setLevel(logging.DEBUG)
    manejador = logging.StreamHandler(sys.stderr)
    manejador.setFormatter(logging.Formatter(FORMATO_REGISTRO, datefmt="%H:%M:%S"))
    registro.addHandler(manejador)
    registro.propagate = False
    return registro


DiccionarioJson = dict[str, Any]


def etiqueta_local(etiqueta: str) -> str:
    """Extrae el nombre local de una etiqueta en notacion Clark: '{uri}local' -> 'local'."""
    return etiqueta.split("}")[-1] if "}" in etiqueta else etiqueta


def prefijo_etiqueta(etiqueta: str) -> str:
    """Extrae el URI y lo convierte en prefijo legible usando NS_INV."""
    if "}" in etiqueta:
        uri = etiqueta.split("}")[0][1:]
        return NS_INV.get(uri, uri[:20])
    return ""


def etiqueta_legible(etiqueta: str) -> str:
    """Retorna 'w:p', 'w:r', etc. desde una etiqueta en notacion Clark."""
    prefijo = prefijo_etiqueta(etiqueta)
    local = etiqueta_local(etiqueta)
    return f"{prefijo}:{local}" if prefijo else local


def validar_docx(ruta: Path) -> None:
    """Lanza ValueError si el archivo no existe o no es un DOCX valido."""
    if not ruta.exists():
        raise ValueError(f"Archivo no encontrado: {ruta}")
    if ruta.suffix.lower() != ".docx":
        raise ValueError(f"No es un archivo .docx: {ruta}")


def validar_xlsx(ruta: Path) -> None:
    """Lanza ValueError si el archivo no existe o no es un Excel valido (.xlsx/.xlsm)."""
    if not ruta.exists():
        raise ValueError(f"Archivo no encontrado: {ruta}")
    if ruta.suffix.lower() not in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        raise ValueError(f"No es un archivo Excel valido (.xlsx/.xlsm): {ruta}")


def exportar_toon(datos: dict | list) -> str:
    """
    Exporta datos en formato hibrido YAML+TOON para maxima eficiencia de tokens en LLMs.
    """
    if isinstance(datos, list):
        if not datos:
            return ""
        if isinstance(datos[0], dict):
            salida = ["# TOON format\n"]
            claves = list(datos[0].keys())
            for elemento in datos:
                salida.append(f"## {claves[0]}: {elemento.get(claves[0], 'N/A')}\n")
                for clave in claves[1:]:
                    salida.append(f"{clave}: {elemento.get(clave)}\n")
                salida.append("\n")
            return "".join(salida)
        return yaml.dump(datos, sort_keys=False, allow_unicode=True)

    if isinstance(datos, dict):
        metadatos = {}
        bloques_toon = []

        for clave, valor in datos.items():
            if isinstance(valor, list) and len(valor) > 0 and isinstance(valor[0], dict):
                bloques_toon.append((clave, valor))
            else:
                metadatos[clave] = valor

        salida = []
        if metadatos:
            salida.append("---")
            salida.append(yaml.dump(metadatos, sort_keys=False, allow_unicode=True).strip())
            salida.append("---")

        for clave, valor in bloques_toon:
            salida.append(f"\n# TOON format: {clave}\n")
            claves = list(valor[0].keys())
            for elemento in valor:
                salida.append(f"## {claves[0]}: {elemento.get(claves[0], 'N/A')}\n")
                for subclave in claves[1:]:
                    salida.append(f"{subclave}: {elemento.get(subclave)}\n")
                salida.append("\n")

        return "\n".join(salida)

    return str(datos)
