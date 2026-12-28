"""
Pruebas de higiene estructural del repositorio LUCERO:
1. Regla permanente contra rutas absolutas de maquina en archivos rastreados.
2. Regla contra caracteres emoji en archivos de codigo fuente Python.
3. Pureza de stdout al importar el servidor MCP (proteccion del protocolo JSON-RPC).
4. Sincronizacion entre las herramientas registradas y `docs/herramientas/`.
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
from pathlib import Path

import pytest

RAIZ_REPO = Path(__file__).resolve().parent.parent

# Excepciones documentadas: submodulo de terceros y este archivo (contiene las regex de prueba)
PREFIJOS_EXCLUIDOS = (
    "ppt_master_integration",
    "graphify-out/",
)
ARCHIVOS_EXCLUIDOS = {
    "tests/test_sin_rutas_absolutas.py",
    "tests/prueba_sin_rutas_absolutas.py",
}
EXTENSIONES_TEXTO = {
    ".py",
    ".md",
    ".toml",
    ".json",
    ".yml",
    ".yaml",
    ".txt",
    ".cfg",
    ".ini",
    ".sh",
    ".ps1",
}

PATRON_RUTA_ABSOLUTA = re.compile(
    r"(?:"
    r"[A-Za-z]:\\Users\\"
    r"|[A-Za-z]:/Users/"
    r"|file:///[A-Za-z]:/"
    r"|(?<![A-Za-z0-9_])/Users/[A-Za-z0-9._-]+"
    r"|(?<![A-Za-z0-9_])/home/[A-Za-z0-9._-]+"
    r")"
)

PATRON_EMOJI = re.compile(
    "["
    "\U0001F300-\U0001FAFF"
    "\U00002600-\U000027BF"
    "\U0001F1E0-\U0001F1FF"
    "]"
)


def _listar_archivos_rastreados() -> list[Path]:
    """Devuelve archivos rastreados por git (o recorre el arbol si no hay .git)."""
    if (RAIZ_REPO / ".git").exists():
        res = subprocess.run(
            ["git", "ls-files", "-z"],
            cwd=str(RAIZ_REPO),
            capture_output=True,
            check=True,
        )
        rutas = [r for r in res.stdout.decode("utf-8", errors="replace").split("\0") if r]
        return [RAIZ_REPO / r for r in rutas if (RAIZ_REPO / r).is_file()]

    return [
        p
        for p in RAIZ_REPO.rglob("*")
        if p.is_file()
        and ".venv" not in p.parts
        and ".git" not in p.parts
        and "__pycache__" not in p.parts
    ]


def prueba_sin_rutas_absolutas_en_archivos_rastreados() -> None:
    """Falla si algun archivo rastreado contiene rutas locales de PC o links file:///."""
    hallazgos: list[str] = []

    for archivo in _listar_archivos_rastreados():
        rel = archivo.relative_to(RAIZ_REPO).as_posix()
        if rel in ARCHIVOS_EXCLUIDOS or rel.startswith(PREFIJOS_EXCLUIDOS):
            continue
        if archivo.suffix.lower() not in EXTENSIONES_TEXTO:
            continue

        contenido = archivo.read_text(encoding="utf-8", errors="ignore")
        for num_linea, linea in enumerate(contenido.splitlines(), start=1):
            coincidencia = PATRON_RUTA_ABSOLUTA.search(linea)
            if coincidencia:
                hallazgos.append(f"{rel}:{num_linea} -> {coincidencia.group(0)}")

    assert not hallazgos, (
        "Se encontraron rutas absolutas de maquina en archivos rastreados:\n"
        + "\n".join(hallazgos[:25])
    )


def prueba_sin_emojis_en_codigo_python() -> None:
    """Garantiza ausencia de emojis en archivos .py rastreados (compatibilidad Windows)."""
    hallazgos: list[str] = []

    for archivo in _listar_archivos_rastreados():
        rel = archivo.relative_to(RAIZ_REPO).as_posix()
        if rel in ARCHIVOS_EXCLUIDOS or rel.startswith(PREFIJOS_EXCLUIDOS):
            continue
        if archivo.suffix.lower() != ".py":
            continue

        contenido = archivo.read_text(encoding="utf-8", errors="ignore")
        for num_linea, linea in enumerate(contenido.splitlines(), start=1):
            coincidencia = PATRON_EMOJI.search(linea)
            if coincidencia:
                hallazgos.append(f"{rel}:{num_linea} -> U+{ord(coincidencia.group(0)):04X}")

    assert not hallazgos, (
        "Se encontraron emojis en codigo fuente Python:\n" + "\n".join(hallazgos[:25])
    )


def prueba_importar_servidor_mcp_no_contamina_stdout() -> None:
    """
    El protocolo MCP usa stdout exclusivamente para JSON-RPC.
    Importar el modulo del servidor no debe emitir ni un solo byte a stdout.
    """
    codigo = (
        "import importlib\n"
        "try:\n"
        "    importlib.import_module('lucero.servidor')\n"
        "except ModuleNotFoundError:\n"
        "    importlib.import_module('src.server')\n"
    )
    entorno = dict(os.environ)
    entorno["PYTHONPATH"] = str(RAIZ_REPO)
    entorno["PYTHONUTF8"] = "1"

    res = subprocess.run(
        [sys.executable, "-c", codigo],
        cwd=str(RAIZ_REPO),
        env=entorno,
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    assert res.returncode == 0, f"Fallo importando el servidor MCP:\n{res.stderr}"
    assert res.stdout == "", (
        f"El servidor MCP contamino stdout al importarse ({len(res.stdout)} bytes): "
        f"{res.stdout!r}"
    )


def prueba_esquemas_herramientas_sincronizados() -> None:
    """Valida que docs/herramientas/ coincida con las herramientas registradas en el servidor."""
    script = RAIZ_REPO / "scripts" / "exportar_herramientas.py"
    if not script.exists():
        pytest.skip("Script exportar_herramientas.py no disponible")

    res = subprocess.run(
        [sys.executable, str(script), "--verificar"],
        cwd=str(RAIZ_REPO),
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    assert res.returncode == 0, f"Esquemas desincronizados:\n{res.stderr}\n{res.stdout}"
