"""
Exporta automaticamente los esquemas JSON de las herramientas principales registradas
en el servidor MCP de LUCERO hacia `docs/herramientas/`, junto con el indice maestro
y el mapa de alias obsoletos de compatibilidad.

Uso:
    uv run python scripts/exportar_herramientas.py
    uv run python scripts/exportar_herramientas.py --verificar
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

RAIZ_PROYECTO = Path(__file__).resolve().parent.parent
if str(RAIZ_PROYECTO) not in sys.path:
    sys.path.insert(0, str(RAIZ_PROYECTO))


def cargar_servidor_mcp() -> tuple[Any, dict[str, tuple[str, Any]]]:
    """Importa el objeto FastMCP activo y el mapa de alias obsoletos."""
    from lucero.servidor import ALIAS_HERRAMIENTAS_OBSOLETAS, mcp

    return mcp, ALIAS_HERRAMIENTAS_OBSOLETAS


def construir_esquemas() -> tuple[dict[str, dict[str, Any]], dict[str, str]]:
    """
    Extrae de forma determinista el esquema de cada herramienta principal registrada
    y el mapa de alias obsoletos (`viejo -> nuevo`).
    """
    servidor, mapa_alias = cargar_servidor_mcp()
    herramientas = servidor._tool_manager._tools  # noqa: SLF001
    esquemas_principales: dict[str, dict[str, Any]] = {}

    for nombre in sorted(herramientas.keys()):
        if nombre in mapa_alias:
            continue
        herramienta = herramientas[nombre]
        esquemas_principales[nombre] = {
            "name": herramienta.name,
            "description": (herramienta.description or "").strip(),
            "parameters": herramienta.parameters,
        }

    alias_planos = {
        legado: nuevo for legado, (nuevo, _fn) in sorted(mapa_alias.items())
    }
    return esquemas_principales, alias_planos


def serializar_json(datos: Any) -> str:
    """Serializa JSON estable y reproducible con salto de linea final."""
    return json.dumps(datos, ensure_ascii=False, indent=2, sort_keys=True) + "\n"


def construir_indice(
    esquemas: dict[str, dict[str, Any]],
    alias_planos: dict[str, str],
) -> dict[str, Any]:
    """Construye el indice maestro de herramientas disponibles."""
    entradas = []
    alias_por_nuevo: dict[str, list[str]] = {}
    for legado, nuevo in alias_planos.items():
        alias_por_nuevo.setdefault(nuevo, []).append(legado)

    for nombre, datos in esquemas.items():
        primera_linea = ""
        for linea in datos["description"].splitlines():
            limpia = linea.strip()
            if limpia:
                primera_linea = limpia
                break
        entrada: dict[str, Any] = {
            "nombre": nombre,
            "archivo": f"{nombre}.json",
            "resumen": primera_linea,
        }
        if nombre in alias_por_nuevo:
            entrada["alias_obsoletos"] = sorted(alias_por_nuevo[nombre])
        entradas.append(entrada)

    return {
        "total_principales": len(entradas),
        "total_alias_obsoletos": len(alias_planos),
        "herramientas": entradas,
    }


def exportar_esquemas(directorio_salida: Path, solo_verificar: bool = False) -> int:
    """
    Exporta todos los esquemas JSON en `directorio_salida`.
    Si `solo_verificar=True`, compara contra el disco y retorna 1 si hay desfase.
    """
    esquemas, alias_planos = construir_esquemas()
    indice = construir_indice(esquemas, alias_planos)

    esperados: dict[str, str] = {
        f"{nombre}.json": serializar_json(datos)
        for nombre, datos in esquemas.items()
    }
    esperados["indice.json"] = serializar_json(indice)
    esperados["alias_obsoletos.json"] = serializar_json(
        {
            "nota": "Alias de compatibilidad registrados en v1.1.0; se retiraran en v2.0.0.",
            "total": len(alias_planos),
            "alias": alias_planos,
        }
    )

    if solo_verificar:
        if not directorio_salida.exists():
            sys.stderr.write(
                f"ERROR: no existe {directorio_salida}. Ejecuta scripts/exportar_herramientas.py.\n"
            )
            return 1

        actuales = {p.name: p.read_text(encoding="utf-8") for p in directorio_salida.glob("*.json")}
        faltantes = sorted(set(esperados) - set(actuales))
        sobrantes = sorted(set(actuales) - set(esperados))
        desactualizados = sorted(
            nombre
            for nombre in (set(esperados) & set(actuales))
            if actuales[nombre].replace("\r\n", "\n") != esperados[nombre]
        )

        if faltantes or sobrantes or desactualizados:
            sys.stderr.write("ERROR: docs/herramientas/ esta desincronizado con el servidor MCP.\n")
            if faltantes:
                sys.stderr.write(f"  Faltantes ({len(faltantes)}): {faltantes[:10]}\n")
            if sobrantes:
                sys.stderr.write(f"  Sobrantes ({len(sobrantes)}): {sobrantes[:10]}\n")
            if desactualizados:
                sys.stderr.write(f"  Desactualizados ({len(desactualizados)}): {desactualizados[:10]}\n")
            sys.stderr.write("Ejecuta: uv run python scripts/exportar_herramientas.py\n")
            return 1

        sys.stdout.write(
            f"OK: {len(esquemas)} herramientas principales + {len(alias_planos)} alias sincronizados en {directorio_salida}\n"
        )
        return 0

    directorio_salida.mkdir(parents=True, exist_ok=True)
    for archivo_viejo in directorio_salida.glob("*.json"):
        if archivo_viejo.name not in esperados:
            archivo_viejo.unlink()

    for nombre_archivo, contenido in esperados.items():
        (directorio_salida / nombre_archivo).write_text(contenido, encoding="utf-8", newline="\n")

    sys.stdout.write(
        f"Exportadas {len(esquemas)} herramientas principales + indice.json + alias_obsoletos.json en {directorio_salida}\n"
    )
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Exporta o verifica los esquemas JSON de herramientas MCP de LUCERO."
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=RAIZ_PROYECTO / "docs" / "herramientas",
        help="Directorio donde guardar los esquemas JSON.",
    )
    parser.add_argument(
        "--verificar",
        action="store_true",
        help="Verifica sincronizacion sin modificar archivos (exit code 1 si hay diferencias).",
    )
    args = parser.parse_args()
    return exportar_esquemas(args.salida, solo_verificar=args.verificar)


if __name__ == "__main__":
    raise SystemExit(main())
