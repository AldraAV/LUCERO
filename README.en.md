# LUCERO

**English** | [Español](README.md)

[![CI Quality & Tests](https://github.com/AldraAV/LUCERO/actions/workflows/ci.yml/badge.svg)](https://github.com/AldraAV/LUCERO/actions/workflows/ci.yml)

An MCP server that edits Word (`.docx`), Excel (`.xlsx`) and PowerPoint (`.pptx`) files at the XML level (OOXML, ECMA-376). An agent can change a word, a cell, a table or an image without regenerating the file, while preserving original formatting.

## What makes LUCERO different

| | Typical editors | LUCERO |
| --- | --- | --- |
| Locating text | Plain-text search | Exact XPath over `<w:t>` nodes |
| Changing one word | Regenerates the whole paragraph | Touches only the target node |
| Text split across runs | May fail silently | Merged automatically |
| Formatting after an edit | Can lose bold, color or styles | Preserved |
| Repackaging | Risk of corrupting the ZIP | Keeps `[Content_Types].xml`, relationships and images intact |
| Excel formulas | May be overwritten | Preserved when editing neighboring cells |
| Local-first operation | Sends text to external APIs silently | 100% local by default; external-API utilities require explicit opt-in |

## Installation

Requires Python 3.11 or later. [`uv`](https://docs.astral.sh/uv/) is recommended.

```bash
git clone --recurse-submodules https://github.com/AldraAV/LUCERO.git
cd LUCERO

# If you cloned without submodules:
git submodule update --init --recursive

# With uv (recommended)
uv sync --extra dev

# Or with pip inside an isolated virtual environment
pip install -e ".[dev]"
```

The `ppt_master_integration` submodule ([hugohe3/ppt-master](https://github.com/hugohe3/ppt-master), a third-party project) is used by PowerPoint SVG/LaTeX tools. Check its license before redistributing.

## Running

```bash
# stdio server
uv run python -m lucero.servidor

# Or with the installed command
uv run lucero
```

### Claude Desktop / MCP client configuration

Add this to `claude_desktop_config.json` and set `cwd` to the path where you cloned the repository:

```json
{
  "mcpServers": {
    "lucero": {
      "command": "lucero",
      "cwd": "/path/to/LUCERO"
    }
  }
}
```

Or run the module directly using Python from your virtual environment:

```json
{
  "mcpServers": {
    "lucero": {
      "command": "python",
      "args": ["-m", "lucero.servidor"],
      "cwd": "/path/to/LUCERO"
    }
  }
}
```

> **v2.0.0 migration:** LUCERO exposes strictly the **61 Spanish tools** with Spanish parameters and the `lucero` CLI command. If you are upgrading from `1.x`, see the full mapping table in [`docs/MIGRACION_2_0.md`](docs/MIGRACION_2_0.md).

## Tools (61 primary)

Full auto-generated JSON schemas and index live in [`docs/herramientas/indice.json`](docs/herramientas/indice.json).

- **Word (`.docx`):** `inspeccionar_arbol_xml`, `ejecutar_xpath`, `reemplazar_texto`, `reemplazar_texto_lote`, `insertar_parrafo_clonado`, `insertar_bloques`, `gestionar_bloques`, `insertar_tabla_apa`, `gestionar_tablas`, `editar_titulos`, `editar_estilo`, `normalizar_estilos_lote`, `editar_diseno_seccion`, `inyectar_estructura_apa`, `listar_plantillas_apa`, `inyectar_tabla_contenido`, `reconstruir_indice`, `inspeccionar_imagenes`, `reemplazar_imagen`, `inyectar_imagen`, `normalizar_evidencia_academica`, `ensamblar_documento_maestro`, `exportar_a_markdown`, `confirmar_cambios`.
- **Excel (`.xlsx`, `.xlsm`):** `inspeccionar_hojas_excel`, `inspeccionar_celdas_excel`, `reemplazar_celda_excel`, `inyectar_tabla_excel`, `buscar_reemplazar_excel`.
- **PowerPoint (`.pptx`):** `pptx_inspeccionar_diapositivas`, `pptx_reemplazar_texto`, `pptx_inyectar_imagen`, `pptx_renderizar_latex`, `pptx_compilar_desde_svg`, `pptx_a_markdown`, `pptx_a_svg`.
- **Document reading, navigation & analysis:** `leer_documento`, `escribir_documento`, `transformar_documento`, `cifrar_documento`, `obtener_esquema_documento`, `buscar_en_documento`, `comparar_documentos`, `extraer_selectivo`, `detectar_conflictos`, `fusion_inteligente`, `validar_estructura`, `puntuar_calidad_ocr`, `referencia_cruzada`, `verificar_completitud`, `procesar_lote`, `seguimiento_versiones`, `crear_indice`, `extraer_relaciones`, `extraer_linea_tiempo`, `generar_resumen`, `generar_pares_pregunta_respuesta`, `generar_rubrica`, `generar_acciones`, `crear_lista_verificacion`, `crear_resumen_ejecutivo`.

> **External API privacy:** `lucero/humanizador.py` is disabled by default. Enabling it requires `LUCERO_PERMITIR_API_EXTERNA=1` and `GEMINI_API_KEY` (passed strictly via HTTP header `x-goog-api-key`).

## Tests and local checks

All tests generate synthetic documents dynamically and run cleanly on Linux and Windows without external fixtures:

```bash
uv run ruff check lucero tests scripts/exportar_herramientas.py
uv run mypy lucero
uv run python scripts/exportar_herramientas.py --verificar
uv run pytest -v
```

## Additional documentation

These documents are written in Spanish:

- [`APA_7_RULES.md`](APA_7_RULES.md): APA 7 formatting rules adapted to OOXML
- [`docs/GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md`](docs/GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md): academic writing guide
- [`RESOLUCION_ERRORES.md`](RESOLUCION_ERRORES.md): server troubleshooting protocol
- [`instrucciones.md`](instrucciones.md): usage instructions for agents
- [`docs/MIGRACION_2_0.md`](docs/MIGRACION_2_0.md): migration guide from `1.x` to `2.0.0` (tools, parameters and modules)
- [`CHANGELOG.md`](CHANGELOG.md): release notes and v2.0.0 changelog

## License

MIT.
