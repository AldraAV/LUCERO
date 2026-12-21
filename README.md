# LUCERO

[English](README.en.md) | **Español**

[![CI de Calidad y Pruebas](https://github.com/AldraAV/LUCERO/actions/workflows/ci.yml/badge.svg)](https://github.com/AldraAV/LUCERO/actions/workflows/ci.yml)

Servidor MCP para editar documentos Word (`.docx`), Excel (`.xlsx`) y PowerPoint (`.pptx`) a nivel de XML (OOXML, ECMA-376). Un agente puede cambiar una palabra, una celda, una tabla o una imagen sin regenerar el archivo, conservando el formato original.

## Qué hace diferente a LUCERO

| | Editores comunes | LUCERO |
| --- | --- | --- |
| Localizar texto | Busca en texto plano | XPath exacto sobre los nodos `<w:t>` |
| Cambiar una palabra | Regenera el párrafo completo | Modifica solo el nodo objetivo |
| Texto partido en varios runs | Puede fallar sin avisar | Los une automáticamente |
| Formato tras editar | Puede perder negritas, colores o estilos | Se conserva |
| Reempaquetado | Riesgo de corromper el ZIP | Respeta `[Content_Types].xml`, relaciones e imágenes |
| Fórmulas en Excel | Pueden sobrescribirse | Se preservan al editar celdas vecinas |
| Operación local | Envía texto a APIs externas sin aviso | 100% local por defecto; utilidades con API externa desactivadas salvo autorización explícita |

## Instalación

Requiere Python 3.11 o superior. Se recomienda [`uv`](https://docs.astral.sh/uv/).

```bash
git clone --recurse-submodules https://github.com/AldraAV/LUCERO.git
cd LUCERO

# Si clonaste sin submódulos:
git submodule update --init --recursive

# Con uv (recomendado)
uv sync --extra dev

# O con pip en un entorno virtual aislado
pip install -e ".[dev]"
```

El submódulo `ppt_master_integration` (proyecto de terceros: [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)) lo usan las herramientas de compilación SVG/LaTeX de PowerPoint. Revisa su licencia antes de redistribuir.

## Ejecución

```bash
# Servidor por stdio
uv run python -m lucero.servidor

# O con el comando instalado
uv run lucero
```

### Configuración en Claude Desktop / Clientes MCP

Agrega esto a tu configuración MCP (`claude_desktop_config.json` o equivalente) ajustando `cwd` a la ruta donde clonaste el repositorio:

```json
{
  "mcpServers": {
    "lucero": {
      "command": "lucero",
      "cwd": "/ruta/a/LUCERO"
    }
  }
}
```

O ejecutando el módulo directamente con Python del entorno virtual:

```json
{
  "mcpServers": {
    "lucero": {
      "command": "python",
      "args": ["-m", "lucero.servidor"],
      "cwd": "/ruta/a/LUCERO"
    }
  }
}
```

> **Migración a v2.0.0:** LUCERO expone únicamente las **61 herramientas en español** con parámetros en español y el comando CLI `lucero`. Si vienes de `1.x`, consulta la tabla completa de equivalencias en [`docs/MIGRACION_2_0.md`](docs/MIGRACION_2_0.md).

## Herramientas (61 principales)

El catálogo completo con firmas y esquemas JSON autogenerados vive en [`docs/herramientas/indice.json`](docs/herramientas/indice.json).

### Word (`.docx`)

| Herramienta | Función |
| --- | --- |
| `inspeccionar_arbol_xml` | Mapa del documento: párrafos, estilos, runs, formato y XPath de cada nodo |
| `ejecutar_xpath` | Ejecuta XPath 1.0 sobre cualquier XML del paquete |
| `reemplazar_texto` | Reemplaza texto tocando solo el contenido de `<w:t>` |
| `reemplazar_texto_lote` | Aplica varios reemplazos e inserciones en una transacción atómica |
| `insertar_parrafo_clonado` | Inserta un párrafo copiando el formato de otro |
| `insertar_bloques` | Inserta bloques estructurados (títulos, párrafos, viñetas, referencias) en lote |
| `gestionar_bloques` | Mueve, elimina por ocurrencia o limpia párrafos vacíos de forma atómica |
| `insertar_tabla_apa` | Inserta tablas nativas APA 7 (tres líneas horizontales, sin mallas verticales) |
| `gestionar_tablas` | Edita celdas, filas, columnas, encabezados o reemplaza tablas existentes de forma atómica |
| `editar_titulos` | Renombra títulos del cuerpo y los normaliza a `Heading1`/`Heading2` sin tocar el índice |
| `editar_estilo`, `normalizar_estilos_lote`, `editar_diseno_seccion` | Modifican estilos puntuales, en lote y diseño de página |
| `inyectar_estructura_apa`, `listar_plantillas_apa` | Inyectan bloques APA 7 nativos (`heading1`–`heading5`, `body_paragraph`, `figure_label`, `figure_note`, `reference`) |
| `inyectar_tabla_contenido`, `reconstruir_indice` | Inyectan el campo TOC y reconstruyen sus entradas cacheadas desde títulos reales |
| `inspeccionar_imagenes`, `reemplazar_imagen`, `inyectar_imagen` | Inspeccionan, sustituyen e inyectan imágenes preservando relaciones (`rId`) |
| `normalizar_evidencia_academica` | Normaliza portada, índice con tabuladores punteados y estilos APA 7 |
| `ensamblar_documento_maestro`, `exportar_a_markdown`, `confirmar_cambios` | Ensamblan documentos, exportan a Markdown y reempaquetan el `.docx` con respaldo |

### Excel (`.xlsx`, `.xlsm`)

| Herramienta | Función |
| --- | --- |
| `inspeccionar_hojas_excel` | Hojas, dimensiones, rangos combinados y tablas |
| `inspeccionar_celdas_excel` | Valor, valor calculado (`data_only`), fórmula y estilo de un rango |
| `reemplazar_celda_excel` | Modifica una celda conservando bordes, fuente y alineación |
| `inyectar_tabla_excel` | Inyecta una tabla estructurada con autoajuste de anchos y estilo opcional |
| `buscar_reemplazar_excel` | Busca y reemplaza en una o todas las hojas sin tocar fórmulas |

### PowerPoint (`.pptx`)

| Herramienta | Función |
| --- | --- |
| `pptx_inspeccionar_diapositivas` | Diapositivas, formas, textos, tablas y notas, con paginación |
| `pptx_reemplazar_texto` | Reemplaza texto conservando tipografía y formato |
| `pptx_inyectar_imagen` | Inserta imágenes con posición exacta |
| `pptx_renderizar_latex` | Renderiza fórmulas LaTeX a PNG con fondo transparente |
| `pptx_compilar_desde_svg` | Convierte diseños SVG en formas editables de PowerPoint |
| `pptx_a_markdown`, `pptx_a_svg` | Extrae la presentación a Markdown o SVG |

### Lectura, navegación y análisis documental

`leer_documento`, `escribir_documento`, `transformar_documento`, `cifrar_documento`, `obtener_esquema_documento`, `buscar_en_documento`, `comparar_documentos`, `extraer_selectivo`, `detectar_conflictos`, `fusion_inteligente`, `validar_estructura`, `puntuar_calidad_ocr`, `referencia_cruzada`, `verificar_completitud`, `procesar_lote`, `seguimiento_versiones`, `crear_indice`, `extraer_relaciones`, `extraer_linea_tiempo`, `generar_resumen`, `generar_pares_pregunta_respuesta`, `generar_rubrica`, `generar_acciones`, `crear_lista_verificacion`, `crear_resumen_ejecutivo`.

> **Privacidad en utilidades con API externa:** `lucero/humanizador.py` está desactivado por defecto. Para habilitarlo conscientemente requiere `LUCERO_PERMITIR_API_EXTERNA=1` y `GEMINI_API_KEY` (enviada exclusivamente por cabecera HTTP `x-goog-api-key`).

## Flujo recomendado

```
1. inspeccionar_arbol_xml  Conocer la estructura real antes de editar
2. reemplazar_texto        Corregir texto sin tocar el formato
3. inyectar_estructura_apa Insertar bloques académicos donde haga falta
4. confirmar_cambios       Un solo guardado limpio al final
```

Para Excel, inspecciona primero (`inspeccionar_hojas_excel`, `inspeccionar_celdas_excel`), confirma qué celdas contienen fórmulas y después edita con `reemplazar_celda_excel` o `inyectar_tabla_excel`.

## Estructura del proyecto

```
LUCERO/
├── lucero/
│   ├── servidor.py               Servidor FastMCP y registro de herramientas
│   ├── motor_docx.py             Motor para Word: XPath + lxml
│   ├── motor_xlsx.py             Motor unificado para Excel
│   ├── motor_pptx.py             Motor para PowerPoint
│   ├── plantillas_apa.py         Plantillas OOXML de APA 7
│   ├── normalizador_academico.py Normalización institucional y APA 7
│   ├── navegador_documentos.py   Exploración por esquema, rangos y búsqueda
│   ├── optimizador_tokens.py     Serialización compacta, paginación y diffs
│   ├── humanizador.py            Utilidad opcional de humanización (off por defecto)
│   ├── herramientas_elite.py     Análisis documental asistido
│   ├── documentos_mcp/           Submódulo de lectura, escritura, transformación y cifrado
│   │   ├── api/principal.py      Aplicación FastAPI
│   │   ├── api/rutas/ejecutar.py Ruta HTTP de ejecución
│   │   ├── nucleo/               Ejecutor y registro base de herramientas
│   │   ├── integraciones/        Cifrado AES-256-GCM (`cifrado.py`)
│   │   └── herramientas/         Herramientas internas de lectura, escritura, transformación y cifrado
│   └── utilidades.py             Namespaces ECMA-376, validadores y logger a stderr
├── tests/                        Pruebas unitarias, E2E y guardias de calidad (100% sintéticas)
├── docs/
│   ├── herramientas/             Esquemas JSON autogenerados e índice maestro (61 herramientas)
│   ├── MIGRACION_2_0.md          Guía de migración 1.x → 2.0.0
│   └── GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md
├── scripts/
│   └── exportar_herramientas.py  Generador y verificador de esquemas para CI
├── .github/workflows/ci.yml      Pipeline CI en Ubuntu y Windows (Ruff, Mypy, Pytest, Build)
├── .agent/skills/lucero/         Skill oficial para agentes
├── APA_7_RULES.md
├── RESOLUCION_ERRORES.md
├── instrucciones.md
└── CHANGELOG.md
```

## Pruebas y verificación local

Todas las pruebas generan documentos sintéticos en memoria/temporales y corren en cualquier máquina sin archivos externos:

```bash
uv run ruff check lucero tests scripts/exportar_herramientas.py
uv run mypy lucero
uv run python scripts/exportar_herramientas.py --verificar
uv run pytest -v
```

## Documentación adicional

- [`APA_7_RULES.md`](APA_7_RULES.md): reglas de formato APA 7 adaptadas a OOXML
- [`docs/GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md`](docs/GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md): guía de redacción académica
- [`RESOLUCION_ERRORES.md`](RESOLUCION_ERRORES.md): protocolo de diagnóstico del servidor
- [`instrucciones.md`](instrucciones.md): instrucciones de uso para agentes
- [`docs/MIGRACION_2_0.md`](docs/MIGRACION_2_0.md): guía de migración de `1.x` a `2.0.0` (herramientas, parámetros y módulos)
- [`CHANGELOG.md`](CHANGELOG.md): historial de versiones y notas de lanzamiento v2.0.0

## Licencia

MIT.
