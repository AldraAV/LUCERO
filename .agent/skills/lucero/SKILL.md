---
name: lucero
description: Guia maestra para LUCERO — servidor MCP de edicion OOXML a nivel de XML y generacion profesional de documentos Word (.docx), Excel (.xlsx) y PowerPoint (.pptx).
---

# LUCERO MCP

**Entorno virtual recomendado:** `.venv` con `uv` (Python 3.11+)
**Autor:** AldraAV
**Entrypoint MCP:** `python -m src.server` (comando instalado: `aldradoc`, pasara a `lucero` en v1.1.0)
**Skill oficial en el repositorio:** [`.agent/skills/lucero/SKILL.md`](SKILL.md)

## Documentacion Normativa y Enlaces Relativos
- **Normas de Formato APA 7ma:** [`APA_7_RULES.md`](../../../APA_7_RULES.md)
- **Guia de Redaccion Academica y Antipatrones de IA:** [`docs/GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md`](../../../docs/GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md)
- **Resolucion de Errores y Diagnostico:** [`RESOLUCION_ERRORES.md`](../../../RESOLUCION_ERRORES.md)
- **Catalogo de Esquemas de Herramientas:** [`docs/herramientas/indice.json`](../../../docs/herramientas/indice.json)

## Que es LUCERO

Servidor MCP de alto nivel con **61 herramientas activas** agrupadas en 5 capas (TIERS) para inspeccion, edicion OOXML sin perdida de formato, generacion academica APA 7, tablas y hojas de calculo Excel, presentaciones PowerPoint y analisis documental.

## Reglas de Oro

### 1. `stdout` esta PROHIBIDO
El protocolo MCP usa `stdout` exclusivamente para JSON-RPC. Nunca agregues `print()` al codigo fuente de LUCERO. Usa siempre el logger interno configurado hacia `stderr`.

### 2. El Fenomeno del "Logo Aplastado"
Cuando reemplazas una imagen, solo se sustituyen los **pixeles**. Para ajustar dimensiones deformadas, edita inmediatamente despues las propiedades de estilo sobre el XPath de la imagen para redefinir `cx` y `cy`.

### 3. Encabezados vs Cuerpo del Documento
La inspeccion de imagenes por defecto escanea `document.xml`. Para imagenes institucionales ubicadas en `word/header1.xml`, utiliza `zip_target` directo (ej. `zip_target="word/media/image3.jpeg"`).

### 4. XPath: Usa Absolutos o por Texto
- Evitar: `//w:p[2]` (puede ser ambiguo).
- Preferir: `(//w:body//w:p)[2]` o `//w:t[contains(text(), "Conclusiones")]`.

### 5. Vinculo Normativo (APA 7ma Edicion)
Todo formato OOXML, inyeccion de tablas, jerarquias de titulos, figuras y tipografia orquestado a traves de LUCERO debe someterse a [`APA_7_RULES.md`](../../../APA_7_RULES.md).

### 6. Calidad Academica y Prevencion de Antipatrones de IA
En documentos academicos, protocolos de investigacion y tesis tecnicas, aplica el protocolo de [`docs/GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md`](../../../docs/GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md):
- Evitar abuso de vinetas en prosa argumentativa.
- Cero adjetivos hiperbolicos vacios (*AI-Puffery*).
- Tablas abiertas APA 7 (3 lineas horizontales maestras; sin mallas verticales cerradas).

---

## Capas (TIERS) de Herramientas MCP

Consulta el indice autogenerado en [`docs/herramientas/indice.json`](../../../docs/herramientas/indice.json) para ver las firmas actualizadas de todas las herramientas disponibles:

- **TIER 1 — Lectura e Inspeccion:** inspeccion de arbol XML, imagenes, lectura/navegacion por rangos, busqueda acotada y hojas/celdas Excel.
- **TIER 2 — Edicion OOXML de Precision:** reemplazo de texto, lotes atomicos, gestion atomica de bloques y tablas, edicion de estilos, diseno de secciones, reconstruccion de tabla de contenido, imagenes y celdas/tablas Excel.
- **TIER 3 — Generacion y Normalizacion Academica:** inyeccion de estructuras APA 7, tablas APA 7, bloques estructurados, normalizacion de evidencias academicas y escritura desde Markdown.
- **TIER 4 — Conversion, Ensamblado y Cifrado:** ensamblado de documento maestro, exportacion a Markdown, transformacion de formatos y cifrado AES-256.
- **TIER 5 — Analisis Documental y Suite PowerPoint:** resumenes, verificacion de completitud, deteccion de conflictos, comparacion documental y herramientas PPTX/SVG/LaTeX.

---

## Regla de Cero Asunciones (Pre-Flight Audit)
Antes de ejecutar cualquier operacion de escritura sobre un DOCX o XLSX, audita primero la estructura real (XPath, estilos `w:pStyle`, tablas `//w:tbl` o celdas con formulas) para prevenir corrupcion de formato y perdida accidental de datos.

## Regla Anti-Scripts Paliativos
Si una manipulacion estructural excede las herramientas MCP expuestas, extiende el motor y expone la nueva herramienta en el servidor MCP en lugar de crear scripts desechables fuera del protocolo.

## Resolucion de Errores
Ante fallas criticas o refactorizaciones profundas del servidor MCP, sigue el protocolo documentado en [`RESOLUCION_ERRORES.md`](../../../RESOLUCION_ERRORES.md).
