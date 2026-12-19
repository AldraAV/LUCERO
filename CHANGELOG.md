# Historial de cambios (CHANGELOG)

## [1.1.0] — 2026-12-19

### Seguridad y portabilidad (Prioridad 0)
- Fijado rango compatible `mcp[cli]>=1.0.0,<2` en `pyproject.toml` para evitar fallas en instalaciones limpias con `mcp 2.x`.
- Declaradas explicitamente las dependencias `requests` y `python-dotenv` y actualizado `uv.lock`.
- Blindado `lucero/humanizador.py`: eliminadas rutas absolutas de maquina, clave de Gemini movida a cabecera `x-goog-api-key` (nunca en URL) y desactivado por defecto salvo autorizacion explicita (`LUCERO_PERMITIR_API_EXTERNA=1`).
- Eliminados scripts escolares con rutas locales del historial rastreado y sustituido el fixture externo de pruebas por generacion determinista en memoria.

### Orden del repositorio, calidad y CI (Prioridad 1)
- Unificados `excel_surgeon.py` y `xlsx_surgeon.py` en un solo motor (`lucero/motor_xlsx.py`) con preservacion de estilos, soporte de valores calculados y tipografia del canon (Montserrat + Roboto).
- Eliminadas carpetas y documentos duplicados (`skills/`, copia raiz de `GUIA_REDACCION_ACADEMICA_Y_ANTIPATRONES_IA.md` y referencias redundantes); centralizados enlaces relativos.
- Reemplazados los 45 archivos `.json` sueltos de la raiz por generacion automatizada en `docs/herramientas/` mediante `scripts/exportar_herramientas.py` (con modo `--verificar` para CI).
- Activados `ruff` (`E`, `F`, `I`, `B`) y `mypy` sobre todo el paquete, corrigiendo defectos reales de firmas en `ensamblar_documento_maestro`, `exportar_a_markdown`, `generar_acciones`, ruta FastAPI y lectura de metadatos PDF nulos.
- Incorporado pipeline de GitHub Actions (`.github/workflows/ci.yml`) para ejecutar Ruff, Mypy, verificacion de esquemas, empaquetado wheel y pruebas en Ubuntu y Windows con Python 3.11 y `uv`.
- Agregadas pruebas de integracion para las 7 herramientas nuevas de tablas/bloques APA, guardia anti-rutas absolutas, cero emojis en Python y pureza `stdout` para JSON-RPC.

### Soberania en espanol y compatibilidad (Prioridad 2)
- Paquete renombrado de `src/` a `lucero/`, con modulos y pruebas en espanol (`servidor.py`, `motor_docx.py`, `motor_xlsx.py`, `motor_pptx.py`, `plantillas_apa.py`, `utilidades.py`, `documentos_mcp/`, `tests/prueba_*.py`).
- Nuevo comando de entrada `lucero` (`lucero.servidor:run`), conservando `aldradoc` como alias temporal.
- Migradas las 51 herramientas heredadas a nombres en `snake_case` en espanol (61 herramientas principales en total), manteniendo los nombres anteriores registrados como alias `[OBSOLETO]` durante v1.1.x (desactivables con `LUCERO_SIN_ALIAS_LEGADOS=1` y previstos para retiro en v2.0.0).
