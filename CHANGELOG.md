# Historial de cambios (CHANGELOG)

## [2.0.0] — 2026-12-20

### Cambios incompatibles
- **Parametros de herramientas en espanol:** los 94 parametros heredados en ingles de las 61 herramientas MCP fueron renombrados a `snake_case` en espanol (`ruta_docx`, `ruta_salida`, `nombre_hoja`, `rango_celdas`, `simulacion`, etc.). Consulta la tabla completa en [`docs/MIGRACION_2_0.md`](docs/MIGRACION_2_0.md).
- **Retiro de los 51 alias `[OBSOLETO]`:** eliminados `ALIAS_HERRAMIENTAS_OBSOLETAS`, `_registrar_alias_compatibilidad`, `LUCERO_SIN_ALIAS_LEGADOS` y `docs/herramientas/alias_obsoletos.json`. El servidor expone exactamente **61 herramientas** en espanol.
- **Retiro del comando `aldradoc`:** el unico punto de entrada CLI es `lucero` (`lucero.servidor:ejecutar_servidor`).
- **Renombre de modulos internos en `lucero/documentos_mcp/`:** `api/main.py` -> `api/principal.py`, `api/routes/execute.py` -> `api/rutas/ejecutar.py`, `core/executor.py` -> `nucleo/ejecutor.py`, `core/tools.py` -> `nucleo/registro_herramientas.py` e `integrations/encryption.py` -> `integraciones/cifrado.py`.
- **Renombre de clases, funciones y registros internos:** `MotorDocx`, `MotorXlsx`, `MotorPptx`, `EjecutorHerramientas`, `HerramientaBase`, `CifradorAES256`, `obtener_registro`, `CATALOGO_PLANTILLAS` y eventos de log estructurado completamente en espanol.

### Documentacion y calidad
- Agregada guia de migracion completa [`docs/MIGRACION_2_0.md`](docs/MIGRACION_2_0.md) e inventario [`docs/INVENTARIO_INGLES.md`](docs/INVENTARIO_INGLES.md).
- Esquemas JSON en `docs/herramientas/` regenerados y verificados en CI para las 61 herramientas sin alias legados.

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
