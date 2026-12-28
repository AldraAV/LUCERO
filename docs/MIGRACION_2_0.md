# Guia de Migracion de LUCERO 1.x a 2.0.0

LUCERO **v2.0.0** completa la soberania linguistica del servidor MCP: todas las herramientas, sus parametros y los modulos internos pasan al espanol, y se retiran los alias legados en ingles y el comando `aldradoc`.

## Resumen de cambios incompatibles

1. **Parametros de herramientas en espanol:** los parametros en ingles (`docx_path`, `output_path`, `sheet_name`, etc.) pasan a `snake_case` en espanol (`ruta_docx`, `ruta_salida`, `nombre_hoja`, etc.).
2. **Retiro de los 51 alias `[OBSOLETO]`:** el servidor expone exactamente **61 herramientas** en espanol.
3. **Retiro del comando `aldradoc`:** el unico punto de entrada CLI es `lucero` (`uv run lucero`).
4. **Modulos internos renombrados:** `api/main.py`, `api/routes/`, `core/`, `integrations/` pasan a `api/principal.py`, `api/rutas/`, `nucleo/`, `integraciones/`.

---

## 1. Tabla de parametros (1.x -> 2.0.0)

| Parametro en 1.x | Parametro en 2.0.0 |
| --- | --- |
| `action` | `accion` |
| `anchor_text` | `texto_ancla` |
| `append` | `es_anexar` |
| `apply_aurora_style` | `es_estilo_aurora` |
| `background_hex` | `fondo_hex` |
| `canvas_format` | `formato_lienzo` |
| `caption` | `pie_figura` |
| `cell_range` | `rango_celdas` |
| `content` | `contenido` |
| `context_lines` | `lineas_contexto` |
| `coordinate` | `coordenada` |
| `document_path` | `ruta_documento` |
| `document_path_1` | `ruta_documento_1` |
| `document_path_2` | `ruta_documento_2` |
| `document_paths` | `rutas_documentos` |
| `docx_path` | `ruta_docx` |
| `encrypt` | `es_cifrar` |
| `end_line` | `linea_fin` |
| `enforce_apa_page_number` | `es_numeracion_apa` |
| `exact_match` | `es_coincidencia_exacta` |
| `excel_path` | `ruta_excel` |
| `expected_sections` | `secciones_esperadas` |
| `extension_filter` | `filtro_extension` |
| `extract_type` | `tipo_extraccion` |
| `figure_number` | `numero_figura` |
| `file_path` | `ruta_archivo` |
| `folder_path` | `ruta_carpeta` |
| `font_size` | `tamano_fuente` |
| `format` | `formato` |
| `headers` | `encabezados` |
| `heading_range` | `rango_encabezados` |
| `height_cm` | `alto_cm` |
| `image_path` | `ruta_imagen` |
| `is_formula` | `es_formula` |
| `left_cm` | `izquierda_cm` |
| `lightweight` | `es_ligero` |
| `limit` | `limite` |
| `margins_twips` | `margenes_twips` |
| `max_items` | `max_elementos` |
| `max_level` | `nivel_maximo` |
| `max_matches` | `max_coincidencias` |
| `max_paragraphs` | `max_parrafos` |
| `max_rows` | `max_filas` |
| `native_shapes` | `es_formas_nativas` |
| `new_image_path` | `ruta_imagen_nueva` |
| `new_value` | `valor_nuevo` |
| `note` | `nota` |
| `note_text` | `texto_nota` |
| `occurrence` | `ocurrencia` |
| `offset` | `desplazamiento` |
| `outline_only` | `solo_esquema` |
| `output_dir` | `ruta_directorio_salida` |
| `output_md` | `ruta_salida_md` |
| `output_path` | `ruta_salida` |
| `output_png` | `ruta_salida_png` |
| `output_pptx` | `ruta_salida_pptx` |
| `page_size_twips` | `tamano_pagina_twips` |
| `password` | `contrasena` |
| `position` | `posicion` |
| `pptx_path` | `ruta_pptx` |
| `properties` | `propiedades` |
| `query` | `consulta` |
| `r_id` | `id_relacion` |
| `replace_text` | `texto_reemplazo` |
| `replacement_text` | `texto_reemplazo` |
| `rows` | `filas` |
| `search_query` | `consulta_busqueda` |
| `search_text` | `texto_busqueda` |
| `set_align` | `alineacion` |
| `set_font` | `nombre_fuente` |
| `set_line_spacing` | `interlineado` |
| `set_size_half_pts` | `tamano_medios_puntos` |
| `set_space_after` | `espacio_posterior` |
| `sheet_name` | `nombre_hoja` |
| `slide_index` | `indice_diapositiva` |
| `source_path` | `ruta_origen` |
| `start_cell` | `celda_inicio` |
| `start_line` | `linea_inicio` |
| `style_filter` | `filtro_estilo` |
| `summary_type` | `tipo_resumen` |
| `svg_paths` | `rutas_svg` |
| `table_name` | `nombre_tabla` |
| `target_format` | `formato_destino` |
| `target_text` | `texto_objetivo` |
| `target_xpath` | `xpath_objetivo` |
| `template_type` | `tipo_plantilla` |
| `title` | `titulo` |
| `top_cm` | `superior_cm` |
| `transition` | `transicion` |
| `transparent` | `es_transparente` |
| `update_doc_defaults` | `es_actualizar_predeterminados` |
| `width_cm` | `ancho_cm` |
| `xpath_expr` | `expresion_xpath` |
| `zip_target` | `destino_zip` |

---

## 2. Tabla de nombres de herramientas retirados (alias 1.x -> 2.0.0)

| Alias retirado (1.x) | Herramienta oficial (2.0.0) |
| --- | --- |
| `batch_normalize_styles` | `normalizar_estilos_lote` |
| `batch_process` | `procesar_lote` |
| `commit_changes` | `confirmar_cambios` |
| `compare_documents` | `comparar_documentos` |
| `completeness_check` | `verificar_completitud` |
| `create_checklist` | `crear_lista_verificacion` |
| `create_executive_brief` | `crear_resumen_ejecutivo` |
| `create_index` | `crear_indice` |
| `cross_reference` | `referencia_cruzada` |
| `detect_conflicts` | `detectar_conflictos` |
| `edit_section_layout` | `editar_diseno_seccion` |
| `extract_relationships` | `extraer_relaciones` |
| `extract_selective` | `extraer_selectivo` |
| `extract_timeline` | `extraer_linea_tiempo` |
| `generate_action_items` | `generar_acciones` |
| `generate_qa_pairs` | `generar_pares_pregunta_respuesta` |
| `generate_rubric` | `generar_rubrica` |
| `generate_summary` | `generar_resumen` |
| `get_document_outline` | `obtener_esquema_documento` |
| `inject_apa_structure` | `inyectar_estructura_apa` |
| `inject_toc` | `inyectar_tabla_contenido` |
| `inspect_excel_cells` | `inspeccionar_celdas_excel` |
| `inspect_excel_sheets` | `inspeccionar_hojas_excel` |
| `inspect_images` | `inspeccionar_imagenes` |
| `inspect_xml_tree` | `inspeccionar_arbol_xml` |
| `list_apa_templates` | `listar_plantillas_apa` |
| `lote_quirurgico` | `reemplazar_texto_lote` |
| `ocr_quality_score` | `puntuar_calidad_ocr` |
| `pptx_compile_from_svg` | `pptx_compilar_desde_svg` |
| `pptx_inject_image` | `pptx_inyectar_imagen` |
| `pptx_inspect_slides` | `pptx_inspeccionar_diapositivas` |
| `pptx_render_latex` | `pptx_renderizar_latex` |
| `pptx_surgical_replace` | `pptx_reemplazar_texto` |
| `pptx_to_markdown` | `pptx_a_markdown` |
| `pptx_to_svg` | `pptx_a_svg` |
| `pro_encrypt_document` | `cifrar_documento` |
| `pro_read_document` | `leer_documento` |
| `pro_transform_document` | `transformar_documento` |
| `pro_write_document` | `escribir_documento` |
| `run_xpath` | `ejecutar_xpath` |
| `search_in_doc` | `buscar_en_documento` |
| `smart_merge` | `fusion_inteligente` |
| `surgical_inject_excel_table` | `inyectar_tabla_excel` |
| `surgical_inject_image` | `inyectar_imagen` |
| `surgical_replace` | `reemplazar_texto` |
| `surgical_replace_excel_cell` | `reemplazar_celda_excel` |
| `surgical_replace_image` | `reemplazar_imagen` |
| `surgical_search_replace_excel` | `buscar_reemplazar_excel` |
| `surgical_style_edit` | `editar_estilo` |
| `validate_structure` | `validar_estructura` |
| `version_tracking` | `seguimiento_versiones` |

---

## 3. Modulos internos renombrados

| Ruta en 1.x | Ruta en 2.0.0 |
| --- | --- |
| `lucero.documentos_mcp.api.main` | `lucero.documentos_mcp.api.principal` |
| `lucero.documentos_mcp.api.routes.execute` | `lucero.documentos_mcp.api.rutas.ejecutar` |
| `lucero.documentos_mcp.core.executor` | `lucero.documentos_mcp.nucleo.ejecutor` |
| `lucero.documentos_mcp.core.tools` | `lucero.documentos_mcp.nucleo.registro_herramientas` |
| `lucero.documentos_mcp.integrations.encryption` | `lucero.documentos_mcp.integraciones.cifrado` |
