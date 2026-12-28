# Inventario de Identificadores en Ingles — LUCERO v2.0.0 (Fase 1, historico)

> **Documento historico:** esta fotografia fue generada en la Fase 1 antes de la migracion a **v2.0.0** y sirve unicamente como registro de auditoria del estado previo. Todos los parametros, modulos, clases, herramientas y pruebas ya fueron migrados a espanol en la rama `v2.0.0-espanol`. Consulta la guia vigente en [`docs/MIGRACION_2_0.md`](MIGRACION_2_0.md).

- **Herramientas expuestas (sin alias legados):** 61
- **Parametros totales evaluados:** 224 (82 nombres unicos en ingles)
- **Modulos/carpetas en ingles en `lucero/`:** 8
- **Funciones, clases, metodos y variables de modulo en ingles en `lucero/`:** 182

---

## 1. Parametros de las 61 herramientas (`list_tools`)

| Herramienta | Parametro actual | En ingles | Propuesta en espanol |
| --- | --- | :---: | --- |
| `inspeccionar_arbol_xml` | `docx_path` | Si | `ruta_docx` |
| `inspeccionar_arbol_xml` | `max_paragraphs` | No | `max_paragraphs` |
| `inspeccionar_arbol_xml` | `style_filter` | Si | `filtro_estilo` |
| `inspeccionar_arbol_xml` | `offset` | Si | `desplazamiento` |
| `inspeccionar_arbol_xml` | `lightweight` | No | `lightweight` |
| `reemplazar_texto` | `docx_path` | Si | `ruta_docx` |
| `reemplazar_texto` | `target_text` | Si | `texto_objetivo` |
| `reemplazar_texto` | `replacement_text` | Si | `texto_reemplazo` |
| `reemplazar_texto` | `output_path` | Si | `ruta_salida` |
| `reemplazar_texto` | `occurrence` | Si | `ocurrencia` |
| `inyectar_estructura_apa` | `docx_path` | Si | `ruta_docx` |
| `inyectar_estructura_apa` | `anchor_text` | Si | `texto_ancla` |
| `inyectar_estructura_apa` | `template_type` | Si | `tipo_plantilla` |
| `inyectar_estructura_apa` | `content` | Si | `contenido` |
| `inyectar_estructura_apa` | `position` | No | `position` |
| `inyectar_estructura_apa` | `output_path` | Si | `ruta_salida` |
| `inyectar_estructura_apa` | `figure_number` | Si | `numero_figura` |
| `inyectar_estructura_apa` | `note_text` | Si | `texto_nota` |
| `confirmar_cambios` | `docx_path` | Si | `ruta_docx` |
| `confirmar_cambios` | `output_path` | Si | `ruta_salida` |
| `insertar_parrafo_clonado` | `docx_path` | Si | `ruta_docx` |
| `insertar_parrafo_clonado` | `texto_ancla` | No | `texto_ancla` |
| `insertar_parrafo_clonado` | `segmentos` | No | `segmentos` |
| `insertar_parrafo_clonado` | `posicion` | No | `posicion` |
| `insertar_parrafo_clonado` | `aparicion` | No | `aparicion` |
| `insertar_parrafo_clonado` | `output_path` | Si | `ruta_salida` |
| `reemplazar_texto_lote` | `docx_path` | Si | `ruta_docx` |
| `reemplazar_texto_lote` | `operaciones` | No | `operaciones` |
| `reemplazar_texto_lote` | `output_path` | Si | `ruta_salida` |
| `reemplazar_texto_lote` | `simulacion` | No | `simulacion` |
| `gestionar_bloques` | `docx_path` | Si | `ruta_docx` |
| `gestionar_bloques` | `operaciones` | No | `operaciones` |
| `gestionar_bloques` | `output_path` | Si | `ruta_salida` |
| `gestionar_bloques` | `simulacion` | No | `simulacion` |
| `insertar_tabla_apa` | `docx_path` | Si | `ruta_docx` |
| `insertar_tabla_apa` | `anchor_text` | Si | `texto_ancla` |
| `insertar_tabla_apa` | `headers` | Si | `encabezados` |
| `insertar_tabla_apa` | `rows` | Si | `filas` |
| `insertar_tabla_apa` | `position` | No | `position` |
| `insertar_tabla_apa` | `caption` | Si | `pie_figura` |
| `insertar_tabla_apa` | `note` | Si | `nota` |
| `insertar_tabla_apa` | `font_size` | Si | `tamano_fuente` |
| `insertar_tabla_apa` | `output_path` | Si | `ruta_salida` |
| `insertar_tabla_apa` | `simulacion` | No | `simulacion` |
| `gestionar_tablas` | `docx_path` | Si | `ruta_docx` |
| `gestionar_tablas` | `operaciones` | No | `operaciones` |
| `gestionar_tablas` | `output_path` | Si | `ruta_salida` |
| `gestionar_tablas` | `simulacion` | No | `simulacion` |
| `insertar_bloques` | `docx_path` | Si | `ruta_docx` |
| `insertar_bloques` | `anchor_text` | Si | `texto_ancla` |
| `insertar_bloques` | `bloques` | No | `bloques` |
| `insertar_bloques` | `position` | No | `position` |
| `insertar_bloques` | `output_path` | Si | `ruta_salida` |
| `insertar_bloques` | `simulacion` | No | `simulacion` |
| `editar_titulos` | `docx_path` | Si | `ruta_docx` |
| `editar_titulos` | `cambios` | No | `cambios` |
| `editar_titulos` | `output_path` | Si | `ruta_salida` |
| `editar_titulos` | `simulacion` | No | `simulacion` |
| `reconstruir_indice` | `docx_path` | Si | `ruta_docx` |
| `reconstruir_indice` | `max_level` | Si | `nivel_maximo` |
| `reconstruir_indice` | `title` | Si | `titulo` |
| `reconstruir_indice` | `output_path` | Si | `ruta_salida` |
| `reconstruir_indice` | `simulacion` | No | `simulacion` |
| `ensamblar_documento_maestro` | `docx_plantilla` | No | `docx_plantilla` |
| `ensamblar_documento_maestro` | `docx_hoja_presentacion` | No | `docx_hoja_presentacion` |
| `ensamblar_documento_maestro` | `docx_contenido_cuerpo` | No | `docx_contenido_cuerpo` |
| `ensamblar_documento_maestro` | `output_path` | Si | `ruta_salida` |
| `ensamblar_documento_maestro` | `limite_portada_parrafos` | No | `limite_portada_parrafos` |
| `ensamblar_documento_maestro` | `ancla_indice` | No | `ancla_indice` |
| `ensamblar_documento_maestro` | `ancla_cuerpo` | No | `ancla_cuerpo` |
| `ensamblar_documento_maestro` | `identificador_cuerpo` | No | `identificador_cuerpo` |
| `exportar_a_markdown` | `docx_path` | Si | `ruta_docx` |
| `exportar_a_markdown` | `output_path` | Si | `ruta_salida` |
| `ejecutar_xpath` | `docx_path` | Si | `ruta_docx` |
| `ejecutar_xpath` | `xpath_expr` | No | `xpath_expr` |
| `editar_estilo` | `docx_path` | Si | `ruta_docx` |
| `editar_estilo` | `xpath_expr` | No | `xpath_expr` |
| `editar_estilo` | `properties` | No | `properties` |
| `editar_estilo` | `output_path` | Si | `ruta_salida` |
| `editar_diseno_seccion` | `file_path` | Si | `ruta_archivo` |
| `editar_diseno_seccion` | `margins_twips` | No | `margins_twips` |
| `editar_diseno_seccion` | `page_size_twips` | Si | `tamano_pagina_twips` |
| `editar_diseno_seccion` | `enforce_apa_page_number` | Si | `es_numeracion_apa` |
| `normalizar_estilos_lote` | `file_path` | Si | `ruta_archivo` |
| `normalizar_estilos_lote` | `target_xpath` | Si | `xpath_objetivo` |
| `normalizar_estilos_lote` | `update_doc_defaults` | Si | `es_actualizar_predeterminados` |
| `normalizar_estilos_lote` | `set_font` | Si | `nombre_fuente` |
| `normalizar_estilos_lote` | `set_size_half_pts` | Si | `tamano_medios_puntos` |
| `normalizar_estilos_lote` | `set_align` | Si | `alineacion` |
| `normalizar_estilos_lote` | `set_line_spacing` | Si | `interlineado` |
| `normalizar_estilos_lote` | `set_space_after` | Si | `espacio_posterior` |
| `inspeccionar_imagenes` | `docx_path` | Si | `ruta_docx` |
| `reemplazar_imagen` | `docx_path` | Si | `ruta_docx` |
| `reemplazar_imagen` | `r_id` | No | `r_id` |
| `reemplazar_imagen` | `new_image_path` | Si | `ruta_imagen_nueva` |
| `reemplazar_imagen` | `zip_target` | Si | `destino_zip` |
| `reemplazar_imagen` | `output_path` | Si | `ruta_salida` |
| `inyectar_imagen` | `docx_path` | Si | `ruta_docx` |
| `inyectar_imagen` | `xpath_expr` | No | `xpath_expr` |
| `inyectar_imagen` | `new_image_path` | Si | `ruta_imagen_nueva` |
| `inyectar_imagen` | `output_path` | Si | `ruta_salida` |
| `inyectar_tabla_contenido` | `docx_path` | Si | `ruta_docx` |
| `inyectar_tabla_contenido` | `anchor_text` | Si | `texto_ancla` |
| `inyectar_tabla_contenido` | `heading_range` | Si | `rango_encabezados` |
| `inyectar_tabla_contenido` | `title` | Si | `titulo` |
| `inyectar_tabla_contenido` | `position` | No | `position` |
| `inyectar_tabla_contenido` | `output_path` | Si | `ruta_salida` |
| `leer_documento` | `file_path` | Si | `ruta_archivo` |
| `leer_documento` | `extract_type` | Si | `tipo_extraccion` |
| `leer_documento` | `start_line` | Si | `linea_inicio` |
| `leer_documento` | `end_line` | Si | `linea_fin` |
| `leer_documento` | `search_query` | Si | `consulta_busqueda` |
| `leer_documento` | `outline_only` | Si | `solo_esquema` |
| `leer_documento` | `offset` | Si | `desplazamiento` |
| `leer_documento` | `limit` | Si | `limite` |
| `obtener_esquema_documento` | `file_path` | Si | `ruta_archivo` |
| `obtener_esquema_documento` | `max_items` | Si | `max_elementos` |
| `buscar_en_documento` | `file_path` | Si | `ruta_archivo` |
| `buscar_en_documento` | `query` | Si | `consulta` |
| `buscar_en_documento` | `context_lines` | Si | `lineas_contexto` |
| `buscar_en_documento` | `max_matches` | Si | `max_coincidencias` |
| `escribir_documento` | `file_path` | Si | `ruta_archivo` |
| `escribir_documento` | `content` | Si | `contenido` |
| `escribir_documento` | `format` | Si | `formato` |
| `escribir_documento` | `append` | Si | `es_anexar` |
| `escribir_documento` | `encrypt` | Si | `es_cifrar` |
| `escribir_documento` | `password` | Si | `contrasena` |
| `transformar_documento` | `source_path` | Si | `ruta_origen` |
| `transformar_documento` | `target_format` | Si | `formato_destino` |
| `transformar_documento` | `output_path` | Si | `ruta_salida` |
| `cifrar_documento` | `file_path` | Si | `ruta_archivo` |
| `cifrar_documento` | `password` | Si | `contrasena` |
| `cifrar_documento` | `output_path` | Si | `ruta_salida` |
| `comparar_documentos` | `document_paths` | No | `document_paths` |
| `extraer_selectivo` | `document_path` | Si | `ruta_documento` |
| `extraer_selectivo` | `extract_type` | Si | `tipo_extraccion` |
| `detectar_conflictos` | `document_paths` | No | `document_paths` |
| `generar_resumen` | `document_path` | Si | `ruta_documento` |
| `generar_resumen` | `summary_type` | Si | `tipo_resumen` |
| `crear_lista_verificacion` | `document_path` | Si | `ruta_documento` |
| `extraer_linea_tiempo` | `document_path` | Si | `ruta_documento` |
| `generar_rubrica` | `document_path` | Si | `ruta_documento` |
| `fusion_inteligente` | `document_paths` | No | `document_paths` |
| `validar_estructura` | `document_path` | Si | `ruta_documento` |
| `puntuar_calidad_ocr` | `document_path` | Si | `ruta_documento` |
| `referencia_cruzada` | `document_paths` | No | `document_paths` |
| `verificar_completitud` | `document_path` | Si | `ruta_documento` |
| `verificar_completitud` | `expected_sections` | Si | `secciones_esperadas` |
| `procesar_lote` | `folder_path` | Si | `ruta_carpeta` |
| `procesar_lote` | `action` | No | `action` |
| `procesar_lote` | `extension_filter` | Si | `filtro_extension` |
| `seguimiento_versiones` | `document_path_1` | Si | `ruta_documento_1` |
| `seguimiento_versiones` | `document_path_2` | Si | `ruta_documento_2` |
| `crear_indice` | `document_path` | Si | `ruta_documento` |
| `extraer_relaciones` | `document_paths` | No | `document_paths` |
| `generar_pares_pregunta_respuesta` | `document_path` | Si | `ruta_documento` |
| `crear_resumen_ejecutivo` | `document_paths` | No | `document_paths` |
| `generar_acciones` | `document_path` | Si | `ruta_documento` |
| `pptx_inspeccionar_diapositivas` | `pptx_path` | Si | `ruta_pptx` |
| `pptx_inspeccionar_diapositivas` | `offset` | Si | `desplazamiento` |
| `pptx_inspeccionar_diapositivas` | `limit` | Si | `limite` |
| `pptx_reemplazar_texto` | `pptx_path` | Si | `ruta_pptx` |
| `pptx_reemplazar_texto` | `search_text` | Si | `texto_busqueda` |
| `pptx_reemplazar_texto` | `replace_text` | Si | `texto_reemplazo` |
| `pptx_reemplazar_texto` | `output_path` | Si | `ruta_salida` |
| `pptx_inyectar_imagen` | `pptx_path` | Si | `ruta_pptx` |
| `pptx_inyectar_imagen` | `slide_index` | Si | `indice_diapositiva` |
| `pptx_inyectar_imagen` | `image_path` | Si | `ruta_imagen` |
| `pptx_inyectar_imagen` | `left_cm` | Si | `izquierda_cm` |
| `pptx_inyectar_imagen` | `top_cm` | Si | `superior_cm` |
| `pptx_inyectar_imagen` | `width_cm` | Si | `ancho_cm` |
| `pptx_inyectar_imagen` | `height_cm` | Si | `alto_cm` |
| `pptx_inyectar_imagen` | `output_path` | Si | `ruta_salida` |
| `pptx_renderizar_latex` | `formula_latex` | No | `formula_latex` |
| `pptx_renderizar_latex` | `output_png` | Si | `ruta_salida_png` |
| `pptx_renderizar_latex` | `dpi` | No | `dpi` |
| `pptx_renderizar_latex` | `color_hex` | No | `color_hex` |
| `pptx_renderizar_latex` | `background_hex` | Si | `fondo_hex` |
| `pptx_renderizar_latex` | `transparent` | No | `transparent` |
| `pptx_compilar_desde_svg` | `svg_paths` | No | `svg_paths` |
| `pptx_compilar_desde_svg` | `output_pptx` | Si | `ruta_salida_pptx` |
| `pptx_compilar_desde_svg` | `canvas_format` | Si | `formato_lienzo` |
| `pptx_compilar_desde_svg` | `native_shapes` | Si | `es_formas_nativas` |
| `pptx_compilar_desde_svg` | `transition` | No | `transition` |
| `pptx_a_markdown` | `pptx_path` | Si | `ruta_pptx` |
| `pptx_a_markdown` | `output_md` | Si | `ruta_salida_md` |
| `pptx_a_svg` | `pptx_path` | Si | `ruta_pptx` |
| `pptx_a_svg` | `output_dir` | Si | `ruta_directorio_salida` |
| `inspeccionar_hojas_excel` | `excel_path` | Si | `ruta_excel` |
| `inspeccionar_celdas_excel` | `excel_path` | Si | `ruta_excel` |
| `inspeccionar_celdas_excel` | `sheet_name` | Si | `nombre_hoja` |
| `inspeccionar_celdas_excel` | `cell_range` | Si | `rango_celdas` |
| `inspeccionar_celdas_excel` | `max_rows` | Si | `max_filas` |
| `reemplazar_celda_excel` | `excel_path` | Si | `ruta_excel` |
| `reemplazar_celda_excel` | `coordinate` | Si | `coordenada` |
| `reemplazar_celda_excel` | `new_value` | Si | `valor_nuevo` |
| `reemplazar_celda_excel` | `sheet_name` | Si | `nombre_hoja` |
| `reemplazar_celda_excel` | `is_formula` | Si | `es_formula` |
| `reemplazar_celda_excel` | `output_path` | Si | `ruta_salida` |
| `inyectar_tabla_excel` | `excel_path` | Si | `ruta_excel` |
| `inyectar_tabla_excel` | `start_cell` | Si | `celda_inicio` |
| `inyectar_tabla_excel` | `headers` | Si | `encabezados` |
| `inyectar_tabla_excel` | `rows` | Si | `filas` |
| `inyectar_tabla_excel` | `sheet_name` | Si | `nombre_hoja` |
| `inyectar_tabla_excel` | `table_name` | Si | `nombre_tabla` |
| `inyectar_tabla_excel` | `apply_aurora_style` | Si | `es_estilo_aurora` |
| `inyectar_tabla_excel` | `output_path` | Si | `ruta_salida` |
| `buscar_reemplazar_excel` | `excel_path` | Si | `ruta_excel` |
| `buscar_reemplazar_excel` | `search_text` | Si | `texto_busqueda` |
| `buscar_reemplazar_excel` | `replace_text` | Si | `texto_reemplazo` |
| `buscar_reemplazar_excel` | `sheet_name` | Si | `nombre_hoja` |
| `buscar_reemplazar_excel` | `exact_match` | Si | `es_coincidencia_exacta` |
| `buscar_reemplazar_excel` | `output_path` | Si | `ruta_salida` |
| `normalizar_evidencia_academica` | `docx_path` | Si | `ruta_docx` |
| `normalizar_evidencia_academica` | `materia` | No | `materia` |
| `normalizar_evidencia_academica` | `evidencia` | No | `evidencia` |
| `normalizar_evidencia_academica` | `alumnos` | No | `alumnos` |
| `normalizar_evidencia_academica` | `unidad` | No | `unidad` |
| `normalizar_evidencia_academica` | `docente` | No | `docente` |
| `normalizar_evidencia_academica` | `fecha` | No | `fecha` |
| `normalizar_evidencia_academica` | `entradas_indice` | No | `entradas_indice` |
| `normalizar_evidencia_academica` | `ancla_fin_indice` | No | `ancla_fin_indice` |
| `normalizar_evidencia_academica` | `carrera` | No | `carrera` |
| `normalizar_evidencia_academica` | `output_path` | Si | `ruta_salida` |

### Resumen de parametros unicos en ingles

| Parametro actual | Apariciones | Propuesta en espanol |
| --- | :---: | --- |
| `output_path` | 25 | `ruta_salida` |
| `docx_path` | 20 | `ruta_docx` |
| `document_path` | 11 | `ruta_documento` |
| `file_path` | 7 | `ruta_archivo` |
| `excel_path` | 5 | `ruta_excel` |
| `pptx_path` | 5 | `ruta_pptx` |
| `anchor_text` | 4 | `texto_ancla` |
| `sheet_name` | 4 | `nombre_hoja` |
| `offset` | 3 | `desplazamiento` |
| `content` | 2 | `contenido` |
| `extract_type` | 2 | `tipo_extraccion` |
| `headers` | 2 | `encabezados` |
| `limit` | 2 | `limite` |
| `new_image_path` | 2 | `ruta_imagen_nueva` |
| `password` | 2 | `contrasena` |
| `replace_text` | 2 | `texto_reemplazo` |
| `rows` | 2 | `filas` |
| `search_text` | 2 | `texto_busqueda` |
| `title` | 2 | `titulo` |
| `append` | 1 | `es_anexar` |
| `apply_aurora_style` | 1 | `es_estilo_aurora` |
| `background_hex` | 1 | `fondo_hex` |
| `canvas_format` | 1 | `formato_lienzo` |
| `caption` | 1 | `pie_figura` |
| `cell_range` | 1 | `rango_celdas` |
| `context_lines` | 1 | `lineas_contexto` |
| `coordinate` | 1 | `coordenada` |
| `document_path_1` | 1 | `ruta_documento_1` |
| `document_path_2` | 1 | `ruta_documento_2` |
| `encrypt` | 1 | `es_cifrar` |
| `end_line` | 1 | `linea_fin` |
| `enforce_apa_page_number` | 1 | `es_numeracion_apa` |
| `exact_match` | 1 | `es_coincidencia_exacta` |
| `expected_sections` | 1 | `secciones_esperadas` |
| `extension_filter` | 1 | `filtro_extension` |
| `figure_number` | 1 | `numero_figura` |
| `folder_path` | 1 | `ruta_carpeta` |
| `font_size` | 1 | `tamano_fuente` |
| `format` | 1 | `formato` |
| `heading_range` | 1 | `rango_encabezados` |
| `height_cm` | 1 | `alto_cm` |
| `image_path` | 1 | `ruta_imagen` |
| `is_formula` | 1 | `es_formula` |
| `left_cm` | 1 | `izquierda_cm` |
| `max_items` | 1 | `max_elementos` |
| `max_level` | 1 | `nivel_maximo` |
| `max_matches` | 1 | `max_coincidencias` |
| `max_rows` | 1 | `max_filas` |
| `native_shapes` | 1 | `es_formas_nativas` |
| `new_value` | 1 | `valor_nuevo` |
| `note` | 1 | `nota` |
| `note_text` | 1 | `texto_nota` |
| `occurrence` | 1 | `ocurrencia` |
| `outline_only` | 1 | `solo_esquema` |
| `output_dir` | 1 | `ruta_directorio_salida` |
| `output_md` | 1 | `ruta_salida_md` |
| `output_png` | 1 | `ruta_salida_png` |
| `output_pptx` | 1 | `ruta_salida_pptx` |
| `page_size_twips` | 1 | `tamano_pagina_twips` |
| `query` | 1 | `consulta` |
| `replacement_text` | 1 | `texto_reemplazo` |
| `search_query` | 1 | `consulta_busqueda` |
| `set_align` | 1 | `alineacion` |
| `set_font` | 1 | `nombre_fuente` |
| `set_line_spacing` | 1 | `interlineado` |
| `set_size_half_pts` | 1 | `tamano_medios_puntos` |
| `set_space_after` | 1 | `espacio_posterior` |
| `slide_index` | 1 | `indice_diapositiva` |
| `source_path` | 1 | `ruta_origen` |
| `start_cell` | 1 | `celda_inicio` |
| `start_line` | 1 | `linea_inicio` |
| `style_filter` | 1 | `filtro_estilo` |
| `summary_type` | 1 | `tipo_resumen` |
| `table_name` | 1 | `nombre_tabla` |
| `target_format` | 1 | `formato_destino` |
| `target_text` | 1 | `texto_objetivo` |
| `target_xpath` | 1 | `xpath_objetivo` |
| `template_type` | 1 | `tipo_plantilla` |
| `top_cm` | 1 | `superior_cm` |
| `update_doc_defaults` | 1 | `es_actualizar_predeterminados` |
| `width_cm` | 1 | `ancho_cm` |
| `zip_target` | 1 | `destino_zip` |

---

## 2. Modulos y carpetas en ingles dentro de `lucero/`

| Tipo | Ruta relativa en `lucero/` | Nombre base |
| --- | --- | --- |
| Modulo | `lucero/documentos_mcp/api/main.py` | `main` |
| Carpeta | `lucero/documentos_mcp/api/routes` | `routes` |
| Modulo | `lucero/documentos_mcp/api/routes/execute.py` | `execute` |
| Carpeta | `lucero/documentos_mcp/core` | `core` |
| Modulo | `lucero/documentos_mcp/core/executor.py` | `executor` |
| Modulo | `lucero/documentos_mcp/core/tools.py` | `tools` |
| Carpeta | `lucero/documentos_mcp/integrations` | `integrations` |
| Modulo | `lucero/documentos_mcp/integrations/encryption.py` | `encryption` |

---

## 3. Funciones, clases, metodos y variables de modulo en ingles en `lucero/`

| Archivo | Tipo | Identificador | Linea |
| --- | --- | --- | :---: |
| `lucero/documentos_mcp/api/main.py` | Variable | `log` | 9 |
| `lucero/documentos_mcp/api/main.py` | Variable | `app` | 19 |
| `lucero/documentos_mcp/api/main.py` | Funcion | `root` | 29 |
| `lucero/documentos_mcp/api/routes/execute.py` | Variable | `router` | 9 |
| `lucero/documentos_mcp/api/routes/execute.py` | Variable | `executor` | 10 |
| `lucero/documentos_mcp/api/routes/execute.py` | Variable | `log` | 12 |
| `lucero/documentos_mcp/api/routes/execute.py` | Funcion | `execute_tool` | 16 |
| `lucero/documentos_mcp/configuracion.py` | Clase | `Settings` | 6 |
| `lucero/documentos_mcp/configuracion.py` | Variable | `settings` | 36 |
| `lucero/documentos_mcp/core/executor.py` | Variable | `log` | 18 |
| `lucero/documentos_mcp/core/executor.py` | Clase | `ToolExecutor` | 20 |
| `lucero/documentos_mcp/core/executor.py` | Metodo | `ToolExecutor._register_default_tools` | 25 |
| `lucero/documentos_mcp/core/executor.py` | Metodo | `ToolExecutor.register_tool` | 33 |
| `lucero/documentos_mcp/core/executor.py` | Metodo | `ToolExecutor.execute` | 37 |
| `lucero/documentos_mcp/core/executor.py` | Metodo | `ToolExecutor.get_schemas` | 62 |
| `lucero/documentos_mcp/core/tools.py` | Variable | `log` | 12 |
| `lucero/documentos_mcp/core/tools.py` | Metodo | `Tool.execute` | 22 |
| `lucero/documentos_mcp/core/tools.py` | Metodo | `Tool.execute_with_timing` | 25 |
| `lucero/documentos_mcp/core/tools.py` | Metodo | `Tool.to_schema` | 53 |
| `lucero/documentos_mcp/core/tools.py` | Metodo | `Tool._mcp_schema` | 64 |
| `lucero/documentos_mcp/core/tools.py` | Metodo | `Tool._groq_schema` | 71 |
| `lucero/documentos_mcp/core/tools.py` | Metodo | `Tool._gemini_schema` | 81 |
| `lucero/documentos_mcp/esquemas.py` | Clase | `DocumentFormat` | 7 |
| `lucero/documentos_mcp/esquemas.py` | Clase | `ExtractType` | 14 |
| `lucero/documentos_mcp/esquemas.py` | Clase | `ReadDocumentRequest` | 21 |
| `lucero/documentos_mcp/esquemas.py` | Metodo | `ReadDocumentRequest.validate_path` | 29 |
| `lucero/documentos_mcp/esquemas.py` | Clase | `WriteDocumentRequest` | 35 |
| `lucero/documentos_mcp/esquemas.py` | Clase | `TransformDocumentRequest` | 43 |
| `lucero/documentos_mcp/esquemas.py` | Clase | `ProcessForAgentRequest` | 50 |
| `lucero/documentos_mcp/esquemas.py` | Clase | `ToolResponse` | 57 |
| `lucero/documentos_mcp/esquemas.py` | Clase | `SchemaResponse` | 63 |
| `lucero/documentos_mcp/herramientas/herramienta_cifrado.py` | Variable | `log` | 9 |
| `lucero/documentos_mcp/herramientas/herramienta_cifrado.py` | Clase | `EncryptTool` | 11 |
| `lucero/documentos_mcp/herramientas/herramienta_cifrado.py` | Metodo | `EncryptTool.execute` | 19 |
| `lucero/documentos_mcp/herramientas/herramienta_escritura.py` | Variable | `log` | 15 |
| `lucero/documentos_mcp/herramientas/herramienta_escritura.py` | Clase | `WriteTool` | 17 |
| `lucero/documentos_mcp/herramientas/herramienta_escritura.py` | Metodo | `WriteTool.execute` | 25 |
| `lucero/documentos_mcp/herramientas/herramienta_escritura.py` | Metodo | `WriteTool._write_docx` | 90 |
| `lucero/documentos_mcp/herramientas/herramienta_lectura.py` | Variable | `log` | 11 |
| `lucero/documentos_mcp/herramientas/herramienta_lectura.py` | Clase | `ReadTool` | 13 |
| `lucero/documentos_mcp/herramientas/herramienta_lectura.py` | Metodo | `ReadTool.execute` | 20 |
| `lucero/documentos_mcp/herramientas/herramienta_lectura.py` | Metodo | `ReadTool._read_docx` | 107 |
| `lucero/documentos_mcp/herramientas/herramienta_lectura.py` | Metodo | `ReadTool._read_pdf` | 130 |
| `lucero/documentos_mcp/herramientas/herramienta_lectura.py` | Metodo | `ReadTool._read_pptx` | 145 |
| `lucero/documentos_mcp/herramientas/herramienta_lectura.py` | Metodo | `ReadTool._mcp_schema` | 175 |
| `lucero/documentos_mcp/herramientas/herramienta_markitdown.py` | Variable | `log` | 8 |
| `lucero/documentos_mcp/herramientas/herramienta_markitdown.py` | Metodo | `MarkitdownTool.execute` | 17 |
| `lucero/documentos_mcp/herramientas/herramienta_ppt_master.py` | Variable | `log` | 13 |
| `lucero/documentos_mcp/herramientas/herramienta_ppt_master.py` | Metodo | `PptMasterTool.execute` | 22 |
| `lucero/documentos_mcp/herramientas/herramienta_transformacion.py` | Variable | `log` | 10 |
| `lucero/documentos_mcp/herramientas/herramienta_transformacion.py` | Clase | `TransformTool` | 12 |
| `lucero/documentos_mcp/herramientas/herramienta_transformacion.py` | Metodo | `TransformTool.execute` | 19 |
| `lucero/documentos_mcp/herramientas/herramienta_transformacion.py` | Metodo | `TransformTool._docx_to_pdf` | 64 |
| `lucero/documentos_mcp/herramientas/herramienta_transformacion.py` | Metodo | `TransformTool._to_markdown` | 74 |
| `lucero/documentos_mcp/integrations/encryption.py` | Variable | `log` | 10 |
| `lucero/documentos_mcp/integrations/encryption.py` | Metodo | `AES256Crypto.encrypt_file` | 22 |
| `lucero/documentos_mcp/integrations/encryption.py` | Metodo | `AES256Crypto.decrypt_file` | 83 |
| `lucero/herramientas_elite.py` | Variable | `log` | 16 |
| `lucero/herramientas_elite.py` | Funcion | `cargar_env` | 19 |
| `lucero/herramientas_elite.py` | Funcion | `generar_items_accion_impl` | 657 |
| `lucero/humanizador.py` | Variable | `logger` | 25 |
| `lucero/humanizador.py` | Variable | `URL_GEMINI_DEFAULT` | 27 |
| `lucero/motor_docx.py` | Variable | `log` | 20 |
| `lucero/motor_docx.py` | Variable | `WORD_DOCUMENT` | 25 |
| `lucero/motor_docx.py` | Variable | `WORD_RELS` | 26 |
| `lucero/motor_docx.py` | Variable | `CONTENT_TYPES` | 27 |
| `lucero/motor_docx.py` | Clase | `DocxSurgeon` | 35 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.content_types_tree` | 67 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._ensure_content_type` | 72 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._load_xml` | 89 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.inspect_tree` | 105 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.inspect_images` | 179 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.surgical_replace` | 213 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._replace_fragmented` | 340 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._info_tabla` | 860 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._set_texto_celda` | 881 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._agregar_runs_formatados` | 1320 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.surgical_replace_image` | 2022 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.surgical_inject_image` | 2051 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.surgical_style_edit` | 2194 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._apply_tblPr` | 2231 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._apply_pPr` | 2271 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._apply_rPr` | 2319 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._asegurar_override_content_type` | 2374 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._siguiente_rid_y_header` | 2404 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon._asegurar_campo_pagina_header` | 2432 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.edit_section_layout` | 2476 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.batch_normalize_styles` | 2575 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.find_by_xpath` | 2720 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.get_styles_list` | 2725 |
| `lucero/motor_docx.py` | Metodo | `DocxSurgeon.replace_section_content` | 2746 |
| `lucero/motor_pptx.py` | Variable | `MSO_SHAPE_TYPE` | 29 |
| `lucero/motor_pptx.py` | Variable | `create_pptx_with_native_svg` | 46 |
| `lucero/motor_pptx.py` | Variable | `latex_render` | 56 |
| `lucero/motor_pptx.py` | Variable | `convert_presentation_to_markdown` | 64 |
| `lucero/motor_pptx.py` | Variable | `convert_pptx_to_svg` | 74 |
| `lucero/motor_pptx.py` | Clase | `PptxSurgeon` | 85 |
| `lucero/motor_xlsx.py` | Clase | `ErrorXlsxSurgeon` | 33 |
| `lucero/motor_xlsx.py` | Clase | `ErrorHojaNoEncontrada` | 37 |
| `lucero/motor_xlsx.py` | Clase | `ErrorCeldaInvalida` | 41 |
| `lucero/motor_xlsx.py` | Clase | `XlsxSurgeon` | 45 |
| `lucero/motor_xlsx.py` | Metodo | `XlsxSurgeon._extraer_info_celda` | 236 |
| `lucero/motor_xlsx.py` | Metodo | `XlsxSurgeon.inspect_sheets` | 529 |
| `lucero/motor_xlsx.py` | Metodo | `XlsxSurgeon.inspect_cells` | 544 |
| `lucero/motor_xlsx.py` | Metodo | `XlsxSurgeon.surgical_replace_cell` | 637 |
| `lucero/motor_xlsx.py` | Metodo | `XlsxSurgeon.surgical_inject_table` | 670 |
| `lucero/motor_xlsx.py` | Metodo | `XlsxSurgeon.surgical_search_replace` | 707 |
| `lucero/motor_xlsx.py` | Metodo | `XlsxSurgeon.close` | 758 |
| `lucero/motor_xlsx.py` | Variable | `ExcelSurgeon` | 778 |
| `lucero/normalizador_academico.py` | Variable | `log` | 20 |
| `lucero/normalizador_academico.py` | Variable | `ESTILOS_HEADING_1` | 22 |
| `lucero/normalizador_academico.py` | Variable | `ESTILOS_HEADING_2` | 23 |
| `lucero/plantillas_apa.py` | Variable | `log` | 12 |
| `lucero/plantillas_apa.py` | Funcion | `_make_run` | 22 |
| `lucero/plantillas_apa.py` | Funcion | `apa_centered_text` | 181 |
| `lucero/plantillas_apa.py` | Funcion | `apa_page_break` | 199 |
| `lucero/plantillas_apa.py` | Funcion | `apa_body_paragraph` | 209 |
| `lucero/plantillas_apa.py` | Funcion | `apa_figure_label` | 231 |
| `lucero/plantillas_apa.py` | Funcion | `apa_figure_note` | 262 |
| `lucero/plantillas_apa.py` | Funcion | `apa_reference_entry` | 281 |
| `lucero/plantillas_apa.py` | Funcion | `apa_in_text_citation` | 313 |
| `lucero/plantillas_apa.py` | Funcion | `apa_header_page_number` | 325 |
| `lucero/plantillas_apa.py` | Variable | `TEMPLATE_CATALOG` | 355 |
| `lucero/servidor.py` | Variable | `log` | 51 |
| `lucero/servidor.py` | Variable | `_EXTRA_PARAMS` | 761 |
| `lucero/servidor.py` | Variable | `lucero_executor` | 1165 |
| `lucero/servidor.py` | Funcion | `inspeccionar_hojas_excel` | 1854 |
| `lucero/servidor.py` | Funcion | `inspeccionar_celdas_excel` | 1871 |
| `lucero/servidor.py` | Funcion | `reemplazar_celda_excel` | 1891 |
| `lucero/servidor.py` | Funcion | `inyectar_tabla_excel` | 1913 |
| `lucero/servidor.py` | Funcion | `buscar_reemplazar_excel` | 1939 |
| `lucero/servidor.py` | Variable | `inspect_xml_tree` | 2026 |
| `lucero/servidor.py` | Variable | `surgical_replace` | 2027 |
| `lucero/servidor.py` | Variable | `list_apa_templates` | 2031 |
| `lucero/servidor.py` | Variable | `run_xpath` | 2032 |
| `lucero/servidor.py` | Variable | `surgical_style_edit` | 2033 |
| `lucero/servidor.py` | Variable | `edit_section_layout` | 2034 |
| `lucero/servidor.py` | Variable | `batch_normalize_styles` | 2035 |
| `lucero/servidor.py` | Variable | `inspect_images` | 2036 |
| `lucero/servidor.py` | Variable | `surgical_replace_image` | 2037 |
| `lucero/servidor.py` | Variable | `surgical_inject_image` | 2038 |
| `lucero/servidor.py` | Variable | `pro_read_document` | 2040 |
| `lucero/servidor.py` | Variable | `pro_write_document` | 2041 |
| `lucero/servidor.py` | Variable | `pro_transform_document` | 2042 |
| `lucero/servidor.py` | Variable | `pro_encrypt_document` | 2043 |
| `lucero/servidor.py` | Variable | `get_document_outline` | 2044 |
| `lucero/servidor.py` | Variable | `search_in_doc` | 2045 |
| `lucero/servidor.py` | Variable | `extract_selective` | 2047 |
| `lucero/servidor.py` | Variable | `smart_merge` | 2049 |
| `lucero/servidor.py` | Variable | `validate_structure` | 2050 |
| `lucero/servidor.py` | Variable | `ocr_quality_score` | 2051 |
| `lucero/servidor.py` | Variable | `completeness_check` | 2053 |
| `lucero/servidor.py` | Variable | `batch_process` | 2054 |
| `lucero/servidor.py` | Variable | `create_index` | 2056 |
| `lucero/servidor.py` | Variable | `extract_relationships` | 2057 |
| `lucero/servidor.py` | Variable | `extract_timeline` | 2058 |
| `lucero/servidor.py` | Variable | `generate_summary` | 2059 |
| `lucero/servidor.py` | Variable | `generate_action_items` | 2062 |
| `lucero/servidor.py` | Variable | `create_checklist` | 2063 |
| `lucero/servidor.py` | Variable | `create_executive_brief` | 2064 |
| `lucero/servidor.py` | Variable | `pptx_inspect_slides` | 2065 |
| `lucero/servidor.py` | Variable | `pptx_surgical_replace` | 2066 |
| `lucero/servidor.py` | Variable | `pptx_inject_image` | 2067 |
| `lucero/servidor.py` | Variable | `pptx_render_latex` | 2068 |
| `lucero/servidor.py` | Variable | `pptx_compile_from_svg` | 2069 |
| `lucero/servidor.py` | Variable | `pptx_to_markdown` | 2070 |
| `lucero/servidor.py` | Variable | `pptx_to_svg` | 2071 |
| `lucero/servidor.py` | Variable | `inspect_excel_sheets` | 2072 |
| `lucero/servidor.py` | Variable | `inspect_excel_cells` | 2073 |
| `lucero/servidor.py` | Variable | `surgical_replace_excel_cell` | 2074 |
| `lucero/servidor.py` | Variable | `surgical_inject_excel_table` | 2075 |
| `lucero/servidor.py` | Variable | `surgical_search_replace_excel` | 2076 |
| `lucero/servidor.py` | Funcion | `run` | 2156 |
| `lucero/utilidades.py` | Variable | `LOG_FORMAT` | 42 |
| `lucero/utilidades.py` | Funcion | `get_logger` | 45 |
| `lucero/utilidades.py` | Variable | `JsonDict` | 59 |
| `lucero/utilidades.py` | Funcion | `tag_local` | 62 |
| `lucero/utilidades.py` | Funcion | `tag_prefix` | 67 |
| `lucero/utilidades.py` | Funcion | `readable_tag` | 75 |
| `lucero/utilidades.py` | Funcion | `validate_docx` | 82 |
| `lucero/utilidades.py` | Funcion | `validate_xlsx` | 90 |
| `lucero/utilidades.py` | Funcion | `export_toon` | 98 |
