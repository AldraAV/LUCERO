"""
server.py — Servidor MCP principal: LUCERO
Expone las herramientas quirúrgicas como Tools MCP usando FastMCP.
"""

from __future__ import annotations

import json
import os
import sys
from collections.abc import Callable
from pathlib import Path
from typing import Annotated, Any

import structlog
from mcp.server.fastmcp import Context, FastMCP

# Configurar structlog a stderr ANTES de importar modulos internos para no contaminar stdout (JSON-RPC)
structlog.configure(
    logger_factory=structlog.PrintLoggerFactory(file=sys.stderr),
)

from .documentos_mcp.nucleo.ejecutor import EjecutorHerramientas  # noqa: E402
from .motor_docx import MotorDocx  # noqa: E402
from .motor_pptx import MotorPptx  # noqa: E402
from .motor_xlsx import MotorXlsx  # noqa: E402
from .navegador_documentos import (  # noqa: E402
    buscar_en_documento as _navegar_buscar_en_documento,
)
from .navegador_documentos import (  # noqa: E402
    obtener_esquema_documento as _navegar_obtener_esquema_documento,
)
from .optimizador_tokens import (  # noqa: E402
    generar_diff_compacto,
    paginar_lista,
    serializar_respuesta_compacta,
    serializar_toon,
)
from .plantillas_apa import (  # noqa: E402
    CATALOGO_PLANTILLAS,
    apa_encabezado1,
    apa_encabezado2,
    apa_encabezado3,
    apa_entrada_referencia,
    apa_etiqueta_figura,
    apa_nota_figura,
    apa_parrafo_cuerpo,
)
from .utilidades import obtener_registro, qn  # noqa: E402

registro = obtener_registro("lucero.servidor")

# ─────────────────────────────────────────────────────────────────────────────
# INSTANCIA MCP
# ─────────────────────────────────────────────────────────────────────────────
mcp = FastMCP(
    name="LUCERO",
    instructions=(
        "Servidor MCP de manipulacion quirurgica de documentos .docx y presentaciones .pptx (PPT-Master).\n"
        "Opera directamente sobre el XML interno (ECMA-376) y DrawingML con precision de nodo y zero format loss.\n\n"
        "Capacidades integradas:\n"
        "1. DOCX (LUCERO Core): inspect_xml_tree, surgical_replace, inject_apa_structure, commit_changes\n"
        "2. PPTX (PPT-Master Hermano): pptx_inspect_slides, pptx_surgical_replace, pptx_inject_image, "
        "pptx_compile_from_svg, pptx_render_latex, pptx_to_markdown, pptx_to_svg\n"
    ),
)

# ─────────────────────────────────────────────────────────────────────────────
# TOOL 1: inspect_xml_tree
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def inspeccionar_arbol_xml(
    ruta_docx: Annotated[str, "Ruta absoluta al archivo .docx"],
    max_parrafos: Annotated[int, "Maximo de parrafos a devolver (default 100)"] = 100,
    filtro_estilo: Annotated[str | None, "Filtrar por ID de estilo (ej. 'Heading1')"] = None,
    desplazamiento: Annotated[int, "Indice de parrafo inicial para paginacion (default 0)"] = 0,
    es_ligero: Annotated[bool, "Si es True, omite runs y XPath para ahorrar tokens"] = False,
) -> str:
    """Devuelve mapa estructural del .docx (paraId, estilo, texto y opcionalmente runs/XPath)."""
    registro.info("[HERRAMIENTA] inspect_xml_tree: %s (max=%d, offset=%d, filter=%s, light=%s)",
             ruta_docx, max_parrafos, desplazamiento, filtro_estilo, es_ligero)
    try:
        surgeon = MotorDocx(ruta_docx)
        data = surgeon.inspeccionar_arbol(max_paragraphs=desplazamiento + max_parrafos)

        if filtro_estilo:
            data = [p for p in data if p.get("style") == filtro_estilo]

        paginado = paginar_lista(data, inicio=desplazamiento, limite=max_parrafos)
        parrafos_salida = paginado["elementos"]
        if es_ligero:
            parrafos_salida = [
                {
                    "index": p.get("index"),
                    "paraId": p.get("paraId"),
                    "style": p.get("style"),
                    "text": p.get("text"),
                }
                for p in parrafos_salida
            ]

        styles = surgeon.obtener_lista_estilos()
        result = {
            "file": Path(ruta_docx).name,
            "total_paragraphs_scanned": paginado["mostrados"],
            "offset": desplazamiento,
            "hay_mas": paginado["hay_mas"],
            "siguiente_offset": paginado.get("siguiente_inicio"),
            "styles_used": styles,
            "paragraphs": parrafos_salida,
        }
        return serializar_toon(
            result,
            nota_paginacion=f"Usa offset={desplazamiento + max_parrafos} o lightweight=True en inspect_xml_tree.",
        )

    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] inspect_xml_tree: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 2: surgical_replace
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def reemplazar_texto(
    ruta_docx: Annotated[str, "Ruta al .docx a operar"],
    texto_objetivo: Annotated[str, "Texto exacto a localizar en nodos <w:t>"],
    texto_reemplazo: Annotated[str, "Texto de reemplazo (preserva formato)"],
    ruta_salida: Annotated[str | None, "Ruta de salida; None sobrescribe original"] = None,
    ocurrencia: Annotated[int, "Aparicion a reemplazar: 1=primera, -1=todas"] = 1,
) -> str:
    """Reemplaza texto en nodos <w:t> preservando el formato <w:rPr> y hace commit automatico."""
    registro.info("[HERRAMIENTA] surgical_replace: %r -> %r en %s",
             texto_objetivo, texto_reemplazo, ruta_docx)
    try:
        surgeon = MotorDocx(ruta_docx)
        replace_result = surgeon.reemplazar_quirurgico(
            target_text=texto_objetivo,
            replacement_text=texto_reemplazo,
            occurrence=ocurrencia,
        )

        if replace_result["occurrences_replaced"] == 0:
            return serializar_respuesta_compacta({
                "success": False,
                "reason": f"No se encontro '{texto_objetivo}' en el documento.",
                "detail": replace_result,
            })

        commit_result = surgeon.commit_changes(ruta_salida)
        diff_compacto = generar_diff_compacto(
            texto_objetivo,
            texto_reemplazo,
            etiqueta=Path(ruta_docx).name,
        )

        return serializar_respuesta_compacta({
            "success": True,
            "replace": replace_result,
            "commit": commit_result,
            "diff": diff_compacto,
        })

    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] surgical_replace: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 3: inject_apa_structure
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def inyectar_estructura_apa(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    texto_ancla: Annotated[str, "Texto del párrafo de anclaje para la inyección"],
    tipo_plantilla: Annotated[str, (
        "Tipo de bloque APA a inyectar. Opciones: "
        "'heading1', 'heading2', 'heading3', 'body_paragraph', "
        "'figure_label', 'figure_note', 'reference'"
    )],
    contenido: Annotated[str, "Texto principal del bloque a inyectar"],
    posicion: Annotated[str, "'before', 'after' o 'replace'"] = "after",
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
    # Parámetros opcionales para plantillas específicas
    numero_figura: Annotated[int | None, "Solo para 'figure_label': número de figura"] = None,
    texto_nota: Annotated[str | None, "Solo para 'figure_note': texto de la nota"] = None,
) -> str:
    """
    Inyecta un bloque de estructura APA 7ª (encabezado, párrafo, etiqueta de figura,
    nota, referencia) en la posición exacta indicada por 'anchor_text'.

    Todos los bloques se generan como XML OOXML nativo — no como texto plano —
    lo que garantiza compatibilidad completa con Word y las normas APA 7ª.

    Catálogo de templates disponibles (llama a list_apa_templates para ver descripciones):
    heading1, heading2, heading3, body_paragraph, figure_label, figure_note, reference
    """
    registro.info("[HERRAMIENTA] inject_apa_structure: template=%s, anchor=%r, position=%s",
             tipo_plantilla, texto_ancla, posicion)
    try:
        from lxml import etree as _etree

        # Seleccionar y construir los nodos según el template
        nodes: list[_etree._Element] = []

        match tipo_plantilla:
            case "heading1":
                nodes = [apa_encabezado1(contenido)]
            case "heading2":
                nodes = [apa_encabezado2(contenido)]
            case "heading3":
                nodes = [apa_encabezado3(contenido)]
            case "body_paragraph":
                nodes = [apa_parrafo_cuerpo(contenido)]
            case "figure_label":
                num = numero_figura or 1
                nodes = apa_etiqueta_figura(num, contenido)
            case "figure_note":
                note = texto_nota or contenido
                nodes = [apa_nota_figura(note)]
            case "reference":
                nodes = [apa_entrada_referencia(contenido)]
            case _:
                available = list(CATALOGO_PLANTILLAS.keys())
                return json.dumps({
                    "error": f"Template '{tipo_plantilla}' no existe.",
                    "available": available,
                }, ensure_ascii=False)

        surgeon = MotorDocx(ruta_docx)
        inject_result = surgeon.inject_apa_structure(
            anchor_text=texto_ancla,
            nodes=nodes,
            position=posicion,
        )

        if not inject_result.get("success"):
            return serializar_respuesta_compacta(inject_result)

        commit_result = surgeon.commit_changes(ruta_salida)

        return json.dumps({
            "success":  True,
            "template": tipo_plantilla,
            "inject":   inject_result,
            "commit":   commit_result,
        }, ensure_ascii=False, indent=2)

    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] inject_apa_structure: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4: commit_changes (explícito, para flujos manuales)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def confirmar_cambios(
    ruta_docx: Annotated[str, "Ruta al .docx con cambios pendientes en memoria"],
    ruta_salida: Annotated[str | None, "Ruta destino. None = sobreescribir el original"] = None,
) -> str:
    """
    Reempaqueta el DOCX asegurando que [Content_Types].xml, todas las
    relaciones, imágenes y metadatos se mantengan íntegros.

    Solo sobreescribe word/document.xml con los cambios quirúrgicos.
    El resto del ZIP se copia byte a byte desde el original.

    Úsalo cuando hayas realizado múltiples operaciones quirúrgicas y quieras
    consolidar todo en un único commit al final (flujo batch).
    """
    registro.info("[HERRAMIENTA] commit_changes: %s → %s", ruta_docx, ruta_salida or "(in-place)")
    try:
        surgeon = MotorDocx(ruta_docx)
        # Marcar dirty para forzar el commit aunque no haya cambios en memoria
        # (útil cuando el XML fue modificado externamente)
        surgeon._dirty = True
        result = surgeon.commit_changes(ruta_salida)
        return serializar_respuesta_compacta(result)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] commit_changes: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.1: insertar_parrafo_clonado
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def insertar_parrafo_clonado(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    texto_ancla: Annotated[str, "Texto del párrafo ancla del cual clonar el formato"],
    segmentos: Annotated[list[str], "Textos de los runs del nuevo párrafo"],
    posicion: Annotated[str, "'antes' o 'despues'"] = "despues",
    aparicion: Annotated[int, "Qué aparición del párrafo ancla usar (1-based)"] = 1,
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
) -> str:
    """
    Crea un nuevo párrafo clonando exactamente las propiedades (pPr: viñeta, sangría,
    estilo) del párrafo ancla, asignando a cada segmento el formato (rPr) de los runs
    del ancla. Garantiza que párrafos insertados tengan exactamente la misma estética.
    """
    registro.info("[HERRAMIENTA] insertar_parrafo_clonado en %s (ancla=%r, pos=%s)", ruta_docx, texto_ancla, posicion)
    try:
        surgeon = MotorDocx(ruta_docx)
        inject_res = surgeon.insertar_parrafo_clonado(
            texto_ancla=texto_ancla,
            segmentos=segmentos,
            posicion=posicion,
            aparicion=aparicion,
        )
        if not inject_res.get("success"):
            return serializar_respuesta_compacta(inject_res)

        commit_res = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "inject": inject_res,
            "commit": commit_res,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] insertar_parrafo_clonado: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.2: lote_quirurgico
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def reemplazar_texto_lote(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    operaciones: Annotated[list[dict[str, Any]], (
        "Lista de operaciones ordenadas:\n"
        "- {'tipo': 'reemplazar', 'objetivo': str, 'reemplazo': str, 'aparicion': int, 'esperadas': int}\n"
        "- {'tipo': 'insertar', 'ancla': str, 'segmentos': list[str], 'posicion': 'despues'|'antes', 'aparicion': int}"
    )],
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
    simulacion: Annotated[bool, "Si True, ejecuta en memoria y retorna el plan sin escribir a disco"] = False,
) -> str:
    """
    Ejecuta un conjunto atómico de reemplazos e inserciones en memoria.
    Si cualquier operación falla (p. ej. texto no encontrado o apariciones esperadas no coinciden),
    se cancela todo y NO se toca el archivo.
    Si todas triunfan y simulacion=False, realiza un único commit con respaldo automático.
    """
    registro.info("[HERRAMIENTA] lote_quirurgico en %s (%d operaciones, simulacion=%s)",
             ruta_docx, len(operaciones), simulacion)
    try:
        surgeon = MotorDocx(ruta_docx)
        resultado_lote = surgeon.aplicar_lote(operaciones)
        if not resultado_lote.get("exito"):
            return json.dumps({
                "success": False,
                "reason": f"El lote falló en la operación #{resultado_lote.get('fallo_en')}",
                "detail": resultado_lote,
            }, ensure_ascii=False, indent=2)

        if simulacion:
            return json.dumps({
                "success": True,
                "simulacion": True,
                "operaciones_ejecutadas": len(operaciones),
                "detail": resultado_lote,
            }, ensure_ascii=False, indent=2)

        commit_res = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "simulacion": False,
            "operaciones_ejecutadas": len(operaciones),
            "detail": resultado_lote,
            "commit": commit_res,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] lote_quirurgico: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.2b: gestionar_bloques  (mover / eliminar bloques por ancla)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def gestionar_bloques(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    operaciones: Annotated[list[dict[str, Any]], (
        "Lista de operaciones ordenadas:\n"
        "- {'tipo': 'eliminar', 'desde': str, 'hasta': str}\n"
        "- {'tipo': 'eliminar_vacios', 'desde': str, 'hasta': str}\n"
        "- {'tipo': 'mover', 'desde': str, 'hasta': str, 'ancla': str, 'posicion': 'antes'|'despues'}"
    )],
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
    simulacion: Annotated[bool, "Si True, ejecuta en memoria y retorna el plan sin escribir a disco"] = False,
) -> str:
    """
    Mueve o elimina bloques contiguos de párrafos identificados por su texto.
    El rango es inclusivo: desde el párrafo que contiene 'desde' hasta el que contiene 'hasta'.
    Si cualquier operación falla, se cancela todo y NO se toca el archivo.
    """
    registro.info("[HERRAMIENTA] gestionar_bloques en %s (%d operaciones, simulacion=%s)",
             ruta_docx, len(operaciones), simulacion)
    try:
        surgeon = MotorDocx(ruta_docx)
        resultado = surgeon.gestionar_bloques(operaciones)
        if not resultado.get("exito"):
            return serializar_respuesta_compacta(resultado)
        if simulacion:
            return json.dumps({
                "success": True,
                "simulacion": True,
                "detail": resultado,
            }, ensure_ascii=False, indent=2)
        commit_result = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "simulacion": False,
            "detail": resultado,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] gestionar_bloques: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.2c: insertar_tabla_apa  (tabla nativa APA 7)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def insertar_tabla_apa(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    texto_ancla: Annotated[str, "Texto del párrafo después del cual se inserta la tabla"],
    encabezados: Annotated[list[str], "Encabezados de columna"],
    filas: Annotated[list[list[str]], "Filas de la tabla (mismo número de columnas que los encabezados)"],
    posicion: Annotated[str, "'after' o 'before' respecto del ancla"] = "after",
    pie_figura: Annotated[str | None, "Etiqueta de tabla en negrita (ej. 'Tabla 2. Operacionalización de variables')"] = None,
    nota: Annotated[str | None, "Nota al pie de la tabla en cursiva"] = None,
    tamano_fuente: Annotated[int, "Tamaño de fuente en puntos"] = 9,
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
    simulacion: Annotated[bool, "Si True, ejecuta en memoria y no escribe a disco"] = False,
) -> str:
    """
    Inserta una tabla con formato APA 7 (tres líneas horizontales, sin mallas verticales),
    encabezado en negrita y repetible entre páginas.
    """
    registro.info("[HERRAMIENTA] insertar_tabla_apa en %s (%dx%d)", ruta_docx, len(filas) + 1, len(encabezados))
    try:
        surgeon = MotorDocx(ruta_docx)
        resultado = surgeon.insertar_tabla_apa(
            anchor_text=texto_ancla,
            headers=encabezados,
            rows=filas,
            position=posicion,
            caption=pie_figura,
            note=nota,
            font_size=tamano_fuente,
        )
        if not resultado.get("success"):
            return serializar_respuesta_compacta(resultado)
        if simulacion:
            resultado["simulacion"] = True
            return json.dumps(resultado, ensure_ascii=False, indent=2)
        commit_result = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "simulacion": False,
            "detail": resultado,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] insertar_tabla_apa: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.2d: insertar_bloques  (títulos, párrafos, viñetas, referencias)
# ─────────────────────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.2c2: gestionar_tablas  (reemplazar / editar tablas existentes)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def gestionar_tablas(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    operaciones: Annotated[list[dict[str, Any]], (
        "Lista de operaciones atómicas. Cada una localiza la tabla con "
        "'indice' (1-based), 'caption' (texto del párrafo anterior) o 'ancla'.\n"
        "- {'tipo':'informacion','indice':1}\n"
        "- {'tipo':'reemplazar','indice':1,'headers':[...],'rows':[[...]],'font_size':9}\n"
        "- {'tipo':'editar_celda','indice':1,'fila':2,'columna':3,'texto':'...',"
        "'negrita':false,'cursiva':false,'alineacion':'left'|'center'|'right'}\n"
        "- {'tipo':'establecer_encabezados','indice':1,'headers':[...]}\n"
        "- {'tipo':'establecer_fila','indice':1,'fila':2,'valores':[...]}\n"
        "- {'tipo':'establecer_columna','indice':1,'columna':2,'valores':[...]}\n"
        "- {'tipo':'agregar_fila','indice':1,'valores':[...],'posicion':'final'|'inicio'|N}\n"
        "- {'tipo':'eliminar_fila','indice':1,'fila':2}\n"
        "- {'tipo':'agregar_columna','indice':1,'encabezado':'...','valores':[...],"
        "'posicion':'final'|'inicio'|N}\n"
        "- {'tipo':'eliminar_columna','indice':1,'columna':2}\n"
        "- {'tipo':'eliminar_tabla','indice':1}"
    )],
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
    simulacion: Annotated[bool, "Si True, ejecuta en memoria y no escribe a disco"] = False,
) -> str:
    """
    Gestiona tablas existentes sin recrear el documento: reemplaza una tabla completa,
    edita celdas, agrega o elimina filas/columnas y actualiza encabezados. Las operaciones
    son atómicas: si una falla, se revierte todo el lote y no se toca el archivo.
    """
    registro.info("[HERRAMIENTA] gestionar_tablas en %s (%d operaciones, simulacion=%s)",
             ruta_docx, len(operaciones), simulacion)
    try:
        surgeon = MotorDocx(ruta_docx)
        resultado = surgeon.gestionar_tablas(operaciones)
        if not resultado.get("exito"):
            return serializar_respuesta_compacta(resultado)
        if simulacion or resultado.get("operaciones_aplicadas", 0) == 0:
            return json.dumps({
                "success": True,
                "simulacion": simulacion,
                "detail": resultado,
            }, ensure_ascii=False, indent=2)
        commit_result = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "simulacion": False,
            "detail": resultado,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] gestionar_tablas: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def insertar_bloques(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    texto_ancla: Annotated[str, "Texto del párrafo de anclaje en el cuerpo"],
    bloques: Annotated[list[dict[str, Any]], (
        "Secuencia de bloques. Cada uno admite: tipo "
        "('titulo1'|'titulo2'|'titulo3'|'parrafo'|'vineta'|'referencia'|'centrado'|'salto'|'vacio'), "
        "texto, negrita, cursiva, alineacion, sangria, colgante, antes, despues, tamano, para_id"
    )],
    posicion: Annotated[str, "'after' o 'before' respecto del ancla"] = "after",
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
    simulacion: Annotated[bool, "Si True, ejecuta en memoria y no escribe a disco"] = False,
) -> str:
    """
    Inserta varios bloques estructurados en una sola operación atómica.
    Los títulos usan Heading1/Heading2/Heading3 y el cuerpo Times New Roman 12.
    Soporta **negrita** y *cursiva* dentro del texto.
    """
    registro.info("[HERRAMIENTA] insertar_bloques en %s (%d bloques)", ruta_docx, len(bloques))
    try:
        surgeon = MotorDocx(ruta_docx)
        resultado = surgeon.insertar_bloques(texto_ancla, bloques, posicion)
        if not resultado.get("exito"):
            return serializar_respuesta_compacta(resultado)
        if simulacion:
            return json.dumps({
                "success": True,
                "simulacion": True,
                "detail": resultado,
            }, ensure_ascii=False, indent=2)
        commit_result = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "simulacion": False,
            "detail": resultado,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] insertar_bloques: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.2e: editar_titulos  (renombrar y normalizar títulos del cuerpo)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def editar_titulos(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    cambios: Annotated[list[dict[str, Any]], (
        "Lista de cambios: {'buscar': str, 'nuevo': str, 'estilo': 'Heading1'|'Heading2', "
        "'ocurrencia': int, 'alineacion': 'left'|'center'}"
    )],
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
    simulacion: Annotated[bool, "Si True, ejecuta en memoria y no escribe a disco"] = False,
) -> str:
    """
    Renombra títulos existentes y los normaliza a Heading1/Heading2.
    Solo opera sobre párrafos hijos directos de <w:body>: nunca toca el índice.
    Si un cambio falla, se revierte todo el lote.
    """
    registro.info("[HERRAMIENTA] editar_titulos en %s (%d cambios)", ruta_docx, len(cambios))
    try:
        surgeon = MotorDocx(ruta_docx)
        resultado = surgeon.editar_titulos(cambios)
        if not resultado.get("exito"):
            return serializar_respuesta_compacta(resultado)
        if simulacion:
            return json.dumps({
                "success": True,
                "simulacion": True,
                "detail": resultado,
            }, ensure_ascii=False, indent=2)
        commit_result = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "simulacion": False,
            "detail": resultado,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] editar_titulos: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.2f: reconstruir_indice  (entradas TOC desde títulos reales)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def reconstruir_indice(
    ruta_docx: Annotated[str, "Ruta al .docx objetivo"],
    nivel_maximo: Annotated[int, "Profundidad máxima de títulos a incluir (1-3)"] = 2,
    titulo: Annotated[str, "Título visible del índice (vacío = sin título)"] = "ÍNDICE",
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
    simulacion: Annotated[bool, "Si True, ejecuta en memoria y no escribe a disco"] = False,
) -> str:
    """
    Reconstruye las entradas cacheadas del campo TOC a partir de los títulos
    reales del cuerpo (Ttulo1/Ttulo2/Ttulo3). Conserva el campo TOC, agrega
    marcadores internos para los PAGEREF y marca settings.xml para que Word
    actualice los números de página al abrir el documento.
    """
    registro.info("[HERRAMIENTA] reconstruir_indice en %s (niveles=%d)", ruta_docx, nivel_maximo)
    try:
        surgeon = MotorDocx(ruta_docx)
        resultado = surgeon.reconstruir_indice(max_level=nivel_maximo, title=titulo)
        if not resultado.get("exito"):
            return serializar_respuesta_compacta(resultado)
        if simulacion:
            return json.dumps({
                "success": True,
                "simulacion": True,
                "detail": resultado,
            }, ensure_ascii=False, indent=2)
        commit_result = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "simulacion": False,
            "detail": resultado,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] reconstruir_indice: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.3: ensamblar_documento_maestro
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def ensamblar_documento_maestro(
    docx_plantilla: Annotated[str, "Ruta al .docx plantilla maestro (ej. Indice LTHDA)"],
    docx_hoja_presentacion: Annotated[str, "Ruta al .docx con la hoja membretada oficial"],
    docx_contenido_cuerpo: Annotated[str, "Ruta al .docx con el cuerpo desarrollado"],
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir la plantilla)"] = None,
    limite_portada_parrafos: Annotated[int, "Máximo de párrafos de portada a extraer"] = 30,
    ancla_indice: Annotated[str, "Texto que identifica el inicio del índice"] = "Índice",
    ancla_cuerpo: Annotated[str, "Texto que identifica el inicio del cuerpo"] = "Resumen",
    identificador_cuerpo: Annotated[str, "Palabra clave para desambiguar el cuerpo real"] = "EmpleaTEC",
) -> str:
    """
    Ensambla quirúrgicamente una plantilla maestra con portada institucional y cuerpo completo:
    - Extrae la portada oficial y transplanta los logos a word/media remapeando sus relaciones rId.
    - Preserva intacto el Índice oficial de la plantilla docente.
    - Sustituye las instrucciones de la plantilla por el contenido desarrollado formal en APA 7
      (Times New Roman 12, justificado, 1.5 interlineado y sangría francesa en bibliografía).
    - Ejecuta un commit seguro con respaldo automático timestamped.
    """
    registro.info("[HERRAMIENTA] ensamblar_documento_maestro en %s", docx_plantilla)
    try:
        surgeon = MotorDocx(docx_plantilla)
        res_ensamblado = surgeon.ensamblar_plantilla_maestra(
            ruta_hoja_presentacion=docx_hoja_presentacion,
            ruta_contenido_cuerpo=docx_contenido_cuerpo,
            limite_portada_parrafos=limite_portada_parrafos,
            ancla_indice=ancla_indice,
            ancla_cuerpo_destino=ancla_cuerpo,
            ancla_cuerpo_origen=ancla_cuerpo,
            identificador_cuerpo_origen=identificador_cuerpo,
        )
        if not res_ensamblado.get("success"):
            return serializar_respuesta_compacta(res_ensamblado)

        commit_res = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "ensamblado": res_ensamblado,
            "commit": commit_res,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] ensamblar_documento_maestro: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 4.4: exportar_a_markdown
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def exportar_a_markdown(
    ruta_docx: Annotated[str, "Ruta al archivo .docx a convertir en Markdown"],
    ruta_salida: Annotated[str | None, "Ruta de salida para el archivo .md (None = mismo nombre .md)"] = None,
) -> str:
    """
    Convierte un documento .docx a formato Markdown usando el motor MarkItDown,
    preservando encabezados, tablas, listas y enlaces sin modificar ni borrar el DOCX original.
    """
    registro.info("[HERRAMIENTA] exportar_a_markdown en %s -> %s", ruta_docx, ruta_salida)
    try:
        surgeon = MotorDocx(ruta_docx)
        res = surgeon.exportar_a_markdown(ruta_salida)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] exportar_a_markdown: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 5: list_apa_templates  (descubrimiento)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def listar_plantillas_apa() -> str:
    """
    Devuelve el catálogo completo de plantillas APA 7ª disponibles
    para inject_apa_structure, con su descripción y parámetros especiales.
    """
    catalog_out = {
        k: {
            "description": v,
            "extra_params": _PARAMETROS_EXTRA.get(k, {}),
        }
        for k, v in CATALOGO_PLANTILLAS.items()
    }
    return serializar_respuesta_compacta(catalog_out)


_PARAMETROS_EXTRA: dict[str, dict] = {
    "figure_label": {"figure_number": "int — número de figura (ej. 3)"},
    "figure_note":  {"note_text": "str — puede diferir de 'content'"},
}


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 6: run_xpath  (poder bruto para operaciones avanzadas)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def ejecutar_xpath(
    ruta_docx: Annotated[str, "Ruta al .docx"],
    expresion_xpath: Annotated[str, "Expresión XPath usando prefijos w:, w14:, r:, etc."],
) -> str:
    """
    Ejecuta una expresión XPath arbitraria sobre el document.xml y devuelve
    los resultados como lista de tags legibles con su texto y atributos.

    Útil para exploración avanzada y diagnóstico quirúrgico.

    Ejemplos de XPath útiles:
    - '//w:p[@w14:paraId]'                    → párrafos con paraId
    - '//w:r[w:rPr/w:b]//w:t'               → runs en negrita
    - '//w:pStyle[@w:val="Heading1"]/..'     → párrafos con Heading1
    - '//w:t[contains(text(), "Conclusión")]' → texto que contiene "Conclusión"
    """
    registro.info("[HERRAMIENTA] run_xpath: %s", expresion_xpath)
    try:
        surgeon = MotorDocx(ruta_docx)
        nodes = surgeon.buscar_por_xpath(expresion_xpath)

        results = []
        for node in nodes[:50]:   # limitar salida a 50 nodos
            text = node.text or ""
            tag  = node.tag
            attrs = dict(node.attrib)
            results.append({
                "tag":   tag,
                "text":  text,
                "attrs": attrs,
            })

        return serializar_toon({
            "xpath":        expresion_xpath,
            "total_found":  len(nodes),
            "shown":        len(results),
            "results":      results,
        })

    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] run_xpath: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 7: surgical_style_edit  (Full Format Control)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def editar_estilo(
    ruta_docx: Annotated[str, "Ruta al .docx a operar"],
    expresion_xpath: Annotated[str, "XPath exacto del párrafo (w:p) o run (w:r) a modificar"],
    propiedades: Annotated[dict, "JSON con propiedades a aplicar (align, size, font, bold, italic, indent_left, indent_hanging)"],
    ruta_salida: Annotated[str | None, "Ruta de salida. Si es None sobreescribe el original"] = None,
) -> str:
    """
    Inyecta o modifica propiedades de estilo avanzadas (OOXML) directamente en el 
    árbol XML en la ubicación indicada por XPath, creando los nodos necesarios
    (w:pPr, w:rPr) si no existen, sin tocar el texto.
    
    properties debe ser un diccionario que soporte las claves:
    - align (str): 'left', 'center', 'right', 'both'
    - size (int): tamaño de fuente en medios puntos (ej. 24 para 12pt)
    - font (str): nombre de la fuente (ej. 'Arial')
    - bold (bool): True/False
    - italic (bool): True/False
    - indent_left (int): sangría izquierda en twips (1 cm = ~567 twips)
    - indent_hanging (int): sangría francesa en twips
    """
    registro.info("[HERRAMIENTA] surgical_style_edit: %s", expresion_xpath)
    try:
        surgeon = MotorDocx(ruta_docx)
        style_result = surgeon.editar_estilo_quirurgico(expresion_xpath, propiedades)

        if not style_result.get("success", False) or style_result.get("nodes_modified", 0) == 0:
            return json.dumps({
                "success": False,
                "reason": "No se aplicaron cambios.",
                "detail": style_result,
            }, ensure_ascii=False, indent=2)

        commit_result = surgeon.commit_changes(ruta_salida)

        return json.dumps({
            "success": True,
            "style_edit": style_result,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)

    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] surgical_style_edit: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def editar_diseno_seccion(
    ruta_archivo: Annotated[str, "Ruta al .docx"],
    margenes_twips: Annotated[dict[str, int] | None, "Margenes {top, bottom, left, right} en twips"] = None,
    tamano_pagina_twips: Annotated[dict[str, int] | None, "Tamano {w, h} en twips"] = None,
    es_numeracion_apa: Annotated[bool, "Inyecta numeracion APA en esquina superior derecha"] = False,
) -> str:
    """Ajusta margenes, tamano de hoja y numeracion APA en secciones (//w:sectPr) y encabezados."""
    registro.info("[HERRAMIENTA] edit_section_layout: %s", ruta_archivo)
    try:
        surgeon = MotorDocx(ruta_archivo)
        res = surgeon.editar_diseno_seccion(
            margins_twips=margenes_twips,
            page_size_twips=tamano_pagina_twips,
            enforce_apa_page_number=es_numeracion_apa,
        )
        if res["secciones_modificadas"] > 0 or res["encabezados_modificados"] > 0:
            surgeon.commit_changes()
        return (
            f"OK: {res['secciones_modificadas']} secciones y "
            f"{res['encabezados_modificados']} encabezados actualizados"
        )
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] edit_section_layout: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def normalizar_estilos_lote(
    ruta_archivo: Annotated[str, "Ruta al .docx"],
    xpath_objetivo: Annotated[str | None, "XPath de nodos w:p o w:r en document.xml"] = None,
    es_actualizar_predeterminados: Annotated[bool, "Actualiza docDefaults y Normal en word/styles.xml"] = False,
    nombre_fuente: Annotated[str | None, "Fuente (ej. 'Times New Roman')"] = None,
    tamano_medios_puntos: Annotated[int | None, "Tamano en medios puntos (ej. 24 = 12pt)"] = None,
    alineacion: Annotated[str | None, "Alineacion: left, center, right, both"] = None,
    interlineado: Annotated[int | None, "Interlineado en 240avos (ej. 480 = doble)"] = None,
    espacio_posterior: Annotated[int | None, "Espacio posterior en twips (ej. 0)"] = None,
) -> str:
    """Normaliza estilos globales en styles.xml y/o nodos XPath en document.xml en una llamada."""
    registro.info("[HERRAMIENTA] batch_normalize_styles: %s", ruta_archivo)
    try:
        surgeon = MotorDocx(ruta_archivo)
        res = surgeon.normalizar_estilos_lote(
            target_xpath=xpath_objetivo,
            update_doc_defaults=es_actualizar_predeterminados,
            set_font=nombre_fuente,
            set_size_half_pts=tamano_medios_puntos,
            set_align=alineacion,
            set_line_spacing=interlineado,
            set_space_after=espacio_posterior,
        )
        if res["nodos_actualizados"] > 0:
            surgeon.commit_changes()
        return f"OK: {res['nodos_actualizados']} nodos actualizados"
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] batch_normalize_styles: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 8: inspect_images
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def inspeccionar_imagenes(
    ruta_docx: Annotated[str, "Ruta al .docx a operar"],
) -> str:
    """
    Escanea el documento y extrae todas las imágenes referenciadas en el XML.
    Útil para encontrar el rId y el nombre físico de una imagen antes de reemplazarla.
    """
    registro.info("[HERRAMIENTA] inspect_images")
    try:
        surgeon = MotorDocx(ruta_docx)
        images = surgeon.inspeccionar_imagenes()
        return json.dumps({
            "success": True,
            "total_images": len(images),
            "images": images
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] inspect_images: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})

# ─────────────────────────────────────────────────────────────────────────────
# TOOL 9: surgical_replace_image  (Opción A)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def reemplazar_imagen(
    ruta_docx: Annotated[str, "Ruta al .docx a operar"],
    id_relacion: Annotated[str | None, "El Relationship ID (ej. 'rId5') de la imagen a reemplazar. Puede ser None si se usa zip_target"],
    ruta_imagen_nueva: Annotated[str, "Ruta a la nueva imagen local"],
    destino_zip: Annotated[str | None, "Ruta directa en el ZIP (ej. 'word/media/image3.jpeg') si no se conoce el r_id. Útil para imágenes en headers."] = None,
    ruta_salida: Annotated[str | None, "Ruta de salida. Si es None sobreescribe el original"] = None,
) -> str:
    """Reemplaza físicamente una imagen dentro del paquete DOCX."""
    registro.info("[HERRAMIENTA] surgical_replace_image: %s / %s con %s", id_relacion, destino_zip, ruta_imagen_nueva)
    try:
        surgeon = MotorDocx(ruta_docx)
        replace_result = surgeon.reemplazar_imagen_quirurgica(id_relacion, ruta_imagen_nueva, zip_target=destino_zip)
        
        if not replace_result.get("success", False):
            return serializar_respuesta_compacta(replace_result)
            
        commit_result = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "replace": replace_result,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] surgical_replace_image: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})

# ─────────────────────────────────────────────────────────────────────────────
# TOOL 10: surgical_inject_image  (Opción B)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def inyectar_imagen(
    ruta_docx: Annotated[str, "Ruta al .docx a operar"],
    expresion_xpath: Annotated[str, "XPath exacto del párrafo (w:p) donde inyectar la imagen"],
    ruta_imagen_nueva: Annotated[str, "Ruta a la nueva imagen local"],
    ruta_salida: Annotated[str | None, "Ruta de salida. Si es None sobreescribe el original"] = None,
) -> str:
    """Inyecta una imagen completamente nueva en el párrafo especificado."""
    registro.info("[HERRAMIENTA] surgical_inject_image: %s en %s", ruta_imagen_nueva, expresion_xpath)
    try:
        surgeon = MotorDocx(ruta_docx)
        inject_result = surgeon.inyectar_imagen_quirurgica(expresion_xpath, ruta_imagen_nueva)
        
        if not inject_result.get("success", False):
            return serializar_respuesta_compacta(inject_result)
            
        commit_result = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": True,
            "inject": inject_result,
            "commit": commit_result,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] surgical_inject_image: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# TOOL 11: inject_toc  (Tabla de Contenido Automática)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def inyectar_tabla_contenido(
    ruta_docx: Annotated[str, "Ruta al .docx donde insertar la tabla de contenido"],
    texto_ancla: Annotated[str, "Texto del párrafo ancla (ej. 'INDICE' o 'Tabla de Contenido')"],
    rango_encabezados: Annotated[str, "Rango de headings a incluir, formato 'min-max' (ej. '1-3')"] = "1-3",
    titulo: Annotated[str, "Título visible sobre la tabla de contenido (vacío = sin título)"] = "",
    posicion: Annotated[str, "'before', 'after' o 'replace'"] = "replace",
    ruta_salida: Annotated[str | None, "Ruta de salida. Si es None sobreescribe el original"] = None,
) -> str:
    """
    Inyecta una Tabla de Contenido (TOC) nativa de Word en el documento.

    Genera un campo TOC OOXML completo con:
    - \\o "1-3" → niveles de heading a incluir
    - \\h → hipervínculos internos
    - \\z → ocultar números de página en vista web
    - \\u → usar estilos de outline

    La TOC se actualiza automáticamente al abrir el documento en Word
    (Word mostrará un aviso para actualizar los campos).

    Parámetros:
    - anchor_text: texto del párrafo que servirá de ancla (ej. 'INDICE')
    - heading_range: '1-3' incluye Heading 1, 2 y 3
    - position: 'replace' sustituye el párrafo ancla por la TOC
    """
    registro.info("[HERRAMIENTA] inject_toc: anchor=%r, range=%s, position=%s",
             texto_ancla, rango_encabezados, posicion)
    try:
        from copy import deepcopy

        from lxml import etree as _etree

        surgeon = MotorDocx(ruta_docx)
        body = surgeon.tree.find(qn("w", "body"))
        if body is None:
            return json.dumps({"error": "No se encontró <w:body>"}, ensure_ascii=False)

        # Localizar el párrafo ancla
        anchor_para = None
        anchor_idx = -1
        for idx, child in enumerate(body):
            if child.tag != qn("w", "p"):
                continue
            para_text = "".join(
                (t.text or "") for t in child.iter(qn("w", "t"))
            )
            if texto_ancla in para_text:
                anchor_para = child
                anchor_idx = idx
                break

        if anchor_para is None:
            return json.dumps({
                "success": False,
                "error": f"No se encontró párrafo con texto: {texto_ancla!r}"
            }, ensure_ascii=False, indent=2)

        # Construir los nodos de la TOC
        toc_nodes = []

        # 1. Título opcional
        if titulo:
            title_xml = f'''
            <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:pPr>
                    <w:jc w:val="center"/>
                </w:pPr>
                <w:r>
                    <w:rPr>
                        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"
                                  w:cs="Times New Roman" w:eastAsia="Times New Roman"/>
                        <w:b/>
                        <w:sz w:val="28"/>
                        <w:szCs w:val="28"/>
                    </w:rPr>
                    <w:t>{titulo}</w:t>
                </w:r>
            </w:p>'''
            toc_nodes.append(_etree.fromstring(title_xml.strip()))

        # 2. SDT con el campo TOC
        sdt_xml = f'''
        <w:sdt xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:sdtPr>
                <w:docPartObj>
                    <w:docPartGallery w:val="Table of Contents"/>
                    <w:docPartUnique/>
                </w:docPartObj>
            </w:sdtPr>
            <w:sdtContent>
                <w:p>
                    <w:r>
                        <w:fldChar w:fldCharType="begin"/>
                    </w:r>
                    <w:r>
                        <w:instrText xml:space="preserve"> TOC \\o "{rango_encabezados}" \\h \\z \\u </w:instrText>
                    </w:r>
                    <w:r>
                        <w:fldChar w:fldCharType="separate"/>
                    </w:r>
                    <w:r>
                        <w:rPr>
                            <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
                            <w:sz w:val="24"/>
                        </w:rPr>
                        <w:t>Actualice este campo para ver la tabla de contenido (Ctrl+A, F9)</w:t>
                    </w:r>
                    <w:r>
                        <w:fldChar w:fldCharType="end"/>
                    </w:r>
                </w:p>
            </w:sdtContent>
        </w:sdt>'''
        toc_nodes.append(_etree.fromstring(sdt_xml.strip()))

        # 3. Inyectar en la posición correcta
        if posicion == "replace":
            body.remove(anchor_para)
            for offset, node in enumerate(toc_nodes):
                body.insert(anchor_idx + offset, deepcopy(node))
        elif posicion == "after":
            for offset, node in enumerate(toc_nodes):
                body.insert(anchor_idx + 1 + offset, deepcopy(node))
        elif posicion == "before":
            for offset, node in enumerate(toc_nodes):
                body.insert(anchor_idx + offset, deepcopy(node))

        # 4. Marcar updateFields en settings.xml para auto-actualizar la TOC
        surgeon._dirty = True

        # 5. Commit
        commit_result = surgeon.commit_changes(ruta_salida)

        return json.dumps({
            "success": True,
            "toc_heading_range": rango_encabezados,
            "title": titulo or "(sin título)",
            "position": posicion,
            "anchor_index": anchor_idx,
            "commit": commit_result,
            "note": "Al abrir en Word, haga clic derecho sobre la TOC → 'Actualizar campo' para poblar las entradas."
        }, ensure_ascii=False, indent=2)

    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] inject_toc: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


ejecutor_lucero = EjecutorHerramientas()

# ─────────────────────────────────────────────────────────────────────────────
# LUCERO PRO STACK TOOLS (Universal Bridge)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
async def leer_documento(
    ruta_archivo: Annotated[str, "Ruta al documento (DOCX, PDF, PPTX, TXT)"],
    tipo_extraccion: Annotated[str, "Tipo: full_text, metadata, tables, all"] = "full_text",
    linea_inicio: Annotated[int | None, "Linea inicial base 1 (opcional)"] = None,
    linea_fin: Annotated[int | None, "Linea final inclusiva (opcional)"] = None,
    consulta_busqueda: Annotated[str | None, "Texto a buscar con contexto acotado (opcional)"] = None,
    solo_esquema: Annotated[bool, "Si es True, devuelve solo indice estructural ligero"] = False,
    desplazamiento: Annotated[int, "Desplazamiento inicial en caracteres para paginacion"] = 0,
    limite: Annotated[int, "Maximo de caracteres por pagina (default 8000)"] = 8000,
) -> str:
    """Lee un documento completo, por rango de lineas numeradas, por busqueda acotada o solo su indice."""
    res = await ejecutor_lucero.ejecutar(
        "mcp",
        "lectura",
        {
            "ruta_archivo": ruta_archivo,
            "tipo_extraccion": tipo_extraccion,
            "linea_inicio": linea_inicio,
            "linea_fin": linea_fin,
            "consulta_busqueda": consulta_busqueda,
            "solo_esquema": solo_esquema,
            "desplazamiento": desplazamiento,
            "limite": limite,
        },
    )
    return serializar_respuesta_compacta(
        res,
        limite=max(500, limite),
        nota_paginacion=f"Usa desplazamiento={desplazamiento + limite} o linea_inicio/linea_fin en leer_documento.",
    )


@mcp.tool()
def obtener_esquema_documento(
    ruta_archivo: Annotated[str, "Ruta absoluta al archivo (DOCX, PPTX, XLSX, PDF, TXT)"],
    max_elementos: Annotated[int, "Maximo de elementos estructurales a devolver"] = 100,
) -> str:
    """Devuelve un indice ligero (encabezados, diapositivas, hojas o paginas) con su linea o indice."""
    try:
        esquema = _navegar_obtener_esquema_documento(ruta_archivo, max_elementos=max_elementos)
        return serializar_toon(esquema)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] obtener_esquema_documento: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def buscar_en_documento(
    ruta_archivo: Annotated[str, "Ruta absoluta al archivo (DOCX, PPTX, XLSX, PDF, TXT)"],
    consulta: Annotated[str, "Texto a buscar dentro del documento"],
    lineas_contexto: Annotated[int, "Lineas de margen superior e inferior por coincidencia"] = 2,
    max_coincidencias: Annotated[int, "Maximo de coincidencias a devolver"] = 20,
) -> str:
    """Busca texto en un documento y devuelve coincidencias numeradas con contexto acotado."""
    try:
        res = _navegar_buscar_en_documento(
            ruta_archivo,
            consulta=consulta,
            lineas_contexto=lineas_contexto,
            max_coincidencias=max_coincidencias,
        )
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] buscar_en_documento: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})

@mcp.tool()
async def escribir_documento(
    ruta_archivo: Annotated[str, "Ruta donde guardar el documento"],
    contenido: Annotated[str, "Contenido a escribir (admite sintaxis Markdown para DOCX)"],
    formato: Annotated[str, "Formato: docx, md, txt"] = "docx",
    es_anexar: Annotated[bool, "Anexar al archivo existente"] = False,
    es_cifrar: Annotated[bool, "Cifrar la salida usando AES-256"] = False,
    contrasena: Annotated[str, "Contrasena de cifrado (si es_cifrar es True)"] = ""
) -> str:
    """Escribe o modifica documentos con soporte completo de formato."""
    parametros = {
        "ruta_archivo": ruta_archivo,
        "contenido": contenido,
        "formato": formato,
        "anexar": es_anexar,
        "cifrar": es_cifrar,
        "contrasena": contrasena,
    }
    res = await ejecutor_lucero.ejecutar("mcp", "escritura", parametros)
    return serializar_respuesta_compacta(res)

@mcp.tool()
async def transformar_documento(
    ruta_origen: Annotated[str, "Ruta al documento de origen"],
    formato_destino: Annotated[str, "Formato destino: pdf, docx, md"],
    ruta_salida: Annotated[str | None, "Ruta de salida personalizada opcional"] = None
) -> str:
    """Convierte entre formatos de documento (por ejemplo, DOCX a PDF o Markdown)."""
    res = await ejecutor_lucero.ejecutar("mcp", "transformacion", {
        "ruta_origen": ruta_origen,
        "formato_destino": formato_destino,
        "ruta_salida": ruta_salida,
    })
    return serializar_respuesta_compacta(res)

@mcp.tool()
async def cifrar_documento(
    ruta_archivo: Annotated[str, "Ruta al archivo a cifrar"],
    contrasena: Annotated[str, "Contrasena para cifrado AES-256"],
    ruta_salida: Annotated[str | None, "Ruta de salida personalizada opcional"] = None
) -> str:
    """Cifra documentos con AES-256-GCM y derivacion PBKDF2."""
    res = await ejecutor_lucero.ejecutar("mcp", "cifrado", {"ruta_archivo": ruta_archivo, "contrasena": contrasena, "ruta_salida": ruta_salida})
    return serializar_respuesta_compacta(res)

# ─────────────────────────────────────────────────────────────────────────────
# HERRAMIENTAS DE NIVEL ÉLITE (TIERS 1-5)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
async def comparar_documentos(
    ctx: Context,
    rutas_documentos: Annotated[list[str], "Lista de rutas absolutas de los archivos a comparar (PDF, DOCX, TXT, MD)"],
) -> str:
    """
    Compara de forma inteligente múltiples documentos de gestión pública para identificar
    puntos en común, contradicciones explícitas y vacíos de información (gaps).
    """
    from .herramientas_elite import comparar_documentos_impl
    registro.info("[HERRAMIENTA] compare_documents: %d archivos", len(rutas_documentos))
    try:
        res = await comparar_documentos_impl(rutas_documentos, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] compare_documents: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def extraer_selectivo(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta absoluta al archivo a analizar (PDF, DOCX, TXT, MD)"],
    tipo_extraccion: Annotated[str, "Tipo de información a extraer: 'dates', 'tables', 'metadata', 'names' u otra específica"],
) -> str:
    """
    Extrae selectivamente del documento la información solicitada sin devolver todo el texto completo.
    Especialmente útil para aislar fechas, tablas o nombres de personas/organizaciones de forma limpia.
    """
    from .herramientas_elite import extraer_selectivo_impl
    registro.info("[HERRAMIENTA] extract_selective: %s (%s)", ruta_documento, tipo_extraccion)
    try:
        res = await extraer_selectivo_impl(ruta_documento, tipo_extraccion, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] extract_selective: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def detectar_conflictos(
    ctx: Context,
    rutas_documentos: Annotated[list[str], "Lista de rutas absolutas a los archivos a analizar de forma cruzada"],
) -> str:
    """
    Detecta discrepancias, inconsistencias conceptuales o discrepancias de datos (ej. montos discrepantes o
    fechas contradictorias para un mismo suceso) entre múltiples documentos.
    """
    from .herramientas_elite import detectar_conflictos_impl
    registro.info("[HERRAMIENTA] detect_conflicts: %d archivos", len(rutas_documentos))
    try:
        res = await detectar_conflictos_impl(rutas_documentos, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] detect_conflicts: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def generar_resumen(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta absoluta al documento a resumir"],
    tipo_resumen: Annotated[str, "Tipo de resumen: 'executive' (resumen ejecutivo), 'detailed' (analítico) o 'bullets' (viñetas)"] = "executive",
) -> str:
    """
    Genera un resumen inteligente y adaptado al tipo solicitado en español para un documento largo.
    """
    from .herramientas_elite import generar_resumen_impl
    registro.info("[HERRAMIENTA] generate_summary: %s (%s)", ruta_documento, tipo_resumen)
    try:
        res = await generar_resumen_impl(ruta_documento, tipo_resumen, ctx=ctx)
        return serializar_respuesta_compacta({"resumen": res})
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] generate_summary: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def crear_lista_verificacion(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta absoluta al documento que contiene los lineamientos o directivas"],
) -> str:
    """
    Analiza un documento de directrices, requerimientos o contrato y genera una lista de verificación (checklist)
    de tareas e hitos estructurada en JSON.
    """
    from .herramientas_elite import crear_checklist_impl
    registro.info("[HERRAMIENTA] create_checklist: %s", ruta_documento)
    try:
        res = await crear_checklist_impl(ruta_documento, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] create_checklist: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def extraer_linea_tiempo(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta absoluta al documento"],
) -> str:
    """
    Extrae todos los eventos con fecha de un documento de forma estructurada y los ordena cronológicamente.
    """
    from .herramientas_elite import extraer_cronograma_impl
    registro.info("[HERRAMIENTA] extract_timeline: %s", ruta_documento)
    try:
        res = await extraer_cronograma_impl(ruta_documento, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] extract_timeline: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def generar_rubrica(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta al documento de evaluación o guías"],
) -> str:
    """
    Crea una tabla estructurada de rúbrica de evaluación con criterios, niveles de desempeño
    y ponderaciones basados en el texto provisto.
    """
    from .herramientas_elite import generar_rubrica_impl
    registro.info("[HERRAMIENTA] generate_rubric: %s", ruta_documento)
    try:
        res = await generar_rubrica_impl(ruta_documento, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] generate_rubric: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def fusion_inteligente(
    ctx: Context,
    rutas_documentos: Annotated[list[str], "Lista de rutas de documentos a fusionar"],
) -> str:
    """
    Fusiona el contenido e información clave de múltiples documentos relacionados eliminando duplicidades
    y redactando un texto maestro consolidado en formato Markdown.
    """
    from .herramientas_elite import fusion_inteligente_impl
    registro.info("[HERRAMIENTA] smart_merge: %d archivos", len(rutas_documentos))
    try:
        res = await fusion_inteligente_impl(rutas_documentos, ctx=ctx)
        return serializar_respuesta_compacta({"merged_content": res})
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] smart_merge: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def validar_estructura(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta al documento a validar"],
) -> str:
    """
    Valida la estructura formal del documento, reportando errores estructurales graves,
    advertencias menores y otorgando una calificación general del diseño del contenido de 0 a 100.
    """
    from .herramientas_elite import validar_estructura_impl
    registro.info("[HERRAMIENTA] validate_structure: %s", ruta_documento)
    try:
        res = await validar_estructura_impl(ruta_documento, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] validate_structure: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def puntuar_calidad_ocr(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta al documento digitalizado o con OCR"],
) -> str:
    """
    Evalúa la calidad del texto extraído en busca de artefactos de OCR corruptos,
    caracteres extraños o errores tipográficos sistemáticos del escaneo.
    """
    from .herramientas_elite import calidad_ocr_impl
    registro.info("[HERRAMIENTA] ocr_quality_score: %s", ruta_documento)
    try:
        res = await calidad_ocr_impl(ruta_documento, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] ocr_quality_score: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def referencia_cruzada(
    ctx: Context,
    rutas_documentos: Annotated[list[str], "Lista de rutas de los documentos a mapear"],
) -> str:
    """
    Mapea referencias y relaciones implícitas o explícitas entre un conjunto de documentos.
    Identifica de qué forma se mencionan, citan o contradicen.
    """
    from .herramientas_elite import mapa_referencias_impl
    registro.info("[HERRAMIENTA] cross_reference: %d archivos", len(rutas_documentos))
    try:
        res = await mapa_referencias_impl(rutas_documentos, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] cross_reference: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def verificar_completitud(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta al documento a auditar"],
    secciones_esperadas: Annotated[list[str], "Lista de secciones obligatorias a buscar (ej: ['Antecedentes', 'Presupuesto'])"],
) -> str:
    """
    Analiza si el documento contiene un listado específico de secciones requeridas,
    indicando cuáles faltan y cómo completarlas.
    """
    from .herramientas_elite import verificacion_completitud_impl
    registro.info("[HERRAMIENTA] completeness_check: %s", ruta_documento)
    try:
        res = await verificacion_completitud_impl(ruta_documento, secciones_esperadas, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] completeness_check: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def procesar_lote(
    ctx: Context,
    ruta_carpeta: Annotated[str, "Ruta absoluta a la carpeta con documentos"],
    accion: Annotated[str, "Operación a realizar: 'resumen', 'cronograma' o 'calidad'"],
    filtro_extension: Annotated[str, "Filtro de extensión (ej. '.pdf', '.docx' o '*')"] = "*",
) -> str:
    """
    Procesa por lotes todos los documentos de una carpeta aplicando una acción específica
    y devolviendo un reporte consolidado.
    """
    from .herramientas_elite import procesar_lote_impl
    registro.info("[HERRAMIENTA] batch_process: %s (%s)", ruta_carpeta, accion)
    try:
        res = await procesar_lote_impl(ruta_carpeta, accion, filtro_extension, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] batch_process: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def seguimiento_versiones(
    ctx: Context,
    ruta_documento_1: Annotated[str, "Ruta al documento de la versión anterior"],
    ruta_documento_2: Annotated[str, "Ruta al documento de la versión actual"],
) -> str:
    """
    Identifica de forma conceptual los cambios, adiciones, eliminaciones o reformulaciones
    entre dos versiones del mismo archivo.
    """
    from .herramientas_elite import seguimiento_versiones_impl
    registro.info("[HERRAMIENTA] version_tracking: %s vs %s", ruta_documento_1, ruta_documento_2)
    try:
        res = await seguimiento_versiones_impl(ruta_documento_1, ruta_documento_2, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] version_tracking: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def crear_indice(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta al documento"],
) -> str:
    """
    Genera un índice temático y conceptual estructurado de temas clave discutidos en el documento.
    """
    from .herramientas_elite import crear_indice_impl
    registro.info("[HERRAMIENTA] create_index: %s", ruta_documento)
    try:
        res = await crear_indice_impl(ruta_documento, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] create_index: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def extraer_relaciones(
    ctx: Context,
    rutas_documentos: Annotated[list[str], "Lista de rutas de documentos"],
) -> str:
    """
    Extrae un grafo relacional de personas, organizaciones, fechas, leyes y conceptos clave
    entrelazados en la documentación.
    """
    from .herramientas_elite import extraer_relaciones_impl
    registro.info("[HERRAMIENTA] extract_relationships: %d archivos", len(rutas_documentos))
    try:
        res = await extraer_relaciones_impl(rutas_documentos, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] extract_relationships: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def generar_pares_pregunta_respuesta(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta al documento"],
) -> str:
    """
    Genera de forma automática pares estructurados de Preguntas y Respuestas esperadas sobre el
    contenido del documento para facilitar entrenamiento o autoevaluación.
    """
    from .herramientas_elite import generar_preguntas_respuestas_impl
    registro.info("[HERRAMIENTA] generate_qa_pairs: %s", ruta_documento)
    try:
        res = await generar_preguntas_respuestas_impl(ruta_documento, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] generate_qa_pairs: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def crear_resumen_ejecutivo(
    ctx: Context,
    rutas_documentos: Annotated[list[str], "Lista de rutas de expedientes o documentos"],
) -> str:
    """
    Consolida un informe ejecutivo analítico ultra-condensado de 1 página a partir de múltiples
    documentos o carpetas complejas.
    """
    from .herramientas_elite import briefing_ejecutivo_impl
    registro.info("[HERRAMIENTA] create_executive_brief: %d archivos", len(rutas_documentos))
    try:
        res = await briefing_ejecutivo_impl(rutas_documentos, ctx=ctx)
        return serializar_respuesta_compacta({"briefing": res})
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] create_executive_brief: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
async def generar_acciones(
    ctx: Context,
    ruta_documento: Annotated[str, "Ruta al documento"],
) -> str:
    """
    Extrae tareas accionables detalladas del documento con responsables implícitos y plazos inferidos.
    """
    from .herramientas_elite import generar_items_accion_impl
    registro.info("[HERRAMIENTA] generate_action_items: %s", ruta_documento)
    try:
        res = await generar_items_accion_impl(ruta_documento, ctx=ctx)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] generate_action_items: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


# ─────────────────────────────────────────────────────────────────────────────
# HERRAMIENTAS PPT-MASTER (HERMANO NATIVO DE PRESENTACIONES)
# ─────────────────────────────────────────────────────────────────────────────

@mcp.tool()
def pptx_inspeccionar_diapositivas(
    ruta_pptx: Annotated[str, "Ruta absoluta al archivo .pptx a inspeccionar"],
    desplazamiento: Annotated[int, "Indice de diapositiva inicial (base 0) para paginacion"] = 0,
    limite: Annotated[int, "Maximo de diapositivas a devolver por llamada"] = 20,
) -> str:
    """Inspecciona diapositivas de un .pptx devolviendo formas, tablas, notas y coordenadas en cm."""
    registro.info("[HERRAMIENTA] pptx_inspect_slides: %s (offset=%d, limit=%d)", ruta_pptx, desplazamiento, limite)
    try:
        cirujano = MotorPptx(ruta_pptx)
        diapositivas = cirujano.inspeccionar_diapositivas()
        paginado = paginar_lista(diapositivas, inicio=desplazamiento, limite=limite)
        resultado = {
            "archivo": Path(ruta_pptx).name,
            "total_diapositivas": paginado["total"],
            "offset": desplazamiento,
            "hay_mas": paginado["hay_mas"],
            "siguiente_offset": paginado.get("siguiente_inicio"),
            "diapositivas": paginado["elementos"],
        }
        return serializar_toon(
            resultado,
            nota_paginacion=f"Usa offset={desplazamiento + limite} en pptx_inspect_slides para ver mas diapositivas.",
        )
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] pptx_inspect_slides: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def pptx_reemplazar_texto(
    ruta_pptx: Annotated[str, "Ruta al archivo .pptx"],
    texto_busqueda: Annotated[str, "Texto exacto a buscar en formas o celdas de tabla"],
    texto_reemplazo: Annotated[str, "Nuevo texto que reemplazara al objetivo"],
    ruta_salida: Annotated[str | None, "Ruta de salida opcional. Si se omite, sobrescribe el archivo"] = None,
) -> str:
    """Reemplaza texto en formas o tablas de un .pptx preservando el formato de runs."""
    registro.info("[HERRAMIENTA] pptx_surgical_replace: %s ('%s' -> '%s')", ruta_pptx, texto_busqueda, texto_reemplazo)
    try:
        cirujano = MotorPptx(ruta_pptx)
        total = cirujano.reemplazo_quirurgico_texto(
            texto_buscar=texto_busqueda,
            texto_reemplazo=texto_reemplazo,
            ruta_salida=ruta_salida
        )
        diff_compacto = generar_diff_compacto(
            texto_busqueda,
            texto_reemplazo,
            etiqueta=Path(ruta_pptx).name,
        ) if total > 0 else ""
        return serializar_respuesta_compacta({
            "exito": total > 0,
            "reemplazos_realizados": total,
            "archivo_salida": ruta_salida or ruta_pptx,
            "diff": diff_compacto,
        })
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] pptx_surgical_replace: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def pptx_inyectar_imagen(
    ruta_pptx: Annotated[str, "Ruta al archivo .pptx"],
    indice_diapositiva: Annotated[int, "Indice de la diapositiva (base 1)"],
    ruta_imagen: Annotated[str, "Ruta absoluta de la imagen a insertar"],
    izquierda_cm: Annotated[float, "Posicion horizontal en centimetros desde el borde izquierdo"],
    superior_cm: Annotated[float, "Posicion vertical en centimetros desde el borde superior"],
    ancho_cm: Annotated[float | None, "Ancho en centimetros (opcional)"] = None,
    alto_cm: Annotated[float | None, "Alto en centimetros (opcional)"] = None,
    ruta_salida: Annotated[str | None, "Ruta de salida opcional"] = None,
) -> str:
    """
    Inyecta una imagen o grafica con coordenadas metricas exactas en una diapositiva especifica.
    """
    registro.info("[HERRAMIENTA] pptx_inject_image: %s (slide=%d, img=%s)", ruta_pptx, indice_diapositiva, ruta_imagen)
    try:
        cirujano = MotorPptx(ruta_pptx)
        exito = cirujano.inyectar_imagen_diapositiva(
            indice_diapositiva=indice_diapositiva,
            ruta_imagen=ruta_imagen,
            izquierda_cm=izquierda_cm,
            arriba_cm=superior_cm,
            ancho_cm=ancho_cm,
            alto_cm=alto_cm,
            ruta_salida=ruta_salida
        )
        return json.dumps({
            "exito": exito,
            "diapositiva": indice_diapositiva,
            "archivo_salida": ruta_salida or ruta_pptx
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] pptx_inject_image: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def pptx_renderizar_latex(
    formula_latex: Annotated[str, "Expresion matematica en sintaxis LaTeX"],
    ruta_salida_png: Annotated[str, "Ruta del archivo PNG resultante"],
    dpi: Annotated[int, "Resolucion en puntos por pulgada (default 300)"] = 300,
    color_hex: Annotated[str, "Color hexadecimal de la fuente (default '000000')"] = "000000",
    fondo_hex: Annotated[str, "Color hexadecimal de fondo (default 'FFFFFF')"] = "FFFFFF",
    es_transparente: Annotated[bool, "Si es True, aplica transparencia alfa al fondo"] = True,
) -> str:
    """
    Renderiza una ecuacion matematica en sintaxis LaTeX a una imagen PNG de alta definicion (300 DPI)
    con fondo transparente mediante la cadena de proveedores de PPT-Master (CodeCogs, QuickLaTeX, MathPad).
    """
    registro.info("[HERRAMIENTA] pptx_render_latex: %s -> %s", formula_latex, ruta_salida_png)
    try:
        resultado = MotorPptx.renderizar_formula_latex(
            formula_latex=formula_latex,
            ruta_salida_png=ruta_salida_png,
            dpi=dpi,
            color_hex=color_hex,
            fondo_hex=fondo_hex,
            hacer_transparente=es_transparente
        )
        return serializar_respuesta_compacta(resultado)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] pptx_render_latex: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def pptx_compilar_desde_svg(
    rutas_svg: Annotated[list[str], "Lista de rutas de diapositivas en formato SVG"],
    ruta_salida_pptx: Annotated[str, "Ruta de la presentacion .pptx a generar"],
    formato_lienzo: Annotated[str, "Formato de lienzo (default 'ppt169')"] = "ppt169",
    es_formas_nativas: Annotated[bool, "Si es True, genera formas DrawingML editables nativas"] = True,
    transicion: Annotated[str, "Efecto de transicion de diapositiva (default 'fade')"] = "fade",
) -> str:
    """
    Compila un conjunto de diapositivas disenadas en SVG a una presentacion PowerPoint editable
    utilizando el compilador DrawingML de PPT-Master, garantizando nitidez vectorial a cualquier escala.
    """
    registro.info("[HERRAMIENTA] pptx_compile_from_svg: %d diapositivas -> %s", len(rutas_svg), ruta_salida_pptx)
    try:
        exito = MotorPptx.compilar_desde_svg(
            archivos_svg=rutas_svg,
            ruta_salida_pptx=ruta_salida_pptx,
            formato_lienzo=formato_lienzo,
            formas_nativas=es_formas_nativas,
            transicion=transicion
        )
        return json.dumps({
            "exito": exito,
            "archivo_salida": ruta_salida_pptx,
            "total_diapositivas": len(rutas_svg)
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] pptx_compile_from_svg: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def pptx_a_markdown(
    ruta_pptx: Annotated[str, "Ruta al archivo .pptx"],
    ruta_salida_md: Annotated[str | None, "Ruta opcional para guardar el Markdown"] = None,
) -> str:
    """
    Extrae el contenido completo de una presentacion PPTX a Markdown estructurado,
    incluyendo titulos, texto por diapositiva, tablas y notas del orador.
    """
    registro.info("[HERRAMIENTA] pptx_to_markdown: %s", ruta_pptx)
    try:
        md = MotorPptx.extraer_a_markdown(ruta_pptx, ruta_salida_md=ruta_salida_md)
        return json.dumps({
            "exito": True,
            "archivo": ruta_pptx,
            "archivo_salida": ruta_salida_md,
            "longitud_caracteres": len(md),
            "markdown": md
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] pptx_to_markdown: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def pptx_a_svg(
    ruta_pptx: Annotated[str, "Ruta al archivo .pptx"],
    ruta_directorio_salida: Annotated[str, "Carpeta donde se guardaran los archivos SVG de cada diapositiva"],
) -> str:
    """
    Convierte una presentacion PPTX en una coleccion de archivos SVG individuales
    leyendo directamente el arbol OOXML sin requerir PowerPoint instalado.
    """
    registro.info("[HERRAMIENTA] pptx_to_svg: %s -> %s", ruta_pptx, ruta_directorio_salida)
    try:
        res = MotorPptx.convertir_a_svg(ruta_pptx, ruta_directorio_salida)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] pptx_to_svg: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def inspeccionar_hojas_excel(
    ruta_excel: Annotated[str, "Ruta absoluta al archivo .xlsx"],
) -> str:
    """
    Inspecciona la totalidad de hojas de un libro Excel:
    nombre, visibilidad, dimensiones, total de filas y columnas con datos, tablas y celdas combinadas.
    """
    registro.info("[HERRAMIENTA] inspect_excel_sheets: %s", ruta_excel)
    try:
        res = MotorXlsx.inspeccionar_hojas_archivo(ruta_excel)
        return serializar_toon(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] inspect_excel_sheets: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def inspeccionar_celdas_excel(
    ruta_excel: Annotated[str, "Ruta absoluta al archivo .xlsx"],
    nombre_hoja: Annotated[str | None, "Nombre de la hoja a inspeccionar (opcional, por defecto activa)"] = None,
    rango_celdas: Annotated[str | None, "Rango de celdas matricial (ej. 'A1:M60', opcional)"] = None,
    max_filas: Annotated[int, "Numero maximo de filas a retornar"] = 100,
) -> str:
    """
    Inspecciona en profundidad un rango de celdas o filas de una hoja de calculo:
    extrae valores, formulas, tipos de datos y metadatos de estilo.
    """
    registro.info("[HERRAMIENTA] inspect_excel_cells: %s (hoja=%s, rango=%s)", ruta_excel, nombre_hoja, rango_celdas)
    try:
        res = MotorXlsx.inspeccionar_celdas_archivo(ruta_excel, nombre_hoja, rango_celdas, max_filas)
        return serializar_toon(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] inspect_excel_cells: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def reemplazar_celda_excel(
    ruta_excel: Annotated[str, "Ruta absoluta al archivo .xlsx"],
    coordenada: Annotated[str, "Coordenada de la celda a reemplazar (ej. 'C14')"],
    valor_nuevo: Annotated[str, "Nuevo valor a asignar"],
    nombre_hoja: Annotated[str | None, "Nombre de la hoja (opcional, por defecto activa)"] = None,
    es_formula: Annotated[bool, "Si es True, el nuevo valor se trata como formula matematica"] = False,
    ruta_salida: Annotated[str | None, "Ruta de salida (opcional, por defecto sobrescribe in-place)"] = None,
) -> str:
    """
    Modifica atomicamente una celda en una hoja de Excel garantizando el principio
    de ZERO FORMAT LOSS: preserva intactas la fuente, bordes, rellenos y alineacion original.
    """
    registro.info("[HERRAMIENTA] surgical_replace_excel_cell: %s en %s -> %s", ruta_excel, coordenada, valor_nuevo)
    try:
        res = MotorXlsx.reemplazar_celda_archivo(ruta_excel, coordenada, valor_nuevo, nombre_hoja, es_formula, ruta_salida)
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] surgical_replace_excel_cell: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def inyectar_tabla_excel(
    ruta_excel: Annotated[str, "Ruta absoluta al archivo .xlsx"],
    celda_inicio: Annotated[str, "Coordenada superior izquierda donde iniciara la tabla (ej. 'A1')"],
    encabezados: Annotated[list[str], "Lista de encabezados de la tabla"],
    filas: Annotated[list[list[Any]], "Matriz de datos con las filas a inyectar"],
    nombre_hoja: Annotated[str | None, "Nombre de la hoja (opcional, por defecto activa)"] = None,
    nombre_tabla: Annotated[str | None, "Nombre descriptivo de la tabla (opcional)"] = None,
    es_estilo_aurora: Annotated[bool, "Si es True, aplica paleta de estilos sobrios del Aldraverso"] = False,
    ruta_salida: Annotated[str | None, "Ruta de salida (opcional, por defecto sobrescribe in-place)"] = None,
) -> str:
    """
    Inyecta una tabla o conjunto de datos estructurados en una hoja de calculo,
    con autoajuste inteligente de anchos de columna y preservacion de formulas.
    """
    registro.info("[HERRAMIENTA] surgical_inject_excel_table: %s en %s (%d filas)", ruta_excel, celda_inicio, len(filas))
    try:
        res = MotorXlsx.inyectar_tabla_archivo(
            ruta_excel, celda_inicio, encabezados, filas, nombre_hoja, nombre_tabla, es_estilo_aurora, ruta_salida
        )
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] surgical_inject_excel_table: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def buscar_reemplazar_excel(
    ruta_excel: Annotated[str, "Ruta absoluta al archivo .xlsx"],
    texto_busqueda: Annotated[str, "Texto o cadena a buscar"],
    texto_reemplazo: Annotated[str, "Texto de reemplazo"],
    nombre_hoja: Annotated[str | None, "Nombre de la hoja especifica (None = todas las hojas)"] = None,
    es_coincidencia_exacta: Annotated[bool, "Si es True, la celda debe coincidir exactamente con search_text"] = False,
    ruta_salida: Annotated[str | None, "Ruta de salida (opcional, por defecto sobrescribe in-place)"] = None,
) -> str:
    """
    Busca y reemplaza cadenas de texto en las celdas de una o todas las hojas del libro,
    conservando intactas las formulas, fuentes, colores, bordes y formatos numericos.
    """
    registro.info("[HERRAMIENTA] surgical_search_replace_excel: %s ('%s' -> '%s')", ruta_excel, texto_busqueda, texto_reemplazo)
    try:
        res = MotorXlsx.buscar_reemplazar_archivo(
            ruta_excel, texto_busqueda, texto_reemplazo, nombre_hoja, es_coincidencia_exacta, ruta_salida
        )
        return serializar_respuesta_compacta(res)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] surgical_search_replace_excel: %s", exc, exc_info=True)
        return serializar_respuesta_compacta({"error": str(exc)})


@mcp.tool()
def normalizar_evidencia_academica(
    ruta_docx: Annotated[str, "Ruta al archivo .docx a normalizar"],
    materia: Annotated[str, "Nombre de la materia (ej. Programación Web)"],
    evidencia: Annotated[str, "Nombre de la evidencia"],
    alumnos: Annotated[list[str], "Lista de alumnos con número de control"],
    unidad: Annotated[str, "Unidad de la asignatura"],
    docente: Annotated[str, "Nombre del docente con grado"],
    fecha: Annotated[str, "Ciudad y fecha (ej. Naranjos, Ver., noviembre 2026)"],
    entradas_indice: Annotated[list[list[Any]], "Lista de entradas del índice [[texto, nivel, pagina], ...]"],
    ancla_fin_indice: Annotated[str, "Texto que identifica el inicio del cuerpo tras el índice"] = "Introducción",
    carrera: Annotated[str, "Nombre de la carrera"] = "INGENIERÍA EN TECNOLOGÍAS DE LA INFORMACIÓN Y COMUNICACIONES",
    ruta_salida: Annotated[str | None, "Ruta de salida (None = sobreescribir)"] = None,
) -> str:
    """
    Normaliza de forma integral una evidencia académica según estándares TecNM y APA 7:
    1. Reestructura la portada institucional (cuadro de texto) colocando la información en el
       renglón debajo de cada enunciado y eliminando cualquier duplicación residual.
    2. Inyecta salto de página formal tras la portada (Página 1).
    3. Construye el Índice General formal con tabuladores punteados (leader='dot') y salto de página (Página 2).
    4. Garantiza que el contenido del cuerpo arranque limpio en la Página 3.
    """
    try:
        from .normalizador_academico import (
            estructurar_indice_general,
            estructurar_portada_institucional,
            limpiar_cuerpo_y_titulos_apa,
        )
        surgeon = MotorDocx(ruta_docx)
        exito_portada = estructurar_portada_institucional(
            motor=surgeon,
            materia=materia,
            evidencia=evidencia,
            alumnos=alumnos,
            unidad=unidad,
            docente=docente,
            fecha=fecha,
            carrera=carrera,
        )
        entradas_tuplas = [(item[0], int(item[1]), int(item[2])) for item in entradas_indice]
        exito_indice = estructurar_indice_general(
            motor=surgeon,
            entradas=entradas_tuplas,
            ancla_fin_indice=ancla_fin_indice,
        )
        res_limpieza = limpiar_cuerpo_y_titulos_apa(surgeon)
        commit_res = surgeon.commit_changes(ruta_salida)
        return json.dumps({
            "success": exito_portada and exito_indice,
            "portada_normalizada": exito_portada,
            "indice_inyectado": exito_indice,
            "limpieza_cuerpo": res_limpieza,
            "commit": commit_res,
        }, ensure_ascii=False, indent=2)
    except Exception as exc:
        registro.error("[ERROR HERRAMIENTA] normalizar_evidencia_academica: %s", exc, exc_info=True)
        return json.dumps({"error": str(exc)}, ensure_ascii=False)


# ─────────────────────────────────────────────────────────────────────────────
# COMPATIBILIDAD RETROACTIVA (v1.1.0): ALIAS OBSOLETOS EN INGLES
# Se retiran en v2.0.0. Pueden desactivarse con LUCERO_SIN_ALIAS_LEGADOS=1.
# ─────────────────────────────────────────────────────────────────────────────

inspect_xml_tree = inspeccionar_arbol_xml
surgical_replace = reemplazar_texto
lote_quirurgico = reemplazar_texto_lote
inject_apa_structure = inyectar_estructura_apa
commit_changes = confirmar_cambios
list_apa_templates = listar_plantillas_apa
run_xpath = ejecutar_xpath
surgical_style_edit = editar_estilo
edit_section_layout = editar_diseno_seccion
batch_normalize_styles = normalizar_estilos_lote
inspect_images = inspeccionar_imagenes
surgical_replace_image = reemplazar_imagen
surgical_inject_image = inyectar_imagen
inject_toc = inyectar_tabla_contenido
pro_read_document = leer_documento
pro_write_document = escribir_documento
pro_transform_document = transformar_documento
pro_encrypt_document = cifrar_documento
get_document_outline = obtener_esquema_documento
search_in_doc = buscar_en_documento
compare_documents = comparar_documentos
extract_selective = extraer_selectivo
detect_conflicts = detectar_conflictos
smart_merge = fusion_inteligente
validate_structure = validar_estructura
ocr_quality_score = puntuar_calidad_ocr
cross_reference = referencia_cruzada
completeness_check = verificar_completitud
batch_process = procesar_lote
version_tracking = seguimiento_versiones
create_index = crear_indice
extract_relationships = extraer_relaciones
extract_timeline = extraer_linea_tiempo
generate_summary = generar_resumen
generate_qa_pairs = generar_pares_pregunta_respuesta
generate_rubric = generar_rubrica
generate_action_items = generar_acciones
create_checklist = crear_lista_verificacion
create_executive_brief = crear_resumen_ejecutivo
pptx_inspect_slides = pptx_inspeccionar_diapositivas
pptx_surgical_replace = pptx_reemplazar_texto
pptx_inject_image = pptx_inyectar_imagen
pptx_render_latex = pptx_renderizar_latex
pptx_compile_from_svg = pptx_compilar_desde_svg
pptx_to_markdown = pptx_a_markdown
pptx_to_svg = pptx_a_svg
inspect_excel_sheets = inspeccionar_hojas_excel
inspect_excel_cells = inspeccionar_celdas_excel
surgical_replace_excel_cell = reemplazar_celda_excel
surgical_inject_excel_table = inyectar_tabla_excel
surgical_search_replace_excel = buscar_reemplazar_excel

ALIAS_HERRAMIENTAS_OBSOLETAS: dict[str, tuple[str, Callable[..., Any]]] = {
    "inspect_xml_tree": ("inspeccionar_arbol_xml", inspeccionar_arbol_xml),
    "surgical_replace": ("reemplazar_texto", reemplazar_texto),
    "lote_quirurgico": ("reemplazar_texto_lote", reemplazar_texto_lote),
    "inject_apa_structure": ("inyectar_estructura_apa", inyectar_estructura_apa),
    "commit_changes": ("confirmar_cambios", confirmar_cambios),
    "list_apa_templates": ("listar_plantillas_apa", listar_plantillas_apa),
    "run_xpath": ("ejecutar_xpath", ejecutar_xpath),
    "surgical_style_edit": ("editar_estilo", editar_estilo),
    "edit_section_layout": ("editar_diseno_seccion", editar_diseno_seccion),
    "batch_normalize_styles": ("normalizar_estilos_lote", normalizar_estilos_lote),
    "inspect_images": ("inspeccionar_imagenes", inspeccionar_imagenes),
    "surgical_replace_image": ("reemplazar_imagen", reemplazar_imagen),
    "surgical_inject_image": ("inyectar_imagen", inyectar_imagen),
    "inject_toc": ("inyectar_tabla_contenido", inyectar_tabla_contenido),
    "pro_read_document": ("leer_documento", leer_documento),
    "pro_write_document": ("escribir_documento", escribir_documento),
    "pro_transform_document": ("transformar_documento", transformar_documento),
    "pro_encrypt_document": ("cifrar_documento", cifrar_documento),
    "get_document_outline": ("obtener_esquema_documento", obtener_esquema_documento),
    "search_in_doc": ("buscar_en_documento", buscar_en_documento),
    "compare_documents": ("comparar_documentos", comparar_documentos),
    "extract_selective": ("extraer_selectivo", extraer_selectivo),
    "detect_conflicts": ("detectar_conflictos", detectar_conflictos),
    "smart_merge": ("fusion_inteligente", fusion_inteligente),
    "validate_structure": ("validar_estructura", validar_estructura),
    "ocr_quality_score": ("puntuar_calidad_ocr", puntuar_calidad_ocr),
    "cross_reference": ("referencia_cruzada", referencia_cruzada),
    "completeness_check": ("verificar_completitud", verificar_completitud),
    "batch_process": ("procesar_lote", procesar_lote),
    "version_tracking": ("seguimiento_versiones", seguimiento_versiones),
    "create_index": ("crear_indice", crear_indice),
    "extract_relationships": ("extraer_relaciones", extraer_relaciones),
    "extract_timeline": ("extraer_linea_tiempo", extraer_linea_tiempo),
    "generate_summary": ("generar_resumen", generar_resumen),
    "generate_qa_pairs": ("generar_pares_pregunta_respuesta", generar_pares_pregunta_respuesta),
    "generate_rubric": ("generar_rubrica", generar_rubrica),
    "generate_action_items": ("generar_acciones", generar_acciones),
    "create_checklist": ("crear_lista_verificacion", crear_lista_verificacion),
    "create_executive_brief": ("crear_resumen_ejecutivo", crear_resumen_ejecutivo),
    "pptx_inspect_slides": ("pptx_inspeccionar_diapositivas", pptx_inspeccionar_diapositivas),
    "pptx_surgical_replace": ("pptx_reemplazar_texto", pptx_reemplazar_texto),
    "pptx_inject_image": ("pptx_inyectar_imagen", pptx_inyectar_imagen),
    "pptx_render_latex": ("pptx_renderizar_latex", pptx_renderizar_latex),
    "pptx_compile_from_svg": ("pptx_compilar_desde_svg", pptx_compilar_desde_svg),
    "pptx_to_markdown": ("pptx_a_markdown", pptx_a_markdown),
    "pptx_to_svg": ("pptx_a_svg", pptx_a_svg),
    "inspect_excel_sheets": ("inspeccionar_hojas_excel", inspeccionar_hojas_excel),
    "inspect_excel_cells": ("inspeccionar_celdas_excel", inspeccionar_celdas_excel),
    "surgical_replace_excel_cell": ("reemplazar_celda_excel", reemplazar_celda_excel),
    "surgical_inject_excel_table": ("inyectar_tabla_excel", inyectar_tabla_excel),
    "surgical_search_replace_excel": ("buscar_reemplazar_excel", buscar_reemplazar_excel),
}


def _registrar_alias_compatibilidad() -> None:
    """Registra alias obsoletos en FastMCP salvo que se desactiven explicitamente."""
    desactivar = os.getenv("LUCERO_SIN_ALIAS_LEGADOS", "").strip().lower()
    if desactivar in {"1", "true", "si", "yes", "on"}:
        return
    for nombre_legado, (nombre_nuevo, funcion) in ALIAS_HERRAMIENTAS_OBSOLETAS.items():
        mcp.add_tool(
            funcion,
            name=nombre_legado,
            description=(
                f"[OBSOLETO] Alias de compatibilidad de '{nombre_nuevo}' "
                f"(se retirara en v2.0). Usa '{nombre_nuevo}'."
            ),
        )


_registrar_alias_compatibilidad()


# ─────────────────────────────────────────────────────────────────────────────
# ENTRYPOINT
# ─────────────────────────────────────────────────────────────────────────────

def ejecutar_servidor() -> None:
    registro.info("Iniciando LUCERO v1.1.0 MCP Server...")
    mcp.run()


ejecutar = ejecutar_servidor

if __name__ == "__main__":
    ejecutar_servidor()
