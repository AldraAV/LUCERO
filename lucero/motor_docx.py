"""
surgeon.py — Motor quirúrgico de manipulación XML.
Opera directamente sobre el document.xml del contenedor DOCX
usando lxml + XPath para precisión de nodo. Zero format loss.
"""

from __future__ import annotations

import copy
import io
import shutil
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

from .utilidades import NS, DiccionarioJson, obtener_registro, qn, validar_docx

registro = obtener_registro("lucero.motor_docx")

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTES
# ─────────────────────────────────────────────────────────────────────────────
DOCUMENTO_WORD  = "word/document.xml"
RELACIONES_WORD      = "word/_rels/document.xml.rels"
TIPOS_CONTENIDO  = "[Content_Types].xml"
PARTES_REQUERIDAS = {DOCUMENTO_WORD, TIPOS_CONTENIDO}


# ─────────────────────────────────────────────────────────────────────────────
# CLASE PRINCIPAL
# ─────────────────────────────────────────────────────────────────────────────

class MotorDocx:
    """
    Abre un .docx en memoria, expone el árbol XML como lxml.Element
    y permite cirugías XPath sin reescribir partes intactas del ZIP.
    """

    def __init__(self, docx_path: str | Path) -> None:
        self.path = Path(docx_path)
        validar_docx(self.path)
        self._zip_bytes: bytes = self.path.read_bytes()
        self._tree: etree._Element | None = None
        self._rels_tree: etree._Element | None = None
        self._content_types_tree: etree._Element | None = None
        self._dirty: bool = False
        self.pending_writes: dict[str, bytes] = {}
        registro.info("MotorDocx inicializado para: %s", self.path.name)

    # ── Propiedad lazy: árbol del document.xml ────────────────────────────────
    @property
    def tree(self) -> etree._Element:
        if self._tree is None:
            self._tree = self._cargar_xml(DOCUMENTO_WORD)
            registro.debug("document.xml parseado (%d nodos raíz)", len(self._tree))
        return self._tree

    @property
    def rels_tree(self) -> etree._Element:
        if self._rels_tree is None:
            self._rels_tree = self._cargar_xml(RELACIONES_WORD)
        return self._rels_tree

    @property
    def arbol_tipos_contenido(self) -> etree._Element:
        if self._content_types_tree is None:
            self._content_types_tree = self._cargar_xml(TIPOS_CONTENIDO)
        return self._content_types_tree

    def _asegurar_tipo_contenido(self, extension: str, content_type: str) -> None:
        """
        Asegura que la extension tenga su tipo MIME registrado en [Content_Types].xml.
        Previene excepciones de KeyError en visores OOXML y python-docx.
        """
        ext = extension.lstrip(".").lower()
        ct_tree = self.arbol_tipos_contenido
        ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"
        for elem in ct_tree.findall(f".//{{{ns_ct}}}Default"):
            if (elem.get("Extension") or "").lower() == ext:
                return
        nuevo_default = etree.SubElement(ct_tree, f"{{{ns_ct}}}Default")
        nuevo_default.set("Extension", ext)
        nuevo_default.set("ContentType", content_type)
        self._dirty = True
        registro.debug("Registrado nuevo Content-Type en [Content_Types].xml: .%s -> %s", ext, content_type)

    def _cargar_xml(self, member: str) -> etree._Element:
        with zipfile.ZipFile(io.BytesIO(self._zip_bytes)) as z:
            raw = z.read(member)
        parser = etree.XMLParser(remove_blank_text=False, recover=True)
        return etree.fromstring(raw, parser)

    def _serialize_xml(self, element: etree._Element) -> bytes:
        return etree.tostring(
            element,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    # ── Inspección del árbol ──────────────────────────────────────────────────

    def inspeccionar_arbol(self, max_paragraphs: int = 100) -> list[DiccionarioJson]:
        """
        Devuelve el mapa estructural de párrafos y runs del document.xml.
        Incluye: índice, paraId, estilo, texto completo y runs individuales.
        """
        registro.info("Inspeccionando árbol XML (max %d párrafos)…", max_paragraphs)
        body = self.tree.find(qn("w", "body"))
        if body is None:
            raise RuntimeError("document.xml no contiene <w:body>")

        paragraphs = body.findall(f".//{qn('w', 'p')}")[:max_paragraphs]
        result: list[DiccionarioJson] = []

        for idx, para in enumerate(paragraphs):
            # estilo
            ppr = para.find(qn("w", "pPr"))
            style_id = None
            if ppr is not None:
                ps = ppr.find(qn("w", "pStyle"))
                if ps is not None:
                    style_id = ps.get(qn("w", "val"))

            # paraId (w14)
            para_id = para.get(f"{{{NS['w14']}}}paraId") or para.get(f"{{{NS['w']}}}rsidR")

            # runs
            runs_data: list[DiccionarioJson] = []
            for r_idx, run in enumerate(para.findall(qn("w", "r"))):
                rpr = run.find(qn("w", "rPr"))
                if rpr is not None:
                    b_el = rpr.find(qn("w", "b"))
                    bold_val = (b_el is not None and b_el.get(qn("w", "val"), "true").lower() not in ("0", "false"))
                    i_el = rpr.find(qn("w", "i"))
                    italic_val = (i_el is not None and i_el.get(qn("w", "val"), "true").lower() not in ("0", "false"))
                    u_el = rpr.find(qn("w", "u"))
                    underline_val = (u_el is not None and u_el.get(qn("w", "val"), "none").lower() not in ("0", "none", "false"))
                    strike_el = rpr.find(qn("w", "strike"))
                    strike_val = (strike_el is not None and strike_el.get(qn("w", "val"), "true").lower() not in ("0", "false"))
                else:
                    bold_val = False
                    italic_val = False
                    underline_val = False
                    strike_val = False

                fmt: dict[str, bool] = {
                    "bold":      bold_val,
                    "italic":    italic_val,
                    "underline": underline_val,
                    "strike":    strike_val,
                }
                t_el = run.find(qn("w", "t"))
                text = (t_el.text or "") if t_el is not None else ""
                runs_data.append({
                    "run_index": r_idx,
                    "text": text,
                    "format": fmt,
                    "xpath": f"(//w:body//w:p)[{idx + 1}]/w:r[{r_idx + 1}]",
                })

            full_text = "".join(rd["text"] for rd in runs_data)
            registro.debug("  p[%d] style=%s text=%r", idx, style_id, full_text[:60])

            result.append({
                "para_index": idx,
                "para_id":    para_id,
                "style":      style_id,
                "text":       full_text,
                "runs":       runs_data,
                "xpath":      f"(//w:body//w:p)[{idx + 1}]",
            })

        registro.info("Inspeccion completada: %d parrafos encontrados", len(result))
        return result

    def inspeccionar_imagenes(self) -> list[dict[str, Any]]:
        """Extrae todas las imágenes (a:blip o v:imagedata) del documento."""
        registro.info("Inspeccionando imágenes en el documento...")
        result = []
        
        # Buscar a:blip
        for blip in self.tree.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
            embed = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
            if embed:
                result.append({"rId": embed, "type": "blip"})
                
        # Buscar v:imagedata (formatos viejos / VML)
        for imagedata in self.tree.findall(".//{urn:schemas-microsoft-com:vml}imagedata"):
            embed = imagedata.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            if embed:
                result.append({"rId": embed, "type": "vml"})
                
        # Cruzar con rels para obtener el Target físico
        for item in result:
            rel_node = self.rels_tree.find(f".//{{http://schemas.openxmlformats.org/package/2006/relationships}}Relationship[@Id='{item['rId']}']")
            if rel_node is not None:
                item["target"] = rel_node.get("Target")
                
        # Deduplicar
        unique_results = list({f"{r['rId']}": r for r in result}.values())
        registro.info("Imágenes encontradas: %s", unique_results)
        return unique_results

    def texto_parrafo(self, p_node: etree._Element) -> str:
        """Devuelve el texto completo concatenado de todos los runs de un párrafo."""
        return "".join((t.text or "") for t in p_node.iter(qn("w", "t")))

    # ── Reemplazo quirúrgico de texto ─────────────────────────────────────────

    def reemplazar_quirurgico(
        self,
        texto_objetivo: str,
        texto_reemplazo: str,
        ocurrencia: int = 1,
    ) -> dict[str, Any]:
        """
        Localiza 'target_text' dentro de runs <w:t> y lo reemplaza
        preservando 100% del formato del <w:r> que lo contiene.

        Maneja runs simples Y runs fragmentados (texto dividido entre
        varios <w:r> consecutivos por autocorrección de Word).

        occurrence: qué aparición reemplazar (1 = primera, 2 = segunda, -1 = todas).
        """
        registro.info("reemplazar_quirurgico: %r -> %r (occurrence=%d)",
                 texto_objetivo, texto_reemplazo, ocurrencia)

        if not isinstance(texto_objetivo, str) or texto_objetivo == "":
            raise ValueError("El texto objetivo (target_text) no puede estar vacio.")

        body = self.tree.find(qn("w", "body"))
        if body is None:
            raise RuntimeError("No se encontró <w:body>")

        # 1. Encontrar todas las apariciones a lo largo del documento
        coincidencias: list[dict[str, Any]] = []

        for _p_idx, para in enumerate(body.iter(qn("w", "p"))):
            runs = [
                r for r in para.findall(f".//{qn('w', 'r')}")
                if r.xpath("ancestor::w:p[1]", namespaces=NS)[0] is para
            ]
            if not runs:
                continue

            para_text = "".join(
                (r.find(qn("w", "t")).text or "")
                for r in runs
                if r.find(qn("w", "t")) is not None
            )

            if texto_objetivo not in para_text:
                continue

            # Mapear rangos de caracteres de cada run
            mapa_runs: list[tuple[etree._Element, etree._Element, str, int, int]] = []
            cursor = 0
            for run in runs:
                t_el = run.find(qn("w", "t"))
                if t_el is not None:
                    txt = t_el.text or ""
                    mapa_runs.append((run, t_el, txt, cursor, cursor + len(txt)))
                    cursor += len(txt)

            # Buscar todas las posiciones de target_text en el texto del párrafo
            pos = 0
            while True:
                idx_hallado = para_text.find(texto_objetivo, pos)
                if idx_hallado == -1:
                    break
                idx_fin = idx_hallado + len(texto_objetivo)

                # Verificar si cae dentro de un único run
                en_run_unico = False
                for r, t_el, _txt, r_ini, r_fin in mapa_runs:
                    if r_ini <= idx_hallado and idx_fin <= r_fin:
                        coincidencias.append({
                            "tipo": "single",
                            "para": para,
                            "run": r,
                            "t_el": t_el,
                            "run_ini": r_ini,
                            "run_fin": r_fin,
                            "local_ini": idx_hallado - r_ini,
                            "local_fin": idx_fin - r_ini,
                        })
                        en_run_unico = True
                        break

                if not en_run_unico:
                    coincidencias.append({
                        "tipo": "multi",
                        "para": para,
                        "runs": runs,
                    })

                pos = idx_hallado + len(texto_objetivo)

        count_found = len(coincidencias)
        count_replaced = 0

        # 2. Determinar cuáles coincidencias reemplazar
        indices_a_reemplazar: list[int] = []
        if ocurrencia == -1:
            indices_a_reemplazar = list(range(count_found))
        elif 1 <= ocurrencia <= count_found:
            indices_a_reemplazar = [ocurrencia - 1]

        # 3. Aplicar reemplazos de mayor a menor para evitar corrimientos
        for idx in sorted(indices_a_reemplazar, reverse=True):
            m = coincidencias[idx]
            if m["tipo"] == "single":
                t_el = m["t_el"]
                txt_actual = t_el.text or ""
                nuevo_txt = txt_actual[:m["local_ini"]] + texto_reemplazo + txt_actual[m["local_fin"]:]
                t_el.text = nuevo_txt
                if nuevo_txt.strip() != nuevo_txt:
                    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                count_replaced += 1
                self._dirty = True
            elif m["tipo"] == "multi":
                reemplazado = self._reemplazar_fragmentado(m["runs"], texto_objetivo, texto_reemplazo)
                if reemplazado:
                    count_replaced += 1
                    self._dirty = True

        result = {
            "target": texto_objetivo,
            "replacement": texto_reemplazo,
            "occurrences_found": count_found,
            "occurrences_replaced": count_replaced,
            "dirty": self._dirty,
        }
        registro.info("reemplazar_quirurgico completado: %s", result)
        return result

    def _reemplazar_fragmentado(
        self,
        runs: list[etree._Element],
        target: str,
        replacement: str,
    ) -> bool:
        """
        Intenta reemplazar texto que está fragmentado en múltiples <w:r> consecutivos.
        Junta el texto de todos los runs, localiza el target, y reconstruye
        el primer run con el texto completo, vaciando los demás.
        """
        texts = []
        t_elements: list[tuple[etree._Element, etree._Element]] = []

        for run in runs:
            t_el = run.find(qn("w", "t"))
            if t_el is not None:
                texts.append(t_el.text or "")
                t_elements.append((run, t_el))

        joined = "".join(texts)
        if target not in joined:
            return False

        new_joined = joined.replace(target, replacement, 1)

        # Poner todo el texto en el primer run y vaciar el resto
        if t_elements:
            first_run, first_t = t_elements[0]
            first_t.text = new_joined
            if new_joined.strip() != new_joined:
                first_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            for _, t_el in t_elements[1:]:
                t_el.text = ""
            registro.info("  [MULTI-RUN] fragmentado resuelto, %d runs fusionados",
                     len(t_elements))
            return True
        return False

    # ── Inserción y Clonación Estructural ─────────────────────────────────────

    def insertar_parrafo_clonado(
        self,
        texto_ancla: str,
        segmentos: list[str],
        posicion: str = "despues",
        aparicion: int = 1,
    ) -> dict[str, Any]:
        """
        Inserta un nuevo párrafo clonando el pPr del párrafo ancla y
        creando runs que heredan el formato de los runs originales.
        `aparicion` selecciona la n-ésima coincidencia del ancla (1-based).
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"success": False, "error": "No se encontró <w:body>"}

        anchor_para = self._ubicar_parrafo(texto_ancla, ocurrencia=aparicion)
        if anchor_para is None:
            return {"success": False, "error": f"Ancla {texto_ancla!r} no encontrada"}

        nuevo_p = etree.Element(qn("w", "p"))
        anchor_ppr = anchor_para.find(qn("w", "pPr"))
        if anchor_ppr is not None:
            nuevo_p.append(copy.deepcopy(anchor_ppr))

        anchor_runs = anchor_para.findall(qn("w", "r"))
        for idx, seg in enumerate(segmentos):
            nuevo_r = etree.SubElement(nuevo_p, qn("w", "r"))
            if idx < len(anchor_runs):
                orig_rpr = anchor_runs[idx].find(qn("w", "rPr"))
                if orig_rpr is not None:
                    nuevo_r.append(copy.deepcopy(orig_rpr))
            elif anchor_runs:
                orig_rpr = anchor_runs[-1].find(qn("w", "rPr"))
                if orig_rpr is not None:
                    nuevo_r.append(copy.deepcopy(orig_rpr))

            t_el = etree.SubElement(nuevo_r, qn("w", "t"))
            t_el.text = seg
            if seg.strip() != seg:
                t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

        if posicion.lower() in ("despues", "después", "after"):
            anchor_para.addnext(nuevo_p)
        else:
            anchor_para.addprevious(nuevo_p)

        self._dirty = True
        return {"success": True, "insertado": True, "segmentos": len(segmentos)}

    # ── Lotes Atómicos de Operaciones ─────────────────────────────────────────

    def aplicar_lote(self, operaciones: list[dict[str, Any]]) -> dict[str, Any]:
        """
        Aplica un lote de operaciones atómicas sobre el documento.
        Si alguna operación falla, se revierten todos los cambios en memoria.
        """
        arbol_respaldo = copy.deepcopy(self._tree) if self._tree is not None else None
        rels_respaldo = copy.deepcopy(self._rels_tree) if self._rels_tree is not None else None
        dirty_respaldo = self._dirty
        escrituras_respaldo = dict(self.pending_writes)

        for idx, op in enumerate(operaciones):
            tipo = op.get("tipo")
            if tipo == "reemplazar":
                objetivo = op.get("objetivo", "")
                reemplazo = op.get("reemplazo", "")
                ocurrencia = op.get("ocurrencia", op.get("aparicion", op.get("occurrence", 1)))
                if not isinstance(objetivo, str) or objetivo == "":
                    self._tree = arbol_respaldo
                    self._rels_tree = rels_respaldo
                    self._dirty = dirty_respaldo
                    self.pending_writes = escrituras_respaldo
                    return {
                        "exito": False,
                        "fallo_en": idx + 1,
                        "error": f"El campo 'objetivo' es obligatorio y no puede estar vacio en la operacion {idx + 1}.",
                    }
                res = self.reemplazar_quirurgico(
                    texto_objetivo=objetivo,
                    texto_reemplazo=reemplazo,
                    ocurrencia=ocurrencia,
                )
                if res.get("occurrences_replaced", 0) == 0:
                    self._tree = arbol_respaldo
                    self._rels_tree = rels_respaldo
                    self._dirty = dirty_respaldo
                    self.pending_writes = escrituras_respaldo
                    return {
                        "exito": False,
                        "fallo_en": idx + 1,
                        "error": f"No se encontró el texto objetivo en la operación {idx + 1}: {objetivo!r}",
                    }
            elif tipo == "insertar_parrafo":
                ancla = op.get("texto_ancla", "")
                segmentos = op.get("segmentos", [])
                posicion = op.get("posicion", "despues")
                res = self.insertar_parrafo_clonado(
                    texto_ancla=ancla,
                    segmentos=segmentos,
                    posicion=posicion,
                )
                if not res.get("success"):
                    self._tree = arbol_respaldo
                    self._rels_tree = rels_respaldo
                    self._dirty = dirty_respaldo
                    self.pending_writes = escrituras_respaldo
                    return {
                        "exito": False,
                        "fallo_en": idx + 1,
                        "error": res.get("error", "Error al insertar párrafo"),
                    }
            else:
                self._tree = arbol_respaldo
                self._rels_tree = rels_respaldo
                self._dirty = dirty_respaldo
                self.pending_writes = escrituras_respaldo
                return {
                    "exito": False,
                    "fallo_en": idx + 1,
                    "error": f"Tipo de operación desconocido: {tipo!r}",
                }

        return {"exito": True, "operaciones_aplicadas": len(operaciones)}

    # ── Gestión de Bloques (mover / eliminar) y Tablas APA ────────────────────

    @staticmethod
    def _texto_de_nodo(nodo: Any) -> str:
        return "".join((t.text or "") for t in nodo.iter(qn("w", "t")))

    def _ubicar_parrafo(
        self,
        texto: str,
        desde_nodo: Any | None = None,
        ocurrencia: int = 1,
    ) -> Any | None:
        """Devuelve el n-ésimo <w:p> cuyo texto contiene `texto`."""
        body = self.tree.find(qn("w", "body"))
        if body is None or not texto:
            return None
        hijos = list(body)
        inicio = 0
        if desde_nodo is not None and desde_nodo in hijos:
            inicio = hijos.index(desde_nodo)
        encontrados = 0
        for el in hijos[inicio:]:
            if el.tag == qn("w", "p") and texto in self._texto_de_nodo(el):
                encontrados += 1
                if encontrados >= max(1, ocurrencia):
                    return el
        return None

    def gestionar_bloques(self, operaciones: list[dict[str, Any]]) -> dict[str, Any]:
        """
        Mueve o elimina bloques contiguos de párrafos identificados por su texto.
        Operaciones atómicas: si una falla, se revierte todo el lote.
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"exito": False, "error": "No se encontró <w:body>"}

        arbol_respaldo = copy.deepcopy(self._tree)
        rels_respaldo = copy.deepcopy(self._rels_tree)
        dirty_respaldo = self._dirty
        escrituras_respaldo = dict(self.pending_writes)

        def _revertir(idx: int, mensaje: str) -> dict[str, Any]:
            self._tree = arbol_respaldo
            self._rels_tree = rels_respaldo
            self._dirty = dirty_respaldo
            self.pending_writes = escrituras_respaldo
            return {"exito": False, "fallo_en": idx + 1, "error": mensaje}

        aplicadas = 0
        for idx, op in enumerate(operaciones):
            tipo = (op.get("tipo") or "").lower()
            desde = op.get("desde", "")
            hasta = op.get("hasta") or desde
            ocurrencia = int(op.get("ocurrencia", 1))

            if tipo == "eliminar_vacios":
                hijos = list(body)
                if desde:
                    p_ini = self._ubicar_parrafo(desde, ocurrencia=ocurrencia)
                    if p_ini is None:
                        return _revertir(idx, f"No se encontró el párrafo inicial: {desde!r}")
                    i = hijos.index(p_ini)
                    if hasta:
                        p_fin = self._ubicar_parrafo(hasta, desde_nodo=p_ini)
                        if p_fin is None:
                            return _revertir(idx, f"No se encontró el párrafo final: {hasta!r}")
                        j = hijos.index(p_fin)
                    else:
                        j = len(hijos) - 1
                else:
                    i, j = -1, len(hijos)
                if j < i:
                    i, j = j, i
                eliminados = 0
                for el in hijos[i + 1:j]:
                    if el.tag != qn("w", "p"):
                        continue
                    if self._texto_de_nodo(el).strip():
                        continue
                    if el.find(f".//{qn('w', 'drawing')}") is not None:
                        continue
                    if el.find(f".//{qn('w', 'pict')}") is not None:
                        continue
                    if el.find(f".//{qn('w', 'br')}") is not None:
                        continue
                    if el.find(f".//{qn('w', 'sectPr')}") is not None:
                        continue
                    if el.find(f".//{qn('w', 'bookmarkStart')}") is not None:
                        continue
                    body.remove(el)
                    eliminados += 1
                aplicadas += 1
                continue

            if not desde:
                return _revertir(idx, "El campo 'desde' es obligatorio.")

            p_ini = self._ubicar_parrafo(desde, ocurrencia=ocurrencia)
            if p_ini is None:
                return _revertir(idx, f"No se encontró el párrafo inicial: {desde!r}")
            p_fin = self._ubicar_parrafo(hasta, desde_nodo=p_ini)
            if p_fin is None:
                return _revertir(idx, f"No se encontró el párrafo final: {hasta!r}")

            hijos = list(body)
            i, j = hijos.index(p_ini), hijos.index(p_fin)
            if j < i:
                i, j = j, i
            nodos = hijos[i:j + 1]
            if any(el.tag == qn("w", "sectPr") for el in nodos):
                return _revertir(idx, "El rango incluye el sectPr final; operación cancelada.")

            if tipo == "eliminar":
                for el in nodos:
                    body.remove(el)
                aplicadas += 1
            elif tipo == "mover":
                ancla_texto = op.get("ancla", "")
                posicion = (op.get("posicion") or "antes").lower()
                ancla = self._ubicar_parrafo(ancla_texto)
                if ancla is None:
                    return _revertir(idx, f"No se encontró el ancla de destino: {ancla_texto!r}")
                if ancla in nodos:
                    return _revertir(idx, "El ancla de destino está dentro del bloque que se mueve.")
                for el in nodos:
                    body.remove(el)
                if posicion in ("antes", "before"):
                    for el in nodos:
                        ancla.addprevious(el)
                else:
                    for el in reversed(nodos):
                        ancla.addnext(el)
                aplicadas += 1
            else:
                return _revertir(idx, f"Tipo de operación desconocido: {tipo!r}")

        self._dirty = True
        return {"exito": True, "operaciones_aplicadas": aplicadas}

    def insertar_tabla_apa(
        self,
        texto_ancla: str,
        encabezados: list[str],
        filas: list[list[str]],
        posicion: str = "after",
        pie_figura: str | None = None,
        nota: str | None = None,
        tamano_fuente: int = 9,
    ) -> dict[str, Any]:
        """Inserta una tabla APA 7 (tres líneas horizontales, sin mallas) tras el ancla."""
        ancla = self._ubicar_parrafo(texto_ancla)
        if ancla is None:
            return {"success": False, "error": f"Ancla {texto_ancla!r} no encontrada"}

        ncols = len(encabezados)
        if ncols == 0:
            return {"success": False, "error": "La tabla requiere al menos una columna."}
        for fila in filas:
            if len(fila) != ncols:
                return {"success": False, "error": "Todas las filas deben tener el mismo número de columnas."}

        total_tw = 9360
        col_tw = int(total_tw / ncols)
        xml_space = "{http://www.w3.org/XML/1998/namespace}space"

        def _texto_run(r, texto: str, negrita: bool, cursiva: bool, size_pt: int) -> None:
            rPr = etree.SubElement(r, qn("w", "rPr"))
            rFonts = etree.SubElement(rPr, qn("w", "rFonts"))
            for atributo in ("ascii", "hAnsi", "cs"):
                rFonts.set(qn("w", atributo), "Times New Roman")
            if negrita:
                etree.SubElement(rPr, qn("w", "b"))
            if cursiva:
                etree.SubElement(rPr, qn("w", "i"))
            sz = etree.SubElement(rPr, qn("w", "sz"))
            sz.set(qn("w", "val"), str(size_pt * 2))
            szCs = etree.SubElement(rPr, qn("w", "szCs"))
            szCs.set(qn("w", "val"), str(size_pt * 2))
            t = etree.SubElement(r, qn("w", "t"))
            t.text = texto
            t.set(xml_space, "preserve")

        def _parrafo(texto: str, negrita: bool = False, cursiva: bool = False,
                     size_pt: int = 11, despues: int = 0) -> Any:
            p = etree.Element(qn("w", "p"))
            pPr = etree.SubElement(p, qn("w", "pPr"))
            sp = etree.SubElement(pPr, qn("w", "spacing"))
            sp.set(qn("w", "before"), "0")
            sp.set(qn("w", "after"), str(despues))
            sp.set(qn("w", "line"), "240")
            sp.set(qn("w", "lineRule"), "auto")
            r = etree.SubElement(p, qn("w", "r"))
            _texto_run(r, texto, negrita, cursiva, size_pt)
            return p

        def _celda(texto: str, negrita: bool = False, centro: bool = False) -> Any:
            tc = etree.Element(qn("w", "tc"))
            tcPr = etree.SubElement(tc, qn("w", "tcPr"))
            tcW = etree.SubElement(tcPr, qn("w", "tcW"))
            tcW.set(qn("w", "w"), str(col_tw))
            tcW.set(qn("w", "type"), "dxa")
            p = etree.SubElement(tc, qn("w", "p"))
            pPr = etree.SubElement(p, qn("w", "pPr"))
            sp = etree.SubElement(pPr, qn("w", "spacing"))
            sp.set(qn("w", "before"), "0")
            sp.set(qn("w", "after"), "0")
            sp.set(qn("w", "line"), "240")
            sp.set(qn("w", "lineRule"), "auto")
            if centro:
                jc = etree.SubElement(pPr, qn("w", "jc"))
                jc.set(qn("w", "val"), "center")
            r = etree.SubElement(p, qn("w", "r"))
            _texto_run(r, str(texto), negrita, False, tamano_fuente)
            return tc

        tbl = etree.Element(qn("w", "tbl"))
        tblPr = etree.SubElement(tbl, qn("w", "tblPr"))
        tblW = etree.SubElement(tblPr, qn("w", "tblW"))
        tblW.set(qn("w", "w"), "0")
        tblW.set(qn("w", "type"), "auto")
        jc = etree.SubElement(tblPr, qn("w", "jc"))
        jc.set(qn("w", "val"), "center")
        borders = etree.SubElement(tblPr, qn("w", "tblBorders"))
        for lado, valor in (("top", "single"), ("bottom", "single"), ("insideH", "single"),
                            ("left", "nil"), ("right", "nil"), ("insideV", "nil")):
            b = etree.SubElement(borders, qn("w", lado))
            b.set(qn("w", "val"), valor)
            if valor != "nil":
                b.set(qn("w", "sz"), "6")
                b.set(qn("w", "space"), "0")
                b.set(qn("w", "color"), "000000")
        layout = etree.SubElement(tblPr, qn("w", "tblLayout"))
        layout.set(qn("w", "type"), "fixed")
        grid = etree.SubElement(tbl, qn("w", "tblGrid"))
        for _ in range(ncols):
            gc = etree.SubElement(grid, qn("w", "gridCol"))
            gc.set(qn("w", "w"), str(col_tw))

        tr = etree.SubElement(tbl, qn("w", "tr"))
        trPr = etree.SubElement(tr, qn("w", "trPr"))
        etree.SubElement(trPr, qn("w", "tblHeader"))
        for encabezado in encabezados:
            tr.append(_celda(encabezado, negrita=True, centro=True))
        for fila in filas:
            tr = etree.SubElement(tbl, qn("w", "tr"))
            for valor in fila:
                tr.append(_celda(valor))

        elementos: list[Any] = []
        if pie_figura:
            elementos.append(_parrafo(pie_figura, negrita=True, size_pt=11))
        elementos.append(tbl)
        if nota:
            elementos.append(_parrafo(nota, cursiva=True, size_pt=9, despues=120))

        if posicion.lower() in ("antes", "before"):
            for el in reversed(elementos):
                ancla.addprevious(el)
        else:
            for el in reversed(elementos):
                ancla.addnext(el)

        self._dirty = True
        return {"success": True, "tabla_insertada": True, "filas": len(filas) + 1,
                "columnas": ncols, "ancla": texto_ancla}

    # ── Inserción de Bloques Estructurados ────────────────────────────────────

    # ── Gestión de Tablas Existentes ──────────────────────────────────────────

    def _tablas_cuerpo(self) -> list[Any]:
        """Devuelve las tablas del cuerpo en orden, excluyendo tablas anidadas."""
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return []
        tablas: list[Any] = []
        for tbl in body.iter(qn("w", "tbl")):
            padre = tbl.getparent()
            anidada = False
            while padre is not None and padre is not body:
                if padre.tag == qn("w", "tbl"):
                    anidada = True
                    break
                padre = padre.getparent()
            if not anidada:
                tablas.append(tbl)
        return tablas

    def _siguiente_tabla(self, nodo: Any) -> Any | None:
        """Busca la siguiente tabla hermana, saltando párrafos vacíos."""
        actual = nodo.getnext()
        while actual is not None:
            if actual.tag == qn("w", "tbl"):
                return actual
            if actual.tag == qn("w", "sdt"):
                content = actual.find(qn("w", "sdtContent"))
                if content is not None:
                    tabla = content.find(qn("w", "tbl"))
                    if tabla is not None:
                        return tabla
            if actual.tag == qn("w", "p") and self._texto_de_nodo(actual).strip():
                break
            actual = actual.getnext()
        return None

    def _localizar_tabla(self, op: dict[str, Any]) -> tuple[Any, int]:
        tablas = self._tablas_cuerpo()
        if not tablas:
            raise ValueError("El documento no contiene tablas.")
        indice = op.get("indice")
        caption = op.get("caption") or op.get("tabla_caption")
        ancla = op.get("ancla") or op.get("anchor_text")
        if indice is not None and str(indice).strip() != "":
            i = int(indice)
            if i < 1 or i > len(tablas):
                raise ValueError(f"Índice de tabla fuera de rango: {i} (hay {len(tablas)} tablas).")
            return tablas[i - 1], i - 1
        if caption:
            parrafo = self._ubicar_parrafo(str(caption))
            if parrafo is None:
                raise ValueError(f"No se encontró el párrafo de caption: {caption!r}")
            tabla = self._siguiente_tabla(parrafo)
            if tabla is None:
                raise ValueError(f"No se encontró una tabla después del caption: {caption!r}")
            for i, candidata in enumerate(tablas):
                if candidata is tabla:
                    return tabla, i
            raise ValueError("La tabla encontrada no pertenece al cuerpo del documento.")
        if ancla:
            parrafo = self._ubicar_parrafo(str(ancla))
            if parrafo is None:
                raise ValueError(f"No se encontró el párrafo ancla: {ancla!r}")
            tabla = self._siguiente_tabla(parrafo)
            if tabla is None:
                raise ValueError(f"No se encontró una tabla después del ancla: {ancla!r}")
            for i, candidata in enumerate(tablas):
                if candidata is tabla:
                    return tabla, i
            raise ValueError("La tabla encontrada no pertenece al cuerpo del documento.")
        if len(tablas) == 1:
            return tablas[0], 0
        raise ValueError("Indica 'indice', 'caption' o 'ancla' para localizar la tabla.")

    def _parrafo_adyacente(self, tabla: Any, antes: bool = True) -> str:
        actual = tabla.getprevious() if antes else tabla.getnext()
        while actual is not None:
            if actual.tag == qn("w", "p"):
                texto = self._texto_de_nodo(actual).strip()
                if texto:
                    return texto
            actual = actual.getprevious() if antes else actual.getnext()
        return ""

    def _info_tabla(self, tabla: Any, indice: int) -> dict[str, Any]:
        filas = tabla.findall(qn("w", "tr"))
        columnas = max((len(fila.findall(qn("w", "tc"))) for fila in filas), default=0)
        encabezados: list[str] = []
        if filas:
            encabezados = [self._texto_de_nodo(tc).strip() for tc in filas[0].findall(qn("w", "tc"))]
        return {
            "indice": indice + 1,
            "filas": len(filas),
            "columnas": columnas,
            "encabezados": encabezados,
            "caption": self._parrafo_adyacente(tabla, antes=True),
            "nota": self._parrafo_adyacente(tabla, antes=False),
        }

    @staticmethod
    def _tiene_combinadas(tabla: Any) -> bool:
        return (tabla.find(f".//{qn('w', 'gridSpan')}") is not None
                or tabla.find(f".//{qn('w', 'vMerge')}") is not None)

    @staticmethod
    def _establecer_texto_celda(tc: Any, texto: Any, negrita: bool | None = None,
                         cursiva: bool | None = None, alineacion: str | None = None) -> None:
        """Reemplaza el texto de una celda conservando tcPr, pPr y rPr."""
        texto = "" if texto is None else str(texto)
        parrafos = tc.findall(qn("w", "p"))
        if not parrafos:
            p = etree.SubElement(tc, qn("w", "p"))
            parrafos = [p]
        p = parrafos[0]
        for extra in parrafos[1:]:
            tc.remove(extra)
        ppr = p.find(qn("w", "pPr"))
        rpr_plantilla = None
        for run in p.findall(qn("w", "r")):
            rpr = run.find(qn("w", "rPr"))
            if rpr is not None:
                rpr_plantilla = copy.deepcopy(rpr)
                break
        for hijo in list(p):
            if hijo is not ppr:
                p.remove(hijo)
        if ppr is None:
            ppr = etree.Element(qn("w", "pPr"))
            p.insert(0, ppr)
        elif p.index(ppr) != 0:
            p.remove(ppr)
            p.insert(0, ppr)
        if alineacion:
            jc = ppr.find(qn("w", "jc"))
            if jc is None:
                jc = etree.SubElement(ppr, qn("w", "jc"))
            jc.set(qn("w", "val"), alineacion)
        run = etree.SubElement(p, qn("w", "r"))
        if rpr_plantilla is not None:
            run.append(rpr_plantilla)
        else:
            rpr = etree.SubElement(run, qn("w", "rPr"))
            rfonts = etree.SubElement(rpr, qn("w", "rFonts"))
            for atributo in ("ascii", "hAnsi", "cs"):
                rfonts.set(qn("w", atributo), "Times New Roman")
            sz = etree.SubElement(rpr, qn("w", "sz"))
            sz.set(qn("w", "val"), "18")
            szcs = etree.SubElement(rpr, qn("w", "szCs"))
            szcs.set(qn("w", "val"), "18")
        rpr = run.find(qn("w", "rPr"))
        if negrita is not None:
            b = rpr.find(qn("w", "b"))
            if negrita:
                if b is None:
                    b = etree.SubElement(rpr, qn("w", "b"))
                b.attrib.pop(qn("w", "val"), None)
            elif b is not None:
                rpr.remove(b)
        if cursiva is not None:
            i = rpr.find(qn("w", "i"))
            if cursiva:
                if i is None:
                    i = etree.SubElement(rpr, qn("w", "i"))
                i.attrib.pop(qn("w", "val"), None)
            elif i is not None:
                rpr.remove(i)
        t = etree.SubElement(run, qn("w", "t"))
        t.text = texto
        if texto != texto.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    @staticmethod
    def _construir_tabla_apa(headers: list[str], rows: list[list[str]], font_size: int = 9) -> Any:
        """Construye una tabla APA 7 sin insertarla en el documento."""
        ncols = len(headers)
        if ncols == 0:
            raise ValueError("La tabla requiere al menos una columna.")
        for fila in rows:
            if len(fila) != ncols:
                raise ValueError("Todas las filas deben tener el mismo número de columnas.")
        total_tw = 9360
        col_tw = int(total_tw / ncols)
        xml_space = "{http://www.w3.org/XML/1998/namespace}space"

        def _texto_run(r: Any, texto: str, negrita: bool, cursiva: bool, size_pt: int) -> None:
            rpr = etree.SubElement(r, qn("w", "rPr"))
            rfonts = etree.SubElement(rpr, qn("w", "rFonts"))
            for atributo in ("ascii", "hAnsi", "cs"):
                rfonts.set(qn("w", atributo), "Times New Roman")
            if negrita:
                etree.SubElement(rpr, qn("w", "b"))
            if cursiva:
                etree.SubElement(rpr, qn("w", "i"))
            sz = etree.SubElement(rpr, qn("w", "sz"))
            sz.set(qn("w", "val"), str(size_pt * 2))
            szcs = etree.SubElement(rpr, qn("w", "szCs"))
            szcs.set(qn("w", "val"), str(size_pt * 2))
            t = etree.SubElement(r, qn("w", "t"))
            t.text = texto
            t.set(xml_space, "preserve")

        def _celda(texto: str, negrita: bool = False, centro: bool = False) -> Any:
            tc = etree.Element(qn("w", "tc"))
            tcpr = etree.SubElement(tc, qn("w", "tcPr"))
            tcw = etree.SubElement(tcpr, qn("w", "tcW"))
            tcw.set(qn("w", "w"), str(col_tw))
            tcw.set(qn("w", "type"), "dxa")
            p = etree.SubElement(tc, qn("w", "p"))
            ppr = etree.SubElement(p, qn("w", "pPr"))
            sp = etree.SubElement(ppr, qn("w", "spacing"))
            sp.set(qn("w", "before"), "0")
            sp.set(qn("w", "after"), "0")
            sp.set(qn("w", "line"), "240")
            sp.set(qn("w", "lineRule"), "auto")
            if centro:
                jc = etree.SubElement(ppr, qn("w", "jc"))
                jc.set(qn("w", "val"), "center")
            r = etree.SubElement(p, qn("w", "r"))
            _texto_run(r, str(texto), negrita, False, font_size)
            return tc

        tabla = etree.Element(qn("w", "tbl"))
        tblpr = etree.SubElement(tabla, qn("w", "tblPr"))
        tblw = etree.SubElement(tblpr, qn("w", "tblW"))
        tblw.set(qn("w", "w"), "0")
        tblw.set(qn("w", "type"), "auto")
        jc = etree.SubElement(tblpr, qn("w", "jc"))
        jc.set(qn("w", "val"), "center")
        borders = etree.SubElement(tblpr, qn("w", "tblBorders"))
        for lado, valor in (("top", "single"), ("bottom", "single"), ("insideH", "single"),
                            ("left", "nil"), ("right", "nil"), ("insideV", "nil")):
            b = etree.SubElement(borders, qn("w", lado))
            b.set(qn("w", "val"), valor)
            if valor != "nil":
                b.set(qn("w", "sz"), "6")
                b.set(qn("w", "space"), "0")
                b.set(qn("w", "color"), "000000")
        layout = etree.SubElement(tblpr, qn("w", "tblLayout"))
        layout.set(qn("w", "type"), "fixed")
        grid = etree.SubElement(tabla, qn("w", "tblGrid"))
        for _ in range(ncols):
            gc = etree.SubElement(grid, qn("w", "gridCol"))
            gc.set(qn("w", "w"), str(col_tw))
        tr = etree.SubElement(tabla, qn("w", "tr"))
        trpr = etree.SubElement(tr, qn("w", "trPr"))
        etree.SubElement(trpr, qn("w", "tblHeader"))
        for encabezado in headers:
            tr.append(_celda(encabezado, negrita=True, centro=True))
        for fila in rows:
            tr = etree.SubElement(tabla, qn("w", "tr"))
            for valor in fila:
                tr.append(_celda(valor))
        return tabla

    @staticmethod
    def _redistribuir_anchos(tabla: Any) -> None:
        grid = tabla.find(qn("w", "tblGrid"))
        if grid is None:
            return
        columnas = grid.findall(qn("w", "gridCol"))
        ncols = len(columnas)
        if ncols == 0:
            return
        ancho = int(9360 / ncols)
        for gc in columnas:
            gc.set(qn("w", "w"), str(ancho))
        for fila in tabla.findall(qn("w", "tr")):
            for tc in fila.findall(qn("w", "tc")):
                tcpr = tc.find(qn("w", "tcPr"))
                if tcpr is None:
                    continue
                tcw = tcpr.find(qn("w", "tcW"))
                if tcw is not None:
                    tcw.set(qn("w", "w"), str(ancho))
                    tcw.set(qn("w", "type"), "dxa")

    def gestionar_tablas(self, operaciones: list[dict[str, Any]]) -> dict[str, Any]:
        """
        Gestiona tablas existentes de forma atómica.
        La tabla se localiza por 'indice' (1-based), 'caption' o 'ancla'.
        Si una operación falla, se revierte todo el lote.
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"exito": False, "error": "No se encontró <w:body>"}
        arbol_respaldo = copy.deepcopy(self._tree)
        rels_respaldo = copy.deepcopy(self._rels_tree)
        dirty_respaldo = self._dirty
        escrituras_respaldo = dict(self.pending_writes)

        def _revertir(indice: int, mensaje: str) -> dict[str, Any]:
            self._tree = arbol_respaldo
            self._rels_tree = rels_respaldo
            self._dirty = dirty_respaldo
            self.pending_writes = escrituras_respaldo
            return {"exito": False, "fallo_en": indice + 1, "error": mensaje}

        aplicadas = 0
        detalle: list[dict[str, Any]] = []
        for idx, op in enumerate(operaciones):
            tipo = (op.get("tipo") or "").lower()
            try:
                if tipo == "informacion":
                    tabla, pos = self._localizar_tabla(op)
                    detalle.append({"tipo": tipo, **self._info_tabla(tabla, pos)})
                    continue

                if tipo == "reemplazar":
                    tabla, pos = self._localizar_tabla(op)
                    headers = op.get("headers") or []
                    rows = op.get("rows") or []
                    nueva = self._construir_tabla_apa(headers, rows, int(op.get("font_size", 9)))
                    tabla.addprevious(nueva)
                    tabla.getparent().remove(tabla)
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1,
                                    "filas": len(rows) + 1, "columnas": len(headers)})
                    continue

                if tipo == "editar_celda":
                    tabla, pos = self._localizar_tabla(op)
                    filas = tabla.findall(qn("w", "tr"))
                    fila = int(op.get("fila", 0))
                    columna = int(op.get("columna", 0))
                    if fila < 1 or fila > len(filas):
                        raise ValueError(f"Fila fuera de rango: {fila} (hay {len(filas)} filas).")
                    celdas = filas[fila - 1].findall(qn("w", "tc"))
                    if columna < 1 or columna > len(celdas):
                        raise ValueError(f"Columna fuera de rango: {columna} (hay {len(celdas)} columnas).")
                    self._establecer_texto_celda(
                        celdas[columna - 1], op.get("texto", ""),
                        op.get("negrita"), op.get("cursiva"), op.get("alineacion"),
                    )
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1, "fila": fila, "columna": columna})
                    continue

                if tipo == "establecer_encabezados":
                    tabla, pos = self._localizar_tabla(op)
                    filas = tabla.findall(qn("w", "tr"))
                    if not filas:
                        raise ValueError("La tabla no tiene filas.")
                    headers = op.get("headers") or []
                    celdas = filas[0].findall(qn("w", "tc"))
                    if len(headers) != len(celdas):
                        raise ValueError(f"Se esperaban {len(celdas)} encabezados y se recibieron {len(headers)}.")
                    for tc, valor in zip(celdas, headers, strict=True):
                        self._establecer_texto_celda(tc, valor, negrita=True, alineacion="center")
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1, "columnas": len(headers)})
                    continue

                if tipo == "establecer_fila":
                    tabla, pos = self._localizar_tabla(op)
                    filas = tabla.findall(qn("w", "tr"))
                    fila = int(op.get("fila", 0))
                    valores = op.get("valores") or []
                    if fila < 1 or fila > len(filas):
                        raise ValueError(f"Fila fuera de rango: {fila} (hay {len(filas)} filas).")
                    celdas = filas[fila - 1].findall(qn("w", "tc"))
                    if len(valores) != len(celdas):
                        raise ValueError(f"Se esperaban {len(celdas)} valores y se recibieron {len(valores)}.")
                    for tc, valor in zip(celdas, valores, strict=True):
                        self._establecer_texto_celda(
                            tc, valor,
                            negrita=(True if fila == 1 else None),
                            alineacion=("center" if fila == 1 else None),
                        )
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1, "fila": fila})
                    continue

                if tipo == "establecer_columna":
                    tabla, pos = self._localizar_tabla(op)
                    filas = tabla.findall(qn("w", "tr"))
                    columna = int(op.get("columna", 0))
                    valores = op.get("valores") or []
                    if len(valores) != len(filas):
                        raise ValueError(f"Se esperaban {len(filas)} valores y se recibieron {len(valores)}.")
                    for i, (fila, valor) in enumerate(zip(filas, valores, strict=True)):
                        celdas = fila.findall(qn("w", "tc"))
                        if columna < 1 or columna > len(celdas):
                            raise ValueError(f"Columna fuera de rango: {columna} (hay {len(celdas)} columnas).")
                        self._establecer_texto_celda(
                            celdas[columna - 1], valor,
                            negrita=(True if i == 0 else None),
                            alineacion=("center" if i == 0 else None),
                        )
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1, "columna": columna})
                    continue

                if tipo == "agregar_fila":
                    tabla, pos = self._localizar_tabla(op)
                    if self._tiene_combinadas(tabla):
                        raise ValueError("La tabla tiene celdas combinadas; no se pueden agregar filas con seguridad.")
                    filas = tabla.findall(qn("w", "tr"))
                    if not filas:
                        raise ValueError("La tabla no tiene filas.")
                    valores = op.get("valores") or []
                    ncols = len(filas[-1].findall(qn("w", "tc")))
                    if len(valores) != ncols:
                        raise ValueError(f"Se esperaban {ncols} valores y se recibieron {len(valores)}.")
                    origen = filas[-1] if len(filas) > 1 else filas[0]
                    nueva = copy.deepcopy(origen)
                    if len(filas) == 1:
                        trpr = nueva.find(qn("w", "trPr"))
                        if trpr is not None:
                            for h in trpr.findall(qn("w", "tblHeader")):
                                trpr.remove(h)
                    negrita = op.get("negrita")
                    if len(filas) == 1 and negrita is None:
                        negrita = False
                    for tc, valor in zip(nueva.findall(qn("w", "tc")), valores, strict=True):
                        self._establecer_texto_celda(tc, valor, negrita=negrita)
                    posicion = op.get("posicion", "final")
                    if posicion in (None, "", "final"):
                        tabla.append(nueva)
                    elif posicion in ("inicio", "principio"):
                        filas[0].addnext(nueva)
                    else:
                        i = int(posicion)
                        if i < 1 or i > len(filas):
                            raise ValueError(f"Posición de fila fuera de rango: {i}.")
                        filas[i - 1].addnext(nueva)
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1, "filas": len(filas) + 1})
                    continue

                if tipo == "eliminar_fila":
                    tabla, pos = self._localizar_tabla(op)
                    if self._tiene_combinadas(tabla):
                        raise ValueError("La tabla tiene celdas combinadas; no se pueden eliminar filas con seguridad.")
                    filas = tabla.findall(qn("w", "tr"))
                    fila = int(op.get("fila", 0))
                    if fila < 1 or fila > len(filas):
                        raise ValueError(f"Fila fuera de rango: {fila} (hay {len(filas)} filas).")
                    if len(filas) <= 1:
                        raise ValueError("No se puede eliminar la única fila de la tabla.")
                    tabla.remove(filas[fila - 1])
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1, "fila": fila})
                    continue

                if tipo == "agregar_columna":
                    tabla, pos = self._localizar_tabla(op)
                    if self._tiene_combinadas(tabla):
                        raise ValueError("La tabla tiene celdas combinadas; no se pueden agregar columnas con seguridad.")
                    filas = tabla.findall(qn("w", "tr"))
                    if not filas:
                        raise ValueError("La tabla no tiene filas.")
                    ncols = len(filas[0].findall(qn("w", "tc")))
                    grid = tabla.find(qn("w", "tblGrid"))
                    gcs = grid.findall(qn("w", "gridCol")) if grid is not None else []
                    if len(gcs) != ncols:
                        raise ValueError("La tabla tiene un tblGrid inconsistente con sus celdas.")
                    encabezado = op.get("encabezado", "")
                    valores = op.get("valores") or []
                    if len(valores) != len(filas) - 1:
                        raise ValueError(
                            f"Se esperaban {len(filas) - 1} valores de datos y se recibieron {len(valores)}."
                        )
                    posicion = op.get("posicion", "final")
                    if posicion in (None, "", "final"):
                        columna = ncols
                    elif posicion in ("inicio", "principio"):
                        columna = 0
                    else:
                        columna = int(posicion)
                        if columna < 0 or columna > ncols:
                            raise ValueError(f"Posición de columna fuera de rango: {columna}.")
                    for i, fila in enumerate(filas):
                        celdas = fila.findall(qn("w", "tc"))
                        origen = celdas[min(max(columna - 1, 0), len(celdas) - 1)]
                        nueva = copy.deepcopy(origen)
                        texto = encabezado if i == 0 else valores[i - 1]
                        self._establecer_texto_celda(
                            nueva, texto,
                            negrita=(True if i == 0 else False),
                            alineacion=("center" if i == 0 else None),
                        )
                        if columna >= len(celdas):
                            fila.append(nueva)
                        else:
                            celdas[columna].addprevious(nueva)
                    nuevo_gc = copy.deepcopy(gcs[-1]) if gcs else etree.Element(qn("w", "gridCol"))
                    if columna >= len(gcs):
                        grid.append(nuevo_gc)
                    else:
                        gcs[columna].addprevious(nuevo_gc)
                    self._redistribuir_anchos(tabla)
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1, "columnas": ncols + 1})
                    continue

                if tipo == "eliminar_columna":
                    tabla, pos = self._localizar_tabla(op)
                    if self._tiene_combinadas(tabla):
                        raise ValueError("La tabla tiene celdas combinadas; no se pueden eliminar columnas con seguridad.")
                    filas = tabla.findall(qn("w", "tr"))
                    if not filas:
                        raise ValueError("La tabla no tiene filas.")
                    ncols = len(filas[0].findall(qn("w", "tc")))
                    columna = int(op.get("columna", 0))
                    if ncols <= 1:
                        raise ValueError("No se puede eliminar la única columna de la tabla.")
                    if columna < 1 or columna > ncols:
                        raise ValueError(f"Columna fuera de rango: {columna} (hay {ncols} columnas).")
                    grid = tabla.find(qn("w", "tblGrid"))
                    gcs = grid.findall(qn("w", "gridCol")) if grid is not None else []
                    if len(gcs) != ncols:
                        raise ValueError("La tabla tiene un tblGrid inconsistente con sus celdas.")
                    for fila in filas:
                        celdas = fila.findall(qn("w", "tc"))
                        if columna > len(celdas):
                            raise ValueError("La tabla tiene filas con menos columnas de las esperadas.")
                        fila.remove(celdas[columna - 1])
                    grid.remove(gcs[columna - 1])
                    self._redistribuir_anchos(tabla)
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1, "columnas": ncols - 1})
                    continue

                if tipo == "eliminar_tabla":
                    tabla, pos = self._localizar_tabla(op)
                    tabla.getparent().remove(tabla)
                    aplicadas += 1
                    detalle.append({"tipo": tipo, "tabla": pos + 1})
                    continue

                raise ValueError(f"Tipo de operación desconocido: {tipo!r}")
            except Exception as exc:
                return _revertir(idx, str(exc))

        if aplicadas > 0:
            self._dirty = True
        return {
            "exito": True,
            "operaciones_aplicadas": aplicadas,
            "tablas": len(self._tablas_cuerpo()),
            "detalle": detalle,
        }

    @staticmethod
    def _agregar_runs_formatados(
        p: Any,
        texto: str,
        negrita: bool = False,
        cursiva: bool = False,
        tamano: int = 24,
    ) -> None:
        """Crea runs Times New Roman con soporte para **negrita** y *cursiva*."""
        import re as _re

        partes = _re.split(r"(\*\*.+?\*\*|\*[^*]+?\*)", texto)
        for parte in partes:
            if not parte:
                continue
            es_negrita = negrita
            es_cursiva = cursiva
            if parte.startswith("**") and parte.endswith("**") and len(parte) > 4:
                parte = parte[2:-2]
                es_negrita = True
            elif parte.startswith("*") and parte.endswith("*") and len(parte) > 2:
                parte = parte[1:-1]
                es_cursiva = True

            r = etree.SubElement(p, qn("w", "r"))
            rPr = etree.SubElement(r, qn("w", "rPr"))
            rFonts = etree.SubElement(rPr, qn("w", "rFonts"))
            for atributo in ("ascii", "hAnsi", "cs"):
                rFonts.set(qn("w", atributo), "Times New Roman")
            if es_negrita:
                etree.SubElement(rPr, qn("w", "b"))
            if es_cursiva:
                etree.SubElement(rPr, qn("w", "i"))
            sz = etree.SubElement(rPr, qn("w", "sz"))
            sz.set(qn("w", "val"), str(tamano))
            szCs = etree.SubElement(rPr, qn("w", "szCs"))
            szCs.set(qn("w", "val"), str(tamano))
            t = etree.SubElement(r, qn("w", "t"))
            t.text = parte
            if parte.strip() != parte:
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    def _crear_parrafo_bloque(self, bloque: dict[str, Any]) -> Any:
        tipo = (bloque.get("tipo") or "parrafo").lower()
        texto = bloque.get("texto", "") or ""
        para_id = bloque.get("para_id")
        estilo = bloque.get("estilo")
        jc = bloque.get("alineacion")
        sangria = bloque.get("sangria")
        colgante = bloque.get("colgante")
        antes = bloque.get("antes")
        despues = bloque.get("despues")
        tamano = int(bloque.get("tamano", 24))
        negrita = bool(bloque.get("negrita", False))
        cursiva = bool(bloque.get("cursiva", False))

        if tipo == "titulo1":
            estilo = estilo or "Ttulo1"
            jc = jc or "center"
            negrita = True
            antes = 240 if antes is None else antes
            despues = 120 if despues is None else despues
            sangria = False
        elif tipo == "titulo2":
            estilo = estilo or "Ttulo2"
            jc = jc or "left"
            negrita = True
            antes = 200 if antes is None else antes
            despues = 80 if despues is None else despues
            sangria = False
        elif tipo == "titulo3":
            estilo = estilo or "Ttulo3"
            jc = jc or "left"
            negrita = True
            antes = 160 if antes is None else antes
            despues = 60 if despues is None else despues
            sangria = False
        elif tipo == "vineta":
            estilo = estilo or "Normal"
            jc = jc or "left"
            sangria = False
            colgante = 360 if colgante is None else colgante
            if not texto.startswith("•"):
                texto = "• " + texto
        elif tipo == "referencia":
            estilo = estilo or "Normal"
            jc = jc or "left"
            sangria = False
            colgante = 720 if colgante is None else colgante
        elif tipo == "centrado":
            estilo = estilo or "Normal"
            jc = jc or "center"
            sangria = False
        else:  # parrafo
            estilo = estilo or "Normal"
            jc = jc or "left"
            sangria = True if sangria is None else sangria
            colgante = 0 if colgante is None else colgante

        p = etree.Element(qn("w", "p"))
        if para_id:
            p.set("{http://schemas.microsoft.com/office/word/2010/wordml}paraId", para_id)
        pPr = etree.SubElement(p, qn("w", "pPr"))
        if estilo:
            pStyle = etree.SubElement(pPr, qn("w", "pStyle"))
            pStyle.set(qn("w", "val"), estilo)
        if tipo in ("titulo1", "titulo2", "titulo3"):
            etree.SubElement(pPr, qn("w", "keepNext"))
        sp = etree.SubElement(pPr, qn("w", "spacing"))
        sp.set(qn("w", "before"), str(antes if antes is not None else 0))
        sp.set(qn("w", "after"), str(despues if despues is not None else 0))
        sp.set(qn("w", "line"), "480")
        sp.set(qn("w", "lineRule"), "auto")
        if colgante:
            ind = etree.SubElement(pPr, qn("w", "ind"))
            ind.set(qn("w", "left"), "720")
            ind.set(qn("w", "hanging"), str(colgante))
        elif sangria:
            ind = etree.SubElement(pPr, qn("w", "ind"))
            ind.set(qn("w", "firstLine"), "720")
        if jc:
            j = etree.SubElement(pPr, qn("w", "jc"))
            j.set(qn("w", "val"), jc)

        if tipo in ("salto", "vacio"):
            if tipo == "salto":
                r = etree.SubElement(p, qn("w", "r"))
                br = etree.SubElement(r, qn("w", "br"))
                br.set(qn("w", "type"), "page")
        elif texto:
            self._agregar_runs_formatados(p, texto, negrita=negrita, cursiva=cursiva, tamano=tamano)
        return p

    def insertar_bloques(
        self,
        texto_ancla: str,
        bloques: list[dict[str, Any]],
        posicion: str = "after",
    ) -> dict[str, Any]:
        """
        Inserta una secuencia de bloques (títulos, párrafos, viñetas, referencias,
        saltos de página o párrafos vacíos) a partir de un ancla del cuerpo.
        Solo considera párrafos hijos directos de <w:body>, nunca el índice.
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"exito": False, "error": "No se encontró <w:body>"}

        ancla = None
        for el in body:
            if el.tag == qn("w", "p") and texto_ancla in self._texto_de_nodo(el):
                ancla = el
                break
        if ancla is None:
            return {"exito": False, "error": f"Ancla {texto_ancla!r} no encontrada en el cuerpo"}

        elementos = [self._crear_parrafo_bloque(b) for b in bloques]
        if not elementos:
            return {"exito": False, "error": "La lista de bloques está vacía"}

        if posicion.lower() in ("antes", "before"):
            for el in elementos:
                ancla.addprevious(el)
        else:
            cursor = ancla
            for el in elementos:
                cursor.addnext(el)
                cursor = el

        self._dirty = True
        return {"exito": True, "bloques_insertados": len(elementos), "ancla": texto_ancla}

    def editar_titulos(self, cambios: list[dict[str, Any]]) -> dict[str, Any]:
        """
        Renombra y normaliza títulos existentes del cuerpo (no del índice).
        Cada cambio admite: buscar, nuevo, estilo, ocurrencia y alineacion.
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"exito": False, "error": "No se encontró <w:body>"}

        arbol_respaldo = copy.deepcopy(self._tree)
        rels_respaldo = copy.deepcopy(self._rels_tree)
        dirty_respaldo = self._dirty
        escrituras_respaldo = dict(self.pending_writes)

        def _revertir(idx: int, mensaje: str) -> dict[str, Any]:
            self._tree = arbol_respaldo
            self._rels_tree = rels_respaldo
            self._dirty = dirty_respaldo
            self.pending_writes = escrituras_respaldo
            return {"exito": False, "fallo_en": idx + 1, "error": mensaje}

        aplicados = 0
        for idx, cambio in enumerate(cambios):
            buscar = cambio.get("buscar", "")
            nuevo = cambio.get("nuevo", "")
            estilo = cambio.get("estilo")
            ocurrencia = int(cambio.get("ocurrencia", 1))
            alineacion = cambio.get("alineacion")

            if estilo:
                mapa_estilos = {
                    "heading1": "Ttulo1",
                    "heading2": "Ttulo2",
                    "heading3": "Ttulo3",
                }
                estilo = mapa_estilos.get(estilo.lower(), estilo)

            if not buscar or not nuevo:
                return _revertir(idx, "Los campos 'buscar' y 'nuevo' son obligatorios")

            candidatos = [
                el for el in body
                if el.tag == qn("w", "p") and buscar in self._texto_de_nodo(el)
            ]
            if len(candidatos) < ocurrencia:
                return _revertir(
                    idx,
                    f"Se esperaban al menos {ocurrencia} coincidencias de {buscar!r} "
                    f"en el cuerpo, pero se encontraron {len(candidatos)}",
                )
            p = candidatos[ocurrencia - 1]

            for hijo in list(p):
                if hijo.tag != qn("w", "pPr"):
                    p.remove(hijo)

            pPr_viejo = p.find(qn("w", "pPr"))
            rPr_conservado = None
            if pPr_viejo is not None:
                rPr_conservado = pPr_viejo.find(qn("w", "rPr"))
                if rPr_conservado is not None:
                    rPr_conservado = copy.deepcopy(rPr_conservado)
                p.remove(pPr_viejo)
            pPr = etree.Element(qn("w", "pPr"))
            p.insert(0, pPr)

            if estilo:
                ps = etree.SubElement(pPr, qn("w", "pStyle"))
                ps.set(qn("w", "val"), estilo)
            if (estilo or "").lower() in ("heading1", "heading2", "heading3", "ttulo1", "ttulo2"):
                etree.SubElement(pPr, qn("w", "keepNext"))
            sp = etree.SubElement(pPr, qn("w", "spacing"))
            sp.set(qn("w", "before"), "240")
            sp.set(qn("w", "after"), "120")
            sp.set(qn("w", "line"), "480")
            sp.set(qn("w", "lineRule"), "auto")
            if alineacion is None:
                alineacion = "center" if (estilo or "").lower() in ("heading1", "ttulo1") else "left"
            jc = etree.SubElement(pPr, qn("w", "jc"))
            jc.set(qn("w", "val"), alineacion)
            if rPr_conservado is not None:
                pPr.append(rPr_conservado)

            self._agregar_runs_formatados(p, nuevo, negrita=True, tamano=24)
            aplicados += 1

        self._dirty = True
        return {"exito": True, "titulos_editados": aplicados}

    # ── Reconstrucción del índice (TOC) ───────────────────────────────────────

    def reconstruir_indice(
        self,
        max_level: int = 2,
        title: str = "ÍNDICE",
    ) -> dict[str, Any]:
        """
        Reconstruye las entradas cacheadas del campo TOC a partir de los
        títulos reales del cuerpo (Ttulo1/Ttulo2/Heading1/Heading2).
        Conserva el campo TOC, agrega marcadores internos para los PAGEREF
        y marca settings.xml para que Word actualice los números de página.
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"exito": False, "error": "No se encontró <w:body>"}

        sdt = None
        for child in body:
            if child.tag != qn("w", "sdt"):
                continue
            for instr in child.iter(qn("w", "instrText")):
                if "TOC" in (instr.text or "").upper():
                    sdt = child
                    break
            if sdt is not None:
                break
        if sdt is None:
            return {"exito": False, "error": "No se encontró un campo TOC en <w:body>"}

        content = sdt.find(qn("w", "sdtContent"))
        if content is None:
            return {"exito": False, "error": "El campo TOC no tiene <w:sdtContent>"}

        mapa_niveles = {
            "Ttulo1": 1, "Heading1": 1,
            "Ttulo2": 2, "Heading2": 2,
            "Ttulo3": 3, "Heading3": 3,
        }
        encabezados: list[tuple[int, str, Any]] = []
        for child in body:
            if child.tag != qn("w", "p"):
                continue
            ppr = child.find(qn("w", "pPr"))
            if ppr is None:
                continue
            ps = ppr.find(qn("w", "pStyle"))
            if ps is None:
                continue
            nivel = mapa_niveles.get(ps.get(qn("w", "val")) or "")
            if not nivel or nivel > max_level:
                continue
            texto = "".join((t.text or "") for t in child.iter(qn("w", "t"))).strip()
            if not texto:
                continue
            encabezados.append((nivel, texto, child))

        def _marcador(p: Any, idx: int) -> str:
            existente = p.find(qn("w", "bookmarkStart"))
            if existente is not None and existente.get(qn("w", "name")):
                return existente.get(qn("w", "name"))
            nombre = f"_TocSV{idx:04d}"
            inicio = etree.Element(qn("w", "bookmarkStart"))
            inicio.set(qn("w", "id"), str(9000 + idx))
            inicio.set(qn("w", "name"), nombre)
            fin = etree.Element(qn("w", "bookmarkEnd"))
            fin.set(qn("w", "id"), str(9000 + idx))
            ppr = p.find(qn("w", "pPr"))
            p.insert(1 if ppr is not None else 0, inicio)
            p.append(fin)
            return nombre

        def _run_texto(padre: Any, texto: str, negrita: bool = False) -> Any:
            r = etree.SubElement(padre, qn("w", "r"))
            rPr = etree.SubElement(r, qn("w", "rPr"))
            rFonts = etree.SubElement(rPr, qn("w", "rFonts"))
            for atributo in ("ascii", "hAnsi", "cs"):
                rFonts.set(qn("w", atributo), "Times New Roman")
            if negrita:
                etree.SubElement(rPr, qn("w", "b"))
            sz = etree.SubElement(rPr, qn("w", "sz"))
            sz.set(qn("w", "val"), "24")
            t = etree.SubElement(r, qn("w", "t"))
            t.text = texto
            return r

        def _campo(padre: Any, tipo: str) -> None:
            r = etree.SubElement(padre, qn("w", "r"))
            fc = etree.SubElement(r, qn("w", "fldChar"))
            fc.set(qn("w", "fldCharType"), tipo)

        for child in list(content):
            content.remove(child)

        if title:
            p_titulo = etree.SubElement(content, qn("w", "p"))
            pPr = etree.SubElement(p_titulo, qn("w", "pPr"))
            ps = etree.SubElement(pPr, qn("w", "pStyle"))
            ps.set(qn("w", "val"), "TtuloTDC")
            jc = etree.SubElement(pPr, qn("w", "jc"))
            jc.set(qn("w", "val"), "center")
            _run_texto(p_titulo, title, negrita=True)

        p_inicio = etree.SubElement(content, qn("w", "p"))
        _campo(p_inicio, "begin")
        r_instr = etree.SubElement(p_inicio, qn("w", "r"))
        instr = etree.SubElement(r_instr, qn("w", "instrText"))
        instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        instr.text = f' TOC \\o "1-{max_level}" \\h \\z \\u '
        _campo(p_inicio, "separate")

        for idx, (nivel, texto, heading) in enumerate(encabezados, start=1):
            bm = _marcador(heading, idx)
            p = etree.SubElement(content, qn("w", "p"))
            pPr = etree.SubElement(p, qn("w", "pPr"))
            ps = etree.SubElement(pPr, qn("w", "pStyle"))
            ps.set(qn("w", "val"), f"TDC{nivel}")
            tabs = etree.SubElement(pPr, qn("w", "tabs"))
            tab = etree.SubElement(tabs, qn("w", "tab"))
            tab.set(qn("w", "val"), "right")
            tab.set(qn("w", "leader"), "dot")
            tab.set(qn("w", "pos"), "9350")
            sp = etree.SubElement(pPr, qn("w", "spacing"))
            sp.set(qn("w", "before"), "0")
            sp.set(qn("w", "after"), "0")
            sp.set(qn("w", "line"), "240")
            sp.set(qn("w", "lineRule"), "auto")
            ind = etree.SubElement(pPr, qn("w", "ind"))
            ind.set(qn("w", "left"), str((nivel - 1) * 360))
            jc = etree.SubElement(pPr, qn("w", "jc"))
            jc.set(qn("w", "val"), "left")

            link = etree.SubElement(p, qn("w", "hyperlink"))
            link.set(qn("w", "anchor"), bm)
            link.set(qn("w", "history"), "1")
            _run_texto(link, texto, negrita=(nivel == 1))
            r_tab = etree.SubElement(link, qn("w", "r"))
            etree.SubElement(r_tab, qn("w", "tab"))
            _campo(link, "begin")
            r_instr = etree.SubElement(link, qn("w", "r"))
            instr = etree.SubElement(r_instr, qn("w", "instrText"))
            instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            instr.text = f" PAGEREF {bm} \\h "
            _campo(link, "separate")
            _run_texto(link, "1")
            _campo(link, "end")

        ultimo = content[-1]
        _campo(ultimo, "end")

        try:
            with zipfile.ZipFile(io.BytesIO(self._zip_bytes)) as z:
                raw_settings = z.read("word/settings.xml")
            settings = etree.fromstring(
                raw_settings,
                parser=etree.XMLParser(remove_blank_text=False, recover=True),
            )
            for previo in settings.findall(qn("w", "updateFields")):
                settings.remove(previo)
            update = etree.SubElement(settings, qn("w", "updateFields"))
            update.set(qn("w", "val"), "true")
            self.pending_writes["word/settings.xml"] = self._serialize_xml(settings)
        except KeyError:
            pass

        self._dirty = True
        return {
            "exito": True,
            "entradas": len(encabezados),
            "niveles": max_level,
            "titulo": title,
        }

    # ── Ensamblado de Plantilla Maestra ───────────────────────────────────────

    def ensamblar_plantilla_maestra(
        self,
        ruta_hoja_presentacion: str | Path | None = None,
        ruta_contenido_cuerpo: str | Path | None = None,
        ancla_indice: str = "Índice",
        ancla_cuerpo_destino: str = "Resumen viejo",
        ancla_cuerpo_origen: str = "Resumen",
        identificador_cuerpo_origen: str = "EmpleaTEC",
        limite_portada_parrafos: int = 30,
    ) -> dict[str, Any]:
        """
        Ensambla una plantilla maestra:
        - Integra hoja de presentación (si se proporciona) antes del índice.
        - Preserva el índice y la estructura previa.
        - Inyecta el contenido del cuerpo a partir del ancla destino.
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"success": False, "error": "No se encontró <w:body>"}

        elementos_cuerpo_inyectados = 0
        elementos_hoja_inyectados = 0

        # 1. Reemplazar o insertar hoja de presentación si se especifica
        if ruta_hoja_presentacion and Path(ruta_hoja_presentacion).exists():
            cirujano_hoja = MotorDocx(ruta_hoja_presentacion)
            hoja_body = cirujano_hoja.tree.find(qn("w", "body"))
            if hoja_body is not None:
                parrafos_hoja = [
                    copy.deepcopy(el) for el in hoja_body
                    if el.tag == qn("w", "p") and el.tag != qn("w", "sectPr")
                ][: max(1, limite_portada_parrafos)]
                # Buscar ancla del índice en la plantilla
                idx_indice = -1
                for i, child in enumerate(body):
                    if child.tag == qn("w", "p"):
                        txt = "".join((t.text or "") for t in child.iter(qn("w", "t")))
                        if ancla_indice in txt:
                            idx_indice = i
                            break
                if idx_indice != -1 and parrafos_hoja:
                    # Remover párrafos antes del índice (portada vieja)
                    for k in range(idx_indice - 1, -1, -1):
                        if body[k].tag == qn("w", "p"):
                            body.remove(body[k])
                    # Inyectar párrafos de hoja al inicio
                    for offset, el in enumerate(parrafos_hoja):
                        body.insert(offset, el)
                        elementos_hoja_inyectados += 1

        # 2. Inyectar contenido del cuerpo
        if ruta_contenido_cuerpo and Path(ruta_contenido_cuerpo).exists():
            cirujano_cuerpo = MotorDocx(ruta_contenido_cuerpo)
            cuerpo_body = cirujano_cuerpo.tree.find(qn("w", "body"))
            if cuerpo_body is not None:
                # Extraer elementos a partir de ancla_cuerpo_origen o identificador
                elementos_origen = []
                capturando = False
                for el in cuerpo_body:
                    if el.tag == qn("w", "sectPr"):
                        continue
                    txt = "".join((t.text or "") for t in el.iter(qn("w", "t")))
                    if not capturando and (ancla_cuerpo_origen in txt or identificador_cuerpo_origen in txt):
                        capturando = True
                    if capturando:
                        elementos_origen.append(copy.deepcopy(el))

                if not elementos_origen:
                    # Si no hubo coincidencia con ancla, tomar todos los párrafos y tablas
                    elementos_origen = [
                        copy.deepcopy(el) for el in cuerpo_body
                        if el.tag in (qn("w", "p"), qn("w", "tbl"))
                    ]

                # Localizar ancla destino en plantilla
                nodo_destino = None
                for child in body:
                    if child.tag == qn("w", "p"):
                        txt = "".join((t.text or "") for t in child.iter(qn("w", "t")))
                        if ancla_cuerpo_destino in txt:
                            nodo_destino = child
                            break

                if nodo_destino is not None:
                    puntero = nodo_destino
                    for el in elementos_origen:
                        puntero.addnext(el)
                        puntero = el
                        elementos_cuerpo_inyectados += 1
                    body.remove(nodo_destino)
                else:
                    sect = body.find(qn("w", "sectPr"))
                    for el in elementos_origen:
                        if sect is not None:
                            sect.addprevious(el)
                        else:
                            body.append(el)
                        elementos_cuerpo_inyectados += 1

        self._dirty = True
        return {
            "success": True,
            "cuerpo_elementos": elementos_cuerpo_inyectados,
            "hoja_elementos": elementos_hoja_inyectados,
        }

    # ── Exportar a Markdown ───────────────────────────────────────────────────

    def exportar_a_markdown(self, ruta_salida_md: str | Path | None = None) -> dict[str, Any]:
        """
        Exporta el contenido de document.xml a un archivo Markdown limpio (.md).
        Preserva encabezados, párrafos y tablas básicas.
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"success": False, "error": "No se encontró <w:body>"}

        lineas_md: list[str] = []

        for elemento in body:
            if elemento.tag == qn("w", "p"):
                # Verificar si es encabezado
                ppr = elemento.find(qn("w", "pPr"))
                nivel_encabezado = 0
                if ppr is not None:
                    pstyle = ppr.find(qn("w", "pStyle"))
                    if pstyle is not None:
                        val = pstyle.get(qn("w", "val"), "").lower()
                        if "heading 1" in val or "título 1" in val or "titulo 1" in val or "heading1" in val:
                            nivel_encabezado = 1
                        elif "heading 2" in val or "título 2" in val or "titulo 2" in val or "heading2" in val:
                            nivel_encabezado = 2
                        elif "heading 3" in val or "título 3" in val or "titulo 3" in val or "heading3" in val:
                            nivel_encabezado = 3

                partes_texto: list[str] = []
                for run in elemento.findall(qn("w", "r")):
                    rpr = run.find(qn("w", "rPr"))
                    t_el = run.find(qn("w", "t"))
                    if t_el is None or not t_el.text:
                        continue
                    txt = t_el.text
                    es_negrita = rpr is not None and rpr.find(qn("w", "b")) is not None
                    es_cursiva = rpr is not None and rpr.find(qn("w", "i")) is not None

                    if es_negrita and es_cursiva:
                        partes_texto.append(f"***{txt.strip()}***")
                    elif es_negrita:
                        partes_texto.append(f"**{txt.strip()}**")
                    elif es_cursiva:
                        partes_texto.append(f"*{txt.strip()}*")
                    else:
                        partes_texto.append(txt)

                parrafo_md = "".join(partes_texto).strip()
                if parrafo_md:
                    if nivel_encabezado > 0:
                        prefijo = "#" * nivel_encabezado
                        lineas_md.append(f"{prefijo} {parrafo_md}\n")
                    else:
                        lineas_md.append(f"{parrafo_md}\n")

            elif elemento.tag == qn("w", "tbl"):
                filas = elemento.findall(qn("w", "tr"))
                if not filas:
                    continue
                matriz_tabla: list[list[str]] = []
                for fila in filas:
                    celdas = fila.findall(qn("w", "tc"))
                    fila_texto = []
                    for celda in celdas:
                        textos_celda = [t.text or "" for t in celda.iter(qn("w", "t"))]
                        fila_texto.append(" ".join(textos_celda).strip())
                    matriz_tabla.append(fila_texto)

                if matriz_tabla:
                    num_cols = max(len(f) for f in matriz_tabla)
                    for f in matriz_tabla:
                        while len(f) < num_cols:
                            f.append("")
                    encabezados = matriz_tabla[0]
                    lineas_md.append("| " + " | ".join(encabezados) + " |")
                    lineas_md.append("| " + " | ".join(["---"] * num_cols) + " |")
                    for fila_datos in matriz_tabla[1:]:
                        lineas_md.append("| " + " | ".join(fila_datos) + " |")
                    lineas_md.append("")

        contenido_md = "\n".join(lineas_md)
        salida = Path(ruta_salida_md) if ruta_salida_md is not None else self.path.with_suffix(".md")
        salida.parent.mkdir(parents=True, exist_ok=True)
        salida.write_text(contenido_md, encoding="utf-8")

        return {
            "success": True,
            "output_path": str(salida),
            "bytes_written": len(contenido_md.encode("utf-8")),
        }

    # ── Inyección de estructura APA ───────────────────────────────────────────

    def inyectar_estructura_apa(
        self,
        texto_ancla: str,
        nodos: list[etree._Element],
        posicion: str = "after",
    ) -> dict[str, Any]:
        """
        Inyecta una lista de nodos XML (plantillas APA) antes o después del
        párrafo que contiene 'anchor_text'. Usa XPath para localización exacta.

        position: 'before' | 'after' | 'replace'
        """
        registro.info("inyectar_estructura_apa: anchor=%r, %d nodos, position=%s",
                 texto_ancla, len(nodos), posicion)

        body = self.tree.find(qn("w", "body"))
        if body is None:
            raise RuntimeError("No se encontró <w:body>")

        anchor_para: etree._Element | None = None
        anchor_idx: int = -1

        for idx, child in enumerate(body):
            if child.tag != qn("w", "p"):
                continue
            para_text = "".join(
                (t.text or "")
                for t in child.iter(qn("w", "t"))
            )
            if texto_ancla in para_text:
                anchor_para = child
                anchor_idx = idx
                registro.debug("Anclaje encontrado en body[%d]: %r", idx, para_text[:80])
                break

        if anchor_para is None:
            msg = f"No se encontró ningún párrafo con el texto: {texto_ancla!r}"
            registro.error(msg)
            return {"success": False, "error": msg}

        # Inyectar nodos en el orden correcto
        if posicion == "after":
            for offset, node in enumerate(nodos):
                body.insert(anchor_idx + 1 + offset, copy.deepcopy(node))
        elif posicion == "before":
            for offset, node in enumerate(nodos):
                body.insert(anchor_idx + offset, copy.deepcopy(node))
        elif posicion == "replace":
            body.remove(anchor_para)
            for offset, node in enumerate(nodos):
                body.insert(anchor_idx + offset, copy.deepcopy(node))
        else:
            raise ValueError(f"posicion invalida: {posicion!r}. Usa 'before', 'after' o 'replace'")

        self._dirty = True
        result = {
            "success":    True,
            "anchor":     texto_ancla,
            "position":   posicion,
            "nodes_injected": len(nodos),
            "anchor_body_index": anchor_idx,
        }
        registro.info("Inyeccion completada: %s", result)
        return result

    # ── Inyección y Reemplazo de Imágenes ─────────────────────────────────────

    def reemplazar_imagen_quirurgica(self, r_id: str | None, new_image_path: str | Path, zip_target: str | None = None) -> dict[str, Any]:
        """Sustituye físicamente una imagen en el ZIP. Puede buscar por r_id en document.xml.rels o usar zip_target directo."""
        registro.info("reemplazar_imagen_quirurgica: r_id=%r, zip_target=%r, path=%r", r_id, zip_target, new_image_path)
        
        if not zip_target:
            if not r_id:
                return {"success": False, "error": "Se debe proveer r_id o zip_target"}
            rel_node = self.rels_tree.find(f".//{{http://schemas.openxmlformats.org/package/2006/relationships}}Relationship[@Id='{r_id}']")
            if rel_node is None:
                return {"success": False, "error": f"No se encontró la relación {r_id} en document.xml.rels"}
            
            target = rel_node.get("Target")
            if not target:
                return {"success": False, "error": f"La relación {r_id} no tiene atributo Target"}
                
            zip_target = target[1:] if target.startswith("/") else f"word/{target}"
            
        img_path = Path(new_image_path)
        if not img_path.exists():
            return {"success": False, "error": f"La nueva imagen no existe: {img_path}"}
            
        img_bytes = img_path.read_bytes()
        self.pending_writes[zip_target] = img_bytes
        self._dirty = True
        
        result = {"success": True, "r_id": r_id, "replaced_file": zip_target, "bytes_written": len(img_bytes)}
        registro.info("Reemplazo de imagen preparado: %s", result)
        return result

    def inyectar_imagen_quirurgica(
        self,
        xpath_expr: str,
        new_image_path: str | Path,
        width_inches: float | None = None,
        height_inches: float | None = None,
    ) -> dict[str, Any]:
        """Inyecta un nuevo nodo <w:drawing> y crea sus relaciones en el DOCX preservando el aspect ratio."""
        rels = self.rels_tree.findall(".//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
        max_id = 0
        for rel in rels:
            rid = rel.get("Id")
            if rid and rid.startswith("rId"):
                try:
                    num = int(rid[3:])
                    max_id = max(max_id, num)
                except ValueError:
                    pass
        
        new_rid = f"rId{max_id + 1}"
        img_path = Path(new_image_path)
        if not img_path.exists():
            return {"success": False, "error": f"La imagen no existe: {img_path}"}
            
        img_bytes = img_path.read_bytes()
        ext = img_path.suffix.lower() or ".png"
        target_name = f"media/image_injected_{max_id + 1}{ext}"
        zip_target = f"word/{target_name}"

        # 1. Registrar Content-Type en [Content_Types].xml para que el DOCX sea valido
        ext_clean = ext.lstrip(".").lower()
        mapa_mime = {
            "jpg": "image/jpeg",
            "jpeg": "image/jpeg",
            "png": "image/png",
            "gif": "image/gif",
            "bmp": "image/bmp",
            "tif": "image/tiff",
            "tiff": "image/tiff",
            "svg": "image/svg+xml",
            "webp": "image/webp",
        }
        mime_type = mapa_mime.get(ext_clean, "image/png")
        self._asegurar_tipo_contenido(ext_clean, mime_type)
        
        new_rel = etree.SubElement(self.rels_tree, "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
        new_rel.set("Id", new_rid)
        new_rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        new_rel.set("Target", target_name)
        
        self.pending_writes[zip_target] = img_bytes
        
        nodes = self.buscar_por_xpath(xpath_expr)
        if not nodes:
            return {"success": False, "error": f"XPath no encontró ningún nodo: {xpath_expr}"}

        # 2. Obtener dimensiones reales para respetar la proporcion (aspect ratio)
        ancho_px, alto_px = 300, 300
        try:
            from PIL import Image as ImagenPIL
            with ImagenPIL.open(io.BytesIO(img_bytes)) as img_obj:
                ancho_px, alto_px = img_obj.size
        except Exception as err:
            registro.warning("No se pudieron leer dimensiones de la imagen con PIL: %s", err)

        proporcion = ancho_px / max(1, alto_px)

        # 1 pulgada = 914400 EMUs
        # Limite maximo en pagina estandar (ancho util ~5.5 pulgadas, alto util ~5.0 pulgadas)
        max_ancho_emu = int(5.5 * 914400)
        max_alto_emu = int(5.0 * 914400)

        if width_inches is not None and height_inches is not None:
            cx = int(width_inches * 914400)
            cy = int(height_inches * 914400)
        elif width_inches is not None:
            cx = int(width_inches * 914400)
            cy = int(cx / proporcion)
        elif height_inches is not None:
            cy = int(height_inches * 914400)
            cx = int(cy * proporcion)
        else:
            # Escala natural a 96 DPI acotada por los maximos manteniendo proporcion exacta
            cx = int((ancho_px / 96.0) * 914400)
            cy = int((alto_px / 96.0) * 914400)
            if cx > max_ancho_emu:
                cx = max_ancho_emu
                cy = int(cx / proporcion)
            if cy > max_alto_emu:
                cy = max_alto_emu
                cx = int(cy * proporcion)

        cx = max(1, cx)
        cy = max(1, cy)
        
        drawing_xml = f"""
        <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <wp:inline distT="0" distB="0" distL="0" distR="0">
                <wp:extent cx="{cx}" cy="{cy}"/>
                <wp:effectExtent l="0" t="0" r="0" b="0"/>
                <wp:docPr id="{max_id + 1}" name="InjectedImage{max_id + 1}"/>
                <wp:cNvGraphicFramePr>
                    <a:graphicFrameLocks noChangeAspect="1"/>
                </wp:cNvGraphicFramePr>
                <a:graphic>
                    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                        <pic:pic>
                            <pic:nvPicPr>
                                <pic:cNvPr id="{max_id + 1}" name="InjectedImage{ext}"/>
                                <pic:cNvPicPr/>
                            </pic:nvPicPr>
                            <pic:blipFill>
                                <a:blip r:embed="{new_rid}"/>
                                <a:stretch>
                                    <a:fillRect/>
                                </a:stretch>
                            </pic:blipFill>
                            <pic:spPr>
                                <a:xfrm>
                                    <a:off x="0" y="0"/>
                                    <a:ext cx="{cx}" cy="{cy}"/>
                                </a:xfrm>
                                <a:prstGeom prst="rect">
                                    <a:avLst/>
                                </a:prstGeom>
                            </pic:spPr>
                        </pic:pic>
                    </a:graphicData>
                </a:graphic>
            </wp:inline>
        </w:drawing>
        """
        drawing_el = etree.fromstring(drawing_xml.strip())
        
        for node in nodes:
            r_el = etree.SubElement(node, "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r")
            r_el.append(copy.deepcopy(drawing_el))
            
        self._dirty = True
        return {"success": True, "injected_rId": new_rid, "target": zip_target, "xpath": xpath_expr}

    # ── Mutación Quirúrgica de Estilos (Full Format Control) ──────────────────

    def editar_estilo_quirurgico(
        self,
        xpath_expr: str,
        properties: dict[str, Any],
    ) -> dict[str, Any]:
        """
        Inyecta o modifica propiedades OOXML en un nodo específico (w:p o w:r).
        """
        registro.info("editar_estilo_quirurgico en %r con propiedades: %r", xpath_expr, properties)
        nodes = self.buscar_por_xpath(xpath_expr)
        if not nodes:
            return {"success": False, "error": f"XPath no encontró ningún nodo: {xpath_expr}"}

        modified_count = 0
        for node in nodes:
            if node.tag == qn("w", "p"):
                self._aplicar_pPr(node, properties)
                for run in node.findall(f".//{qn('w', 'r')}"):
                    self._aplicar_rPr(run, properties)
                modified_count += 1
            elif node.tag == qn("w", "r"):
                self._aplicar_rPr(node, properties)
                modified_count += 1
            elif node.tag == qn("w", "tbl"):
                self._aplicar_tblPr(node, properties)
                modified_count += 1
            else:
                registro.warning("El nodo objetivo no es w:p, w:r ni w:tbl: %s", node.tag)

        self._dirty = modified_count > 0
        return {
            "success": True,
            "nodes_modified": modified_count,
            "xpath": xpath_expr,
            "dirty": self._dirty
        }

    def _aplicar_tblPr(self, tbl_node: etree._Element, props: dict[str, Any]) -> None:
        tblPr = tbl_node.find(qn("w", "tblPr"))
        if tblPr is None:
            tblPr = etree.Element(qn("w", "tblPr"))
            tbl_node.insert(0, tblPr)
            
        margin_props = ["margin_top", "margin_left", "margin_bottom", "margin_right"]
        if any(p in props for p in margin_props):
            tblCellMar = tblPr.find(qn("w", "tblCellMar"))
            if tblCellMar is None:
                tblCellMar = etree.SubElement(tblPr, qn("w", "tblCellMar"))
                
            if "margin_top" in props:
                top = tblCellMar.find(qn("w", "top"))
                if top is None:
                    top = etree.SubElement(tblCellMar, qn("w", "top"))
                top.set(qn("w", "w"), str(props["margin_top"]))
                top.set(qn("w", "type"), "dxa")
                
            if "margin_bottom" in props:
                bottom = tblCellMar.find(qn("w", "bottom"))
                if bottom is None:
                    bottom = etree.SubElement(tblCellMar, qn("w", "bottom"))
                bottom.set(qn("w", "w"), str(props["margin_bottom"]))
                bottom.set(qn("w", "type"), "dxa")
                
            if "margin_left" in props:
                left = tblCellMar.find(qn("w", "left"))
                if left is None:
                    left = etree.SubElement(tblCellMar, qn("w", "left"))
                left.set(qn("w", "w"), str(props["margin_left"]))
                left.set(qn("w", "type"), "dxa")
                
            if "margin_right" in props:
                right = tblCellMar.find(qn("w", "right"))
                if right is None:
                    right = etree.SubElement(tblCellMar, qn("w", "right"))
                right.set(qn("w", "w"), str(props["margin_right"]))
                right.set(qn("w", "type"), "dxa")

    def _aplicar_pPr(self, p_node: etree._Element, props: dict[str, Any]) -> None:
        pPr = p_node.find(qn("w", "pPr"))
        if pPr is None:
            pPr = etree.Element(qn("w", "pPr"))
            p_node.insert(0, pPr)

        if "p_style" in props or "style" in props:
            style_val = props.get("p_style") or props.get("style")
            pStyle = pPr.find(qn("w", "pStyle"))
            if pStyle is None:
                pStyle = etree.SubElement(pPr, qn("w", "pStyle"))
            pStyle.set(qn("w", "val"), str(style_val))

        if "align" in props:
            jc = pPr.find(qn("w", "jc"))
            if jc is None:
                jc = etree.SubElement(pPr, qn("w", "jc"))
            jc.set(qn("w", "val"), props["align"])

        if "indent_left" in props or "indent_hanging" in props:
            ind = pPr.find(qn("w", "ind"))
            if ind is None:
                ind = etree.SubElement(pPr, qn("w", "ind"))
            if "indent_left" in props:
                ind.set(qn("w", "left"), str(props["indent_left"]))
            if "indent_hanging" in props:
                ind.set(qn("w", "hanging"), str(props["indent_hanging"]))

        if "indent_first_line" in props:
            ind = pPr.find(qn("w", "ind"))
            if ind is None:
                ind = etree.SubElement(pPr, qn("w", "ind"))
            ind.set(qn("w", "firstLine"), str(props["indent_first_line"]))

        if any(k in props for k in ["line_spacing", "space_after", "space_before"]):
            espaciado = pPr.find(qn("w", "spacing"))
            if espaciado is None:
                espaciado = etree.SubElement(pPr, qn("w", "spacing"))
            if "line_spacing" in props:
                espaciado.set(qn("w", "line"), str(props["line_spacing"]))
                espaciado.set(qn("w", "lineRule"), "auto")
            if "space_after" in props:
                espaciado.set(qn("w", "after"), str(props["space_after"]))
            if "space_before" in props:
                espaciado.set(qn("w", "before"), str(props["space_before"]))

        self._aplicar_rPr(pPr, props)

    def _aplicar_rPr(self, parent_node: etree._Element, props: dict[str, Any]) -> None:
        rPr = parent_node.find(qn("w", "rPr"))
        if rPr is None:
            if any(k in props for k in ["size", "font", "bold", "italic"]):
                rPr = etree.Element(qn("w", "rPr"))
                parent_node.insert(0, rPr)
            else:
                return

        if "size" in props:
            sz = rPr.find(qn("w", "sz"))
            if sz is None:
                sz = etree.SubElement(rPr, qn("w", "sz"))
            sz.set(qn("w", "val"), str(props["size"]))
            szCs = rPr.find(qn("w", "szCs"))
            if szCs is None:
                szCs = etree.SubElement(rPr, qn("w", "szCs"))
            szCs.set(qn("w", "val"), str(props["size"]))

        if "font" in props:
            rFonts = rPr.find(qn("w", "rFonts"))
            if rFonts is None:
                rFonts = etree.SubElement(rPr, qn("w", "rFonts"))
            rFonts.set(qn("w", "ascii"), props["font"])
            rFonts.set(qn("w", "hAnsi"), props["font"])
            rFonts.set(qn("w", "cs"), props["font"])

        if props.get("bold") is True:
            if rPr.find(qn("w", "b")) is None:
                etree.SubElement(rPr, qn("w", "b"))
        elif props.get("bold") is False:
            b_el = rPr.find(qn("w", "b"))
            if b_el is not None:
                rPr.remove(b_el)

        if props.get("italic") is True:
            if rPr.find(qn("w", "i")) is None:
                etree.SubElement(rPr, qn("w", "i"))
        elif props.get("italic") is False:
            i_el = rPr.find(qn("w", "i"))
            if i_el is not None:
                rPr.remove(i_el)
        if "highlight" in props:
            hl_el = rPr.find(qn("w", "highlight"))
            if hl_el is not None:
                if props["highlight"] in (None, False, "none"):
                    rPr.remove(hl_el)
                else:
                    hl_el.set(qn("w", "val"), str(props["highlight"]))
            elif props["highlight"] not in (None, False, "none"):
                hl_el = etree.SubElement(rPr, qn("w", "highlight"))
                hl_el.set(qn("w", "val"), str(props["highlight"]))

    # ── Cirugia de Secciones (sectPr) y Encabezados APA ──────────────────────

    def _asegurar_override_content_type(self, part_name: str, content_type: str) -> None:
        """Registra un Override en [Content_Types].xml si aun no existe."""
        ct_tree = self.arbol_tipos_contenido
        ns_ct = NS["ct"]
        part_norm = part_name if part_name.startswith("/") else f"/{part_name}"
        for elem in ct_tree.findall(f".//{{{ns_ct}}}Override"):
            if (elem.get("PartName") or "").lower() == part_norm.lower():
                return
        nuevo = etree.SubElement(ct_tree, f"{{{ns_ct}}}Override")
        nuevo.set("PartName", part_norm)
        nuevo.set("ContentType", content_type)
        self._dirty = True

    def _obtener_fuente_documento(self) -> str:
        """Detecta la fuente principal en word/styles.xml o devuelve Times New Roman."""
        try:
            styles_tree = self._cargar_xml("word/styles.xml")
            rfonts = styles_tree.find(f".//{qn('w', 'docDefaults')}//{qn('w', 'rFonts')}")
            if rfonts is None:
                rfonts = styles_tree.find(
                    f".//{qn('w', 'style')}[@{qn('w', 'styleId')}='Normal']//{qn('w', 'rFonts')}"
                )
            if rfonts is not None:
                fuente = rfonts.get(qn("w", "ascii")) or rfonts.get(qn("w", "hAnsi"))
                if fuente:
                    return fuente
        except Exception:
            pass
        return "Times New Roman"

    def _siguiente_rid_y_header(self) -> tuple[str, str]:
        """Genera un rId libre en document.xml.rels y un nombre de archivo header libre."""
        rels = self.rels_tree
        ids_existentes = {el.get("Id") for el in rels if el.get("Id")}
        idx = 1
        while f"rId{idx}" in ids_existentes:
            idx += 1
        nuevo_rid = f"rId{idx}"

        with zipfile.ZipFile(io.BytesIO(self._zip_bytes)) as z:
            nombres_zip = set(z.namelist())
        nombres_zip.update(self.pending_writes.keys())

        num_hdr = 1
        while f"word/header{num_hdr}.xml" in nombres_zip:
            num_hdr += 1
        return nuevo_rid, f"header{num_hdr}.xml"

    def _contiene_campo_pagina(self, hdr_tree: etree._Element) -> bool:
        """Verifica si el encabezado ya tiene un campo PAGE (fldSimple o instrText)."""
        for fld in hdr_tree.iter(qn("w", "fldSimple")):
            if "PAGE" in (fld.get(qn("w", "instr")) or "").upper():
                return True
        for instr in hdr_tree.iter(qn("w", "instrText")):
            if "PAGE" in (instr.text or "").upper():
                return True
        return False

    def _asegurar_campo_pagina_header(self, ruta_zip_header: str, fuente: str) -> bool:
        """
        Carga o crea el encabezado XML y garantiza un parrafo alineado a la derecha
        con el campo dinamico PAGE. Devuelve True si se modifico o creo.
        """
        if ruta_zip_header in self.pending_writes:
            parser = etree.XMLParser(remove_blank_text=False, recover=True)
            hdr_tree = etree.fromstring(self.pending_writes[ruta_zip_header], parser)
        else:
            try:
                hdr_tree = self._cargar_xml(ruta_zip_header)
            except KeyError:
                hdr_tree = etree.Element(
                    qn("w", "hdr"),
                    nsmap={"w": NS["w"], "r": NS["r"]},
                )

        if self._contiene_campo_pagina(hdr_tree):
            return False

        parrafo = etree.SubElement(hdr_tree, qn("w", "p"))
        ppr = etree.SubElement(parrafo, qn("w", "pPr"))
        jc = etree.SubElement(ppr, qn("w", "jc"))
        jc.set(qn("w", "val"), "right")

        fld_simple = etree.SubElement(parrafo, qn("w", "fldSimple"))
        fld_simple.set(qn("w", "instr"), "PAGE")

        run = etree.SubElement(fld_simple, qn("w", "r"))
        rpr = etree.SubElement(run, qn("w", "rPr"))
        rfonts = etree.SubElement(rpr, qn("w", "rFonts"))
        rfonts.set(qn("w", "ascii"), fuente)
        rfonts.set(qn("w", "hAnsi"), fuente)
        rfonts.set(qn("w", "cs"), fuente)
        texto = etree.SubElement(run, qn("w", "t"))
        texto.text = "1"

        self.pending_writes[ruta_zip_header] = self._serialize_xml(hdr_tree)
        self._asegurar_override_content_type(
            ruta_zip_header,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
        )
        return True

    def editar_diseno_seccion(
        self,
        margins_twips: dict[str, int] | None = None,
        page_size_twips: dict[str, int] | None = None,
        enforce_apa_page_number: bool = False,
    ) -> dict[str, Any]:
        """
        Modifica margenes, tamano de hoja y numeracion APA en todas las secciones (//w:sectPr)
        y sus encabezados vinculados.
        """
        secciones = self.buscar_por_xpath("//w:sectPr")
        if not secciones:
            body = self.tree.find(qn("w", "body"))
            if body is None:
                raise RuntimeError("document.xml no contiene <w:body>")
            secciones = [etree.SubElement(body, qn("w", "sectPr"))]

        secciones_modificadas = 0
        encabezados_modificados = 0
        fuente_doc = self._obtener_fuente_documento() if enforce_apa_page_number else ""

        for sect_pr in secciones:
            tocado = False

            if margins_twips:
                pg_mar = sect_pr.find(qn("w", "pgMar"))
                if pg_mar is None:
                    pg_mar = etree.SubElement(sect_pr, qn("w", "pgMar"))
                for clave in ("top", "bottom", "left", "right"):
                    if clave in margins_twips and margins_twips[clave] is not None:
                        pg_mar.set(qn("w", clave), str(margins_twips[clave]))
                tocado = True

            if page_size_twips:
                pg_sz = sect_pr.find(qn("w", "pgSz"))
                if pg_sz is None:
                    pg_sz = etree.SubElement(sect_pr, qn("w", "pgSz"))
                for clave in ("w", "h"):
                    if clave in page_size_twips and page_size_twips[clave] is not None:
                        pg_sz.set(qn("w", clave), str(page_size_twips[clave]))
                tocado = True

            if enforce_apa_page_number:
                pg_num = sect_pr.find(qn("w", "pgNumType"))
                if pg_num is None:
                    pg_num = etree.SubElement(sect_pr, qn("w", "pgNumType"))
                pg_num.set(qn("w", "start"), "1")
                tocado = True

                hdr_ref = None
                for ref in sect_pr.findall(qn("w", "headerReference")):
                    if (ref.get(qn("w", "type")) or "default") == "default":
                        hdr_ref = ref
                        break

                ruta_header_zip: str | None = None
                if hdr_ref is not None:
                    rid = hdr_ref.get(qn("r", "id"))
                    if rid:
                        for rel in self.rels_tree:
                            if rel.get("Id") == rid:
                                destino = (rel.get("Target") or "").lstrip("/")
                                ruta_header_zip = destino if destino.startswith("word/") else f"word/{destino}"
                                break

                if ruta_header_zip is None:
                    nuevo_rid, nombre_archivo = self._siguiente_rid_y_header()
                    ns_rel = NS["rel"]
                    nueva_rel = etree.SubElement(self.rels_tree, f"{{{ns_rel}}}Relationship")
                    nueva_rel.set("Id", nuevo_rid)
                    nueva_rel.set(
                        "Type",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
                    )
                    nueva_rel.set("Target", nombre_archivo)

                    if hdr_ref is None:
                        hdr_ref = etree.Element(qn("w", "headerReference"))
                        hdr_ref.set(qn("w", "type"), "default")
                        sect_pr.insert(0, hdr_ref)
                    hdr_ref.set(qn("r", "id"), nuevo_rid)
                    ruta_header_zip = f"word/{nombre_archivo}"

                if self._asegurar_campo_pagina_header(ruta_header_zip, fuente_doc):
                    encabezados_modificados += 1

            if tocado:
                secciones_modificadas += 1

        if secciones_modificadas > 0 or encabezados_modificados > 0:
            self._dirty = True

        return {
            "secciones_modificadas": secciones_modificadas,
            "encabezados_modificados": encabezados_modificados,
        }

    # ── Normalizacion Masiva de Estilos (styles.xml + XPath) ─────────────────

    def normalizar_estilos_lote(
        self,
        target_xpath: str | None = None,
        update_doc_defaults: bool = False,
        set_font: str | None = None,
        set_size_half_pts: int | None = None,
        set_align: str | None = None,
        set_line_spacing: int | None = None,
        set_space_after: int | None = None,
    ) -> dict[str, Any]:
        """
        Estandariza docDefaults y estilo Normal en word/styles.xml y/o aplica formato
        en lote a multiples nodos en word/document.xml mediante XPath.
        """
        if not update_doc_defaults and not target_xpath:
            raise ValueError("Debe especificar update_doc_defaults=True o un target_xpath.")

        props: dict[str, Any] = {}
        if set_font is not None:
            props["font"] = set_font
        if set_size_half_pts is not None:
            props["size"] = set_size_half_pts
        if set_align is not None:
            props["align"] = set_align
        if set_line_spacing is not None:
            props["line_spacing"] = set_line_spacing
        if set_space_after is not None:
            props["space_after"] = set_space_after

        if not props:
            raise ValueError("Debe proporcionar al menos una propiedad de estilo a modificar.")

        nodos_actualizados = 0

        if update_doc_defaults:
            styles_tree = self._cargar_xml("word/styles.xml")
            doc_defaults = styles_tree.find(qn("w", "docDefaults"))
            if doc_defaults is None:
                doc_defaults = etree.Element(qn("w", "docDefaults"))
                styles_tree.insert(0, doc_defaults)

            if any(k in props for k in ("font", "size")):
                rpr_def = doc_defaults.find(qn("w", "rPrDefault"))
                if rpr_def is None:
                    rpr_def = etree.SubElement(doc_defaults, qn("w", "rPrDefault"))
                self._aplicar_rPr(rpr_def, props)
                nodos_actualizados += 1

            if any(k in props for k in ("align", "line_spacing", "space_after")):
                ppr_def = doc_defaults.find(qn("w", "pPrDefault"))
                if ppr_def is None:
                    ppr_def = etree.SubElement(doc_defaults, qn("w", "pPrDefault"))
                self._aplicar_pPr(ppr_def, props)
                nodos_actualizados += 1

            estilo_normal = styles_tree.find(
                f".//{qn('w', 'style')}[@{qn('w', 'styleId')}='Normal']"
            )
            if estilo_normal is not None:
                self._aplicar_pPr(estilo_normal, props)
                self._aplicar_rPr(estilo_normal, props)
                nodos_actualizados += 1

            self.pending_writes["word/styles.xml"] = self._serialize_xml(styles_tree)
            self._dirty = True

        if target_xpath:
            res_xpath = self.editar_estilo_quirurgico(target_xpath, props)
            nodos_actualizados += int(res_xpath.get("nodes_modified", 0))

        if nodos_actualizados > 0:
            self._dirty = True

        return {"nodos_actualizados": nodos_actualizados}


    # ── Commit: reempaquetado seguro del ZIP ──────────────────────────────────

    def commit_changes(self, output_path: str | Path | None = None) -> dict[str, Any]:
        """
        Reempaqueta el DOCX con el document.xml modificado.
        Preserva: [Content_Types].xml, relaciones, imágenes y todos
        los demás miembros del ZIP sin tocarlos.

        Si output_path es None o es igual al archivo original, genera
        una copia de respaldo (.bak) y sobreescribe el original.
        """
        if not self._dirty:
            registro.warning("commit_changes llamado sin cambios pendientes. Abortando.")
            return {"committed": False, "reason": "no hay cambios pendientes"}

        out = Path(output_path) if output_path else self.path
        registro.info("Committing cambios a: %s", out)

        backup_path = None
        if out.resolve() == self.path.resolve() and self.path.exists():
            backup_file = self.path.with_suffix(self.path.suffix + ".bak")
            shutil.copy2(self.path, backup_file)
            backup_path = str(backup_file)

        # Serializar el árbol modificado
        new_doc_xml = self._serialize_xml(self.tree)
        registro.debug("document.xml serializado (%d bytes)", len(new_doc_xml))

        out_buffer = io.BytesIO()
        self.pending_writes[DOCUMENTO_WORD] = new_doc_xml
        if self._rels_tree is not None:
            self.pending_writes[RELACIONES_WORD] = self._serialize_xml(self.rels_tree)
        if self._content_types_tree is not None:
            self.pending_writes[TIPOS_CONTENIDO] = self._serialize_xml(self.arbol_tipos_contenido)

        with zipfile.ZipFile(io.BytesIO(self._zip_bytes)) as src_zip:
            names = set(src_zip.namelist())
            missing = PARTES_REQUERIDAS - names
            if missing:
                raise RuntimeError(f"DOCX corrupto: faltan partes: {missing}")

            with zipfile.ZipFile(out_buffer, "w", zipfile.ZIP_DEFLATED) as dst_zip:
                for item in src_zip.infolist():
                    if item.filename in self.pending_writes:
                        dst_zip.writestr(item, self.pending_writes.pop(item.filename))
                        registro.debug("  [REPLACED] %s", item.filename)
                    else:
                        dst_zip.writestr(item, src_zip.read(item.filename))
                        
                for filename, data in self.pending_writes.items():
                    dst_zip.writestr(filename, data)
                    registro.debug("  [ADDED] %s", filename)

        out.write_bytes(out_buffer.getvalue())
        size_kb = out.stat().st_size / 1024
        self._dirty = False

        result = {
            "committed":   True,
            "output_path": str(out),
            "size_kb":     round(size_kb, 1),
            "xml_size_bytes": len(new_doc_xml),
            "backup_path": backup_path,
        }
        registro.info("Commit exitoso: %s (%.1f KB)", out.name, size_kb)
        return result

    # ── Utilidades adicionales ────────────────────────────────────────────────

    def buscar_por_xpath(self, xpath_expr: str) -> list[etree._Element]:
        """Ejecuta una expresión XPath arbitraria sobre el document.xml."""
        registro.debug("XPath: %s", xpath_expr)
        return self.tree.xpath(xpath_expr, namespaces=NS)

    def obtener_lista_estilos(self) -> list[str]:
        """Lista todos los estilos usados en el documento."""
        styles: list[str] = []
        for ps in self.tree.iter(qn("w", "pStyle")):
            val = ps.get(qn("w", "val"))
            if val and val not in styles:
                styles.append(val)
        for rs in self.tree.iter(qn("w", "rStyle")):
            val = rs.get(qn("w", "val"))
            if val and val not in styles:
                styles.append(val)
        registro.debug("Estilos encontrados: %s", styles)
        return sorted(styles)

    def discard_changes(self) -> None:
        """Descarta todos los cambios en memoria y recarga desde disco."""
        self._tree = None
        self._rels_tree = None
        self._dirty = False
        registro.info("Cambios descartados. Árbol recargado.")

    def reemplazar_contenido_seccion(self, anchor_heading_text: str, new_xml_elements: list[etree._Element]) -> dict[str, Any]:
        """
        Encuentra el encabezado indicado y reemplaza todo su contenido (hasta el siguiente 
        encabezado del mismo nivel o superior) con los nuevos elementos XML.
        """
        body = self.tree.find(qn("w", "body"))
        if body is None:
            return {"success": False, "msg": "No se encontro el body."}
            
        children = list(body)
        start_idx = -1
        heading_level = 0
        
        for i, p in enumerate(children):
            if p.tag != qn("w", "p"):
                continue
            texto = "".join(p.itertext()).strip()
            if anchor_heading_text in texto:
                start_idx = i
                pPr = p.find(qn("w", "pPr"))
                if pPr is not None:
                    pStyle = pPr.find(qn("w", "pStyle"))
                    if pStyle is not None:
                        val = pStyle.get(qn("w", "val"))
                        if val and val.startswith("Ttulo"):
                            try:
                                heading_level = int(val.replace("Ttulo", ""))
                            except ValueError:
                                pass
                break
                
        if start_idx == -1:
            return {"success": False, "msg": f"Heading no encontrado: {anchor_heading_text}"}
            
        end_idx = len(children)
        if heading_level > 0:
            for i in range(start_idx + 1, len(children)):
                p = children[i]
                if p.tag != qn("w", "p"):
                    continue
                pPr = p.find(qn("w", "pPr"))
                if pPr is not None:
                    pStyle = pPr.find(qn("w", "pStyle"))
                    if pStyle is not None:
                        val = pStyle.get(qn("w", "val"))
                        if val and val.startswith("Ttulo"):
                            try:
                                lvl = int(val.replace("Ttulo", ""))
                                if lvl <= heading_level:
                                    end_idx = i
                                    break
                            except ValueError:
                                pass
                                
        removed = 0
        for i in range(start_idx + 1, end_idx):
            body.remove(children[i])
            removed += 1
            
        puntero = children[start_idx]
        for el in new_xml_elements:
            puntero.addnext(el)
            puntero = el
            
        self._dirty = True
        return {"success": True, "removed": removed, "injected": len(new_xml_elements)}


