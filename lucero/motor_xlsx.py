"""
xlsx_surgeon.py — Motor unificado para hojas de calculo Excel (.xlsx, .xlsm).
Opera con precision atomica sobre celdas, formulas, estilos, tablas y rangos
preservando el formato existente y cerrando siempre los descriptores de archivo.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils.cell import (
        coordinate_to_tuple,
        get_column_letter,
        range_boundaries,
    )
    from openpyxl.worksheet.table import Table, TableStyleInfo
except ImportError:
    openpyxl = None
    Alignment = Border = Font = PatternFill = Side = None
    coordinate_to_tuple = get_column_letter = range_boundaries = None
    Table = TableStyleInfo = None

from .utilidades import get_logger, validate_xlsx

registro = get_logger("lucero.motor_xlsx")


class ErrorXlsxSurgeon(Exception):
    """Excepcion base para errores del motor Excel."""


class ErrorHojaNoEncontrada(ErrorXlsxSurgeon):
    """Se lanza cuando una hoja solicitada no existe en el libro."""


class ErrorCeldaInvalida(ErrorXlsxSurgeon):
    """Se lanza cuando una coordenada o rango de celdas es invalido."""


class XlsxSurgeon:
    """
    Motor unificado para hojas de calculo Excel (.xlsx / .xlsm).
    Ofrece tanto API de instancia (context manager con guardado transaccional)
    como metodos de fachada por ruta de archivo para el servidor MCP.
    """

    def __init__(
        self,
        ruta_excel: str | Path | None = None,
        solo_lectura: bool = False,
        mantener_vba: bool = True,
    ) -> None:
        if openpyxl is None:
            raise RuntimeError(
                "La libreria openpyxl no esta instalada en el entorno virtual."
            )

        self.ruta: Path | None = Path(ruta_excel) if ruta_excel else None
        self.solo_lectura: bool = solo_lectura
        # Solo activar keep_vba en archivos que admiten macros (.xlsm, .xltm).
        es_vba = self.ruta.suffix.lower() in {".xlsm", ".xltm"} if self.ruta else False
        self.mantener_vba: bool = mantener_vba and es_vba
        self._libro: Any | None = None
        self._modificado: bool = False

        if self.ruta:
            validate_xlsx(self.ruta)
            registro.info("Cargando libro Excel: %s", self.ruta.name)
            self._libro = openpyxl.load_workbook(
                filename=str(self.ruta),
                read_only=self.solo_lectura,
                keep_vba=self.mantener_vba,
                data_only=False,
            )
            registro.debug(
                "Libro cargado con exito. Total hojas: %d",
                len(self._libro.sheetnames),
            )

    @property
    def libro(self) -> Any:
        """Instancia activa de openpyxl.Workbook."""
        if self._libro is None:
            registro.info("Creando nuevo libro Excel en memoria...")
            self._libro = openpyxl.Workbook()
        return self._libro

    @property
    def modificado(self) -> bool:
        """Indica si el libro ha sufrido modificaciones pendientes de guardar."""
        return self._modificado

    def _obtener_hoja(self, nombre_hoja: str | None = None) -> Any:
        """Resuelve y retorna la hoja solicitada o la activa por defecto."""
        if nombre_hoja:
            if nombre_hoja not in self.libro.sheetnames:
                raise ErrorHojaNoEncontrada(
                    f"La hoja '{nombre_hoja}' no existe en el libro. "
                    f"Hojas disponibles: {self.libro.sheetnames}"
                )
            return self.libro[nombre_hoja]
        return self.libro.active

    @staticmethod
    def _convertir_valor(nuevo_valor: Any, es_formula: bool = False) -> Any:
        """Convierte cadenas numericas puras a int/float respetando formulas."""
        if es_formula or (isinstance(nuevo_valor, str) and nuevo_valor.strip().startswith("=")):
            return str(nuevo_valor).strip()
        if isinstance(nuevo_valor, str):
            val_limpio = nuevo_valor.strip()
            if re.fullmatch(r"^-?\d+$", val_limpio):
                try:
                    return int(val_limpio)
                except ValueError:
                    return val_limpio
            if re.fullmatch(r"^-?\d+\.\d+$", val_limpio):
                try:
                    return float(val_limpio)
                except ValueError:
                    return val_limpio
        return nuevo_valor

    # ─────────────────────────────────────────────────────────────────────────
    # TIER 1: INSPECCION DE ESTRUCTURA Y CELDAS
    # ─────────────────────────────────────────────────────────────────────────

    def inspeccionar_hojas(self) -> list[dict[str, Any]]:
        """
        Inspecciona los metadatos de todas las hojas del libro:
        nombre, visibilidad, dimensiones, conteo de filas/columnas, tablas y
        rangos de celdas combinadas.
        """
        registro.info("Inspeccionando hojas del libro...")
        informe_hojas: list[dict[str, Any]] = []

        for hoja in self.libro.worksheets:
            tablas_info: list[str] = (
                list(hoja.tables.keys())
                if hasattr(hoja, "tables") and hoja.tables
                else []
            )
            combinadas_info: list[str] = (
                [str(rango) for rango in hoja.merged_cells.ranges]
                if hasattr(hoja, "merged_cells") and hoja.merged_cells
                else []
            )

            informe_hojas.append({
                "nombre": hoja.title,
                "estado_visibilidad": getattr(hoja, "sheet_state", "visible"),
                "dimensiones": getattr(hoja, "dimensions", "A1"),
                "max_filas": hoja.max_row,
                "max_columnas": hoja.max_column,
                "total_tablas": len(tablas_info),
                "nombres_tablas": tablas_info,
                "tablas": tablas_info,
                "celdas_combinadas": combinadas_info,
            })

        return informe_hojas

    def inspeccionar_celdas(
        self,
        nombre_hoja: str | None = None,
        rango_celdas: str | None = None,
        max_filas: int = 100,
    ) -> dict[str, Any]:
        """
        Extrae datos detallados y estilos de un rango de celdas o de las filas
        activas de una hoja.
        """
        hoja = self._obtener_hoja(nombre_hoja)
        registro.info(
            "Inspeccionando celdas en hoja '%s' (rango: %s, max_filas: %d)...",
            hoja.title,
            rango_celdas or "automatico",
            max_filas,
        )

        celdas_resultado: list[dict[str, Any]] = []

        if rango_celdas:
            if ":" in rango_celdas:
                try:
                    min_col, min_row, max_col, max_row = range_boundaries(rango_celdas)
                except Exception as error_rango:
                    raise ErrorCeldaInvalida(
                        f"Rango de celdas invalido '{rango_celdas}': {error_rango}"
                    ) from error_rango
                limite_fila = min(max_row, min_row + max_filas - 1)
                iterador_filas = hoja.iter_rows(
                    min_row=min_row,
                    max_row=limite_fila,
                    min_col=min_col,
                    max_col=max_col,
                )
            else:
                celda_unica = hoja[rango_celdas]
                return {
                    "hoja": hoja.title,
                    "rango_inspeccionado": rango_celdas,
                    "total_celdas": 1,
                    "celdas": [self._extraer_info_celda(celda_unica)],
                }
        else:
            fila_final = min(hoja.max_row or 1, max_filas)
            col_final = hoja.max_column or 1
            iterador_filas = hoja.iter_rows(
                min_row=1,
                max_row=fila_final,
                min_col=1,
                max_col=col_final,
            )

        for fila in iterador_filas:
            for celda in fila:
                if celda.value is not None or celda.has_style:
                    celdas_resultado.append(self._extraer_info_celda(celda))

        rango_defecto = (
            f"A1:{get_column_letter(hoja.max_column or 1)}"
            f"{min(hoja.max_row or 1, max_filas)}"
        )
        return {
            "hoja": hoja.title,
            "rango_inspeccionado": rango_celdas or rango_defecto,
            "total_celdas": len(celdas_resultado),
            "celdas": celdas_resultado,
        }

    def _extraer_info_celda(self, celda: Any) -> dict[str, Any]:
        """Extrae de forma limpia el valor, formula y estilo completo de una celda."""
        es_formula = False
        valor_str = None

        if celda.value is not None:
            valor_crudo = str(celda.value)
            es_formula = valor_crudo.startswith("=")
            valor_str = valor_crudo

        estilo_info: dict[str, Any] = {}
        if celda.has_style:
            fuente = celda.font
            if fuente:
                estilo_info["fuente"] = {
                    "nombre": fuente.name,
                    "tamano": fuente.size,
                    "negrita": bool(fuente.bold),
                    "cursiva": bool(fuente.italic),
                    "color": str(fuente.color.rgb) if fuente.color and fuente.color.rgb else None,
                }
            alineacion = celda.alignment
            if alineacion:
                estilo_info["alineacion"] = {
                    "horizontal": alineacion.horizontal,
                    "vertical": alineacion.vertical,
                    "ajuste_texto": bool(alineacion.wrap_text),
                }
            if celda.number_format:
                estilo_info["formato_numero"] = celda.number_format

            relleno = celda.fill
            if relleno and relleno.fill_type:
                estilo_info["relleno"] = {
                    "tipo": relleno.fill_type,
                    "color": (
                        str(relleno.start_color.rgb)
                        if relleno.start_color and relleno.start_color.rgb
                        else None
                    ),
                }

        letra_columna = getattr(celda, "column_letter", None)
        if not letra_columna and hasattr(celda, "column") and celda.column:
            letra_columna = get_column_letter(celda.column)

        return {
            "coordenada": getattr(celda, "coordinate", ""),
            "fila": getattr(celda, "row", 0),
            "columna": getattr(celda, "column", 0),
            "columna_letra": letra_columna or "",
            "valor": valor_str,
            "tipo_dato": getattr(celda, "data_type", "s"),
            "es_formula": es_formula,
            "estilo": estilo_info,
        }

    # ─────────────────────────────────────────────────────────────────────────
    # TIER 2: EDICION ATOMICA DE CELDAS Y TABLAS
    # ─────────────────────────────────────────────────────────────────────────

    def reemplazar_celda_quirurgica(
        self,
        nombre_hoja: str | None,
        coordenada: str,
        nuevo_valor: Any,
        es_formula: bool = False,
    ) -> dict[str, Any]:
        """
        Reemplaza el valor o formula de una celda garantizando la preservacion
        al 100% de sus estilos originales (fuente, borde, alineacion, formato numerico).
        """
        hoja = self._obtener_hoja(nombre_hoja)
        coordenada_limpia = coordenada.strip().upper()

        try:
            celda = hoja[coordenada_limpia]
        except Exception as error_coord:
            raise ErrorCeldaInvalida(
                f"Coordenada invalida '{coordenada}': {error_coord}"
            ) from error_coord

        valor_anterior = celda.value
        tipo_anterior = celda.data_type
        valor_a_asignar = self._convertir_valor(nuevo_valor, es_formula=es_formula)

        celda.value = valor_a_asignar
        self._modificado = True

        registro.info(
            "Edicion de celda [%s!%s]: '%s' -> '%s' (estilos intactos)",
            hoja.title,
            coordenada_limpia,
            valor_anterior,
            valor_a_asignar,
        )

        return {
            "hoja": hoja.title,
            "coordenada": coordenada_limpia,
            "valor_anterior": "" if valor_anterior is None else str(valor_anterior),
            "valor_nuevo": str(valor_a_asignar),
            "tipo_anterior": tipo_anterior,
            "tipo_nuevo": celda.data_type,
            "estilo_preservado": True,
        }

    def inyectar_tabla_quirurgica(
        self,
        nombre_hoja: str | None,
        celda_inicio: str,
        encabezados: list[str],
        filas: list[list[Any]],
        nombre_tabla: str | None = None,
        aplicar_estilo_aurora: bool = False,
    ) -> dict[str, Any]:
        """
        Inserta una matriz estructurada de encabezados y filas a partir de una celda,
        con opcion de aplicar la paleta sobria Aurora y registrar la tabla formalmente.
        """
        hoja = self._obtener_hoja(nombre_hoja)
        coord_limpia = celda_inicio.strip().upper()

        try:
            fila_inicio, col_inicio = coordinate_to_tuple(coord_limpia)
        except Exception as error_coord:
            raise ErrorCeldaInvalida(
                f"Celda de inicio invalida '{celda_inicio}': {error_coord}"
            ) from error_coord

        total_columnas = len(encabezados)
        total_filas = len(filas)

        registro.info(
            "Inyectando tabla en [%s!%s]: %d columnas, %d filas",
            hoja.title,
            coord_limpia,
            total_columnas,
            total_filas,
        )

        # Paleta Aurora calibrada con canon tipografico soberano (Montserrat + Roboto)
        fuente_encabezado = Font(name="Montserrat", size=11, bold=True, color="F1F5F9")
        relleno_encabezado = PatternFill(
            start_color="090D16", end_color="090D16", fill_type="solid"
        )
        alineacion_encabezado = Alignment(horizontal="center", vertical="center", wrap_text=True)

        borde_sutil = Border(
            left=Side(style="thin", color="E2E8F0"),
            right=Side(style="thin", color="E2E8F0"),
            top=Side(style="thin", color="E2E8F0"),
            bottom=Side(style="thin", color="E2E8F0"),
        )
        fuente_datos = Font(name="Roboto", size=10)
        alineacion_datos = Alignment(vertical="center")

        for idx_col, texto_encabezado in enumerate(encabezados):
            col_actual = col_inicio + idx_col
            celda = hoja.cell(row=fila_inicio, column=col_actual, value=texto_encabezado)
            if aplicar_estilo_aurora:
                celda.font = fuente_encabezado
                celda.fill = relleno_encabezado
                celda.alignment = alineacion_encabezado
                celda.border = borde_sutil

        for idx_fila, datos_fila in enumerate(filas):
            fila_actual = fila_inicio + 1 + idx_fila
            for idx_col in range(total_columnas):
                valor_raw = datos_fila[idx_col] if idx_col < len(datos_fila) else ""
                valor_celda = self._convertir_valor(valor_raw)
                col_actual = col_inicio + idx_col
                celda = hoja.cell(row=fila_actual, column=col_actual, value=valor_celda)
                if aplicar_estilo_aurora:
                    celda.font = fuente_datos
                    celda.alignment = alineacion_datos
                    celda.border = borde_sutil

        for idx_col in range(total_columnas):
            letra_col = get_column_letter(col_inicio + idx_col)
            longitud_maxima = len(str(encabezados[idx_col]))
            for datos_fila in filas:
                if idx_col < len(datos_fila):
                    longitud_maxima = max(longitud_maxima, len(str(datos_fila[idx_col])))
            ancho_sugerido = max(longitud_maxima + 4, 12)
            hoja.column_dimensions[letra_col].width = min(ancho_sugerido, 50)

        col_fin_letra = get_column_letter(col_inicio + max(total_columnas - 1, 0))
        fila_fin = fila_inicio + total_filas
        rango_total = f"{coord_limpia}:{col_fin_letra}{fila_fin}"

        if nombre_tabla and total_columnas > 0:
            nombre_tabla_sanitizado = re.sub(r"[^A-Za-z0-9_]", "_", nombre_tabla)
            tabla_excel = Table(displayName=nombre_tabla_sanitizado, ref=rango_total)
            if not aplicar_estilo_aurora:
                estilo_tabla = TableStyleInfo(
                    name="TableStyleLight1",
                    showFirstColumn=False,
                    showLastColumn=False,
                    showRowStripes=True,
                    showColumnStripes=False,
                )
                tabla_excel.tableStyleInfo = estilo_tabla
            hoja.add_table(tabla_excel)
            registro.info("Tabla estructurada '%s' registrada.", nombre_tabla_sanitizado)

        self._modificado = True

        return {
            "hoja": hoja.title,
            "rango_inyectado": rango_total,
            "total_filas_datos": total_filas,
            "total_columnas": total_columnas,
            "nombre_tabla": nombre_tabla,
            "estilo_aurora_aplicado": aplicar_estilo_aurora,
        }

    def buscar_y_reemplazar(
        self,
        texto_buscar: str,
        texto_reemplazo: str,
        nombre_hoja: str | None = None,
        coincidencia_exacta: bool = False,
    ) -> dict[str, Any]:
        """
        Busca y reemplaza cadenas de texto en celdas de una hoja (o todas las hojas),
        conservando intactas las formulas y todos los estilos existentes.
        """
        hojas_a_procesar = (
            [self._obtener_hoja(nombre_hoja)] if nombre_hoja else self.libro.worksheets
        )
        reemplazos_efectuados: list[dict[str, str]] = []

        registro.info(
            "Buscando '%s' para reemplazar por '%s' (coincidencia_exacta=%s)...",
            texto_buscar,
            texto_reemplazo,
            coincidencia_exacta,
        )

        for hoja in hojas_a_procesar:
            for fila in hoja.iter_rows():
                for celda in fila:
                    if celda.value is None:
                        continue
                    valor_actual = str(celda.value)
                    # Nunca corromper formulas
                    if valor_actual.startswith("="):
                        continue

                    hubo_cambio = False
                    nuevo_valor = valor_actual

                    if coincidencia_exacta:
                        if valor_actual == texto_buscar:
                            nuevo_valor = texto_reemplazo
                            hubo_cambio = True
                    elif texto_buscar in valor_actual:
                        nuevo_valor = valor_actual.replace(texto_buscar, texto_reemplazo)
                        hubo_cambio = True

                    if hubo_cambio:
                        valor_final = self._convertir_valor(nuevo_valor)
                        celda.value = valor_final
                        reemplazos_efectuados.append({
                            "hoja": hoja.title,
                            "coordenada": celda.coordinate,
                            "valor_previo": valor_actual,
                            "valor_nuevo": str(valor_final),
                            "antes": valor_actual,
                            "despues": str(valor_final),
                        })

        if reemplazos_efectuados:
            self._modificado = True

        registro.info(
            "Reemplazos concluidos: %d celdas modificadas.",
            len(reemplazos_efectuados),
        )

        return {
            "texto_buscado": texto_buscar,
            "texto_reemplazo": texto_reemplazo,
            "total_reemplazos": len(reemplazos_efectuados),
            "detalles": reemplazos_efectuados,
        }

    # ─────────────────────────────────────────────────────────────────────────
    # FACHADAS ESTATICAS POR ARCHIVO (CONSUMIDAS POR EL SERVIDOR MCP)
    # ─────────────────────────────────────────────────────────────────────────

    @classmethod
    def inspect_sheets(cls, excel_path: str) -> dict[str, Any]:
        """Inspecciona todas las hojas de un libro Excel a partir de su ruta."""
        p = Path(excel_path)
        if not p.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {excel_path}")

        with cls(p, solo_lectura=False) as motor:
            hojas = motor.inspeccionar_hojas()
            return {
                "archivo": str(p),
                "total_hojas": len(hojas),
                "hojas": hojas,
            }

    @classmethod
    def inspect_cells(
        cls,
        excel_path: str,
        sheet_name: str | None = None,
        cell_range: str | None = None,
        max_rows: int = 100,
    ) -> dict[str, Any]:
        """
        Inspecciona celdas, valores, valores calculados (data_only=True), formulas
        y estilos en un rango de una hoja de calculo.
        """
        p = Path(excel_path)
        if not p.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {excel_path}")

        wb = openpyxl.load_workbook(p, data_only=False)
        wb_data = openpyxl.load_workbook(p, data_only=True)
        try:
            nombre_hoja = (
                sheet_name if sheet_name and sheet_name in wb.sheetnames else wb.active.title
            )
            ws = wb[nombre_hoja]
            ws_data = wb_data[nombre_hoja]

            celdas_resultado: dict[str, Any] = {}

            if cell_range:
                rango = ws[cell_range]
                if isinstance(rango, openpyxl.cell.cell.Cell):
                    rango_filas: Any = ((rango,),)
                elif (
                    isinstance(rango, tuple)
                    and len(rango) > 0
                    and isinstance(rango[0], openpyxl.cell.cell.Cell)
                ):
                    rango_filas = (rango,)
                else:
                    rango_filas = rango
            else:
                rango_filas = ws.iter_rows(max_row=max_rows)

            filas_procesadas = 0
            for fila in rango_filas:
                filas_procesadas += 1
                if filas_procesadas > max_rows:
                    break
                for celda in fila:
                    if celda is None or (celda.value is None and not celda.comment):
                        continue

                    coord = celda.coordinate
                    val = celda.value
                    val_calc = ws_data[coord].value if ws_data is not None else None
                    es_formula = str(val).startswith("=") if val is not None else False

                    estilo_info = {
                        "fuente": celda.font.name if celda.font else None,
                        "tamano": celda.font.size if celda.font else None,
                        "negrita": celda.font.bold if celda.font else False,
                        "cursiva": celda.font.italic if celda.font else False,
                        "color_fuente": (
                            str(celda.font.color.rgb)
                            if (celda.font and celda.font.color and hasattr(celda.font.color, "rgb"))
                            else None
                        ),
                        "formato_numero": celda.number_format,
                        "alineacion": celda.alignment.horizontal if celda.alignment else None,
                    }

                    celdas_resultado[coord] = {
                        "valor": str(val) if val is not None else "",
                        "valor_calculado": val_calc,
                        "tipo_dato": celda.data_type,
                        "es_formula": es_formula,
                        "estilo": estilo_info,
                    }

            rango_defecto = (
                f"A1:{get_column_letter(ws.max_column or 1)}"
                f"{min(ws.max_row or 1, max_rows)}"
            )
            return {
                "archivo": str(p),
                "hoja": ws.title,
                "rango_inspeccionado": cell_range or rango_defecto,
                "total_celdas_con_dato": len(celdas_resultado),
                "celdas": celdas_resultado,
            }
        finally:
            wb.close()
            wb_data.close()

    @classmethod
    def surgical_replace_cell(
        cls,
        excel_path: str,
        coordinate: str,
        new_value: str,
        sheet_name: str | None = None,
        is_formula: bool = False,
        output_path: str | None = None,
    ) -> dict[str, Any]:
        """Modifica atomicamente una celda en un libro Excel preservando estilos."""
        p = Path(excel_path)
        if not p.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {excel_path}")

        destino = Path(output_path) if output_path else p
        with cls(p) as motor:
            res = motor.reemplazar_celda_quirurgica(
                nombre_hoja=sheet_name,
                coordenada=coordinate,
                nuevo_valor=new_value,
                es_formula=is_formula,
            )
            motor.guardar(destino)
            return {
                "exito": True,
                "archivo_salida": str(destino),
                "hoja": res["hoja"],
                "coordenada": res["coordenada"],
                "valor_anterior": res["valor_anterior"],
                "nuevo_valor": res["valor_nuevo"],
            }

    @classmethod
    def surgical_inject_table(
        cls,
        excel_path: str,
        start_cell: str,
        headers: list[str],
        rows: list[list[Any]],
        sheet_name: str | None = None,
        table_name: str | None = None,
        apply_aurora_style: bool = False,
        output_path: str | None = None,
    ) -> dict[str, Any]:
        """Inyecta una tabla estructurada en un libro Excel y guarda el resultado."""
        p = Path(excel_path)
        if not p.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {excel_path}")

        destino = Path(output_path) if output_path else p
        with cls(p) as motor:
            res = motor.inyectar_tabla_quirurgica(
                nombre_hoja=sheet_name,
                celda_inicio=start_cell,
                encabezados=headers,
                filas=rows,
                nombre_tabla=table_name,
                aplicar_estilo_aurora=apply_aurora_style,
            )
            motor.guardar(destino)
            return {
                "exito": True,
                "archivo_salida": str(destino),
                "hoja": res["hoja"],
                "celda_inicio": start_cell,
                "total_encabezados": res["total_columnas"],
                "total_filas_inyectadas": res["total_filas_datos"],
            }

    @classmethod
    def surgical_search_replace(
        cls,
        excel_path: str,
        search_text: str,
        replace_text: str,
        sheet_name: str | None = None,
        exact_match: bool = False,
        output_path: str | None = None,
    ) -> dict[str, Any]:
        """Busca y reemplaza texto en celdas no-formula de un libro Excel."""
        p = Path(excel_path)
        if not p.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {excel_path}")

        destino = Path(output_path) if output_path else p
        with cls(p) as motor:
            res = motor.buscar_y_reemplazar(
                texto_buscar=search_text,
                texto_reemplazo=replace_text,
                nombre_hoja=sheet_name,
                coincidencia_exacta=exact_match,
            )
            motor.guardar(destino)
            return {
                "exito": True,
                "archivo_salida": str(destino),
                "texto_buscado": res["texto_buscado"],
                "texto_reemplazo": res["texto_reemplazo"],
                "total_reemplazos": res["total_reemplazos"],
                "detalles": res["detalles"],
            }

    # ─────────────────────────────────────────────────────────────────────────
    # GUARDADO Y CONSOLIDACION
    # ─────────────────────────────────────────────────────────────────────────

    def guardar(self, ruta_destino: str | Path | None = None) -> Path:
        """Guarda el libro en disco preservando integridad."""
        destino = Path(ruta_destino) if ruta_destino else self.ruta
        if not destino:
            raise ErrorXlsxSurgeon(
                "No se especifico ninguna ruta de destino para guardar el archivo Excel."
            )

        destino.parent.mkdir(parents=True, exist_ok=True)
        registro.info("Guardando libro en: %s", destino.resolve())
        self.libro.save(str(destino))
        self._modificado = False
        registro.info("Libro guardado exitosamente.")
        return destino.resolve()

    def close(self) -> None:
        """Cierra el libro de openpyxl y libera descriptores de archivo."""
        if self._libro is not None:
            try:
                self._libro.close()
                registro.debug("Workbook de openpyxl cerrado correctamente.")
            except Exception as err:
                registro.warning("Advertencia al cerrar el workbook: %s", err)
            finally:
                self._libro = None

    def __enter__(self) -> XlsxSurgeon:
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.close()


# Aliases de compatibilidad
CirujanoXlsx = XlsxSurgeon
ExcelSurgeon = XlsxSurgeon
MotorXlsx = XlsxSurgeon
