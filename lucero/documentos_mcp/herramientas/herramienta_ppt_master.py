"""Herramienta interna de generacion de presentaciones PPTX via ppt-master."""

import asyncio
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

import structlog

from ..nucleo.registro_herramientas import HerramientaBase

registro = structlog.get_logger()


class HerramientaPptMaster(HerramientaBase):
    def __init__(self) -> None:
        super().__init__(
            nombre="generar_presentacion_elite",
            descripcion=(
                "Genera una presentacion nativa de alta calidad (.pptx) usando el "
                "orquestador ppt-master con estetica del Aldraverso."
            ),
        )

    async def ejecutar(self, parametros: dict[str, Any]) -> dict[str, Any]:
        contenido = parametros.get("contenido") or parametros.get("content")
        if not contenido:
            return {"success": False, "error": "El parametro 'contenido' es requerido."}

        tema = parametros.get("tema") or parametros.get("topic", "Presentacion")
        num_diapositivas = parametros.get(
            "num_diapositivas", parametros.get("num_slides", 5)
        )

        clave_api = os.getenv("GEMINI_API_KEY")
        if not clave_api:
            return {
                "success": False,
                "error": "GEMINI_API_KEY no configurado en el entorno de LUCERO.",
            }

        try:
            directorio_temporal = tempfile.mkdtemp(prefix="ppt_master_")
            directorio_svg = Path(directorio_temporal) / "svg_output"
            directorio_svg.mkdir(exist_ok=True)

            registro.info("ppt_master.generando_svgs", num_diapositivas=num_diapositivas)
            svgs_generados = await self._generar_svgs_gemini(
                clave_api, tema, contenido, num_diapositivas
            )

            if not svgs_generados:
                return {"success": False, "error": "Gemini no genero ningun codigo SVG valido."}

            for indice, contenido_svg in enumerate(svgs_generados):
                numero_pagina = str(indice + 1).zfill(2)
                archivo_svg = directorio_svg / f"page_{numero_pagina}.svg"
                archivo_svg.write_text(contenido_svg, encoding="utf-8")

            salida_pptx = Path(directorio_temporal) / f"{tema.replace(' ', '_')}.pptx"

            raiz_lucero = Path(__file__).parent.parent.parent.parent
            script_svg_a_pptx = (
                raiz_lucero
                / "ppt_master_integration"
                / "skills"
                / "ppt-master"
                / "scripts"
                / "svg_to_pptx.py"
            )

            if not script_svg_a_pptx.exists():
                return {
                    "success": False,
                    "error": f"No se encontro svg_to_pptx.py en {script_svg_a_pptx}",
                }

            comando = [
                "python",
                str(script_svg_a_pptx),
                "--input",
                str(directorio_temporal),
                "--output",
                str(salida_pptx),
            ]

            registro.info("ppt_master.compilando_pptx", comando=" ".join(comando))

            proceso = await asyncio.create_subprocess_exec(
                *comando,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            _, stderr = await proceso.communicate()

            if proceso.returncode != 0:
                registro.error("ppt_master.error_compilacion", stderr=stderr.decode())
                return {"success": False, "error": f"Error al compilar PPTX: {stderr.decode()}"}

            ruta_final = raiz_lucero / f"presentacion_elite_{tema.replace(' ', '_')}.pptx"
            shutil.copy(str(salida_pptx), str(ruta_final))

            return {
                "success": True,
                "data": {
                    "output_path": str(ruta_final),
                    "slides_generated": len(svgs_generados),
                    "credits": "Powered by ppt-master (Hugohe3) & Gemini 3.1",
                },
            }

        except Exception as error:
            registro.error("error_ppt_master", error=str(error))
            return {"success": False, "error": str(error)}

    async def _generar_svgs_gemini(
        self, clave_api: str, tema: str, contenido: str, num_diapositivas: int
    ) -> list[str]:
        from google import genai
        from google.genai import types

        cliente = genai.Client(api_key=clave_api)

        instruccion_sistema = f"""
Eres un disenador experto (ppt-master Strategist & Executor) del 'Aldraverso'.
Tu objetivo es transformar el contenido proporcionado en {num_diapositivas} paginas de presentacion, devolviendo EXCLUSIVAMENTE codigo SVG para cada diapositiva.

### REGLAS INAPELABLES DEL ALDRAVERSO:
1. **Idioma Estricto**: Todo el texto debe estar en Espanol Soberano (sin Title Case anglosajon ni verbos inflados de IA).
2. **Tipografias (Canon Tipografico Soberano)**:
   - Titulos y encabezados modernos: `Montserrat` o `Futura` (o `Baskerville` / `Garamond` para corte editorial). Queda PROHIBIDA `Space Grotesk`.
   - Texto base y descripciones: `Roboto` o `Helvetica`.
   - Datos tabulares numericos y metricas: `JetBrains Mono`.
3. **Colores (Aurora Visual Aesthetics / Paleta de la Nube)**:
   - Colores principales Aurora: Obsidiana Profunda (`#04060A`), Ambar Sunlight (`#F59E0B`), Cherry & Lava (`#E11D48`), Jade (`#10B981`).
   - PROHIBIDO usar purpura/indigo (Purple Ban) o lineas decorativas bajo los titulos.
4. **Dimensiones**: Cada SVG debe ser `<svg width="1920" height="1080" viewBox="0 0 1920 1080" xmlns="http://www.w3.org/2000/svg">`
5. **Formato de Respuesta**:
   Debes devolver CADA diapositiva envuelta en etiquetas:
   ```xml
   <slide>
   <svg width="1920" height="1080" ...>
   ...
   </svg>
   </slide>
   ```
   Genera exactamente {num_diapositivas} bloques <slide>. NO incluyas explicaciones, solo XML.
"""

        solicitud_usuario = f"Tema: {tema}\n\nContenido base:\n{contenido}"
        identificador_modelo = "gemini-2.5-pro"

        try:
            respuesta = await asyncio.to_thread(
                cliente.models.generate_content,
                model=identificador_modelo,
                contents=solicitud_usuario,
                config=types.GenerateContentConfig(
                    system_instruction=instruccion_sistema,
                    temperature=0.3,
                ),
            )
            texto_respuesta = respuesta.text or ""
        except Exception as error:
            registro.warning("ppt_master.respaldo_modelo", error=str(error))
            respuesta = await asyncio.to_thread(
                cliente.models.generate_content,
                model="gemini-2.0-flash",
                contents=solicitud_usuario,
                config=types.GenerateContentConfig(
                    system_instruction=instruccion_sistema,
                    temperature=0.3,
                ),
            )
            texto_respuesta = respuesta.text or ""

        return re.findall(r"<svg.*?</svg>", texto_respuesta, re.DOTALL)
