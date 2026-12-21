"""
Modulo opcional de humanizacion de texto para LUCERO.

AVISO DE PRIVACIDAD:
Esta utilidad envia fragmentos de texto del documento a la API externa de Gemini.
Por diseno, permanece DESACTIVADA por defecto para preservar la operacion 100% local.
Para habilitarla de forma explicita, defina la variable de entorno
`LUCERO_PERMITIR_API_EXTERNA=1` (o pase `permitir_api_externa=True`) y configure
`GEMINI_API_KEY` en el entorno o en un archivo `.env` local.
"""

from __future__ import annotations

import os
import time
from pathlib import Path
from typing import Any

import requests
from dotenv import load_dotenv

from .motor_docx import MotorDocx
from .utilidades import NS, obtener_registro

registro = obtener_registro("lucero.humanizador")

URL_GEMINI_PREDETERMINADA = (
    "https://generativelanguage.googleapis.com/v1beta/models/"
    "gemini-2.5-flash:generateContent"
)


def api_externa_habilitada(permitir_api_externa: bool = False) -> bool:
    """Determina si el usuario autorizo explicitamente el uso de APIs externas."""
    if permitir_api_externa:
        return True
    bandera = os.getenv("LUCERO_PERMITIR_API_EXTERNA", "").strip().lower()
    return bandera in {"1", "true", "si", "yes", "on"}


def obtener_clave_gemini(ruta_env: str | Path | None = None) -> str:
    """
    Recupera `GEMINI_API_KEY` desde variables de entorno o desde un `.env` local
    en el directorio de trabajo actual (sin rutas absolutas de maquina).
    """
    if ruta_env is not None:
        archivo_env = Path(ruta_env)
        if archivo_env.exists():
            load_dotenv(archivo_env, override=False)
    else:
        env_local = Path.cwd() / ".env"
        if env_local.exists():
            load_dotenv(env_local, override=False)
        else:
            load_dotenv(override=False)

    return os.getenv("GEMINI_API_KEY", "").strip()


def llamar_llm_humanizador(
    texto: str,
    clave_api: str,
    espera_segundos: float = 4.1,
    url_api: str = URL_GEMINI_PREDETERMINADA,
) -> str:
    """
    Invoca la API REST de Gemini enviando la credencial exclusivamente por cabecera
    HTTP (`x-goog-api-key`) para evitar filtraciones en URLs o registros.
    """
    if not texto or not texto.strip():
        return texto
    if not clave_api or not clave_api.strip():
        raise ValueError("La clave de API de Gemini no puede estar vacia.")

    cabeceras = {
        "Content-Type": "application/json",
        "x-goog-api-key": clave_api.strip(),
    }

    instruccion = (
        "Actua como un redactor profesional experto. "
        "Reescribe el siguiente texto para que suene natural, directo y humano. "
        "Elimina las muletillas, frases rimbombantes y el tono robotico tipico de la IA, "
        "pero CONSERVA la relevancia, los datos duros y el mensaje original exacto. "
        "Devuelve UNICAMENTE el texto humanizado, sin introducciones, sin comentarios, "
        "sin markdown de bloques de codigo y sin comillas.\n\n"
        f"Texto original:\n{texto}"
    )

    datos: dict[str, Any] = {
        "contents": [{"parts": [{"text": instruccion}]}],
        "generationConfig": {"temperature": 0.3},
    }

    try:
        respuesta = requests.post(url_api, headers=cabeceras, json=datos, timeout=20)
        if espera_segundos > 0:
            time.sleep(espera_segundos)
        if respuesta.status_code == 200:
            json_resp = respuesta.json()
            try:
                texto_generado = json_resp["candidates"][0]["content"]["parts"][0]["text"]
                return str(texto_generado).strip()
            except (KeyError, IndexError, TypeError):
                return texto
        registro.warning("Error en API de Gemini: codigo HTTP %s", respuesta.status_code)
        return texto
    except requests.RequestException as err:
        registro.error("Fallo de conexion con Gemini: %s", err)
        return texto


def humanizar_documento_completo(
    ruta_docx: str,
    *,
    permitir_api_externa: bool = False,
    ruta_env: str | Path | None = None,
) -> dict[str, int | bool | str]:
    """
    Recorre los parrafos de cuerpo de un DOCX y, si el usuario habilito explicitamente
    la API externa, los humaniza mediante Gemini.
    """
    if not api_externa_habilitada(permitir_api_externa):
        mensaje = (
            "Humanizacion externa desactivada por defecto. "
            "Configure LUCERO_PERMITIR_API_EXTERNA=1 o pase permitir_api_externa=True."
        )
        registro.warning(mensaje)
        return {"exito": False, "parrafos_modificados": 0, "motivo": mensaje}

    clave_api = obtener_clave_gemini(ruta_env=ruta_env)
    if not clave_api:
        mensaje = "Operacion abortada: no se encontro GEMINI_API_KEY en el entorno."
        registro.error(mensaje)
        return {"exito": False, "parrafos_modificados": 0, "motivo": mensaje}

    cirujano = MotorDocx(ruta_docx)
    nodos_parrafo = cirujano.buscar_por_xpath("//w:p")
    registro.info(
        "Analisis inicial: se detectaron %d parrafos en la estructura XML.",
        len(nodos_parrafo),
    )

    parrafos_modificados = 0
    palabras_excluidas = ("heading", "title", "ttulo", "toc", "caption", "list", "index")

    for parrafo in nodos_parrafo:
        estilos = parrafo.xpath(".//w:pStyle/@w:val", namespaces=NS)
        if estilos:
            val_estilo = str(estilos[0]).lower()
            if any(palabra in val_estilo for palabra in palabras_excluidas):
                continue

        nodos_texto = parrafo.xpath(".//w:t", namespaces=NS)
        if not nodos_texto:
            continue

        texto_completo = "".join(t.text for t in nodos_texto if t.text)
        if len(texto_completo.strip()) < 60:
            continue

        texto_humanizado = llamar_llm_humanizador(texto_completo, clave_api)
        if texto_humanizado and texto_humanizado != texto_completo:
            for indice, nodo_t in enumerate(nodos_texto):
                nodo_t.text = texto_humanizado if indice == 0 else ""
            parrafos_modificados += 1
            cirujano._dirty = True

    if parrafos_modificados > 0:
        cirujano.commit_changes()
        registro.info(
            "Humanizacion completada: %d parrafos actualizados.",
            parrafos_modificados,
        )
    else:
        registro.info("Sin parrafos candidatos o sin cambios tras el analisis.")

    return {"exito": True, "parrafos_modificados": parrafos_modificados}
