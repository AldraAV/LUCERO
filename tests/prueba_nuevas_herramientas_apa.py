"""
Pruebas de integracion para las herramientas incorporadas en el commit 96138c9
y validaciones de seguridad del modulo humanizador y ensamblado/exportacion.
"""

from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path
from typing import Any
from unittest.mock import MagicMock, patch

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

from lucero.humanizador import humanizar_documento_completo, llamar_llm_humanizador
from lucero.motor_docx import MotorDocx
from lucero.servidor import (
    editar_titulos,
    ensamblar_documento_maestro,
    exportar_a_markdown,
    gestionar_bloques,
    gestionar_tablas,
    insertar_bloques,
    insertar_tabla_apa,
    inyectar_tabla_contenido,
    normalizar_evidencia_academica,
    reconstruir_indice,
)
from lucero.utilidades import qn


def _crear_docx_academico(destino: Path, incluir_portada: bool = False) -> Path:
    """Crea un DOCX sintetico con titulos, parrafos duplicados y opcionalmente portada."""
    content_types = b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>"""
    rels = b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    doc_rels = b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>"""
    settings_xml = b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"""

    bloque_portada = ""
    if incluir_portada:
        bloque_portada = """
    <w:p>
      <w:r>
        <w:pict>
          <v:shape xmlns:v="urn:schemas-microsoft-com:vml">
            <v:textbox>
              <w:txbxContent>
                <w:p><w:r><w:t>Portada original</w:t></w:r></w:p>
              </w:txbxContent>
            </v:textbox>
          </v:shape>
        </w:pict>
      </w:r>
    </w:p>
    <w:p><w:r><w:t>Indice viejo a reemplazar</w:t></w:r></w:p>"""

    doc_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>{bloque_portada}
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Introduccion</w:t></w:r></w:p>
    <w:p><w:r><w:t>Parrafo base de introduccion para anclaje de pruebas.</w:t></w:r></w:p>
    <w:p><w:r><w:t>   </w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>2.5.3 Duplicado</w:t></w:r></w:p>
    <w:p><w:r><w:t>Contenido bueno de la seccion.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>2.5.3 Duplicado</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Conclusiones</w:t></w:r></w:p>
    <w:p><w:r><w:t>Texto final de cierre del documento.</w:t></w:r></w:p>
  </w:body>
</w:document>""".encode("utf-8")

    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/_rels/document.xml.rels", doc_rels)
        z.writestr("word/settings.xml", settings_xml)
        z.writestr("word/document.xml", doc_xml)
    return destino


@pytest.fixture
def docx_academico(tmp_path: Path) -> Path:
    return _crear_docx_academico(tmp_path / "academico.docx", incluir_portada=False)


def prueba_insertar_tabla_apa_y_gestionar_tablas_atomico(docx_academico: Path, tmp_path: Path) -> None:
    salida = tmp_path / "con_tabla.docx"
    res_ins = json.loads(
        insertar_tabla_apa(
            ruta_docx=str(docx_academico),
            texto_ancla="Parrafo base de introduccion",
            encabezados=["Variable", "Indicador", "Escala"],
            filas=[["Latencia", "Milisegundos", "Razon"], ["Precision", "Porcentaje", "Intervalo"]],
            pie_figura="Tabla 1. Operacionalizacion de variables",
            nota="Nota. Elaboracion propia.",
            ruta_salida=str(salida),
        )
    )
    assert res_ins["success"] is True
    assert salida.exists()

    # Operaciones multiples sobre la tabla recien insertada
    res_ops = json.loads(
        gestionar_tablas(
            ruta_docx=str(salida),
            operaciones=[
                {"tipo": "informacion", "indice": 1},
                {"tipo": "editar_celda", "indice": 1, "fila": 2, "columna": 2, "texto": "ms promedio"},
                {"tipo": "agregar_fila", "indice": 1, "valores": ["Disponibilidad", "Uptime", "Porcentaje"]},
                {"tipo": "agregar_columna", "indice": 1, "encabezado": "Fuente", "valores": ["Logs", "Metricas", "Monitor"]},
            ],
        )
    )
    assert res_ops["success"] is True
    assert res_ops["detail"]["operaciones_aplicadas"] == 3

    # Verificar estado resultante y rollback atomico ante operacion invalida
    cirujano = MotorDocx(salida)
    tablas = cirujano.tree.findall(f".//{qn('w', 'tbl')}")
    assert len(tablas) == 1
    assert len(tablas[0].findall(qn("w", "tr"))) == 4

    res_fallo = json.loads(
        gestionar_tablas(
            ruta_docx=str(salida),
            operaciones=[
                {"tipo": "editar_celda", "indice": 1, "fila": 2, "columna": 1, "texto": "NO_DEBE_GUARDARSE"},
                {"tipo": "eliminar_fila", "indice": 1, "fila": 999},
            ],
        )
    )
    assert res_fallo.get("exito") is False
    cirujano_post = MotorDocx(salida)
    texto_post = "".join(cirujano_post.tree.itertext())
    assert "NO_DEBE_GUARDARSE" not in texto_post


def prueba_insertar_bloques_y_gestionar_bloques_con_ocurrencia(docx_academico: Path) -> None:
    res_bloques = json.loads(
        insertar_bloques(
            ruta_docx=str(docx_academico),
            texto_ancla="Parrafo base de introduccion",
            bloques=[
                {"tipo": "titulo2", "texto": "1.1 Contexto"},
                {"tipo": "parrafo", "texto": "Texto con **negrita** y *cursiva*."},
            ],
            posicion="after",
        )
    )
    assert res_bloques["success"] is True

    # Eliminar la SEGUNDA ocurrencia de '2.5.3 Duplicado' preservando la primera, y limpiar vacios
    res_gest = json.loads(
        gestionar_bloques(
            ruta_docx=str(docx_academico),
            operaciones=[
                {"tipo": "eliminar", "desde": "2.5.3 Duplicado", "hasta": "2.5.3 Duplicado", "ocurrencia": 2},
                {"tipo": "eliminar_vacios", "desde": "Introduccion", "hasta": "Conclusiones"},
            ],
        )
    )
    assert res_gest["success"] is True

    cirujano = MotorDocx(docx_academico)
    parrafos = ["".join(p.itertext()).strip() for p in cirujano.tree.findall(f".//{qn('w', 'p')}")]
    assert parrafos.count("2.5.3 Duplicado") == 1
    assert "1.1 Contexto" in parrafos


def prueba_editar_titulos_y_reconstruir_indice(docx_academico: Path) -> None:
    res_toc = json.loads(
        inyectar_tabla_contenido(
            ruta_docx=str(docx_academico),
            texto_ancla="Introduccion",
            posicion="before",
            titulo="INDICE",
        )
    )
    assert res_toc["success"] is True

    res_ed = json.loads(
        editar_titulos(
            ruta_docx=str(docx_academico),
            cambios=[{"buscar": "Conclusiones", "nuevo": "Conclusiones Finales", "estilo": "Heading1"}],
        )
    )
    assert res_ed["success"] is True

    res_rec = json.loads(
        reconstruir_indice(
            ruta_docx=str(docx_academico),
            nivel_maximo=2,
            titulo="INDICE GENERAL",
        )
    )
    assert res_rec["success"] is True
    assert res_rec["detail"]["entradas"] >= 2

    # Confirmar que settings.xml tiene updateFields activado
    with zipfile.ZipFile(docx_academico, "r") as z:
        settings_bytes = z.read("word/settings.xml").decode("utf-8")
        assert "updateFields" in settings_bytes


def prueba_normalizar_evidencia_academica_idempotente(tmp_path: Path) -> None:
    ruta = _crear_docx_academico(tmp_path / "evidencia.docx", incluir_portada=True)
    entradas = [["Introduccion", 1, 3], ["Conclusiones", 1, 4]]

    res1 = json.loads(
        normalizar_evidencia_academica(
            ruta_docx=str(ruta),
            materia="Ingenieria de Software",
            evidencia="Evidencia de prueba",
            alumnos=["Estudiante Prueba - 241H0001"],
            unidad="Unidad 1",
            docente="Docente Titular",
            fecha="Ciudad, diciembre 2026",
            entradas_indice=entradas,
            ancla_fin_indice="Introduccion",
        )
    )
    assert res1["success"] is True

    # Segunda ejecucion: el indice debe seguir siendo idempotente (sin duplicar titulo)
    res2 = json.loads(
        normalizar_evidencia_academica(
            ruta_docx=str(ruta),
            materia="Ingenieria de Software",
            evidencia="Evidencia de prueba",
            alumnos=["Estudiante Prueba - 241H0001"],
            unidad="Unidad 1",
            docente="Docente Titular",
            fecha="Ciudad, diciembre 2026",
            entradas_indice=entradas,
            ancla_fin_indice="Introduccion",
        )
    )
    assert res2["success"] is True
    cirujano = MotorDocx(ruta)
    textos = ["".join(p.itertext()).strip() for p in cirujano.tree.findall(f".//{qn('w', 'p')}")]
    assert textos.count("ÍNDICE") <= 1


def prueba_ensamblar_y_exportar_markdown_default_path(tmp_path: Path) -> None:
    plantilla = _crear_docx_academico(tmp_path / "plantilla.docx", incluir_portada=True)
    portada = _crear_docx_academico(tmp_path / "portada.docx", incluir_portada=False)
    cuerpo = _crear_docx_academico(tmp_path / "cuerpo.docx", incluir_portada=False)
    salida = tmp_path / "maestro.docx"

    res_ens = json.loads(
        ensamblar_documento_maestro(
            docx_plantilla=str(plantilla),
            docx_hoja_presentacion=str(portada),
            docx_contenido_cuerpo=str(cuerpo),
            ruta_salida=str(salida),
            limite_portada_parrafos=5,
            ancla_indice="Indice viejo",
            ancla_cuerpo="Introduccion",
            identificador_cuerpo="Introduccion",
        )
    )
    assert res_ens["success"] is True
    assert salida.exists()

    # exportar_a_markdown con output_path=None debe crear <mismo_nombre>.md
    res_md = json.loads(exportar_a_markdown(ruta_docx=str(salida), ruta_salida=None))
    assert res_md["success"] is True
    assert Path(res_md["output_path"]).exists()


def prueba_humanizador_desactivado_por_defecto_y_cabecera_segura(
    docx_academico: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.delenv("LUCERO_PERMITIR_API_EXTERNA", raising=False)
    res = humanizar_documento_completo(str(docx_academico))
    assert res["exito"] is False
    assert res["parrafos_modificados"] == 0

    respuesta_falsa = MagicMock()
    respuesta_falsa.status_code = 200
    respuesta_falsa.json.return_value = {
        "candidates": [{"content": {"parts": [{"text": "Texto natural."}]}}]
    }

    with patch("lucero.humanizador.requests.post", return_value=respuesta_falsa) as mock_post:
        resultado = llamar_llm_humanizador(
            "Texto original de prueba.",
            clave_api="CLAVE_SECRETA_PRUEBA",
            espera_segundos=0,
        )
        assert resultado == "Texto natural."
        assert mock_post.called
        args, kwargs = mock_post.call_args
        url_llamada: str = args[0]
        cabeceras: dict[str, Any] = kwargs["headers"]
        assert "key=" not in url_llamada
        assert "CLAVE_SECRETA_PRUEBA" not in url_llamada
        assert cabeceras.get("x-goog-api-key") == "CLAVE_SECRETA_PRUEBA"
