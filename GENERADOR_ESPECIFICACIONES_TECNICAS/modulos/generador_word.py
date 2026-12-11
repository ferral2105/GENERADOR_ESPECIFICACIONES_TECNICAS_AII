"""Módulo para la generación del documento Word (.docx) de especificaciones técnicas."""

from __future__ import annotations

import copy
from pathlib import Path
from typing import Dict, Optional

import docx
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from lxml import etree

from .comparador import (
    ESTADO_DIFERENCIA_UNIDAD,
    ESTADO_EN_CATALOGO_SIN_EETT,
    ESTADO_PENDIENTE_VALIDACION,
    ResultadoPartida,
    ResumenComparacion,
)
from .identificador_partidas import ResultadoPresupuesto
from .lector_word import BancoEspecificaciones


def _eliminar_marcas_de_agua(doc: docx.Document) -> None:
    """Elimina fondos y marcas de agua referenciales de la plantilla Word."""
    bg = doc.element.find(qn("w:background"))
    if bg is not None:
        doc.element.remove(bg)

    for sec in doc.sections:
        partes = [
            sec.header,
            sec.first_page_header,
            sec.even_page_header,
            sec.footer,
            sec.first_page_footer,
            sec.even_page_footer,
        ]
        for parte in partes:
            if parte is None or getattr(parte, "_element", None) is None:
                continue
            el_parte = parte._element
            for pict in list(el_parte.findall(".//" + qn("w:pict"))):
                xml_txt = etree.tostring(pict, encoding="unicode")
                if any(k in xml_txt.upper() for k in ("WATERMARK", "REFERENCIAL", "BORRADOR", "PROYECTO")):
                    parent = pict.getparent()
                    if parent is not None:
                        parent.remove(pict)


def _limpiar_cuerpo_plantilla(doc: docx.Document) -> None:
    """Elimina todo el contenido previo del documento plantilla conservando solo <w:sectPr>."""
    body = doc.element.body
    for el in list(body):
        if not el.tag.endswith("}sectPr"):
            body.remove(el)


def _insertar_antes_de_sectpr(doc: docx.Document, elemento_xml) -> None:
    """Inserta un elemento XML al final del cuerpo, justo antes de <w:sectPr>."""
    body = doc.element.body
    sect_pr = body.find(qn("w:sectPr"))
    if sect_pr is not None:
        sect_pr.addprevious(elemento_xml)
    else:
        body.append(elemento_xml)


def _agregar_linea_info(
    doc: docx.Document,
    texto: str,
    color_hex: str = "334155",
    negrita: bool = False,
    cursiva: bool = True,
) -> None:
    """Agrega una línea informativa breve integrada dentro de la partida correspondiente."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(texto)
    run.bold = negrita
    run.italic = cursiva
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor.from_string(color_hex)


def generar_documento_word(
    presupuesto: ResultadoPresupuesto,
    resumen: ResumenComparacion,
    banco: BancoEspecificaciones,
    ruta_salida: str | Path,
    nombre_proyecto: str = "",
) -> Path:
    """Genera el archivo Word (.docx) reproduciendo la estructura del presupuesto y la validación."""
    doc = docx.Document(banco.ruta_archivo)
    _eliminar_marcas_de_agua(doc)
    _limpiar_cuerpo_plantilla(doc)

    titulo_doc = doc.add_paragraph()
    titulo_doc.style = doc.styles["Body Text"] if "Body Text" in doc.styles else doc.styles["Normal"]
    titulo_doc.paragraph_format.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    titulo_doc.paragraph_format.space_after = Pt(10)
    titulo_doc.paragraph_format.keep_with_next = True
    r_tit = titulo_doc.add_run("ESPECIFICACIONES TÉCNICAS")
    r_tit.bold = True
    r_tit.font.size = Pt(14)

    if nombre_proyecto.strip():
        p_proy = doc.add_paragraph()
        p_proy.paragraph_format.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        p_proy.paragraph_format.space_after = Pt(12)
        p_proy.paragraph_format.keep_with_next = True
        r_p = p_proy.add_run(nombre_proyecto.strip())
        r_p.bold = True
        r_p.font.size = Pt(11)

    mapa_resultados: Dict[int, ResultadoPartida] = {
        r.partida_presupuesto.orden: r for r in resumen.resultados
    }

    hay_subtitulo_activo = False

    for elem in presupuesto.elementos:
        texto_encabezado = f"{elem.codigo} {elem.nombre}".strip()

        if elem.tipo == "TITULO":
            hay_subtitulo_activo = False
            p = doc.add_paragraph(texto_encabezado, style="Heading 1")
            p.paragraph_format.keep_with_next = True
            continue

        if elem.tipo == "SUBTITULO":
            hay_subtitulo_activo = True
            p = doc.add_paragraph(texto_encabezado, style="Heading 2")
            p.paragraph_format.keep_with_next = True
            continue

        # PARTIDA
        estilo_partida = "Heading 3" if (hay_subtitulo_activo or elem.nivel >= 3) else "Heading 2"
        if estilo_partida not in doc.styles:
            estilo_partida = "Heading 2"

        p_part = doc.add_paragraph(texto_encabezado, style=estilo_partida)
        p_part.paragraph_format.keep_with_next = True

        res: Optional[ResultadoPartida] = mapa_resultados.get(elem.orden)
        if res is None:
            continue

        # Información de trazabilidad requerida en cada partida
        info_meta = (
            f"Unidad de medida: {elem.unidad or 'No especificada'} | "
            f"Porcentaje de coincidencia: {res.similitud:.1f}% ({res.clasificacion_coincidencia})."
        )
        _agregar_linea_info(doc, info_meta, color_hex="334155", negrita=False, cursiva=True)

        nombre_catalogo = (
            res.partida_catalogo.descripcion
            if res.partida_catalogo is not None
            else (res.partida_banco.nombre if res.partida_banco is not None else "")
        )
        if nombre_catalogo:
            cod_cat = f"[{res.partida_catalogo.codigo}] " if res.partida_catalogo is not None else ""
            _agregar_linea_info(
                doc,
                f"Partida encontrada en el catálogo: {cod_cat}{nombre_catalogo}",
                color_hex="1E3A8A",
                negrita=False,
                cursiva=True,
            )

        if res.incorporar_especificacion and res.partida_banco is not None:
            for el_xml in res.partida_banco.elementos_xml:
                _insertar_antes_de_sectpr(doc, copy.deepcopy(el_xml))

        elif res.estado == ESTADO_DIFERENCIA_UNIDAD:
            und_esp = res.partida_banco.unidad if res.partida_banco else "No especificada"
            und_cat = res.partida_catalogo.unidad if res.partida_catalogo else ""
            detalle_und = f"Unidad del presupuesto: {elem.unidad or 'No especificada'} | Unidad de la especificación: {und_esp}."
            if und_cat:
                detalle_und += f" | Unidad del catálogo: {und_cat}."
            _agregar_linea_info(
                doc,
                f"DIFERENCIA DE UNIDAD: REQUIERE VALIDACIÓN TÉCNICA. {detalle_und}",
                color_hex="9A3412",
                negrita=True,
                cursiva=False,
            )

        elif res.estado == ESTADO_PENDIENTE_VALIDACION:
            _agregar_linea_info(
                doc,
                "PARTIDA NO ENCONTRADA O PENDIENTE DE SELECCIÓN",
                color_hex="9A3412",
                negrita=True,
                cursiva=False,
            )
            cands = res.candidatos_ambiguos or []
            if cands:
                alt_txt = " | ".join(f"{c.nombre} ({sc:.1f}%)" for c, sc in cands)
                _agregar_linea_info(
                    doc,
                    f"Posibles coincidencias en banco: {alt_txt}",
                    color_hex="7C2D12",
                    negrita=False,
                    cursiva=True,
                )
            elif res.candidatos_catalogo:
                alt_txt = " | ".join(f"[{c.codigo}] {c.descripcion} ({sc:.1f}%)" for c, sc in res.candidatos_catalogo)
                _agregar_linea_info(
                    doc,
                    f"Posibles coincidencias en catálogo: {alt_txt}",
                    color_hex="7C2D12",
                    negrita=False,
                    cursiva=True,
                )

        elif res.estado == ESTADO_EN_CATALOGO_SIN_EETT:
            _agregar_linea_info(
                doc,
                "PARTIDA NO ENCONTRADA O PENDIENTE DE SELECCIÓN (existente en catálogo pero sin especificación técnica en el banco Word).",
                color_hex="991B1B",
                negrita=True,
                cursiva=False,
            )

        else:
            _agregar_linea_info(
                doc,
                "PARTIDA NO ENCONTRADA O PENDIENTE DE SELECCIÓN",
                color_hex="991B1B",
                negrita=True,
                cursiva=False,
            )

    ruta_out = Path(ruta_salida)
    ruta_out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(ruta_out))
    return ruta_out


def validar_word_generado(
    ruta_docx: str | Path,
    presupuesto: ResultadoPresupuesto,
) -> list[str]:
    """Verifica que el Word exista, pueda abrirse, mantenga estructura y no tenga advertencias."""
    errores: list[str] = []
    ruta = Path(ruta_docx)
    if not ruta.exists() or ruta.stat().st_size == 0:
        return [f"El archivo Word no existe o está vacío: {ruta}"]

    try:
        doc_check = docx.Document(str(ruta))
    except Exception as exc:
        return [f"No se pudo abrir el documento Word generado: {exc}"]

    texto_total = "\n".join(p.text for p in doc_check.paragraphs)

    if "ADVERTENCIA" in texto_total:
        errores.append("Se detectó texto de ADVERTENCIA inicial en el Word generado.")
    if "Espacio reservado" in texto_total or "COINCIDENCIA PENDIENTE DE VALIDACIÓN TÉCNICA" in texto_total:
        errores.append("Se detectaron cuadros de diagnóstico o espacios reservados en el Word generado.")

    headings_word = [
        p.text.strip()
        for p in doc_check.paragraphs
        if p.style.name in ("Heading 1", "Heading 2", "Heading 3") and p.text.strip()
    ]
    esperados = [f"{e.codigo} {e.nombre}".strip() for e in presupuesto.elementos]
    if headings_word != esperados:
        errores.append(
            f"La estructura del Word ({len(headings_word)} encabezados) no coincide exactamente con el presupuesto ({len(esperados)})."
        )

    return errores
