"""Batería de pruebas integrales para el Generador Automático de Especificaciones Técnicas."""

from __future__ import annotations

import sys
from pathlib import Path

import docx
import openpyxl
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib.styles import getSampleStyleSheet

# Agregar raíz del proyecto al path
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from modulos.comparador import (
    ESTADO_CONFORME,
    ESTADO_DIFERENCIA_UNIDAD,
    ESTADO_EN_CATALOGO_SIN_EETT,
    ESTADO_NO_ENCONTRADA,
    ESTADO_NO_ENCONTRADA_CATALOGO,
    ESTADO_PENDIENTE_VALIDACION,
    procesar_comparacion,
)
from modulos.generador_control import generar_excel_control
from modulos.generador_word import generar_documento_word
from modulos.lector_catalogo import buscar_archivo_catalogo, cargar_catalogo_aii
from modulos.lector_excel import leer_presupuesto_excel
from modulos.lector_pdf import leer_presupuesto_pdf
from modulos.lector_word import buscar_archivo_banco, cargar_banco_word


DIR_PRUEBAS = Path(__file__).resolve().parent
DIR_SALIDAS = ROOT / "salidas"


def crear_excel_prueba(ruta: Path) -> None:
    """Crea un presupuesto Excel realista con todos los casos de aceptación."""
    wb = openpyxl.Workbook()

    # Hoja 1: Portada / Resumen (no debe confundirse con presupuesto)
    ws_info = wb.active
    ws_info.title = "DATOS GENERALES"
    ws_info.append(["ACTIVIDAD", "MANTENIMIENTO DE INFRAESTRUCTURA AII"])
    ws_info.append(["MODALIDAD", "LLAMKASUN PERÚ"])

    # Hoja 2: Presupuesto real
    ws = wb.create_sheet("PRESUPUESTO")
    ws.append(["PRESUPUESTO DE ACTIVIDAD DE INTERVENCIÓN INMEDIATA"])
    ws.append([])
    ws.append(["ITEM", "DESCRIPCIÓN", "UND.", "METRADO", "P.U.", "PARCIAL"])

    filas = [
        # 1. Títulos y partidas existentes exactas / normalizadas
        ["01", "TRABAJOS PROVISIONALES", "", "", "", ""],
        ["01.01", "ALQUILER DE LOCAL PARA ALMACÉN DE LA ACTIVIDAD", "mes", 2, 800, 1600],
        # Caso 3: Diferencia de unidad (m³ vs m²)
        ["01.02", "CASETA PREFABRICADA INC. SUMINISTRO E INSTALACION", "m³", 1, 2500, 2500],
        # Caso 3b: ml vs m -> REQUIERE VALIDACIÓN
        ["01.03", "LIMPIEZA MANUAL DE CUNETAS", "ml", 100, 9.5, 950],
        # Caso 4 y 5: Subtítulo + código 3 niveles + código 4 niveles
        ["02", "MOVIMIENTO DE TIERRAS", "", "", "", ""],
        ["02.01", "NIVELACION", "", "", "", ""],
        ["02.01.01", "NIVELACION, REFINE Y COMPACTACION C/PISON MANUAL", "m²", 120, 12.5, 1500],
        ["02.01.02", "EXCAVACION MANUAL DE TERRENO SUELTO", "m³", 45, 35, 1575],
        # Caso 6: Nombre similar pero técnicamente diferente (2.40X1.20M no existe, solo 3.60X2.40M)
        ["02.02.01.01", "CARTEL DE ACTIVIDAD DE 2.40X1.20M C/ SOPORTE DE MADERA HABILITA Y DADO DE CONCRETO", "Und", 1, 700, 700],
        # Caso 7 (Catálogo): Partida existente en PARTIDAS AII pero SIN especificación técnica en Word
        ["03.37", "LIMPIEZA Y/O DESCOLMATACIÓN DE RESERVORIO DE GEOMEMBRANA", "m3", 10, 45, 450],
        # Caso 2: Partida inexistente en el catálogo y en el banco
        ["03", "OBRAS ESPECIALES DE PRUEBA", "", "", "", ""],
        ["03.01", "SUMINISTRO E INSTALACIÓN DE SENSOR CUÁNTICO EXPERIMENTAL", "Und", 2, 500, 1000],
        # Totales e insumos que NO deben ser tratados como partidas
        ["", "COSTO DIRECTO", "", "", "", 9825],
        ["", "GASTOS GENERALES (10%)", "", "", "", 982.5],
        ["", "TOTAL PRESUPUESTO", "", "", "", 10807.5],
    ]
    for f in filas:
        ws.append(f)

    wb.save(str(ruta))


def crear_pdf_digital_prueba(ruta: Path) -> None:
    """Crea un PDF digital con tabla de presupuesto."""
    doc = SimpleDocTemplate(str(ruta), pagesize=A4)
    styles = getSampleStyleSheet()
    elementos = [Paragraph("PRESUPUESTO AII - PRUEBA PDF DIGITAL", styles["Title"])]

    datos = [
        ["ITEM", "DESCRIPCION", "UND", "METRADO", "P.U.", "PARCIAL"],
        ["01", "TRABAJOS PROVISIONALES", "", "", "", ""],
        ["01.01", "ALQUILER DE LOCAL PARA ALMACEN DE LA ACTIVIDAD", "mes", "2.00", "800.00", "1600.00"],
        ["02", "MOVIMIENTO DE TIERRAS", "", "", "", ""],
        ["02.01", "NIVELACION", "", "", "", ""],
        ["02.01.01", "NIVELACION, REFINE Y COMPACTACION C/PISON MANUAL", "m2", "100.00", "12.00", "1200.00"],
        ["02.01.02", "PARTIDA INEXISTENTE EN BANCO PARA PDF", "Glb", "1.00", "500.00", "500.00"],
        ["", "COSTO DIRECTO", "", "", "", "3300.00"],
    ]
    t = Table(datos, colWidths=[55, 250, 40, 55, 55, 65])
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
    ]))
    elementos.append(t)
    doc.build(elementos)


def crear_pdf_escaneado_prueba(ruta: Path) -> None:
    """Crea un PDF escaneado (solo imagen, sin capa de texto) con una tabla de presupuesto."""
    img = Image.new("RGB", (1654, 1100), "white")
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("arial.ttf", 26)
        font_b = ImageFont.truetype("arialbd.ttf", 28)
    except Exception:
        font = ImageFont.load_default()
        font_b = font

    draw.text((80, 60), "PRESUPUESTO DE OBRA - DOCUMENTO ESCANEADO", fill="black", font=font_b)

    lineas = [
        ("ITEM", "DESCRIPCION", "UND", "METRADO", "PARCIAL", True),
        ("01", "TRABAJOS PROVISIONALES", "", "", "", True),
        ("01.01", "ALQUILER DE LOCAL PARA ALMACEN DE LA ACTIVIDAD", "mes", "2.00", "1600.00", False),
        ("01.02", "CASETA PREFABRICADA INC. SUMINISTRO E INSTALACION", "Und", "1.00", "2500.00", False),
        ("02", "MOVIMIENTO DE TIERRAS", "", "", "", True),
        ("02.01", "NIVELACION, REFINE Y COMPACTACION C/PISON MANUAL", "m2", "120.00", "1500.00", False),
    ]

    y = 140
    for cod, desc, und, met, par, bold in lineas:
        f = font_b if bold else font
        draw.rectangle([60, y - 8, 1590, y + 42], outline="black", width=2)
        draw.text((75, y), cod, fill="black", font=f)
        draw.text((210, y), desc, fill="black", font=f)
        draw.text((1120, y), und, fill="black", font=f)
        draw.text((1250, y), met, fill="black", font=f)
        draw.text((1420, y), par, fill="black", font=f)
        y += 50

    img.save(str(ruta), "PDF", resolution=200.0)


def ejecutar_pruebas() -> None:
    print("1. Cargando banco Word y catálogo maestro AII...")
    ruta_banco = buscar_archivo_banco(ROOT / "banco")
    assert ruta_banco is not None, "No se encontró el banco Word."
    banco = cargar_banco_word(ruta_banco)
    ruta_cat = buscar_archivo_catalogo(ROOT / "banco")
    assert ruta_cat is not None, "No se encontró el catálogo PARTIDAS AII.xls."
    catalogo = cargar_catalogo_aii(ruta_cat)
    print(f"   Banco cargado: {banco.nombre_archivo} ({len(banco.partidas)} partidas)")
    print(f"   Catálogo cargado: {catalogo.nombre_archivo} ({len(catalogo.partidas)} partidas)")
    assert len(banco.partidas) >= 850
    assert len(catalogo.partidas) >= 850

    # --- PRUEBA EXCEL ---
    print("2. Probando presupuesto Excel (.xlsx)...")
    xlsx_prueba = DIR_PRUEBAS / "presupuesto_prueba.xlsx"
    crear_excel_prueba(xlsx_prueba)
    ppto_xlsx = leer_presupuesto_excel(xlsx_prueba)
    print(f"   Hojas detectadas: {ppto_xlsx.hojas_o_paginas_detectadas}")
    print(f"   Elementos: {len(ppto_xlsx.elementos)}, Partidas: {len(ppto_xlsx.partidas)}")
    assert len(ppto_xlsx.partidas) == 8, f"Esperadas 8 partidas, encontradas {len(ppto_xlsx.partidas)}"

    res_xlsx = procesar_comparacion(ppto_xlsx, banco, catalogo=catalogo)
    assert res_xlsx.validacion_ok, f"Validación falló: {res_xlsx.errores_validacion}"
    estados = {r.partida_presupuesto.codigo: r.estado for r in res_xlsx.resultados}
    print("   Estados Excel:", estados)
    assert estados["01.01"] == ESTADO_CONFORME
    assert estados["01.02"] == ESTADO_DIFERENCIA_UNIDAD
    assert estados["01.03"] == ESTADO_DIFERENCIA_UNIDAD  # ml vs m -> requiere validación técnica de unidad
    assert estados["02.01.01"] == ESTADO_CONFORME
    assert estados["02.01.02"] == ESTADO_CONFORME
    assert estados["02.02.01.01"] == ESTADO_PENDIENTE_VALIDACION  # 2.40x1.20 vs 3.60x2.40
    assert estados["03.37"] == ESTADO_EN_CATALOGO_SIN_EETT
    assert estados["03.01"] == ESTADO_NO_ENCONTRADA_CATALOGO

    out_docx = DIR_SALIDAS / "TEST_EETT_EXCEL.docx"
    out_ctrl = DIR_SALIDAS / "TEST_CONTROL_EXCEL.xlsx"
    generar_documento_word(ppto_xlsx, res_xlsx, banco, out_docx, nombre_proyecto="PRUEBA INTEGRAL AII")
    generar_excel_control(res_xlsx, out_ctrl)

    # Verificar contenido del Word generado (sin advertencias, sin marcas de agua, orden exacto)
    doc_gen = docx.Document(str(out_docx))
    texto_doc = "\n".join(p.text for p in doc_gen.paragraphs)
    assert "ADVERTENCIA" not in texto_doc, "No debe existir página inicial de advertencias"
    assert "Espacio reservado" not in texto_doc, "No debe existir espacio reservado de diagnóstico"
    assert "COINCIDENCIA PENDIENTE DE VALIDACIÓN TÉCNICA" not in texto_doc
    assert "DIFERENCIA DE UNIDAD: REQUIERE VALIDACIÓN TÉCNICA." in texto_doc
    assert "PARTIDA NO ENCONTRADA O PENDIENTE DE SELECCIÓN" in texto_doc
    assert "Porcentaje de coincidencia:" in texto_doc
    assert "Partida encontrada en el catálogo:" in texto_doc
    assert "DESCRIPCIÓN" in texto_doc
    assert "MÉTODO DE MEDICIÓN" in texto_doc
    assert "BASES DE PAGO" in texto_doc

    # Verificar que todos los títulos, subtítulos y partidas del presupuesto estén en orden exacto en el Word
    headings_word = [p.text.strip() for p in doc_gen.paragraphs if p.style.name in ("Heading 1", "Heading 2", "Heading 3") and p.text.strip()]
    esperados_headings = [f"{e.codigo} {e.nombre}".strip() for e in ppto_xlsx.elementos]
    assert headings_word == esperados_headings, f"Estructura Word no coincide con Excel: {headings_word} vs {esperados_headings}"

    # Pruebas de selección manual: top-3 alternativas ordenadas, cambio de selección y prevalencia sobre %
    from modulos.comparador import aplicar_selecciones_manuales, SELECCION_SELECCIONADA, SELECCION_NO_ENCONTRADA
    r_pend = next(r for r in res_xlsx.resultados if r.partida_presupuesto.codigo == "02.02.01.01")
    assert 1 <= len(r_pend.alternativas) <= 3
    porcs = [a.porcentaje for a in r_pend.alternativas]
    assert porcs == sorted(porcs, reverse=True), "Las alternativas deben estar ordenadas descendentemente"
    assert r_pend.indice_seleccionado is None, "No debe auto-seleccionarse una coincidencia dudosa"

    # Seleccionar alternativa 2 (si existe >=2), luego cambiar a alternativa 1, luego a None
    alt_elegir = 2 if len(r_pend.alternativas) >= 2 else 1
    aplicar_selecciones_manuales(ppto_xlsx, res_xlsx, {r_pend.correlativo: alt_elegir})
    assert r_pend.estado_seleccion == SELECCION_SELECCIONADA
    assert r_pend.incorporar_especificacion is True
    nombre_alt_elegida = r_pend.alternativa_seleccionada

    out_docx_manual = DIR_SALIDAS / "TEST_EETT_MANUAL.docx"
    generar_documento_word(ppto_xlsx, res_xlsx, banco, out_docx_manual, nombre_proyecto="PRUEBA SELECCION MANUAL")
    doc_man = docx.Document(str(out_docx_manual))
    txt_man = "\n".join(p.text for p in doc_man.paragraphs)
    assert nombre_alt_elegida in txt_man
    # Verificar que no se dupliquen encabezados ni especificaciones
    headings_man = [p.text.strip() for p in doc_man.paragraphs if p.style.name in ("Heading 1", "Heading 2", "Heading 3") and p.text.strip()]
    assert headings_man == esperados_headings

    # Cambiar selección a NO SELECCIONAR NINGUNA
    aplicar_selecciones_manuales(ppto_xlsx, res_xlsx, {r_pend.correlativo: None})
    assert r_pend.estado_seleccion == SELECCION_NO_ENCONTRADA
    assert r_pend.incorporar_especificacion is False

    # Pruebas específicas de similitud RapidFuzz (tildes, espacios, puntuación, pequeñas variaciones, distinto significado)
    from modulos.identificador_partidas import ElementoPresupuesto
    from modulos.comparador import buscar_partida_en_banco, calcular_porcentaje_similitud, clasificar_coincidencia
    assert calcular_porcentaje_similitud(
        "ALQUILER DE LOCAL PARA ALMACEN DE LA ACTIVIDAD",
        "ALQUILER DE LOCAL PARA ALMACÉN DE LA ACTIVIDAD",
    ) == 100.0
    assert calcular_porcentaje_similitud(
        "  NIVELACION,   REFINE Y   COMPACTACION  C/PISON MANUAL ",
        "NIVELACION, REFINE Y COMPACTACION C/PISON MANUAL",
    ) == 100.0
    assert calcular_porcentaje_similitud(
        "EXCAVACION MANUAL DE TERRENO SUELTO.",
        "EXCAVACION MANUAL DE TERRENO SUELTO",
    ) == 100.0
    sc_var = calcular_porcentaje_similitud(
        "CASETA DE ALMACÉN Y GUARDIANÍA C/TRIPLAY Y PARANTES DE MADERA TORNILLO (APROX. 12M2) + CALAMINA",
        "CASETA DE ALMACEN Y GUDIANIA C/TRIPLAY Y PARANTES DE MADERA TORNILLO (APROX. 12M2) + CALAMINA",
    )
    assert 98.0 <= sc_var < 100.0, f"Esperado 98-99.9%, obtenido {sc_var}"
    assert clasificar_coincidencia(sc_var) == "Coincidencia prácticamente equivalente"

    # Verificar que diferencia de unidad NO incorpora automáticamente la especificación
    r_dif_und = next(r for r in res_xlsx.resultados if r.partida_presupuesto.codigo == "01.02")
    assert r_dif_und.similitud == 100.0
    assert r_dif_und.estado == ESTADO_DIFERENCIA_UNIDAD
    assert r_dif_und.incorporar_especificacion is False

    # Verificar que la enumeración NO se use para buscar (ej: código 99.99 con descripción real debe encontrarse)
    ep_renum = ElementoPresupuesto(
        orden=1, tipo="PARTIDA", codigo="99.99", codigo_limpio="99.99",
        nivel=2, nombre="ALQUILER DE LOCAL PARA ALMACÉN DE LA ACTIVIDAD", unidad="mes"
    )
    res_renum = buscar_partida_en_banco(ep_renum, banco, correlativo=1, catalogo=catalogo)
    assert res_renum.estado == ESTADO_CONFORME, f"Debe coincidir por descripción ignorando código 99.99: {res_renum.estado}"
    assert res_renum.partida_catalogo is not None and res_renum.partida_catalogo.codigo == "01.01"

    print(
        f"   CONTROL RESUMEN EXCEL -> Total: {res_xlsx.total_partidas}, "
        f"Incorporadas Word: {res_xlsx.incorporadas}, "
        f"Sin especificación: {res_xlsx.no_encontradas}, "
        f"Diferencias unidad: {res_xlsx.diferencias_unidad}, "
        f"Pendientes validación: {res_xlsx.pendientes_validacion}"
    )

    # Verificar contenido del Excel de control (columna PORCENTAJE DE COINCIDENCIA (%))
    wb_ctrl = openpyxl.load_workbook(str(out_ctrl))
    assert "CONTROL_PARTIDAS" in wb_ctrl.sheetnames
    ws_ctrl = wb_ctrl["CONTROL_PARTIDAS"]
    headers_ctrl = [ws_ctrl.cell(row=1, column=c).value for c in range(1, ws_ctrl.max_column + 1)]
    assert "PORCENTAJE DE COINCIDENCIA (%)" in headers_ctrl
    assert "3 partidas con mayor coincidencia" in headers_ctrl
    assert "Alternativa seleccionada" in headers_ctrl
    assert "Estado" in headers_ctrl
    assert ws_ctrl.max_row == 9  # 1 header + 8 partidas

    # --- PRUEBA PDF DIGITAL ---
    print("3. Probando presupuesto PDF digital...")
    pdf_dig = DIR_PRUEBAS / "presupuesto_digital.pdf"
    crear_pdf_digital_prueba(pdf_dig)
    ppto_pdf = leer_presupuesto_pdf(pdf_dig)
    print(f"   Páginas detectadas: {ppto_pdf.hojas_o_paginas_detectadas}, Partidas: {len(ppto_pdf.partidas)}")
    assert len(ppto_pdf.partidas) == 3
    res_pdf = procesar_comparacion(ppto_pdf, banco)
    assert res_pdf.validacion_ok
    assert res_pdf.conformes == 2
    assert res_pdf.no_encontradas == 1

    # --- PRUEBA PDF ESCANEADO (OCR) ---
    print("4. Probando presupuesto PDF escaneado con tablas (Windows OCR)...")
    pdf_scan = DIR_PRUEBAS / "presupuesto_escaneado.pdf"
    crear_pdf_escaneado_prueba(pdf_scan)
    ppto_scan = leer_presupuesto_pdf(pdf_scan)
    print(f"   Páginas OCR detectadas: {ppto_scan.hojas_o_paginas_detectadas}, Partidas: {len(ppto_scan.partidas)}")
    for p in ppto_scan.partidas:
        print(f"     OCR -> {p.codigo} | {p.nombre} | {p.unidad}")
    assert len(ppto_scan.partidas) >= 3, "OCR debe extraer las 3 partidas del PDF escaneado"
    res_scan = procesar_comparacion(ppto_scan, banco)
    assert res_scan.validacion_ok
    assert res_scan.conformes == 3

    print("TODAS LAS PRUEBAS PASARON EXITOSAMENTE.")


if __name__ == "__main__":
    ejecutar_pruebas()
