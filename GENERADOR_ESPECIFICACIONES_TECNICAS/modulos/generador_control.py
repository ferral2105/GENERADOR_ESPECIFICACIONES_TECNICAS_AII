"""Módulo para la generación del reporte Excel de control con top-3 alternativas y selección manual."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .comparador import (
    ESTADO_CONFORME,
    ESTADO_DIFERENCIA_UNIDAD,
    ESTADO_EN_CATALOGO_SIN_EETT,
    ESTADO_NO_ENCONTRADA,
    ESTADO_NO_ENCONTRADA_CATALOGO,
    ESTADO_PENDIENTE_VALIDACION,
    SELECCION_NO_ENCONTRADA,
    SELECCION_PENDIENTE,
    SELECCION_SELECCIONADA,
    ResumenComparacion,
)


COLORES_SELECCION = {
    SELECCION_SELECCIONADA: "DCFCE7",
    SELECCION_PENDIENTE: "FEF3C7",
    SELECCION_NO_ENCONTRADA: "FEE2E2",
}

COLORES_ESTADO = {
    ESTADO_CONFORME: "DCFCE7",
    ESTADO_DIFERENCIA_UNIDAD: "FEF3C7",
    ESTADO_EN_CATALOGO_SIN_EETT: "FFEDD5",
    ESTADO_NO_ENCONTRADA: "FEE2E2",
    ESTADO_NO_ENCONTRADA_CATALOGO: "FEE2E2",
    ESTADO_PENDIENTE_VALIDACION: "FFEDD5",
}


def generar_excel_control(
    resumen: ResumenComparacion,
    ruta_salida: str | Path,
) -> Path:
    """Genera el archivo Excel de control con una fila por partida y sus 3 mejores alternativas."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CONTROL_PARTIDAS"

    encabezados = [
        "Número correlativo",
        "Código de partida",
        "Nombre de la partida del presupuesto",
        "Unidad del presupuesto",
        "Partida del Excel de especificaciones técnicas",
        "3 partidas con mayor coincidencia",
        "Alternativa 1",
        "% Coincidencia 1",
        "Unidad 1",
        "Alternativa 2",
        "% Coincidencia 2",
        "Unidad 2",
        "Alternativa 3",
        "% Coincidencia 3",
        "Unidad 3",
        "PORCENTAJE DE COINCIDENCIA (%)",
        "Unidad",
        "Alternativa seleccionada",
        "Estado",
        "Estado técnico",
        "Observación",
    ]

    fill_hdr = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    borde_fino = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.append(encabezados)
    for col_idx in range(1, len(encabezados) + 1):
        celda = ws.cell(row=1, column=col_idx)
        celda.fill = fill_hdr
        celda.font = font_hdr
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = borde_fino
    ws.row_dimensions[1].height = 34

    for r in resumen.resultados:
        alts = r.alternativas
        a1 = alts[0] if len(alts) >= 1 else None
        a2 = alts[1] if len(alts) >= 2 else None
        a3 = alts[2] if len(alts) >= 3 else None

        resumen_3 = "\n".join(
            f"{a.indice}. [{a.porcentaje:.1f}%] {a.nombre} ({a.unidad})"
            for a in alts
        )
        partida_cat_txt = (
            f"[{r.partida_catalogo.codigo}] {r.partida_catalogo.descripcion}"
            if r.partida_catalogo is not None
            else (r.partida_banco.nombre if r.partida_banco is not None else "")
        )
        und_sel = (
            r.partida_banco.unidad
            if r.partida_banco is not None
            else (r.partida_catalogo.unidad if r.partida_catalogo is not None else (a1.unidad if a1 else ""))
        )

        fila = [
            r.correlativo,
            r.partida_presupuesto.codigo,
            r.partida_presupuesto.nombre,
            r.partida_presupuesto.unidad,
            partida_cat_txt,
            resumen_3,
            a1.nombre if a1 else "",
            round(a1.porcentaje, 1) if a1 else 0.0,
            a1.unidad if a1 else "",
            a2.nombre if a2 else "",
            round(a2.porcentaje, 1) if a2 else 0.0,
            a2.unidad if a2 else "",
            a3.nombre if a3 else "",
            round(a3.porcentaje, 1) if a3 else 0.0,
            a3.unidad if a3 else "",
            round(r.similitud, 1),
            und_sel,
            r.alternativa_seleccionada,
            r.estado_seleccion,
            r.estado,
            r.observacion,
        ]
        ws.append(fila)
        row_idx = ws.max_row

        fill_sel = (
            PatternFill(start_color=COLORES_SELECCION[r.estado_seleccion], end_color=COLORES_SELECCION[r.estado_seleccion], fill_type="solid")
            if r.estado_seleccion in COLORES_SELECCION
            else None
        )
        fill_est = (
            PatternFill(start_color=COLORES_ESTADO[r.estado], end_color=COLORES_ESTADO[r.estado], fill_type="solid")
            if r.estado in COLORES_ESTADO
            else None
        )

        for col_idx in range(1, len(encabezados) + 1):
            celda = ws.cell(row=row_idx, column=col_idx)
            celda.border = borde_fino
            celda.font = Font(name="Calibri", size=10)
            horiz = "center" if col_idx in (1, 2, 4, 8, 9, 11, 12, 14, 15, 16, 17, 19, 20) else "left"
            celda.alignment = Alignment(horizontal=horiz, vertical="top", wrap_text=True)
            if col_idx in (8, 11, 14, 16):
                celda.number_format = '0.0"%"'
                if col_idx == 16:
                    celda.font = Font(name="Calibri", size=10, bold=True)
            if col_idx == 19 and fill_sel is not None:
                celda.fill = fill_sel
                celda.font = Font(name="Calibri", size=10, bold=True)
            if col_idx == 20 and fill_est is not None:
                celda.fill = fill_est
                celda.font = Font(name="Calibri", size=10, bold=True)

    anchos = [10, 14, 36, 14, 36, 48, 34, 14, 10, 34, 14, 10, 34, 14, 10, 18, 12, 36, 18, 28, 44]
    for idx, ancho in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = ancho

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(encabezados))}{ws.max_row}"

    ws_res = wb.create_sheet(title="RESUMEN")
    ws_res.append(["Indicador", "Cantidad"])
    ws_res.append(["Total de partidas identificadas", resumen.total_partidas])
    ws_res.append(["Partidas seleccionadas", resumen.seleccionadas_manual])
    ws_res.append(["Especificaciones incorporadas en Word", resumen.incorporadas])
    ws_res.append(["Partidas conformes", resumen.conformes])
    ws_res.append(["Diferencias de unidad", resumen.diferencias_unidad])
    ws_res.append(["Coincidencias pendientes de validación", resumen.pendientes_validacion])
    ws_res.append(["Partidas no encontradas", resumen.no_encontradas])
    ws_res.append(["Validación integral", "APROBADA" if resumen.validacion_ok else "CON OBSERVACIONES"])
    ws_res.column_dimensions["A"].width = 48
    ws_res.column_dimensions["B"].width = 18

    ruta_out = Path(ruta_salida)
    ruta_out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(ruta_out))
    return ruta_out
