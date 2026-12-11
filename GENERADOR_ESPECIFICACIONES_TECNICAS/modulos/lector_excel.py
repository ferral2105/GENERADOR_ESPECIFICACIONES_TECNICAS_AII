"""Módulo para la lectura de presupuestos en formato Excel (.xlsx y .xls)."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import xlrd

from .identificador_partidas import (
    FilaCruda,
    ResultadoPresupuesto,
    clasificar_filas_presupuesto,
    es_codigo_jerarquico,
    es_unidad_valida,
)
from .lector_word import normalizar_basico


COLS_CODIGO = ("ITEM", "ITEMS", "CODIGO", "COD", "COD.", "NRO", "N°", "NUM", "NO.")
COLS_DESCRIPCION = (
    "DESCRIPCION",
    "DESCRIPCION DE LA PARTIDA",
    "DESCRIPCION DE PARTIDA",
    "PARTIDA",
    "PARTIDAS",
    "ACTIVIDAD",
    "CONCEPTO",
    "ESPECIFICACION",
    "NOMBRE DE LA PARTIDA",
)
COLS_UNIDAD = ("UND", "UND.", "UNID", "UNID.", "UNIDAD", "U.M.", "UM", "MEDIDA", "U.M")
COLS_METRADO = ("METRADO", "CANTIDAD", "CANT", "CANT.", "METRADO TOTAL")
COLS_PU = ("P.U.", "PU", "PRECIO UNITARIO", "PRECIO", "COSTO UNITARIO", "C.U.")
COLS_PARCIAL = ("PARCIAL", "TOTAL", "SUBTOTAL", "MONTO")


def _limpiar_celda(val: Any) -> str:
    """Convierte el valor de una celda Excel a cadena limpia sin perder formato de código."""
    if val is None:
        return ""
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val).strip()
    return re.sub(r"\s+", " ", str(val)).strip()


def _detectar_encabezado(matriz: List[List[str]]) -> Optional[Tuple[int, Dict[str, int]]]:
    """Busca la fila de encabezados de presupuesto y mapea índices de columnas."""
    max_filas = min(len(matriz), 45)
    for r_idx in range(max_filas):
        fila = matriz[r_idx]
        mapeo: Dict[str, int] = {}
        for c_idx, raw in enumerate(fila):
            t = normalizar_basico(raw)
            if not t:
                continue
            if "codigo" not in mapeo and (t in COLS_CODIGO or t.startswith("ITEM")):
                mapeo["codigo"] = c_idx
            elif "descripcion" not in mapeo and (
                t in COLS_DESCRIPCION or "DESCRIPCION" in t
            ):
                mapeo["descripcion"] = c_idx
            elif "unidad" not in mapeo and (t in COLS_UNIDAD or t.startswith("UNID")):
                mapeo["unidad"] = c_idx
            elif "metrado" not in mapeo and (t in COLS_METRADO or "METRADO" in t):
                mapeo["metrado"] = c_idx
            elif "pu" not in mapeo and (t in COLS_PU or "PRECIO" in t):
                mapeo["pu"] = c_idx
            elif "parcial" not in mapeo and (t in COLS_PARCIAL or "PARCIAL" in t):
                mapeo["parcial"] = c_idx

        # Criterio mínimo: descripción + (código o unidad)
        if "descripcion" in mapeo and ("codigo" in mapeo or "unidad" in mapeo):
            # Si no se detectó columna código explícita, asumir columna anterior a descripción si existe
            if "codigo" not in mapeo and mapeo["descripcion"] > 0:
                mapeo["codigo"] = mapeo["descripcion"] - 1
            return r_idx, mapeo
    return None


def _leer_hojas_xlsx(ruta: Path) -> Dict[str, List[List[str]]]:
    """Lee todas las hojas de un archivo .xlsx."""
    wb = openpyxl.load_workbook(str(ruta), data_only=True, read_only=True)
    hojas: Dict[str, List[List[str]]] = {}
    try:
        for nombre in wb.sheetnames:
            ws = wb[nombre]
            matriz: List[List[str]] = []
            for row in ws.iter_rows(values_only=True):
                fila_txt = [_limpiar_celda(c) for c in row]
                if any(fila_txt):
                    matriz.append(fila_txt)
            if matriz:
                hojas[nombre] = matriz
    finally:
        wb.close()
    return hojas


def _leer_hojas_xls(ruta: Path) -> Dict[str, List[List[str]]]:
    """Lee todas las hojas de un archivo .xls."""
    wb = xlrd.open_workbook(str(ruta))
    hojas: Dict[str, List[List[str]]] = {}
    for nombre in wb.sheet_names():
        ws = wb.sheet_by_name(nombre)
        matriz: List[List[str]] = []
        for r in range(ws.nrows):
            fila_txt = [_limpiar_celda(ws.cell_value(r, c)) for c in range(ws.ncols)]
            if any(fila_txt):
                matriz.append(fila_txt)
        if matriz:
            hojas[nombre] = matriz
    return hojas


def _extraer_filas_sin_encabezado(matriz: List[List[str]], nombre_hoja: str) -> List[FilaCruda]:
    """Respaldo heurístico cuando la hoja no tiene fila de encabezados estándar."""
    filas: List[FilaCruda] = []
    for row in matriz:
        cod = ""
        desc = ""
        und = ""
        for idx, val in enumerate(row):
            if not val:
                continue
            if not cod and es_codigo_jerarquico(val):
                cod = val
            elif cod and not desc and len(val) > 3 and not es_unidad_valida(val):
                desc = val
            elif desc and not und and es_unidad_valida(val):
                und = val
                break
        if cod and desc:
            filas.append(FilaCruda(codigo=cod, descripcion=desc, unidad=und, origen=nombre_hoja))
    return filas


def leer_presupuesto_excel(ruta_excel: str | Path) -> ResultadoPresupuesto:
    """Identifica automáticamente las hojas de presupuesto en Excel y extrae las partidas."""
    ruta = Path(ruta_excel)
    ext = ruta.suffix.lower()
    if ext == ".xlsx":
        hojas = _leer_hojas_xlsx(ruta)
    elif ext == ".xls":
        hojas = _leer_hojas_xls(ruta)
    else:
        raise ValueError(f"Formato Excel no soportado: {ext}")

    filas_totales: List[FilaCruda] = []
    hojas_detectadas: List[str] = []

    for nombre_hoja, matriz in hojas.items():
        # Ignorar hojas típicamente de insumos o ACU si no tienen estructura de presupuesto
        nombre_norm = normalizar_basico(nombre_hoja)
        if any(excl in nombre_norm for excl in ("INSUMO", "RECURSO", "ACU", "ANALISIS DE COSTO")):
            # Igual revisar si tiene encabezado claro de presupuesto, sino saltar
            pass

        det = _detectar_encabezado(matriz)
        if det is not None:
            idx_hdr, cols = det
            filas_hoja: List[FilaCruda] = []
            for row in matriz[idx_hdr + 1 :]:
                def _get(key: str) -> str:
                    c = cols.get(key)
                    if c is not None and c < len(row):
                        return row[c]
                    return ""

                cod = _get("codigo")
                desc = _get("descripcion")
                und = _get("unidad")
                met = _get("metrado")
                pu = _get("pu")
                par = _get("parcial")

                if not desc and not cod:
                    continue

                filas_hoja.append(
                    FilaCruda(
                        codigo=cod,
                        descripcion=desc,
                        unidad=und,
                        metrado=met,
                        precio_unitario=pu,
                        parcial=par,
                        origen=nombre_hoja,
                    )
                )

            # Verificar que realmente contenga partidas o códigos jerárquicos
            con_cod = sum(1 for f in filas_hoja if es_codigo_jerarquico(f.codigo))
            if con_cod >= 2:
                hojas_detectadas.append(nombre_hoja)
                filas_totales.extend(filas_hoja)
        else:
            # Intento heurístico si la hoja se llama presupuesto o tiene varios códigos jerárquicos
            if "PRESUPUESTO" in nombre_norm or "PPTO" in nombre_norm:
                filas_heur = _extraer_filas_sin_encabezado(matriz, nombre_hoja)
                if len(filas_heur) >= 2:
                    hojas_detectadas.append(nombre_hoja)
                    filas_totales.extend(filas_heur)

    return clasificar_filas_presupuesto(filas_totales, origenes_detectados=hojas_detectadas)

