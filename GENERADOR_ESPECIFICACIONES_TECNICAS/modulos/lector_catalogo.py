"""Módulo para la lectura y estructuración del Catálogo Maestro de Partidas AII (PARTIDAS AII.xls)."""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional

import xlrd

from .identificador_partidas import limpiar_codigo
from .lector_word import normalizar_basico, normalizar_canonico


@dataclass
class PartidaCatalogo:
    """Representa una partida oficial del catálogo maestro PARTIDAS AII."""

    codigo: str
    codigo_limpio: str
    descripcion: str
    desc_norm: str
    desc_canon: str
    unidad: str
    detalle: str = ""
    rendimiento: str = ""


@dataclass
class CatalogoAII:
    """Contenedor del catálogo maestro permanente de partidas AII."""

    ruta_archivo: str
    nombre_archivo: str
    partidas: List[PartidaCatalogo]
    indice_por_codigo: Dict[str, List[PartidaCatalogo]]
    indice_por_desc: Dict[str, List[PartidaCatalogo]]
    indice_por_norm: Dict[str, List[PartidaCatalogo]]
    indice_por_canon: Dict[str, List[PartidaCatalogo]]


def buscar_archivo_catalogo(directorio_banco: Path) -> Optional[Path]:
    """Busca el archivo Excel del catálogo maestro en el directorio banco/."""
    if not directorio_banco.exists():
        return None
    preferidos = ["PARTIDAS AII.xls", "PARTIDAS AII.xlsx"]
    for nombre in preferidos:
        candidato = directorio_banco / nombre
        if candidato.exists():
            return candidato
    for ext in ("*.xls", "*.xlsx"):
        archivos = sorted(directorio_banco.glob(ext))
        if archivos:
            return archivos[0]
    return None


def _celda_str(val: object) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return re.sub(r"\s+", " ", str(val)).strip()


def cargar_catalogo_aii(ruta_xls: str | Path) -> CatalogoAII:
    """Lee y estructura la hoja PARTIDAS AII del archivo catálogo maestro."""
    ruta = Path(ruta_xls)
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró el catálogo maestro en: {ruta}")

    wb = xlrd.open_workbook(str(ruta))
    if "PARTIDAS AII" not in wb.sheet_names():
        raise ValueError(f"El archivo {ruta.name} no contiene la hoja 'PARTIDAS AII'.")

    ws = wb.sheet_by_name("PARTIDAS AII")

    # Detectar fila de encabezados (Item, Descripción, Und.)
    fila_inicio = 2
    col_cod, col_desc, col_und, col_det, col_rend = 0, 1, 2, 3, 4
    for r in range(min(15, ws.nrows)):
        fila_norm = [normalizar_basico(_celda_str(ws.cell_value(r, c))) for c in range(ws.ncols)]
        if "ITEM" in fila_norm and any("DESCRIPCION" in x for x in fila_norm):
            fila_inicio = r + 1
            col_cod = fila_norm.index("ITEM")
            for idx, txt in enumerate(fila_norm):
                if "DESCRIPCION" in txt:
                    col_desc = idx
                elif txt in ("UND", "UNIDAD", "UNID"):
                    col_und = idx
                elif "DETALLE" in txt:
                    col_det = idx
                elif "REND" in txt:
                    col_rend = idx
            break

    partidas: List[PartidaCatalogo] = []
    idx_cod: Dict[str, List[PartidaCatalogo]] = {}
    idx_desc: Dict[str, List[PartidaCatalogo]] = {}
    idx_norm: Dict[str, List[PartidaCatalogo]] = {}
    idx_canon: Dict[str, List[PartidaCatalogo]] = {}

    for r in range(fila_inicio, ws.nrows):
        cod = _celda_str(ws.cell_value(r, col_cod))
        desc = _celda_str(ws.cell_value(r, col_desc))
        und = _celda_str(ws.cell_value(r, col_und)) if col_und < ws.ncols else ""
        det = _celda_str(ws.cell_value(r, col_det)) if col_det < ws.ncols else ""
        rend = _celda_str(ws.cell_value(r, col_rend)) if col_rend < ws.ncols else ""

        # Solo incorporar partidas con código, descripción y unidad de medida (no títulos)
        if not cod or not desc or not und:
            continue

        cod_limpio = limpiar_codigo(cod).upper()
        p = PartidaCatalogo(
            codigo=cod,
            codigo_limpio=cod_limpio,
            descripcion=desc,
            desc_norm=normalizar_basico(desc),
            desc_canon=normalizar_canonico(desc),
            unidad=und,
            detalle=det,
            rendimiento=rend,
        )
        partidas.append(p)
        idx_cod.setdefault(cod_limpio, []).append(p)
        idx_desc.setdefault(desc.strip(), []).append(p)
        idx_norm.setdefault(p.desc_norm, []).append(p)
        idx_canon.setdefault(p.desc_canon, []).append(p)

    return CatalogoAII(
        ruta_archivo=str(ruta),
        nombre_archivo=ruta.name,
        partidas=partidas,
        indice_por_codigo=idx_cod,
        indice_por_desc=idx_desc,
        indice_por_norm=idx_norm,
        indice_por_canon=idx_canon,
    )

