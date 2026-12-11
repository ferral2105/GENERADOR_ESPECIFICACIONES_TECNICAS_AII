"""Módulo para identificar la estructura jerárquica y partidas de un presupuesto."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from .lector_word import normalizar_basico


# Unidades válidas frecuentes en presupuestos de obra / AII
UNIDADES_CONOCIDAS = {
    "M", "ML", "M2", "M²", "M3", "M³", "KM", "HA",
    "UND", "UNID", "U", "PZA", "PZAS", "PTO", "PTOS",
    "GLB", "GLOBAL", "EST", "MES", "DIA", "DIAS", "SEM",
    "KG", "TON", "TN", "BOL", "BLS", "GAL", "GLN", "LT", "L",
    "P2", "P²", "PIE2", "PIES2", "HH", "HM", "VAR", "JGO", "KIT",
    "ROLLO", "RLL", "SAC", "SACO", "PLN", "PL", "CJA", "CAJA",
}

PALABRAS_TOTALES_O_RESUMEN = (
    "COSTO DIRECTO",
    "GASTOS GENERALES",
    "UTILIDAD",
    "SUB TOTAL",
    "SUBTOTAL",
    "SUB-TOTAL",
    "I.G.V",
    "IGV",
    "TOTAL PRESUPUESTO",
    "PRESUPUESTO TOTAL",
    "TOTAL GENERAL",
    "TOTAL COSTO",
    "MONTO TOTAL",
    "SON:",
    "VALOR REFERENCIAL",
)

PALABRAS_RECURSOS_INSUMOS = (
    "MANO DE OBRA",
    "MATERIALES",
    "EQUIPOS",
    "HERRAMIENTAS",
    "SUBCONTRATOS",
    "CAPATAZ",
    "OPERARIO",
    "OFICIAL",
    "PEON",
    "%MO",
    "% M.O.",
)


@dataclass
class FilaCruda:
    """Fila cruda extraída de Excel o PDF antes de clasificar."""

    codigo: str = ""
    descripcion: str = ""
    unidad: str = ""
    metrado: str = ""
    precio_unitario: str = ""
    parcial: str = ""
    origen: str = ""  # Hoja o página de origen
    linea_completa: str = ""


@dataclass
class ElementoPresupuesto:
    """Elemento clasificado del presupuesto manteniendo orden y numeración original."""

    orden: int
    tipo: str  # "TITULO", "SUBTITULO", "PARTIDA"
    codigo: str
    codigo_limpio: str
    nivel: int
    nombre: str
    unidad: str = ""
    metrado: str = ""
    origen: str = ""
    titulo_padre: str = ""
    subtitulo_padre: str = ""


@dataclass
class ResultadoPresupuesto:
    """Resultado completo de la extracción e identificación del presupuesto."""

    elementos: List[ElementoPresupuesto] = field(default_factory=list)
    partidas: List[ElementoPresupuesto] = field(default_factory=list)
    hojas_o_paginas_detectadas: List[str] = field(default_factory=list)
    advertencias: List[str] = field(default_factory=list)


def limpiar_codigo(codigo: str) -> str:
    """Limpia espacios y punto final de un código para calcular su nivel jerárquico."""
    if not codigo:
        return ""
    c = str(codigo).strip()
    c = re.sub(r"\s+", "", c)
    c = c.rstrip(".")
    return c


def es_codigo_jerarquico(texto: str) -> bool:
    """Verifica si un texto tiene formato de código de presupuesto (ej. 01, 01.01, 01.01.02)."""
    if not texto:
        return False
    c = limpiar_codigo(texto)
    return bool(re.match(r"^\d{1,3}(?:\.\d{1,3})*$", c))


def nivel_codigo(codigo: str) -> int:
    """Calcula el nivel jerárquico a partir de los segmentos del código."""
    c = limpiar_codigo(codigo)
    if not c:
        return 0
    return len(c.split("."))


def es_unidad_valida(unidad: str) -> bool:
    """Determina si el texto corresponde a una unidad de medida válida."""
    if not unidad:
        return False
    u = normalizar_basico(unidad).replace(".", "").strip()
    if not u or len(u) > 15:
        return False
    if u in UNIDADES_CONOCIDAS:
        return True
    # Unidades compuestas como M2/DIA, KG/M2, etc., donde al menos una parte es unidad conocida
    if "/" in u:
        partes = [p.strip() for p in u.split("/") if p.strip()]
        if len(partes) == 2 and any(p in UNIDADES_CONOCIDAS for p in partes):
            return True
    return False


def es_fila_total_o_recurso(codigo: str, descripcion: str, unidad: str) -> bool:
    """Filtra filas de totales, subtotales, encabezados repetidos o insumos."""
    desc_norm = normalizar_basico(descripcion)
    if not desc_norm:
        return True

    for p in PALABRAS_TOTALES_O_RESUMEN:
        if desc_norm.startswith(p) or desc_norm == p:
            return True

    # Encabezado de tabla repetido en varias páginas
    if desc_norm in ("DESCRIPCION", "PARTIDA", "DESCRIPCION DE PARTIDA", "ITEM", "ESPECIFICACIONES"):
        return True

    # Si no tiene código jerárquico y parece insumo/recurso
    if not es_codigo_jerarquico(codigo):
        for r in PALABRAS_RECURSOS_INSUMOS:
            if desc_norm == r or desc_norm.startswith(r + " "):
                return True
        u_norm = normalizar_basico(unidad).replace(".", "")
        if u_norm in ("HH", "HM", "%MO"):
            return True

    return False


def clasificar_filas_presupuesto(
    filas: List[FilaCruda],
    origenes_detectados: Optional[List[str]] = None,
) -> ResultadoPresupuesto:
    """Convierte filas crudas en una estructura jerárquica validada de títulos, subtítulos y partidas."""
    elementos_crudos: List[Tuple[FilaCruda, str, int]] = []
    advertencias: List[str] = []

    for fila in filas:
        cod = str(fila.codigo or "").strip()
        desc = re.sub(r"\s+", " ", str(fila.descripcion or "")).strip()
        und = str(fila.unidad or "").strip()

        if not desc:
            continue
        if es_fila_total_o_recurso(cod, desc, und):
            continue

        # Si el código viene pegado al inicio de la descripción y la columna código está vacía
        if not cod:
            m = re.match(r"^(\d{1,3}(?:\.\d{1,3})*\.?)\s+(.+)$", desc)
            if m and es_codigo_jerarquico(m.group(1)):
                cod = m.group(1).strip()
                desc = m.group(2).strip()

        if not es_codigo_jerarquico(cod):
            # Ignorar líneas que no tienen código jerárquico (suelen ser notas, totales o insumos)
            continue

        cod_limpio = limpiar_codigo(cod)
        niv = nivel_codigo(cod_limpio)
        elementos_crudos.append((FilaCruda(
            codigo=cod,
            descripcion=desc,
            unidad=und,
            metrado=str(fila.metrado or "").strip(),
            precio_unitario=str(fila.precio_unitario or "").strip(),
            parcial=str(fila.parcial or "").strip(),
            origen=fila.origen,
            linea_completa=fila.linea_completa,
        ), cod_limpio, niv))

    elementos: List[ElementoPresupuesto] = []
    partidas: List[ElementoPresupuesto] = []
    titulo_actual = ""
    subtitulo_actual = ""

    for idx, (fila, cod_limpio, niv) in enumerate(elementos_crudos):
        tiene_unidad = es_unidad_valida(fila.unidad)

        # Verificar si el siguiente elemento es hijo directo de este código
        es_padre = False
        if idx + 1 < len(elementos_crudos):
            sig_cod = elementos_crudos[idx + 1][1]
            if sig_cod.startswith(cod_limpio + "."):
                es_padre = True

        if tiene_unidad and not es_padre:
            tipo = "PARTIDA"
        elif tiene_unidad and es_padre:
            # Caso raro: tiene unidad pero también hijos; si tiene unidad válida, suele ser partida o subtítulo con error
            tipo = "PARTIDA"
        elif niv == 1 or (es_padre and niv == 1):
            tipo = "TITULO"
        elif es_padre or not tiene_unidad:
            if niv == 1:
                tipo = "TITULO"
            else:
                tipo = "SUBTITULO"
        else:
            tipo = "SUBTITULO"

        if tipo == "TITULO":
            titulo_actual = f"{fila.codigo} {fila.descripcion}".strip()
            subtitulo_actual = ""
        elif tipo == "SUBTITULO":
            subtitulo_actual = f"{fila.codigo} {fila.descripcion}".strip()

        elem = ElementoPresupuesto(
            orden=len(elementos) + 1,
            tipo=tipo,
            codigo=fila.codigo,
            codigo_limpio=cod_limpio,
            nivel=niv,
            nombre=fila.descripcion,
            unidad=fila.unidad if tipo == "PARTIDA" else "",
            metrado=fila.metrado,
            origen=fila.origen,
            titulo_padre=titulo_actual if tipo != "TITULO" else "",
            subtitulo_padre=subtitulo_actual if tipo == "PARTIDA" else "",
        )
        elementos.append(elem)
        if tipo == "PARTIDA":
            partidas.append(elem)

    if not partidas:
        advertencias.append("No se identificaron partidas con unidad de medida en el archivo cargado.")

    return ResultadoPresupuesto(
        elementos=elementos,
        partidas=partidas,
        hojas_o_paginas_detectadas=origenes_detectados or [],
        advertencias=advertencias,
    )
