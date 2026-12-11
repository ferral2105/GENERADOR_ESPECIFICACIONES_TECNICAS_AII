"""Módulo para la lectura y estructuración del banco de especificaciones técnicas en Word."""

from __future__ import annotations

import copy
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import docx
from docx.oxml.ns import qn


# Abreviaturas comunes en presupuestos peruanos (AII / Llamkasun Perú)
ABREVIATURAS_TECNICAS: List[Tuple[str, str]] = [
    (r"\bC\s*/\s*", "CON "),
    (r"\bS\s*/\s*", "SIN "),
    (r"\bP\s*/\s*", "PARA "),
    (r"\bINC\.?\b", "INCLUYE"),
    (r"\bINCL\.?\b", "INCLUYE"),
    (r"\bAPROX\.?\b", "APROXIMADAMENTE"),
    (r"\bSECC\.?\b", "SECCION"),
    (r"\bPROM\.?\b", "PROMEDIO"),
    (r"\bMAX\.?\b", "MAXIMO"),
    (r"\bMIN\.?\b", "MINIMO"),
    (r"\bDIAM\.?\b", "DIAMETRO"),
    (r"\bESP\.?\b", "ESPESOR"),
    (r"\bLONG\.?\b", "LONGITUD"),
    (r"\bALT\.?\b", "ALTURA"),
    (r"\bPROV\.?\b", "PROVISIONAL"),
    (r"\bINST\.?\b", "INSTALACION"),
    (r"\bEXCAV\.?\b", "EXCAVACION"),
    (r"\bCOMPACT\.?\b", "COMPACTACION"),
    (r"\bNIVELAC\.?\b", "NIVELACION"),
    (r"\bDEMOLIC\.?\b", "DEMOLICION"),
    (r"\bELIMINAC\.?\b", "ELIMINACION"),
    (r"\bACARREO\b", "ACARREO"),
    (r"\bTRANSP\.?\b", "TRANSPORTE"),
    (r"\bHABILIT\.?\b", "HABILITADA"),
    (r"\bPREP\.?\b", "PREPARACION"),
    (r"\bSUM\.?\b", "SUMINISTRO"),
    (r"\bCOLOC\.?\b", "COLOCACION"),
    (r"\bREPOS\.?\b", "REPOSICION"),
    (r"\bMANT\.?\b", "MANTENIMIENTO"),
]


def quitar_tildes(texto: str) -> str:
    """Elimina tildes y diacríticos manteniendo letras base."""
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def normalizar_basico(texto: str) -> str:
    """Normaliza tildes, mayúsculas, espacios duplicados y puntuación menor.

    No elimina dimensiones, medidas, materiales, espesores ni proporciones.
    """
    if not texto:
        return ""
    t = quitar_tildes(texto).upper()
    t = t.replace("²", "2").replace("³", "3")
    # Unificar espacios alrededor de signos sin borrar los signos técnicos
    t = re.sub(r"[,;]+", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    # Quitar punto final suelto si no es parte de número
    t = re.sub(r"(?<!\d)\.$", "", t).strip()
    return t


def normalizar_canonico(texto: str) -> str:
    """Normalización extendida que expande abreviaturas manteniendo datos técnicos."""
    t = normalizar_basico(texto)
    for patron, reemplazo in ABREVIATURAS_TECNICAS:
        t = re.sub(patron, reemplazo, t)
    # Normalizar separadores de dimensiones como 3.60 X 2.40 -> 3.60X2.40
    t = re.sub(r"(\d)\s*[Xx×]\s*(\d)", r"\1X\2", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t


def extraer_unidad_de_texto(texto: str) -> str:
    """Extrae la unidad de medida entre paréntesis desde el texto técnico."""
    if not texto:
        return ""
    coincidencias = re.findall(r"\(([^()]{1,25})\)", texto)
    if coincidencias:
        return coincidencias[0].strip()
    return ""


def _nombre_estilo_elemento(el: Any, style_id_to_name: Dict[str, str]) -> str:
    """Obtiene el nombre del estilo de un elemento <w:p> en XML."""
    pPr = el.find(qn("w:pPr"))
    if pPr is not None:
        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is not None:
            val = pStyle.get(qn("w:val"))
            if val:
                return style_id_to_name.get(val, val)
    return "Normal"


from docx.table import Table
from docx.text.paragraph import Paragraph


def _texto_elemento(el: Any) -> str:
    """Extrae el texto limpio de un elemento XML (<w:p> o <w:tbl>) usando python-docx."""
    if el.tag.endswith("}p"):
        return Paragraph(el, None).text.strip()
    if el.tag.endswith("}tbl"):
        tbl = Table(el, None)
        partes = []
        for row in tbl.rows:
            celdas = [c.text.strip() for c in row.cells if c.text.strip()]
            if celdas:
                partes.append(" | ".join(celdas))
        return "\n".join(partes).strip()
    return "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()


def _detectar_apartado(texto_linea: str) -> Optional[str]:
    """Detecta si una línea corresponde a uno de los 4 apartados estándar."""
    t = normalizar_basico(texto_linea)
    if len(t) > 55:
        return None
    if t.startswith("DESCRIPCION"):
        return "descripcion"
    if "METODO DE CONSTRUCCION" in t or "METODO DE EJECUCION" in t or "ACTIVIDAD" == t:
        return "metodo_construccion"
    if "METODO DE MEDICION" in t or "UNIDAD DE MEDIDA" in t:
        return "metodo_medicion"
    if "BASES DE PAGO" in t or "FORMA DE PAGO" in t or "CONDICIONES DE PAGO" in t:
        return "bases_pago"
    return None


@dataclass
class PartidaBanco:
    """Representa una partida técnica extraída del banco Word."""

    id_banco: int
    titulo_principal: str
    subtitulo: str
    codigo: str
    nombre: str
    nombre_norm: str
    nombre_canon: str
    unidad: str
    secciones: Dict[str, List[str]] = field(default_factory=dict)
    elementos_xml: List[Any] = field(default_factory=list)
    tiene_tablas: bool = False

    @property
    def texto_completo(self) -> str:
        partes: List[str] = []
        for k in ("descripcion", "metodo_construccion", "metodo_medicion", "bases_pago", "otros"):
            if k in self.secciones and self.secciones[k]:
                partes.extend(self.secciones[k])
        return "\n".join(partes)


@dataclass
class BancoEspecificaciones:
    """Contenedor del banco completo de especificaciones técnicas."""

    ruta_archivo: str
    nombre_archivo: str
    partidas: List[PartidaBanco]
    indice_por_codigo: Dict[str, List[PartidaBanco]]
    indice_por_nombre: Dict[str, List[PartidaBanco]]
    indice_por_norm: Dict[str, List[PartidaBanco]]
    indice_por_canon: Dict[str, List[PartidaBanco]]
    num_elementos_portada: int


def buscar_archivo_banco(directorio_banco: Path) -> Optional[Path]:
    """Busca el archivo Word del banco en el directorio especificado."""
    if not directorio_banco.exists():
        return None
    preferidos = [
        "Especificaciones_tecnicas3(2).docx",
        "Especificaciones_tecnicas3.docx",
    ]
    for nombre in preferidos:
        candidato = directorio_banco / nombre
        if candidato.exists():
            return candidato
    docx_files = sorted(directorio_banco.glob("*.docx"))
    return docx_files[0] if docx_files else None


def cargar_banco_word(ruta_docx: str | Path) -> BancoEspecificaciones:
    """Lee y estructura todas las partidas del archivo Word de referencia."""
    ruta = Path(ruta_docx)
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró el banco Word en: {ruta}")

    doc = docx.Document(str(ruta))
    style_id_to_name = {s.style_id: s.name for s in doc.styles if s.style_id and s.name}

    body_elements = list(doc.element.body)
    # Excluir sectPr final del cuerpo
    elementos_cuerpo = [el for el in body_elements if not el.tag.endswith("}sectPr")]

    # Identificar todos los encabezados (Heading 1, Heading 2, Heading 3)
    encabezados: List[Tuple[int, str, str]] = []
    for idx, el in enumerate(elementos_cuerpo):
        if el.tag.endswith("}p"):
            estilo = _nombre_estilo_elemento(el, style_id_to_name)
            if estilo in ("Heading 1", "Heading 2", "Heading 3"):
                txt = _texto_elemento(el)
                if txt:
                    encabezados.append((idx, estilo, txt))

    primer_h1_idx = encabezados[0][0] if encabezados else len(elementos_cuerpo)

    partidas: List[PartidaBanco] = []
    titulo_actual = ""
    subtitulo_actual = ""

    for pos, (idx_el, estilo, txt_heading) in enumerate(encabezados):
        if estilo == "Heading 1":
            titulo_actual = txt_heading
            subtitulo_actual = ""
            continue

        siguiente_idx = encabezados[pos + 1][0] if pos + 1 < len(encabezados) else len(elementos_cuerpo)
        elementos_contenido = elementos_cuerpo[idx_el + 1 : siguiente_idx]

        # Si es Heading 2 seguido inmediatamente de Heading 3 sin contenido intermedio, es un subtítulo
        if estilo == "Heading 2" and pos + 1 < len(encabezados) and encabezados[pos + 1][1] == "Heading 3":
            textos_intermedios = [_texto_elemento(e) for e in elementos_contenido if _texto_elemento(e)]
            if not textos_intermedios:
                subtitulo_actual = txt_heading
                continue

        if estilo == "Heading 2":
            subtitulo_actual = ""

        # Extraer código si el encabezado tuviera uno al inicio (ej. "01.01 NOMBRE")
        codigo = ""
        nombre = txt_heading.strip()
        m_cod = re.match(r"^(\d+(?:\.\d+)+)\s+(.+)$", nombre)
        if m_cod:
            codigo = m_cod.group(1).strip()
            nombre = m_cod.group(2).strip()

        secciones: Dict[str, List[str]] = {
            "descripcion": [],
            "metodo_construccion": [],
            "metodo_medicion": [],
            "bases_pago": [],
            "otros": [],
        }
        apartado_actual = "otros"
        tiene_tablas = False

        for el in elementos_contenido:
            if el.tag.endswith("}tbl"):
                tiene_tablas = True
                t_txt = _texto_elemento(el)
                if t_txt:
                    secciones[apartado_actual].append(t_txt)
                continue
            txt = _texto_elemento(el)
            if not txt:
                continue
            nuevo_apartado = _detectar_apartado(txt)
            if nuevo_apartado:
                apartado_actual = nuevo_apartado
            else:
                secciones[apartado_actual].append(txt)

        # Extraer unidad desde MÉTODO DE MEDICIÓN o BASES DE PAGO
        unidad = ""
        for linea in secciones["metodo_medicion"]:
            unidad = extraer_unidad_de_texto(linea)
            if unidad:
                break
        if not unidad:
            for linea in secciones["bases_pago"]:
                unidad = extraer_unidad_de_texto(linea)
                if unidad:
                    break

        # Copiar elementos XML profundos para preservar formato original sin mutar el banco
        xml_copiados = [copy.deepcopy(el) for el in elementos_contenido]

        partida = PartidaBanco(
            id_banco=len(partidas) + 1,
            titulo_principal=titulo_actual,
            subtitulo=subtitulo_actual,
            codigo=codigo,
            nombre=nombre,
            nombre_norm=normalizar_basico(nombre),
            nombre_canon=normalizar_canonico(nombre),
            unidad=unidad,
            secciones=secciones,
            elementos_xml=xml_copiados,
            tiene_tablas=tiene_tablas,
        )
        partidas.append(partida)

    # Construir índices rápidos
    idx_cod: Dict[str, List[PartidaBanco]] = {}
    idx_nom: Dict[str, List[PartidaBanco]] = {}
    idx_norm: Dict[str, List[PartidaBanco]] = {}
    idx_canon: Dict[str, List[PartidaBanco]] = {}

    for p in partidas:
        if p.codigo:
            idx_cod.setdefault(p.codigo.upper(), []).append(p)
        idx_nom.setdefault(p.nombre.strip(), []).append(p)
        idx_norm.setdefault(p.nombre_norm, []).append(p)
        idx_canon.setdefault(p.nombre_canon, []).append(p)

    return BancoEspecificaciones(
        ruta_archivo=str(ruta),
        nombre_archivo=ruta.name,
        partidas=partidas,
        indice_por_codigo=idx_cod,
        indice_por_nombre=idx_nom,
        indice_por_norm=idx_norm,
        indice_por_canon=idx_canon,
        num_elementos_portada=primer_h1_idx,
    )
