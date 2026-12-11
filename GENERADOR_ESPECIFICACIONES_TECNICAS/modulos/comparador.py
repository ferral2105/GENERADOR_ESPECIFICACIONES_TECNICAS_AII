"""Motor de búsqueda de partidas, top-3 alternativas (RapidFuzz), selección manual y validación de unidades."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

from rapidfuzz import fuzz

from .identificador_partidas import ElementoPresupuesto, ResultadoPresupuesto
from .lector_catalogo import CatalogoAII, PartidaCatalogo
from .lector_word import (
    BancoEspecificaciones,
    PartidaBanco,
    normalizar_basico,
    normalizar_canonico,
)


# Estados oficiales de validación técnica
ESTADO_CONFORME = "CONFORME"
ESTADO_DIFERENCIA_UNIDAD = "DIFERENCIA DE UNIDAD"
ESTADO_NO_ENCONTRADA = "PARTIDA NO ENCONTRADA"
ESTADO_NO_ENCONTRADA_CATALOGO = "PARTIDA NO ENCONTRADA EN EL CATÁLOGO"
ESTADO_EN_CATALOGO_SIN_EETT = "PARTIDA EXISTENTE EN EL CATÁLOGO, PERO SIN ESPECIFICACIÓN TÉCNICA"
ESTADO_PENDIENTE_VALIDACION = "COINCIDENCIA PENDIENTE DE VALIDACIÓN"

# Estados de selección manual
SELECCION_SELECCIONADA = "SELECCIONADA"
SELECCION_PENDIENTE = "PENDIENTE"
SELECCION_NO_ENCONTRADA = "NO ENCONTRADA"

# Equivalencias técnicas estrictas de escritura de unidades
GRUPOS_EQUIVALENCIA_UNIDADES: List[Set[str]] = [
    {"M2", "M²"},
    {"M3", "M³"},
    {"UND", "UNID", "U"},
    {"GLB", "GLOBAL"},
    {"PTO", "PTOS"},
    {"PZA", "PZAS"},
    {"P2", "P²", "PIE2", "PIES2"},
    {"MES", "MESES"},
    {"DIA", "DIAS"},
    {"BOL", "BOLS", "BOLSA", "BOLSAS", "BLS"},
    {"KG", "KGS", "KILO", "KILOS"},
    {"TON", "TN"},
    {"GAL", "GLN"},
    {"LT", "L", "LITRO", "LITROS"},
    {"M"},
    {"ML"},
    {"KM"},
    {"HA"},
    {"EST"},
    {"ACU"},
    {"HH"},
    {"HM"},
]

MAPA_UNIDAD_CANONICA: Dict[str, str] = {}
for _grupo in GRUPOS_EQUIVALENCIA_UNIDADES:
    _canon = sorted(_grupo)[0]
    for _u in _grupo:
        MAPA_UNIDAD_CANONICA[_u] = _canon

PALABRAS_TECNICAS_CRITICAS = {
    "MANUAL", "MECANICO", "MECANICA", "PLANCHA", "VIBRADO", "PISON",
    "SUELTO", "SEMIROCOSO", "ROCOSO", "NORMAL", "SATURADO", "AGUA",
    "CONCRETO", "MORTERO", "CEMENTO", "ASBESTO", "CALAMINA", "ETERNIT",
    "TRIPLAY", "MADERA", "ROLLIZO", "ROLLIZA", "HABILITADA", "HABILITA",
    "METALICA", "METALICO", "ACERO", "FIERRO", "PVC", "HDPE", "F°G°",
    "SIMPLE", "ARMADO", "CICLOPEO", "PREFABRICADA", "PREFABRICADO",
    "TORNILLO", "EUCALIPTO", "PINO",
}


def normalizar_para_similitud(texto: str) -> str:
    """Normaliza mayúsculas, tildes, espacios y puntuación irrelevante para comparar nombres."""
    t = normalizar_canonico(texto)
    t = re.sub(r"[()\"'°:;,\-_]+", " ", t)
    t = re.sub(r"(?<!\d)\.|\.(?!\d)", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t


def calcular_porcentaje_similitud(nombre_presupuesto: str, nombre_referencia: str) -> float:
    """Calcula el porcentaje de coincidencia (0.0 a 100.0) usando RapidFuzz."""
    if not nombre_presupuesto or not nombre_referencia:
        return 0.0
    if (
        normalizar_basico(nombre_presupuesto) == normalizar_basico(nombre_referencia)
        or normalizar_para_similitud(nombre_presupuesto) == normalizar_para_similitud(nombre_referencia)
    ):
        return 100.0

    a = normalizar_para_similitud(nombre_presupuesto)
    b = normalizar_para_similitud(nombre_referencia)
    if not a or not b:
        return 0.0

    score_ratio = fuzz.ratio(a, b)
    score_sort = fuzz.token_sort_ratio(a, b)
    combinado = round(0.5 * score_ratio + 0.5 * score_sort, 1)
    return min(99.9, combinado)


def clasificar_coincidencia(porcentaje: float) -> str:
    """Clasifica el porcentaje de coincidencia según la escala oficial."""
    if porcentaje >= 100.0:
        return "Coincidencia exacta o equivalente normalizada"
    if porcentaje >= 98.0:
        return "Coincidencia prácticamente equivalente"
    if porcentaje >= 90.0:
        return "Coincidencia alta, requiere revisión"
    if porcentaje >= 80.0:
        return "Coincidencia parcial, requiere validación"
    return "No considerar como coincidencia automática"


@dataclass
class AlternativaPartida:
    """Representa una de las 3 mejores alternativas candidatas para una partida."""

    indice: int
    nombre: str
    unidad: str
    porcentaje: float
    codigo_catalogo: str = ""
    partida_banco: Optional[PartidaBanco] = None
    partida_catalogo: Optional[PartidaCatalogo] = None
    estado_unidad: str = "CONFORME"


@dataclass
class ResultadoPartida:
    """Resultado completo de comparación y selección para una partida del presupuesto."""

    correlativo: int
    partida_presupuesto: ElementoPresupuesto
    # Top 3 alternativas ordenadas descendentemente por porcentaje
    alternativas: List[AlternativaPartida] = field(default_factory=list)
    indice_seleccionado: Optional[int] = None  # 1, 2, 3 o None
    estado_seleccion: str = SELECCION_PENDIENTE  # SELECCIONADA, PENDIENTE, NO ENCONTRADA
    alternativa_seleccionada: str = ""
    # Validación independiente 1: Catálogo Maestro AII
    partida_catalogo: Optional[PartidaCatalogo] = None
    tipo_coincidencia_catalogo: str = "NO EVALUADO"
    estado_catalogo: str = "NO EVALUADO"
    estado_unidad_catalogo: str = ""
    # Validación independiente 2: Banco Word de Especificaciones Técnicas
    partida_banco: Optional[PartidaBanco] = None
    tipo_coincidencia: str = "NINGUNA"
    similitud: float = 0.0
    clasificacion_coincidencia: str = "No considerar como coincidencia automática"
    estado_unidad: str = ""
    estado_especificacion: str = "SIN ESPECIFICACIÓN TÉCNICA"
    incorporar_especificacion: bool = False
    # Resultado consolidado
    estado: str = ESTADO_NO_ENCONTRADA
    observacion: str = ""
    candidatos_ambiguos: List[Tuple[PartidaBanco, float]] = field(default_factory=list)
    candidatos_catalogo: List[Tuple[PartidaCatalogo, float]] = field(default_factory=list)


@dataclass
class ResumenComparacion:
    """Resumen consolidado e indicadores del procesamiento."""

    resultados: List[ResultadoPartida] = field(default_factory=list)
    total_partidas: int = 0
    catalogo_activo: bool = False
    en_catalogo: int = 0
    no_en_catalogo: int = 0
    en_catalogo_sin_eett: int = 0
    encontradas: int = 0
    incorporadas: int = 0
    no_encontradas: int = 0
    conformes: int = 0
    diferencias_unidad: int = 0
    pendientes_validacion: int = 0
    seleccionadas_manual: int = 0
    validacion_ok: bool = True
    errores_validacion: List[str] = field(default_factory=list)


def _normalizar_unidad(unidad: str) -> str:
    if not unidad:
        return ""
    return normalizar_basico(unidad).replace(".", "").replace(" ", "")


def comparar_unidades(unidad_presupuesto: str, unidad_referencia: str) -> Tuple[str, str]:
    """Compara la unidad del presupuesto contra una unidad de referencia (catálogo o banco)."""
    u_p = _normalizar_unidad(unidad_presupuesto)
    u_r = _normalizar_unidad(unidad_referencia)

    if not u_p or not u_r:
        return (
            "REQUIERE VALIDACIÓN",
            f"Unidad faltante para comparación (Presupuesto: '{unidad_presupuesto or '-'}', Referencia: '{unidad_referencia or '-'}').",
        )

    canon_p = MAPA_UNIDAD_CANONICA.get(u_p, u_p)
    canon_r = MAPA_UNIDAD_CANONICA.get(u_r, u_r)

    if canon_p == canon_r:
        return ("CONFORME", "")

    if {canon_p, canon_r} == {"M", "ML"}:
        return (
            "REQUIERE VALIDACIÓN",
            f"Presupuesto consigna '{unidad_presupuesto}' y referencia consigna '{unidad_referencia}'. Requiere validación técnica.",
        )

    return (
        "DIFERENCIA DE UNIDAD",
        f"Diferencia de unidad: Presupuesto '{unidad_presupuesto}' vs Referencia '{unidad_referencia}'.",
    )


def _extraer_tokens_numericos(texto_norm: str) -> Set[str]:
    return set(re.findall(r"\d+(?:[./:X×]\d+)*(?:[A-Z]+)?", texto_norm))


def _extraer_palabras_criticas(texto_canon: str) -> Set[str]:
    palabras = set(re.findall(r"[A-Z0-9]+", texto_canon))
    return palabras.intersection(PALABRAS_TECNICAS_CRITICAS)


def _conflicto_tecnico(nombre_p: str, nombre_b: str) -> Optional[str]:
    p_canon = normalizar_canonico(nombre_p)
    b_canon = normalizar_canonico(nombre_b)

    nums_p = _extraer_tokens_numericos(p_canon)
    nums_b = _extraer_tokens_numericos(b_canon)
    if nums_p != nums_b and (nums_p or nums_b):
        return f"Difieren dimensiones/medidas ({sorted(nums_p)} vs {sorted(nums_b)})"

    crit_p = _extraer_palabras_criticas(p_canon)
    crit_b = _extraer_palabras_criticas(b_canon)
    if crit_p != crit_b and (crit_p or crit_b):
        dif = crit_p ^ crit_b
        return f"Difieren términos técnicos clave ({', '.join(sorted(dif))})"

    return None


def _top_alternativas_banco(
    nom_exact: str,
    unidad_presupuesto: str,
    banco: BancoEspecificaciones,
    catalogo: Optional[CatalogoAII],
) -> List[AlternativaPartida]:
    """Obtiene las 3 mejores alternativas del banco Word (y catálogo) ordenadas por porcentaje descendente."""
    puntuados_banco: List[Tuple[PartidaBanco, float]] = []
    for pb in banco.partidas:
        sc = calcular_porcentaje_similitud(nom_exact, pb.nombre)
        if sc >= 55.0:
            puntuados_banco.append((pb, sc))
    puntuados_banco.sort(key=lambda x: -x[1])

    # Índice auxiliar del catálogo por nombre normalizado para asociar código oficial si existe
    alternativas: List[AlternativaPartida] = []
    nombres_vistos: Set[str] = set()

    for pb, sc in puntuados_banco[:6]:
        if pb.nombre_norm in nombres_vistos:
            continue
        nombres_vistos.add(pb.nombre_norm)
        cat_asoc: Optional[PartidaCatalogo] = None
        if catalogo is not None:
            cands_cat = catalogo.indice_por_norm.get(pb.nombre_norm) or catalogo.indice_por_canon.get(pb.nombre_canon)
            if cands_cat:
                cat_asoc = cands_cat[0]
        est_und, _ = comparar_unidades(unidad_presupuesto, pb.unidad)
        alternativas.append(
            AlternativaPartida(
                indice=len(alternativas) + 1,
                nombre=pb.nombre,
                unidad=pb.unidad,
                porcentaje=sc,
                codigo_catalogo=cat_asoc.codigo if cat_asoc else "",
                partida_banco=pb,
                partida_catalogo=cat_asoc,
                estado_unidad=est_und,
            )
        )
        if len(alternativas) == 3:
            break

    # Si hay coincidencias en el catálogo que aún no están en las 3 del banco (ej. partida en catálogo sin EETT)
    if catalogo is not None and len(alternativas) < 3:
        puntuados_cat: List[Tuple[PartidaCatalogo, float]] = []
        for pc in catalogo.partidas:
            sc = calcular_porcentaje_similitud(nom_exact, pc.descripcion)
            if sc >= 70.0:
                puntuados_cat.append((pc, sc))
        puntuados_cat.sort(key=lambda x: -x[1])
        for pc, sc in puntuados_cat:
            if pc.desc_norm in nombres_vistos:
                continue
            nombres_vistos.add(pc.desc_norm)
            # Buscar si el catálogo puentea a alguna partida del banco Word
            pb_puente = None
            cands_pb = banco.indice_por_norm.get(pc.desc_norm) or banco.indice_por_canon.get(pc.desc_canon)
            if cands_pb:
                pb_puente = cands_pb[0]
            und_ref = pb_puente.unidad if pb_puente else pc.unidad
            est_und, _ = comparar_unidades(unidad_presupuesto, und_ref)
            alternativas.append(
                AlternativaPartida(
                    indice=len(alternativas) + 1,
                    nombre=pc.descripcion,
                    unidad=und_ref,
                    porcentaje=sc,
                    codigo_catalogo=pc.codigo,
                    partida_banco=pb_puente,
                    partida_catalogo=pc,
                    estado_unidad=est_und,
                )
            )
            if len(alternativas) == 3:
                break

    # Ordenar estrictamente de mayor a menor porcentaje y reenumerar 1..3
    alternativas.sort(key=lambda a: -a.porcentaje)
    for i, alt in enumerate(alternativas[:3], start=1):
        alt.indice = i
    return alternativas[:3]


def _buscar_en_catalogo(
    partida: ElementoPresupuesto,
    catalogo: CatalogoAII,
) -> Tuple[Optional[PartidaCatalogo], str, str, float, List[Tuple[PartidaCatalogo, float]], str]:
    """Valida la partida contra el catálogo PARTIDAS AII usando la DESCRIPCIÓN como criterio principal."""
    cod_clean = partida.codigo_limpio.upper()
    nom_exact = partida.nombre.strip()

    puntuados: List[Tuple[PartidaCatalogo, float]] = []
    for pc in catalogo.partidas:
        sc = calcular_porcentaje_similitud(nom_exact, pc.descripcion)
        if sc >= 80.0:
            puntuados.append((pc, sc))

    puntuados.sort(key=lambda x: (-x[1], 0 if x[0].codigo_limpio == cod_clean else 1))

    if not puntuados:
        return (None, "NO ENCONTRADA", ESTADO_NO_ENCONTRADA_CATALOGO, 0.0, [], "")

    mejor_pc, mejor_sc = puntuados[0]
    conflicto = _conflicto_tecnico(nom_exact, mejor_pc.descripcion)
    empate_cercano = (
        len(puntuados) > 1
        and puntuados[1][1] >= 98.0
        and abs(mejor_sc - puntuados[1][1]) < 0.5
        and puntuados[1][0].codigo_limpio != cod_clean
    )

    if mejor_sc >= 98.0 and not conflicto and not empate_cercano:
        etiqueta = "DESCRIPCIÓN EXACTA/NORMALIZADA (100%)" if mejor_sc >= 100.0 else f"SIMILITUD EQUIVALENTE ({mejor_sc:.1f}%)"
        nota = (
            f"Código catálogo complementario: '{mejor_pc.codigo}'."
            if cod_clean and mejor_pc.codigo_limpio != cod_clean
            else ""
        )
        return (mejor_pc, etiqueta, "ENCONTRADA EN CATÁLOGO", mejor_sc, puntuados[:3], nota)

    if mejor_sc >= 90.0 or conflicto:
        razon = conflicto if conflicto else f"coincidencia {mejor_sc:.1f}% requiere revisión"
        return (
            None,
            f"COINCIDENCIA ALTA ({mejor_sc:.1f}%)",
            "COINCIDENCIA PENDIENTE DE VALIDACIÓN",
            mejor_sc,
            puntuados[:3],
            f"Catálogo requiere validación ({mejor_pc.codigo} {mejor_pc.descripcion} - {mejor_sc:.1f}%): {razon}.",
        )

    return (
        None,
        f"COINCIDENCIA PARCIAL ({mejor_sc:.1f}%)",
        ESTADO_NO_ENCONTRADA_CATALOGO,
        mejor_sc,
        puntuados[:3],
        f"Coincidencia parcial en catálogo ({mejor_pc.codigo} {mejor_pc.descripcion} - {mejor_sc:.1f}%), no automática.",
    )


def _buscar_en_banco_word(
    partida: ElementoPresupuesto,
    banco: BancoEspecificaciones,
    descripcion_puente_catalogo: str = "",
) -> Tuple[Optional[PartidaBanco], str, float, List[Tuple[PartidaBanco, float]], str]:
    """Busca la especificación técnica en el banco Word exclusivamente por DESCRIPCIÓN."""
    nom_exact = partida.nombre.strip()

    puntuados: List[Tuple[PartidaBanco, float]] = []
    for pb in banco.partidas:
        sc = calcular_porcentaje_similitud(nom_exact, pb.nombre)
        if descripcion_puente_catalogo:
            sc_cat = calcular_porcentaje_similitud(descripcion_puente_catalogo, pb.nombre)
            if sc_cat > sc and not _conflicto_tecnico(nom_exact, pb.nombre):
                sc = sc_cat
        if sc >= 80.0:
            puntuados.append((pb, sc))

    puntuados.sort(key=lambda x: -x[1])

    if not puntuados:
        return (None, "NO ENCONTRADA", 0.0, [], "Partida sin especificación técnica equivalente en el banco Word.")

    mejor_pb, mejor_sc = puntuados[0]
    conflicto = _conflicto_tecnico(nom_exact, mejor_pb.nombre)
    empate_cercano = len(puntuados) > 1 and puntuados[1][1] >= 98.0 and abs(mejor_sc - puntuados[1][1]) < 0.5

    if mejor_sc >= 98.0 and not conflicto and not empate_cercano:
        etiqueta = "NOMBRE EXACTO/NORMALIZADO (100%)" if mejor_sc >= 100.0 else f"SIMILITUD EQUIVALENTE ({mejor_sc:.1f}%)"
        return (mejor_pb, etiqueta, mejor_sc, puntuados[:3], "")

    if mejor_sc >= 90.0 or conflicto:
        razones = []
        if conflicto:
            razones.append(conflicto)
        if empate_cercano:
            razones.append("múltiples candidatas con igual coincidencia")
        if not razones:
            razones.append("coincidencia entre 90% y 97% requiere revisión antes de incorporar")
        nota = "Requiere validación en banco: " + "; ".join(razones) + "."
        return (None, f"COINCIDENCIA ALTA ({mejor_sc:.1f}%)", mejor_sc, puntuados[:3], nota)

    return (
        None,
        f"COINCIDENCIA PARCIAL ({mejor_sc:.1f}%)",
        mejor_sc,
        puntuados[:3],
        f"Coincidencia parcial ({mejor_sc:.1f}%), no considerada automática.",
    )


def buscar_partida_en_banco(
    partida: ElementoPresupuesto,
    banco: BancoEspecificaciones,
    correlativo: int,
    catalogo: Optional[CatalogoAII] = None,
) -> ResultadoPartida:
    """Calcula top-3 alternativas, porcentaje RapidFuzz y estado inicial sin auto-seleccionar dudosas."""
    alternativas = _top_alternativas_banco(partida.nombre.strip(), partida.unidad, banco, catalogo)

    cat_match: Optional[PartidaCatalogo] = None
    tipo_cat = "NO EVALUADO"
    estado_cat = "NO EVALUADO"
    sim_cat = 0.0
    cands_cat: List[Tuple[PartidaCatalogo, float]] = []
    nota_cat = ""
    est_und_cat = ""
    obs_und_cat = ""

    if catalogo is not None:
        cat_match, tipo_cat, estado_cat, sim_cat, cands_cat, nota_cat = _buscar_en_catalogo(partida, catalogo)
        if cat_match is not None:
            est_und_cat, obs_und_cat = comparar_unidades(partida.unidad, cat_match.unidad)

    puente_desc = cat_match.descripcion if cat_match is not None else ""
    banco_match, tipo_banco, sim_banco, cands_banco, nota_banco = _buscar_en_banco_word(
        partida, banco, descripcion_puente_catalogo=puente_desc
    )

    porcentaje_final = max(sim_banco, sim_cat)
    clasificacion = clasificar_coincidencia(porcentaje_final)

    est_und_banco = ""
    obs_und_banco = ""
    if banco_match is not None:
        est_und_banco, obs_und_banco = comparar_unidades(partida.unidad, banco_match.unidad)
        estado_eett = "CON ESPECIFICACIÓN TÉCNICA"
    elif sim_banco >= 90.0 or (cands_banco and _conflicto_tecnico(partida.nombre, cands_banco[0][0].nombre)):
        estado_eett = "COINCIDENCIA PENDIENTE DE VALIDACIÓN"
    else:
        estado_eett = "SIN ESPECIFICACIÓN TÉCNICA"

    observaciones: List[str] = []
    if nota_cat:
        observaciones.append(nota_cat)

    incorporar_eett = False
    indice_sel: Optional[int] = None
    estado_sel = SELECCION_PENDIENTE
    alt_sel_nombre = ""

    if (
        (sim_banco >= 90.0 and banco_match is None)
        or estado_cat == "COINCIDENCIA PENDIENTE DE VALIDACIÓN"
    ):
        estado_final = ESTADO_PENDIENTE_VALIDACION
        estado_sel = SELECCION_PENDIENTE
        if nota_banco:
            observaciones.append(nota_banco)
    elif catalogo is not None and cat_match is None:
        estado_final = ESTADO_NO_ENCONTRADA_CATALOGO
        estado_sel = SELECCION_NO_ENCONTRADA
        observaciones.append("PARTIDA NO ENCONTRADA EN EL CATÁLOGO DE ESPECIFICACIONES TÉCNICAS.")
    elif catalogo is not None and cat_match is not None and banco_match is None:
        estado_final = ESTADO_EN_CATALOGO_SIN_EETT
        estado_sel = SELECCION_PENDIENTE
        observaciones.append("PARTIDA EXISTENTE EN EL CATÁLOGO, PERO SIN ESPECIFICACIÓN TÉCNICA.")
        if est_und_cat in ("DIFERENCIA DE UNIDAD", "REQUIERE VALIDACIÓN"):
            observaciones.append(f"Catálogo: {obs_und_cat}")
    elif banco_match is None:
        estado_final = ESTADO_NO_ENCONTRADA
        estado_sel = SELECCION_NO_ENCONTRADA
        observaciones.append(nota_banco or "PARTIDA NO ENCONTRADA EN EL CATÁLOGO DE ESPECIFICACIONES TÉCNICAS.")
    else:
        hay_dif_unidad = (est_und_banco in ("DIFERENCIA DE UNIDAD", "REQUIERE VALIDACIÓN")) or (
            est_und_cat in ("DIFERENCIA DE UNIDAD", "REQUIERE VALIDACIÓN")
        )
        if hay_dif_unidad:
            estado_final = ESTADO_DIFERENCIA_UNIDAD
            estado_sel = SELECCION_PENDIENTE
            incorporar_eett = False
            if est_und_banco in ("DIFERENCIA DE UNIDAD", "REQUIERE VALIDACIÓN"):
                observaciones.append(f"Banco Word: {obs_und_banco}")
            if est_und_cat in ("DIFERENCIA DE UNIDAD", "REQUIERE VALIDACIÓN"):
                observaciones.append(f"Catálogo AII: {obs_und_cat}")
            observaciones.append("DIFERENCIA DE UNIDAD: REQUIERE VALIDACIÓN TÉCNICA.")
        else:
            estado_final = ESTADO_CONFORME
            incorporar_eett = True
            estado_sel = SELECCION_SELECCIONADA
            # Ubicar cuál alternativa corresponde a banco_match
            for alt in alternativas:
                if alt.partida_banco is not None and alt.partida_banco.id_banco == banco_match.id_banco:
                    indice_sel = alt.indice
                    alt_sel_nombre = alt.nombre
                    break
            if indice_sel is None:
                alt_sel_nombre = banco_match.nombre
            observaciones.append("Coincidencia verificada y unidad conforme.")

    return ResultadoPartida(
        correlativo=correlativo,
        partida_presupuesto=partida,
        alternativas=alternativas,
        indice_seleccionado=indice_sel,
        estado_seleccion=estado_sel,
        alternativa_seleccionada=alt_sel_nombre,
        partida_catalogo=cat_match,
        tipo_coincidencia_catalogo=tipo_cat,
        estado_catalogo=estado_cat,
        estado_unidad_catalogo=est_und_cat,
        partida_banco=banco_match,
        tipo_coincidencia=tipo_banco,
        similitud=porcentaje_final,
        clasificacion_coincidencia=clasificacion,
        estado_unidad=est_und_banco or est_und_cat or "NO APLICA",
        estado_especificacion=estado_eett,
        incorporar_especificacion=incorporar_eett,
        estado=estado_final,
        observacion=" ".join(o for o in observaciones if o).strip(),
        candidatos_ambiguos=cands_banco,
        candidatos_catalogo=cands_cat,
    )


def aplicar_selecciones_manuales(
    presupuesto: ResultadoPresupuesto,
    resumen: ResumenComparacion,
    selecciones: Dict[int, Optional[int]],
) -> ResumenComparacion:
    """Aplica la selección manual de alternativas (1, 2, 3 o None) prevaleciendo sobre el porcentaje."""
    for r in resumen.resultados:
        corr = r.correlativo
        if corr not in selecciones:
            continue
        elegido_idx = selecciones[corr]

        if elegido_idx is None:
            r.indice_seleccionado = None
            r.estado_seleccion = SELECCION_NO_ENCONTRADA
            r.alternativa_seleccionada = "NO SELECCIONAR NINGUNA / PARTIDA NO ENCONTRADA"
            r.partida_banco = None
            r.incorporar_especificacion = False
            r.estado = ESTADO_NO_ENCONTRADA
            r.estado_especificacion = "SIN ESPECIFICACIÓN TÉCNICA"
            r.observacion = "Marcada manualmente como NO SELECCIONAR NINGUNA / PARTIDA NO ENCONTRADA."
            continue

        alt = next((a for a in r.alternativas if a.indice == elegido_idx), None)
        if alt is None:
            continue

        r.indice_seleccionado = alt.indice
        r.estado_seleccion = SELECCION_SELECCIONADA
        r.alternativa_seleccionada = alt.nombre
        r.partida_banco = alt.partida_banco
        r.partida_catalogo = alt.partida_catalogo or r.partida_catalogo
        r.similitud = alt.porcentaje
        r.clasificacion_coincidencia = clasificar_coincidencia(alt.porcentaje)
        r.tipo_coincidencia = f"SELECCIÓN MANUAL (ALT. {alt.indice} - {alt.porcentaje:.1f}%)"

        und_ref = alt.partida_banco.unidad if alt.partida_banco is not None else alt.unidad
        est_und, obs_und = comparar_unidades(r.partida_presupuesto.unidad, und_ref)
        r.estado_unidad = est_und

        if alt.partida_banco is None:
            r.incorporar_especificacion = False
            r.estado = ESTADO_EN_CATALOGO_SIN_EETT
            r.estado_especificacion = "SIN ESPECIFICACIÓN TÉCNICA"
            r.observacion = "Alternativa seleccionada manualmente en catálogo, pero sin especificación técnica en el banco Word."
        elif est_und in ("DIFERENCIA DE UNIDAD", "REQUIERE VALIDACIÓN"):
            r.incorporar_especificacion = False
            r.estado = ESTADO_DIFERENCIA_UNIDAD
            r.estado_especificacion = "CON ESPECIFICACIÓN TÉCNICA"
            r.observacion = f"Selección manual con diferencia de unidad: {obs_und} DIFERENCIA DE UNIDAD: REQUIERE VALIDACIÓN TÉCNICA."
        else:
            r.incorporar_especificacion = True
            r.estado = ESTADO_CONFORME
            r.estado_especificacion = "CON ESPECIFICACIÓN TÉCNICA"
            r.observacion = f"Alternativa {alt.indice} seleccionada manualmente y unidad conforme."

    _recalcular_totales(resumen)
    validar_resultados(presupuesto, resumen)
    return resumen


def _recalcular_totales(resumen: ResumenComparacion) -> None:
    resultados = resumen.resultados
    resumen.en_catalogo = sum(1 for r in resultados if r.partida_catalogo is not None)
    resumen.no_en_catalogo = sum(1 for r in resultados if r.estado_catalogo == ESTADO_NO_ENCONTRADA_CATALOGO)
    resumen.en_catalogo_sin_eett = sum(1 for r in resultados if r.estado == ESTADO_EN_CATALOGO_SIN_EETT)
    resumen.encontradas = sum(1 for r in resultados if r.partida_banco is not None)
    resumen.incorporadas = sum(1 for r in resultados if r.incorporar_especificacion)
    resumen.no_encontradas = sum(1 for r in resultados if not r.incorporar_especificacion and r.estado != ESTADO_PENDIENTE_VALIDACION)
    resumen.conformes = sum(1 for r in resultados if r.estado == ESTADO_CONFORME)
    resumen.diferencias_unidad = sum(1 for r in resultados if r.estado == ESTADO_DIFERENCIA_UNIDAD)
    resumen.pendientes_validacion = sum(1 for r in resultados if r.estado == ESTADO_PENDIENTE_VALIDACION)
    resumen.seleccionadas_manual = sum(1 for r in resultados if r.estado_seleccion == SELECCION_SELECCIONADA)


def procesar_comparacion(
    presupuesto: ResultadoPresupuesto,
    banco: BancoEspecificaciones,
    catalogo: Optional[CatalogoAII] = None,
) -> ResumenComparacion:
    """Procesa todas las partidas contra el catálogo maestro (si existe) y el banco Word."""
    resultados: List[ResultadoPartida] = []
    for idx, partida in enumerate(presupuesto.partidas, start=1):
        res = buscar_partida_en_banco(partida, banco, correlativo=idx, catalogo=catalogo)
        resultados.append(res)

    resumen = ResumenComparacion(
        resultados=resultados,
        total_partidas=len(resultados),
        catalogo_activo=catalogo is not None,
    )
    _recalcular_totales(resumen)
    validar_resultados(presupuesto, resumen)
    return resumen


def validar_resultados(presupuesto: ResultadoPresupuesto, resumen: ResumenComparacion) -> None:
    """Ejecuta las validaciones obligatorias de integridad antes de generar salidas."""
    errores: List[str] = []

    if len(resumen.resultados) != len(presupuesto.partidas):
        errores.append(
            f"Cantidad procesada ({len(resumen.resultados)}) no coincide con partidas extraídas ({len(presupuesto.partidas)})."
        )

    for i, (p_orig, r) in enumerate(zip(presupuesto.partidas, resumen.resultados)):
        if r.partida_presupuesto.orden != p_orig.orden or r.partida_presupuesto.codigo != p_orig.codigo:
            errores.append(f"Alteración de orden o código en posición {i + 1}: {p_orig.codigo}.")
        if r.incorporar_especificacion and (r.partida_banco is None or not r.partida_banco.elementos_xml):
            errores.append(f"Contenido técnico vacío o truncado para partida {p_orig.codigo} {p_orig.nombre}.")
        if not r.incorporar_especificacion and r.estado == ESTADO_CONFORME:
            errores.append(f"Partida marcada CONFORME sin especificación incorporable: {p_orig.codigo}.")

    resumen.errores_validacion = errores
    resumen.validacion_ok = len(errores) == 0
