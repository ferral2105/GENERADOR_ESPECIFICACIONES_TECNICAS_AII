"""Aplicación Streamlit: Generador Automático de Especificaciones Técnicas."""

from __future__ import annotations

import base64
import importlib
import sys
import tempfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st


def _asegurar_modulos_actualizados() -> None:
    """Recarga submódulos si cambiaron en disco (estado a nivel de proceso, no solo por sesión)."""
    mod_dir = Path(__file__).resolve().parent / "modulos"
    mtimes = {p.stem: p.stat().st_mtime for p in mod_dir.glob("*.py") if p.stem != "__init__"}
    prev = getattr(sys, "_eett_mod_mtimes", None)
    ya_cargados = any(n in sys.modules for n in ("modulos.comparador", "modulos.generador_word", "modulos.generador_control"))
    comp_mod = sys.modules.get("modulos.comparador")
    falta_simbolo = comp_mod is not None and not hasattr(comp_mod, "SELECCION_NO_ENCONTRADA")

    if (prev is None and ya_cargados) or (prev is not None and prev != mtimes) or falta_simbolo:
        orden = [
            "modulos.lector_word",
            "modulos.lector_catalogo",
            "modulos.identificador_partidas",
            "modulos.lector_excel",
            "modulos.lector_pdf",
            "modulos.comparador",
            "modulos.generador_word",
            "modulos.generador_control",
        ]
        for nombre in orden:
            if nombre in sys.modules:
                importlib.reload(sys.modules[nombre])
        st.cache_resource.clear()
        st.session_state.pop("word_bytes", None)
        st.session_state.pop("excel_bytes", None)
    sys._eett_mod_mtimes = mtimes


_asegurar_modulos_actualizados()

from modulos.comparador import (
    ESTADO_CONFORME,
    ESTADO_DIFERENCIA_UNIDAD,
    ESTADO_EN_CATALOGO_SIN_EETT,
    ESTADO_NO_ENCONTRADA,
    ESTADO_NO_ENCONTRADA_CATALOGO,
    ESTADO_PENDIENTE_VALIDACION,
    SELECCION_NO_ENCONTRADA,
    SELECCION_PENDIENTE,
    SELECCION_SELECCIONADA,
    aplicar_selecciones_manuales,
    procesar_comparacion,
)
from modulos.generador_control import generar_excel_control
from modulos.generador_word import generar_documento_word, validar_word_generado
from modulos.lector_catalogo import buscar_archivo_catalogo, cargar_catalogo_aii
from modulos.lector_excel import leer_presupuesto_excel
from modulos.lector_pdf import leer_presupuesto_pdf
from modulos.lector_word import buscar_archivo_banco, cargar_banco_word


BASE_DIR = Path(__file__).resolve().parent
DIR_BANCO = BASE_DIR / "banco"
DIR_ASSETS = BASE_DIR / "assets"
DIR_SALIDAS = BASE_DIR / "salidas"
DIR_SALIDAS.mkdir(parents=True, exist_ok=True)


st.set_page_config(
    page_title="Generador de Especificaciones Técnicas de Actividades de Intervención Inmediata",
    page_icon="🏛️",
    layout="wide",
)


def _img_b64(ruta: Path) -> str:
    if not ruta.exists():
        return ""
    return base64.b64encode(ruta.read_bytes()).decode("ascii")


def _renderizar_cabecera_institucional() -> None:
    b64_mtpe = _img_b64(DIR_ASSETS / "logo_mtpe.png")
    b64_llam = _img_b64(DIR_ASSETS / "logo_llamkasun.png")
    img_mtpe_html = (
        f'<img src="data:image/png;base64,{b64_mtpe}" alt="Ministerio de Trabajo y Promoción del Empleo" />'
        if b64_mtpe
        else ""
    )
    img_llam_html = (
        f'<img src="data:image/png;base64,{b64_llam}" alt="Programa Llamkasun Perú" />'
        if b64_llam
        else ""
    )

    st.markdown(
        f"""
        <style>
        .inst-header-wrap {{
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 10px;
            overflow: hidden;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
            margin-bottom: 1.25rem;
        }}
        .inst-top-bar {{
            height: 6px;
            width: 100%;
            background: linear-gradient(90deg, #B91C1C 0%, #B91C1C 34%, #4D7C0F 34%, #4D7C0F 67%, #1E3A8A 67%, #1E3A8A 100%);
        }}
        .inst-header-body {{
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 1.25rem;
            padding: 1rem 1.5rem;
            background-color: #FFFFFF;
        }}
        .inst-logo-left, .inst-logo-right {{
            flex: 0 0 auto;
            display: flex;
            align-items: center;
        }}
        .inst-logo-left img {{
            height: 54px;
            width: auto;
            object-fit: contain;
        }}
        .inst-logo-right img {{
            height: 62px;
            width: auto;
            object-fit: contain;
        }}
        .inst-title-box {{
            flex: 1 1 auto;
            text-align: center;
            padding: 0 0.5rem;
        }}
        .inst-title {{
            margin: 0;
            font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
            font-size: 1.22rem;
            font-weight: 700;
            color: #1E3A8A;
            letter-spacing: 0.015em;
            line-height: 1.25;
        }}
        .inst-subtitle {{
            margin: 0.35rem 0 0 0;
            font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
            font-size: 0.92rem;
            font-weight: 600;
            color: #475569;
            line-height: 1.35;
        }}
        .inst-subtitle span {{
            color: #4D7C0F;
        }}
        @media (max-width: 820px) {{
            .inst-header-body {{
                flex-direction: column;
                text-align: center;
                padding: 1rem;
            }}
            .inst-logo-left img, .inst-logo-right img {{
                height: 46px;
            }}
            .inst-title {{
                font-size: 1.1rem;
            }}
        }}
        </style>
        <div class="inst-header-wrap">
            <div class="inst-top-bar"></div>
            <div class="inst-header-body">
                <div class="inst-logo-left">{img_mtpe_html}</div>
                <div class="inst-title-box">
                    <h1 class="inst-title">GENERADOR DE ESPECIFICACIONES TÉCNICAS DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA</h1>
                    <p class="inst-subtitle">
                        <span>Programa Llamkasun Perú</span><br/>
                        Ministerio de Trabajo y Promoción del Empleo.
                    </p>
                </div>
                <div class="inst-logo-right">{img_llam_html}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


@st.dialog("Acerca del Sistema")
def _mostrar_acerca_del_sistema() -> None:
    st.markdown(
        """
        <div style="border-top: 4px solid #B91C1C; padding-top: 0.75rem;">
            <h3 style="margin: 0; color: #1E3A8A; font-size: 1.05rem;">
                GENERADOR DE ESPECIFICACIONES TÉCNICAS DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA
            </h3>
            <p style="margin: 0.25rem 0 0 0; color: #4D7C0F; font-weight: 600;">
                Programa Llamkasun Perú
            </p>
            <p style="margin: 0.15rem 0 0 0; color: #475569; font-size: 0.9rem;">
                Versión 1.0.0
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.divider()
    st.markdown(
        "**ELABORADO POR:**  \n"
        "Unidad Funcional de Gestión de Intervenciones  \n"
        "Ministerio de Trabajo y Promoción del Empleo."
    )
    st.divider()
    st.markdown(
        "**DESARROLLO Y SOPORTE DEL SISTEMA**  \n"
        "Ing. Fernando Ramos Alvarado"
    )
    st.markdown(
        "**Soporte y actualizaciones**  \n"
        "Para reportar errores, realizar consultas o solicitar actualizaciones:  \n"
        "[framos@llamkasunperu.gob.pe](mailto:framos@llamkasunperu.gob.pe)"
    )
    st.divider()
    st.caption("© Programa Llamkasun Perú. Todos los derechos reservados.")
    if st.button("Aceptar", type="primary", use_container_width=True):
        st.rerun()


@st.cache_resource(show_spinner="Cargando banco de especificaciones técnicas...")
def obtener_banco():
    ruta_banco = buscar_archivo_banco(DIR_BANCO)
    if ruta_banco is None:
        return None
    return cargar_banco_word(ruta_banco)


@st.cache_resource(show_spinner="Cargando catálogo maestro PARTIDAS AII...")
def obtener_catalogo():
    ruta_cat = buscar_archivo_catalogo(DIR_BANCO)
    if ruta_cat is None:
        return None
    return cargar_catalogo_aii(ruta_cat)


def main() -> None:
    _renderizar_cabecera_institucional()
    st.caption(
        "Sistema automatizado para identificar partidas presupuestales, localizar sus especificaciones técnicas "
        "y generar documentos Word a partir de presupuestos en Excel o PDF de Actividades de Intervención Inmediata (AII)."
    )

    banco = obtener_banco()
    catalogo = obtener_catalogo()
    if banco is None:
        st.error(
            f"No se encontró el archivo del banco de especificaciones en `{DIR_BANCO}`. "
            "Coloque `Especificaciones_tecnicas3.docx` en dicha carpeta."
        )
        st.stop()

    with st.container(border=True):
        col_b1, col_b2, col_b3 = st.columns([2.5, 1, 1])
        with col_b1:
            st.markdown(f"**Banco Word activo:** `{banco.nombre_archivo}`")
            if catalogo is not None:
                st.markdown(f"**Catálogo Maestro activo:** `{catalogo.nombre_archivo}`")
            else:
                st.warning("Catálogo `PARTIDAS AII.xls` no encontrado en `banco/`.")
        with col_b2:
            st.metric("Partidas en banco", len(banco.partidas))
        with col_b3:
            st.metric("Partidas en catálogo", len(catalogo.partidas) if catalogo else 0)

    st.subheader("1. Cargar presupuesto del proyecto")
    col_u1, col_u2 = st.columns([2, 1])
    with col_u1:
        archivo_subido = st.file_uploader(
            "Seleccione el archivo de presupuesto (Excel .xlsx / .xls o PDF digital / escaneado)",
            type=["xlsx", "xls", "pdf"],
        )
    with col_u2:
        nombre_proyecto = st.text_input(
            "Nombre de la actividad / proyecto (opcional)",
            placeholder="Ej. AII Limpieza y Mantenimiento...",
        )

    procesar_btn = st.button(
        "PROCESAR PRESUPUESTO",
        type="primary",
        disabled=archivo_subido is None,
        use_container_width=False,
    )

    if procesar_btn and archivo_subido is not None:
        ext = Path(archivo_subido.name).suffix.lower()
        with st.spinner("Extrayendo estructura del presupuesto y buscando especificaciones..."):
            with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as tmp:
                tmp.write(archivo_subido.getbuffer())
                tmp_path = Path(tmp.name)
            try:
                if ext in (".xlsx", ".xls"):
                    presupuesto = leer_presupuesto_excel(tmp_path)
                else:
                    presupuesto = leer_presupuesto_pdf(tmp_path)

                resumen = procesar_comparacion(presupuesto, banco, catalogo=catalogo)
                st.session_state["presupuesto"] = presupuesto
                st.session_state["resumen"] = resumen
                st.session_state["nombre_archivo"] = Path(archivo_subido.name).stem
                st.session_state["nombre_proyecto"] = nombre_proyecto
                st.session_state.pop("word_bytes", None)
                st.session_state.pop("excel_bytes", None)
            finally:
                tmp_path.unlink(missing_ok=True)

    if "resumen" in st.session_state:
        presupuesto = st.session_state["presupuesto"]
        resumen = st.session_state["resumen"]

        if presupuesto.hojas_o_paginas_detectadas:
            st.info(
                "Origen(es) detectado(s): " + ", ".join(presupuesto.hojas_o_paginas_detectadas)
            )
        for adv in presupuesto.advertencias:
            st.warning(adv)

        st.subheader("2. Indicadores de procesamiento")
        m1, m2, m3, m4, m5, m6 = st.columns(6)
        m1.metric("Total de partidas", resumen.total_partidas)
        m2.metric("En catálogo AII", resumen.en_catalogo)
        m3.metric("Con especificación", resumen.encontradas)
        m4.metric("En cat. sin EETT", resumen.en_catalogo_sin_eett)
        m5.metric("Diferencias de unidad", resumen.diferencias_unidad)
        m6.metric("Pendientes validación", resumen.pendientes_validacion)

        # Resumen de validaciones obligatorias
        if resumen.validacion_ok:
            st.success(
                f"Validación integral aprobada: las {resumen.total_partidas} partidas fueron procesadas "
                "conservando el orden, numeración original e integridad del contenido técnico."
            )
        else:
            st.error("Se detectaron alertas en la validación:\n- " + "\n- ".join(resumen.errores_validacion))

        tab_prev, tab_comp, tab_sel = st.tabs([
            "Vista previa de estructura",
            "Resumen de coincidencias (Top 3)",
            "Selección manual de alternativas",
        ])

        with tab_prev:
            filas_est = [
                {
                    "Orden": e.orden,
                    "Tipo": e.tipo,
                    "Código": e.codigo,
                    "Descripción": e.nombre,
                    "Unidad": e.unidad,
                    "Origen": e.origen,
                }
                for e in presupuesto.elementos
            ]
            st.dataframe(pd.DataFrame(filas_est), use_container_width=True, hide_index=True)

        with tab_comp:
            filas_comp = [
                {
                    "Código de partida": r.partida_presupuesto.codigo,
                    "Nombre de la partida del presupuesto": r.partida_presupuesto.nombre,
                    "Partida del Excel de especificaciones técnicas": (
                        r.partida_catalogo.descripcion
                        if r.partida_catalogo is not None
                        else (r.partida_banco.nombre if r.partida_banco is not None else "—")
                    ),
                    "3 partidas con mayor coincidencia": " | ".join(
                        f"{a.indice}. [{a.porcentaje:.1f}%] {a.nombre} ({a.unidad})"
                        for a in r.alternativas
                    ) or "Sin coincidencias >= 55%",
                    "% coincidencia": f"{r.similitud:.1f}%",
                    "Unidad": r.partida_presupuesto.unidad,
                    "Estado selección": r.estado_seleccion,
                    "Estado técnico": r.estado,
                }
                for r in resumen.resultados
            ]
            df_comp = pd.DataFrame(filas_comp)

            filtro_estado = st.multiselect(
                "Filtrar por estado técnico",
                options=[
                    ESTADO_CONFORME,
                    ESTADO_DIFERENCIA_UNIDAD,
                    ESTADO_EN_CATALOGO_SIN_EETT,
                    ESTADO_NO_ENCONTRADA_CATALOGO,
                    ESTADO_PENDIENTE_VALIDACION,
                    ESTADO_NO_ENCONTRADA,
                ],
                default=[],
            )
            if filtro_estado:
                df_comp = df_comp[df_comp["Estado técnico"].isin(filtro_estado)]

            st.dataframe(df_comp, use_container_width=True, hide_index=True)

        with tab_sel:
            st.caption(
                "Seleccione una única alternativa por cada partida del presupuesto (o elija 'NO SELECCIONAR NINGUNA / PARTIDA NO ENCONTRADA'). "
                "La selección manual prevalece sobre el porcentaje de coincidencia al generar el Word."
            )
            OPCION_NINGUNA = "NO SELECCIONAR NINGUNA / PARTIDA NO ENCONTRADA"
            selecciones_ui: dict[int, int | None] = {}

            solo_pendientes = st.checkbox(
                "Mostrar solo partidas pendientes o con diferencia de unidad",
                value=False,
            )

            for r in resumen.resultados:
                if solo_pendientes and r.incorporar_especificacion:
                    selecciones_ui[r.correlativo] = r.indice_seleccionado
                    continue

                with st.container(border=True):
                    c_tit, c_est = st.columns([3, 1])
                    with c_tit:
                        st.markdown(
                            f"**{r.correlativo}. `{r.partida_presupuesto.codigo}` {r.partida_presupuesto.nombre}** "
                            f"(Und: `{r.partida_presupuesto.unidad or '-'}`)"
                        )
                    with c_est:
                        st.caption(f"Estado actual: **{r.estado_seleccion}** | {r.estado}")

                    opciones = [
                        f"{a.indice}. [{a.porcentaje:.1f}%] {a.nombre} (Und: {a.unidad})"
                        for a in r.alternativas
                    ]
                    opciones.append(OPCION_NINGUNA)

                    if r.indice_seleccionado is not None and 1 <= r.indice_seleccionado <= len(r.alternativas):
                        idx_def = r.indice_seleccionado - 1
                    else:
                        idx_def = len(opciones) - 1

                    elegida = st.radio(
                        f"Alternativa para {r.partida_presupuesto.codigo}",
                        options=opciones,
                        index=idx_def,
                        key=f"radio_sel_{r.correlativo}_{st.session_state.get('nombre_archivo', 'p')}",
                        label_visibility="collapsed",
                    )

                    if elegida == OPCION_NINGUNA:
                        selecciones_ui[r.correlativo] = None
                    else:
                        num_alt = int(elegida.split(".", 1)[0])
                        selecciones_ui[r.correlativo] = num_alt

            st.session_state["selecciones_ui"] = selecciones_ui

        st.subheader("3. Generación y descarga de documentos")
        if st.button("GENERAR ESPECIFICACIONES TÉCNICAS WORD", type="primary"):
            selecciones_aplicar = st.session_state.get("selecciones_ui", {})
            if selecciones_aplicar:
                resumen = aplicar_selecciones_manuales(presupuesto, resumen, selecciones_aplicar)
                st.session_state["resumen"] = resumen

            with st.spinner("Generando documento Word y reporte de control Excel..."):
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                base_name = st.session_state.get("nombre_archivo", "presupuesto")
                ruta_docx = DIR_SALIDAS / f"EETT_{base_name}_{ts}.docx"
                ruta_xlsx = DIR_SALIDAS / f"CONTROL_{base_name}_{ts}.xlsx"

                generar_documento_word(
                    presupuesto=presupuesto,
                    resumen=resumen,
                    banco=banco,
                    ruta_salida=ruta_docx,
                    nombre_proyecto=st.session_state.get("nombre_proyecto", ""),
                )
                errores_word = validar_word_generado(ruta_docx, presupuesto)
                generar_excel_control(resumen=resumen, ruta_salida=ruta_xlsx)

                st.session_state["word_bytes"] = ruta_docx.read_bytes()
                st.session_state["word_filename"] = ruta_docx.name
                st.session_state["excel_bytes"] = ruta_xlsx.read_bytes()
                st.session_state["excel_filename"] = ruta_xlsx.name
                if errores_word:
                    st.warning("Alertas en validación del Word:\n- " + "\n- ".join(errores_word))
                else:
                    st.success("Documento Word y Excel de control generados y validados correctamente.")

        if "word_bytes" in st.session_state and "excel_bytes" in st.session_state:
            col_d1, col_d2 = st.columns(2)
            with col_d1:
                st.download_button(
                    label="DESCARGAR WORD",
                    data=st.session_state["word_bytes"],
                    file_name=st.session_state["word_filename"],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True,
                )
            with col_d2:
                st.download_button(
                    label="DESCARGAR CONTROL EXCEL",
                    data=st.session_state["excel_bytes"],
                    file_name=st.session_state["excel_filename"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

    st.divider()
    col_f1, col_f2, col_f3 = st.columns([2, 1, 2])
    with col_f2:
        if st.button("ACERCA DEL SISTEMA", use_container_width=True):
            _mostrar_acerca_del_sistema()


if __name__ == "__main__":
    main()

