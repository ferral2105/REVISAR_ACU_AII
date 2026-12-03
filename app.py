"""
Aplicación web Streamlit para la revisión de Análisis de Costos Unitarios (ACU)
de Actividades de Intervención Inmediata (AII) — verificar_ACU.
"""

from __future__ import annotations

import pandas as pd
import streamlit as st

from lector_excel import cargar_base_oficial
from motor_revision import ejecutar_revision


st.set_page_config(
    page_title="verificar_ACU | Revisión ACU - AII",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)


@st.cache_resource(show_spinner="Cargando configuración de Base Oficial AII...")
def obtener_info_base() -> dict:
    base = cargar_base_oficial()
    return {
        "version": base["config"].get("VERSION_BASE", "2.1"),
        "fecha_generacion": base["config"].get("FECHA_GENERACION", "-"),
        "total_partidas": base["total_partidas"],
        "total_recursos": base["total_recursos"],
        "total_relaciones": base["total_relaciones"],
        "config": base["config"],
    }


def main() -> None:
    st.title("📋 verificar_ACU — Revisión de ACU para AII")
    st.caption(
        "Verificación automatizada de Análisis de Costos Unitarios (ACU) para "
        "Actividades de Intervención Inmediata (AII) frente a la Base Oficial."
    )

    try:
        info_base = obtener_info_base()
    except Exception as exc:
        st.error(f"No se pudo cargar la Base Oficial AII: {exc}")
        st.stop()

    with st.sidebar:
        st.header("Configuración del Sistema")
        st.success(f"Base Oficial AII v{info_base['version']} cargada")
        st.markdown(
            f"""
            - **Partidas oficiales:** {info_base['total_partidas']}
            - **Recursos catalogados:** {info_base['total_recursos']}
            - **Relaciones ACU:** {info_base['total_relaciones']}
            """
        )

        st.divider()
        st.subheader("Reglas de Comparación (AII)")
        cfg = info_base["config"]
        reglas = [
            ("Ignorar tildes", cfg.get("IGNORAR_TILDES", True)),
            ("Ignorar mayúsculas", cfg.get("IGNORAR_MAYUSCULAS", True)),
            ("Ignorar espacios extra", cfg.get("IGNORAR_ESPACIOS", True)),
            ("Comparar unidad", cfg.get("COMPARAR_UNIDAD", True)),
            ("Comparar cuadrilla", cfg.get("COMPARAR_CUADRILLA", True)),
            ("Comparar cantidad", cfg.get("COMPARAR_CANTIDAD", True)),
            ("Comparar rendimiento", cfg.get("COMPARAR_RENDIMIENTO", True)),
            ("Comparar precio", cfg.get("COMPARAR_PRECIO", False)),
        ]
        for etiqueta, activo in reglas:
            icono = "✅" if activo else "⛔"
            st.write(f"{icono} {etiqueta}: **{'SÍ' if activo else 'NO'}**")

        st.divider()
        st.info(
            "Alcance exclusivo para **Actividades de Intervención Inmediata (AII)**. "
            "Los archivos cargados se procesan en memoria y no se almacenan públicamente."
        )

    st.subheader("1. Cargar Excel de ACU del Organismo Proponente")
    archivo_subido = st.file_uploader(
        "Seleccione el archivo Excel (.xlsx o .xls) con los Análisis de Costos Unitarios del proyecto AII",
        type=["xlsx", "xls"],
        help="Admite reportes ACU en formato S10/Llamkasun Perú o tablas estructuradas.",
    )

    if archivo_subido is not None:
        col_info, col_btn = st.columns([3, 1])
        with col_info:
            st.write(f"**Archivo seleccionado:** `{archivo_subido.name}` ({archivo_subido.size / 1024:.1f} KB)")
        with col_btn:
            ejecutar_btn = st.button("🔍 Ejecutar Revisión", type="primary", use_container_width=True)

        if ejecutar_btn:
            with st.spinner("Analizando partidas y comparando recursos contra la Base Oficial AII..."):
                try:
                    contenido = archivo_subido.getvalue()
                    resultado = ejecutar_revision(
                        archivo_proponente=contenido,
                        nombre_archivo=archivo_subido.name,
                        guardar_en_outputs=False,
                    )
                    st.session_state["resultado_acu"] = resultado
                    st.session_state["archivo_evaluado"] = archivo_subido.name
                except Exception as exc:
                    st.error(f"Error al procesar el archivo: {exc}")
                    st.stop()

    resultado = st.session_state.get("resultado_acu")
    if resultado is not None:
        resumen = resultado["resumen"]
        advertencias = resultado.get("advertencias", [])

        if advertencias:
            for adv in advertencias:
                st.warning(adv)

        st.divider()
        st.subheader("2. Resultados de la Revisión")

        c1, c2, c3, c4, c5, c6 = st.columns(6)
        c1.metric("Partidas Evaluadas", resumen["total_partidas_evaluadas"])
        c2.metric("Conformes", resumen["partidas_conformes"])
        c3.metric("Observadas", resumen["partidas_observadas"])
        c4.metric("No Encontradas", resumen["partidas_no_encontradas"])
        c5.metric("Conformidad", f"{resumen['porcentaje_conformidad']}%")
        c6.metric("Observaciones", resumen["total_observaciones"])

        st.download_button(
            label="📥 Descargar REPORTE_VERIFICACION_ACU.xlsx",
            data=resultado["reporte_bytes"],
            file_name="REPORTE_VERIFICACION_ACU.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        tab_part, tab_obs, tab_rec, tab_meta = st.tabs(
            [
                "📊 Resultado por Partida",
                "⚠️ Observaciones Detalladas",
                "🔎 Comparativo de Recursos",
                "⚙️ Resumen Técnico",
            ]
        )

        with tab_part:
            df_part = pd.DataFrame(resultado["resultados_partidas"])
            if df_part.empty:
                st.info("No se identificaron partidas en el archivo cargado.")
            else:
                estados = ["Todos"] + sorted(df_part["ESTADO"].unique().tolist())
                filtro_est = st.selectbox("Filtrar por estado:", estados, key="filtro_estado_part")
                df_mostrar = (
                    df_part if filtro_est == "Todos" else df_part[df_part["ESTADO"] == filtro_est]
                )
                st.dataframe(df_mostrar, use_container_width=True, hide_index=True)

        with tab_obs:
            df_obs = pd.DataFrame(resultado["observaciones"])
            if df_obs.empty:
                st.success("No se detectaron observaciones técnicas. Todas las partidas evaluadas son conformes.")
            else:
                col_f1, col_f2 = st.columns(2)
                with col_f1:
                    sevs = ["Todas"] + sorted(df_obs["SEVERIDAD"].unique().tolist())
                    f_sev = st.selectbox("Filtrar por severidad:", sevs, key="filtro_sev")
                with col_f2:
                    cats = ["Todas"] + sorted(df_obs["CATEGORIA"].unique().tolist())
                    f_cat = st.selectbox("Filtrar por categoría:", cats, key="filtro_cat")

                df_obs_f = df_obs.copy()
                if f_sev != "Todas":
                    df_obs_f = df_obs_f[df_obs_f["SEVERIDAD"] == f_sev]
                if f_cat != "Todas":
                    df_obs_f = df_obs_f[df_obs_f["CATEGORIA"] == f_cat]
                st.dataframe(df_obs_f, use_container_width=True, hide_index=True)

        with tab_rec:
            df_comp = pd.DataFrame(resultado["comparativo_recursos"])
            if df_comp.empty:
                st.info("No hay comparativo de recursos disponible.")
            else:
                col_r1, col_r2 = st.columns(2)
                with col_r1:
                    partidas_lista = ["Todas"] + sorted(
                        df_comp["NOMBRE_PARTIDA"].unique().tolist()
                    )
                    f_part_rec = st.selectbox("Filtrar por partida:", partidas_lista, key="filtro_part_rec")
                with col_r2:
                    solo_obs_rec = st.checkbox("Mostrar solo recursos observados / faltantes / adicionales")

                df_comp_f = df_comp.copy()
                if f_part_rec != "Todas":
                    df_comp_f = df_comp_f[df_comp_f["NOMBRE_PARTIDA"] == f_part_rec]
                if solo_obs_rec:
                    df_comp_f = df_comp_f[df_comp_f["ESTADO_RECURSO"] != "CONFORME"]
                st.dataframe(df_comp_f, use_container_width=True, hide_index=True)

        with tab_meta:
            st.json(resumen)


if __name__ == "__main__":
    main()
