"""
Aplicación web Streamlit para la revisión de Análisis de Costos Unitarios (ACU)
de Actividades de Intervención Inmediata (AII) — verificar_ACU.
"""

from __future__ import annotations

import pandas as pd
import streamlit as st

from lector_excel import cargar_base_oficial, leer_acu_proponente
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


def _mostrar_diagnostico_lectura(
    diagnostico_hojas: list[dict],
    advertencias: list[str],
    patrones_buscados: list[str] | None = None,
    descartes_partidas: list[str] | None = None,
) -> None:
    for adv in advertencias:
        st.error(adv)

    with st.expander("🔍 Diagnóstico detallado de hojas examinadas", expanded=True):
        if patrones_buscados:
            st.markdown("**Patrones buscados por el lector:**")
            for p in patrones_buscados:
                st.write(f"- {p}")

        if descartes_partidas:
            st.markdown("**Posibles partidas descartadas y motivo:**")
            for d in descartes_partidas:
                st.warning(d)

        for hoja_info in diagnostico_hojas:
            st.divider()
            st.markdown(
                f"### Hoja: `{hoja_info['hoja']}`\n"
                f"- **Filas totales:** `{hoja_info['filas_totales']}` | "
                f"**Columnas totales:** `{hoja_info.get('columnas_totales', 0)}` | "
                f"**Filas con datos:** `{hoja_info['filas_con_datos']}`\n"
                f"- **Celdas combinadas:** `{hoja_info['celdas_combinadas']}` "
                f"{('(' + ', '.join(hoja_info.get('detalle_combinadas', [])[:10]) + ')') if hoja_info.get('detalle_combinadas') else ''}\n"
                f"- **Filas ocultas:** `{hoja_info.get('filas_ocultas', [])}` | "
                f"**Columnas ocultas:** `{hoja_info.get('columnas_ocultas', [])}`"
            )

            col_d1, col_d2 = st.columns(2)
            with col_d1:
                st.markdown("**Coordenadas de posibles códigos / partidas:**")
                st.code(
                    "\n".join(hoja_info.get("coords_codigos", [])) or "(Ninguno detectado)",
                    language="text",
                )
                st.markdown("**Coordenadas de posibles unidades:**")
                st.code(
                    "\n".join(hoja_info.get("coords_unidad", [])) or "(Ninguna detectada)",
                    language="text",
                )
            with col_d2:
                st.markdown("**Coordenadas de posibles rendimientos:**")
                st.code(
                    "\n".join(hoja_info.get("coords_rendimiento", [])) or "(Ninguno detectado)",
                    language="text",
                )
                st.markdown("**Posibles encabezados de recursos:**")
                st.code(
                    "\n".join(hoja_info.get("posibles_headers_recursos", [])) or "(Ninguno detectado)",
                    language="text",
                )

            if hoja_info.get("formulas_muestra"):
                st.markdown("**Fórmulas detectadas (primeras 50 filas):**")
                st.code("\n".join(hoja_info["formulas_muestra"]), language="text")

            primeras = hoja_info.get("primeras_50_filas", [])
            st.markdown("**Contenido de las primeras 50 filas (con coordenadas):**")
            if primeras:
                st.code("\n".join(primeras), language="text")
            else:
                st.caption("Hoja vacía o sin texto legible.")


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

    st.subheader("1. Cargar Excel Original de ACU del Organismo Proponente")
    archivo_subido = st.file_uploader(
        "Seleccione el archivo original de Análisis de Costos Unitarios presentado por el Organismo Proponente",
        type=["xlsx", "xls"],
        help="No cargue un reporte REPORTE_VERIFICACION_ACU.xlsx generado previamente; cargue el Excel original de ACU del proyecto AII.",
    )

    lectura_previa = None
    if archivo_subido is not None:
        contenido = archivo_subido.getvalue()
        clave_archivo = f"{archivo_subido.name}:{len(contenido)}"
        if st.session_state.get("clave_archivo_leido") != clave_archivo:
            st.session_state.pop("resultado_acu", None)
            with st.spinner("Leyendo estructura del archivo Excel..."):
                try:
                    lectura_previa = leer_acu_proponente(
                        contenido,
                        nombre_archivo=archivo_subido.name,
                        config=info_base["config"],
                    )
                    st.session_state["lectura_previa"] = lectura_previa
                    st.session_state["clave_archivo_leido"] = clave_archivo
                except Exception as exc:
                    st.error(f"Error al leer el archivo Excel: {exc}")
                    st.stop()
        else:
            lectura_previa = st.session_state.get("lectura_previa")

        st.write(
            f"**Archivo seleccionado:** `{archivo_subido.name}` ({archivo_subido.size / 1024:.1f} KB)"
        )

    if lectura_previa is not None:
        st.divider()
        st.subheader("2. Validación de Lectura (Vista Previa)")
        tipo_archivo = lectura_previa.get("tipo_archivo", "NO_RECONOCIDO")
        partidas_detectadas = lectura_previa["partidas"]
        total_rec_detectados = sum(len(p.get("recursos", [])) for p in partidas_detectadas)

        if tipo_archivo == "REPORTE_VERIFICACION":
            st.error(
                "El archivo cargado corresponde a un reporte de verificación y no a un archivo original de ACU. "
                "Seleccione el Excel presentado por el Organismo Proponente."
            )
            st.button("🔍 EJECUTAR REVISIÓN", type="primary", disabled=True, use_container_width=False)
        elif not partidas_detectadas or total_rec_detectados == 0:
            _mostrar_diagnostico_lectura(
                lectura_previa.get("diagnostico_hojas", []),
                lectura_previa.get("advertencias", []),
                patrones_buscados=lectura_previa.get("patrones_buscados", []),
                descartes_partidas=lectura_previa.get("descartes_partidas", []),
            )
            st.warning(
                "No es posible ejecutar la comparación mientras no se identifiquen partidas y recursos válidos en el archivo."
            )
            st.button("🔍 EJECUTAR REVISIÓN", type="primary", disabled=True, use_container_width=False)
        else:
            col_m1, col_m2, col_m3, col_btn = st.columns([1, 1, 1.4, 1.3])
            col_m1.metric("Partidas Identificadas", len(partidas_detectadas))
            col_m2.metric("Recursos Extraídos", total_rec_detectados)
            col_m3.metric("Formato Detectado", lectura_previa["formato_detectado"])
            with col_btn:
                st.write("")
                ejecutar_btn = st.button(
                    "🔍 EJECUTAR REVISIÓN", type="primary", use_container_width=True
                )

            with st.expander("👁️ Vista previa de las primeras partidas identificadas", expanded=True):
                df_prev = pd.DataFrame(lectura_previa.get("vista_previa", []))
                st.dataframe(df_prev, use_container_width=True, hide_index=True)

            if ejecutar_btn:
                with st.spinner("Comparando partidas y recursos contra la Base Oficial AII..."):
                    try:
                        resultado = ejecutar_revision(
                            archivo_proponente=archivo_subido.getvalue(),
                            nombre_archivo=archivo_subido.name,
                            guardar_en_outputs=False,
                        )
                        st.session_state["resultado_acu"] = resultado
                    except Exception as exc:
                        st.error(f"Error al procesar el archivo: {exc}")
                        st.stop()

    resultado = st.session_state.get("resultado_acu")
    if resultado is not None:
        if not resultado.get("lectura_exitosa", False):
            st.error("La revisión no pudo completarse porque no se identificaron partidas ACU.")
            _mostrar_diagnostico_lectura(
                resultado.get("diagnostico_hojas", []),
                resultado.get("advertencias", []),
            )
            st.stop()

        resumen = resultado["resumen"]
        st.divider()
        st.subheader("3. Resultados de la Revisión")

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

        tab_part, tab_rec, tab_obs, tab_meta = st.tabs(
            [
                "📊 RESUMEN (Partidas)",
                "🔎 COMPARACION_VISUAL (Recursos)",
                "⚠️ DIFERENCIAS",
                "⚙️ Resumen Técnico",
            ]
        )

        with tab_part:
            df_part = pd.DataFrame(resultado["resultados_partidas"])
            estados = ["Todos"] + sorted(df_part["ESTADO"].unique().tolist())
            filtro_est = st.selectbox("Filtrar por estado:", estados, key="filtro_estado_part")
            df_mostrar = (
                df_part if filtro_est == "Todos" else df_part[df_part["ESTADO"] == filtro_est]
            )
            st.dataframe(df_mostrar, use_container_width=True, hide_index=True)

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
                    f_part_rec = st.selectbox(
                        "Filtrar por partida:", partidas_lista, key="filtro_part_rec"
                    )
                with col_r2:
                    solo_obs_rec = st.checkbox(
                        "Mostrar solo recursos observados / faltantes / adicionales"
                    )

                df_comp_f = df_comp.copy()
                if f_part_rec != "Todas":
                    df_comp_f = df_comp_f[df_comp_f["NOMBRE_PARTIDA"] == f_part_rec]
                if solo_obs_rec:
                    df_comp_f = df_comp_f[df_comp_f["ESTADO_RECURSO"] != "CONFORME"]
                st.dataframe(df_comp_f, use_container_width=True, hide_index=True)

        with tab_obs:
            df_obs = pd.DataFrame(resultado["observaciones"])
            if df_obs.empty:
                st.success(
                    "No se detectaron observaciones técnicas. Todas las partidas evaluadas son conformes."
                )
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

        with tab_meta:
            st.json(resumen)


if __name__ == "__main__":
    main()
