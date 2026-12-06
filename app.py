"""
Aplicación web Streamlit para la revisión de Análisis de Costos Unitarios (ACU)
de Actividades de Intervención Inmediata (AII) — Programa Llamkasun Perú / MTPE.
"""

from __future__ import annotations

import base64
from pathlib import Path

import pandas as pd
import streamlit as st

from lector_excel import cargar_base_oficial, leer_acu_proponente
from motor_revision import ejecutar_revision


st.set_page_config(
    page_title="Revisión ACU - AII | Llamkasun Perú - MTPE",
    page_icon="🏛️",
    layout="wide",
    initial_sidebar_state="expanded",
)


def _cargar_logo_base64(nombre_archivo: str) -> str | None:
    ruta = Path(__file__).resolve().parent / "assets" / nombre_archivo
    if not ruta.is_file():
        return None
    return base64.b64encode(ruta.read_bytes()).decode("ascii")


def _renderizar_estilos_y_cabecera() -> None:
    logo_mtpe = _cargar_logo_base64("logo_mtpe.png")
    logo_llamkasun = _cargar_logo_base64("logo_llamkasun.png")

    st.markdown(
        """
        <style>
            .block-container {
                padding-top: 1.2rem !important;
                padding-bottom: 2rem !important;
                max-width: 1240px;
            }
            .cabecera-institucional {
                background: #ffffff;
                border: 1px solid #cbd5e1;
                border-top: 5px solid #b91c1c;
                border-radius: 10px;
                padding: 1.15rem 1.8rem 1.05rem 1.8rem;
                margin-bottom: 1rem;
                box-shadow: 0 4px 14px rgba(0, 0, 0, 0.18);
                text-align: center;
            }
            .logos-fila {
                display: flex;
                justify-content: center;
                align-items: center;
                gap: 2.8rem;
                flex-wrap: wrap;
                margin: 0 0 0.75rem 0;
            }
            .logos-fila img {
                height: 76px;
                width: auto;
                max-width: 100%;
                object-fit: contain;
            }
            .cabecera-institucional h1.titulo-institucional {
                color: #0f2942 !important;
                font-size: 1.72rem !important;
                font-weight: 800 !important;
                letter-spacing: 0.01em;
                line-height: 1.22 !important;
                margin: 0 auto 0.45rem auto !important;
                padding: 0 !important;
                max-width: 960px;
            }
            .cabecera-institucional p.subtitulo-programa {
                color: #991b1b !important;
                font-size: 1.05rem !important;
                font-weight: 800 !important;
                letter-spacing: 0.04em;
                margin: 0 0 0.12rem 0 !important;
                padding: 0 !important;
            }
            .cabecera-institucional p.subtitulo-ministerio {
                color: #334155 !important;
                font-size: 0.96rem !important;
                font-weight: 600 !important;
                margin: 0 0 0.5rem 0 !important;
                padding: 0 !important;
            }
            .cabecera-institucional p.descripcion-institucional {
                color: #64748b !important;
                font-size: 0.85rem !important;
                font-weight: 400 !important;
                line-height: 1.4 !important;
                max-width: 780px;
                margin: 0 auto !important;
                padding: 0 !important;
            }
            .divisor-sutil {
                height: 1px;
                background: linear-gradient(90deg, transparent, rgba(148, 163, 184, 0.45) 20%, rgba(148, 163, 184, 0.45) 80%, transparent);
                margin: 0.2rem 0 1.1rem 0;
                border: none;
            }
            .seccion-titulo {
                color: var(--text-color, #ffffff) !important;
                font-size: 1.15rem;
                font-weight: 700;
                letter-spacing: 0.02em;
                margin: 0.25rem 0 0.85rem 0;
                padding-left: 0.7rem;
                border-left: 4px solid #dc2626;
            }
            .regla-item {
                display: flex;
                justify-content: space-between;
                align-items: center;
                padding: 0.34rem 0.6rem;
                margin-bottom: 0.3rem;
                background-color: rgba(148, 163, 184, 0.12);
                border: 1px solid rgba(148, 163, 184, 0.24);
                border-radius: 6px;
                font-size: 0.85rem;
                color: var(--text-color, #f8fafc);
            }
            @media (max-width: 768px) {
                .cabecera-institucional {
                    padding: 0.95rem 0.9rem;
                }
                .logos-fila {
                    gap: 1.2rem;
                    margin-bottom: 0.65rem;
                }
                .logos-fila img {
                    height: 52px;
                }
                .cabecera-institucional h1.titulo-institucional {
                    font-size: 1.18rem !important;
                }
                .cabecera-institucional p.subtitulo-programa {
                    font-size: 0.92rem !important;
                }
                .cabecera-institucional p.subtitulo-ministerio {
                    font-size: 0.86rem !important;
                }
                .cabecera-institucional p.descripcion-institucional {
                    font-size: 0.8rem !important;
                }
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    imgs_html = []
    if logo_mtpe:
        imgs_html.append(
            f'<img src="data:image/png;base64,{logo_mtpe}" alt="Ministerio de Trabajo y Promoción del Empleo" />'
        )
    if logo_llamkasun:
        imgs_html.append(
            f'<img src="data:image/png;base64,{logo_llamkasun}" alt="Programa Llamkasun Perú" />'
        )

    logos_bloque = f'<div class="logos-fila">{"".join(imgs_html)}</div>' if imgs_html else ""

    st.markdown(
        f"""
        <div class="cabecera-institucional">
            {logos_bloque}
            <h1 class="titulo-institucional">
                REVISIÓN DE LOS COSTOS UNITARIOS DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA
            </h1>
            <p class="subtitulo-programa">PROGRAMA LLAMKASUN PERÚ</p>
            <p class="subtitulo-ministerio">Ministerio de Trabajo y Promoción del Empleo</p>
            <p class="descripcion-institucional">
                Plataforma de verificación automatizada de los Análisis de Costos Unitarios (ACU)
                presentados por los Organismos Proponentes, en comparación con la Base Oficial del Programa.
            </p>
        </div>
        <hr class="divisor-sutil" />
        """,
        unsafe_allow_html=True,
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


@st.dialog("Acerca del Sistema")
def mostrar_acerca_del_sistema() -> None:
    st.markdown(
        "**REVISIÓN DE LOS COSTOS UNITARIOS DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA**\n\n"
        "Programa Llamkasun Perú · Versión 1.0.0\n\n"
        "**Elaborado por:**\n"
        "Unidad Funcional de Gestión de Intervenciones\n"
        "Ministerio de Trabajo y Promoción del Empleo"
    )
    st.divider()
    st.markdown(
        "**DESARROLLO Y SOPORTE DEL SISTEMA**\n\n"
        "Ing. Fernando Ramos Alvarado\n\n"
        "**Soporte y actualizaciones**\n"
        "Para reportar errores, realizar consultas o solicitar actualizaciones:\n"
        "[framos@llamkasunperu.gob.pe](mailto:framos@llamkasunperu.gob.pe)\n\n"
        "© Programa Llamkasun Perú · Todos los derechos reservados."
    )
    if st.button("Aceptar", type="primary", use_container_width=True):
        st.rerun()


def main() -> None:
    _renderizar_estilos_y_cabecera()

    try:
        info_base = obtener_info_base()
    except Exception as exc:
        st.error(f"No se pudo cargar la Base Oficial AII: {exc}")
        st.stop()

    with st.sidebar:
        st.header("Base Oficial AII")
        st.success(f"Base Oficial v{info_base['version']} activa")
        st.markdown(
            f"""
            - **Partidas oficiales:** `{info_base['total_partidas']}`
            - **Recursos catalogados:** `{info_base['total_recursos']}`
            - **Relaciones ACU:** `{info_base['total_relaciones']}`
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
            estado_txt = "✅ SÍ" if activo else "⛔ NO"
            st.markdown(
                f'<div class="regla-item"><span>{etiqueta}</span><strong>{estado_txt}</strong></div>',
                unsafe_allow_html=True,
            )

        st.divider()
        st.info(
            "Alcance exclusivo para **Actividades de Intervención Inmediata (AII)**. "
            "Los archivos cargados se procesan en memoria y no se almacenan públicamente."
        )

    st.markdown(
        '<div class="seccion-titulo">1. CARGA DEL ARCHIVO ACU DEL ORGANISMO PROPONENTE</div>',
        unsafe_allow_html=True,
    )
    with st.container(border=True):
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

        st.caption(
            f"Archivo seleccionado: **`{archivo_subido.name}`** ({archivo_subido.size / 1024:.1f} KB)"
        )

    if lectura_previa is not None:
        st.divider()
        st.markdown(
            '<div class="seccion-titulo">2. VALIDACIÓN DE LECTURA (VISTA PREVIA)</div>',
            unsafe_allow_html=True,
        )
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
        st.markdown(
            '<div class="seccion-titulo">3. RESULTADOS DE LA REVISIÓN</div>',
            unsafe_allow_html=True,
        )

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

    st.divider()
    _, col_acerca, _ = st.columns([2, 1.5, 2])
    with col_acerca:
        if st.button("ℹ️ ACERCA DEL SISTEMA", use_container_width=True):
            mostrar_acerca_del_sistema()


if __name__ == "__main__":
    main()
