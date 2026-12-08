"""
Aplicación web Streamlit para la revisión de Análisis de Costos Unitarios (ACU)
de Actividades de Intervención Inmediata (AII) — Programa Llamkasun Perú / MTPE.
"""

from __future__ import annotations

import base64
import html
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


def _formatear_tamano(tamano_bytes: int) -> str:
    if tamano_bytes < 1024:
        return f"{tamano_bytes} B"
    kb = tamano_bytes / 1024
    if kb < 1024:
        return f"{kb:.1f} KB"
    return f"{kb / 1024:.2f} MB"


def _estilizar_estado_partida(val: object) -> str:
    texto = str(val).strip().upper()
    if texto == "CONFORME":
        return "background-color: #dcfce7; color: #166534; font-weight: 700;"
    if texto == "OBSERVADO":
        return "background-color: #ffedd5; color: #9a3412; font-weight: 700;"
    if texto == "NO ENCONTRADO":
        return "background-color: #fee2e2; color: #991b1b; font-weight: 700;"
    return ""


def _estilizar_estado_recurso(val: object) -> str:
    texto = str(val).strip().upper()
    if texto == "CONFORME":
        return "background-color: #dcfce7; color: #166534; font-weight: 700;"
    if any(k in texto for k in ("OBSERVADO", "DIFERENCIA", "CAMBIO")):
        return "background-color: #ffedd5; color: #9a3412; font-weight: 700;"
    if any(k in texto for k in ("FALTANTE", "ADICIONAL", "NO ENCONTRADO")):
        return "background-color: #fee2e2; color: #991b1b; font-weight: 700;"
    return ""


def _estilizar_severidad(val: object) -> str:
    texto = str(val).strip().upper()
    if texto == "ALTA":
        return "background-color: #fee2e2; color: #991b1b; font-weight: 700;"
    if texto == "MEDIA":
        return "background-color: #ffedd5; color: #9a3412; font-weight: 700;"
    if texto == "BAJA":
        return "background-color: #e0f2fe; color: #075985; font-weight: 700;"
    return ""


@st.dialog("Acerca del Sistema", width="large")
def mostrar_acerca_del_sistema(info_base: dict | None = None) -> None:
    st.markdown(
        """
        <div style="border-left: 4px solid #b91c1c; padding: 0.25rem 0 0.25rem 0.85rem; margin-bottom: 0.9rem;">
            <div style="color: #0f2942; font-size: 1.05rem; font-weight: 800;">
                REVISIÓN DE LOS COSTOS UNITARIOS DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA
            </div>
            <div style="color: #991b1b; font-size: 0.88rem; font-weight: 700;">
                Programa Llamkasun Perú · Versión 1.0.0
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(
        "**Elaborado por:**\n"
        "Unidad Funcional de Gestión de Intervenciones\n"
        "Ministerio de Trabajo y Promoción del Empleo\n\n"
        "**Alcance y privacidad:**\n"
        "- Alcance exclusivo para **Actividades de Intervención Inmediata (AII)**.\n"
        "- Los archivos cargados (`.xlsx` y `.xls`) se procesan íntegramente en memoria y no se almacenan públicamente.\n"
        "- No modifica el archivo original del proyecto ni la Base Oficial.\n\n"
        "**Estructura del reporte generado (`REPORTE_VERIFICACION_ACU.xlsx`):**\n"
        "1. **`RESUMEN`**: Estado general por partida (`CONFORME`, `OBSERVADO`, `NO ENCONTRADO`) y total de observaciones.\n"
        "2. **`COMPARACION_VISUAL`**: Comparativo detallado de recursos del proyecto frente a la Base Oficial.\n"
        "3. **`DIFERENCIAS`**: Listado consolidado de observaciones técnicas con severidad y valores comparados."
    )
    if info_base is not None:
        st.divider()
        c1, c2, c3 = st.columns(3)
        c1.metric("Versión Base Oficial", f"v{info_base['version']}")
        c2.metric("Partidas Oficiales", info_base["total_partidas"])
        c3.metric("Recursos Catalogados", info_base["total_recursos"])
    st.divider()
    st.markdown(
        "**DESARROLLO Y SOPORTE DEL SISTEMA**\n\n"
        "Ing. Fernando Ramos Alvarado\n\n"
        "**Soporte y actualizaciones**\n"
        "Para reportar errores, realizar consultas o solicitar actualizaciones:\n"
        "[framos@llamkasunperu.gob.pe](mailto:framos@llamkasunperu.gob.pe)\n\n"
        "© Programa Llamkasun Perú · Todos los derechos reservados."
    )
    if st.button("Aceptar", type="primary", use_container_width=True, key="btn_cerrar_acerca"):
        st.rerun()


def _renderizar_estilos_y_cabecera() -> None:
    logo_mtpe = _cargar_logo_base64("logo_mtpe.png")
    logo_llamkasun = _cargar_logo_base64("logo_llamkasun.png")

    st.markdown(
        """
        <style>
            /* Contenedor principal y fondo institucional */
            .stApp {
                background-color: #f4f6f9;
            }
            .block-container {
                padding-top: 2.6rem !important;
                padding-bottom: 2.2rem !important;
                max-width: 1280px;
            }

            /* Cabecera institucional compacta */
            .cabecera-institucional {
                background: #ffffff;
                border: 1px solid #dbe2ea;
                border-top: 4px solid #b91c1c;
                border-radius: 10px;
                padding: 0.9rem 1.5rem;
                margin-bottom: 1rem;
                box-shadow: 0 2px 10px rgba(15, 41, 66, 0.06);
            }
            .cabecera-grid {
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 1.25rem;
            }
            .cabecera-logo-box {
                flex: 0 0 auto;
                display: flex;
                align-items: center;
                justify-content: center;
            }
            .cabecera-logo-box img {
                height: 58px;
                width: auto;
                max-width: 190px;
                object-fit: contain;
            }
            .cabecera-centro {
                flex: 1 1 auto;
                text-align: center;
                padding: 0 0.5rem;
            }
            .cabecera-badge {
                display: inline-block;
                background: #fef2f2;
                color: #991b1b;
                border: 1px solid #fecaca;
                font-size: 0.74rem;
                font-weight: 800;
                letter-spacing: 0.06em;
                text-transform: uppercase;
                padding: 0.16rem 0.65rem;
                border-radius: 999px;
                margin-bottom: 0.35rem;
            }
            .cabecera-institucional h1.titulo-institucional {
                color: #0f2942 !important;
                font-size: 1.38rem !important;
                font-weight: 800 !important;
                letter-spacing: 0.01em;
                line-height: 1.22 !important;
                margin: 0 auto 0.25rem auto !important;
                padding: 0 !important;
            }
            .cabecera-institucional p.subtitulo-ministerio {
                color: #334155 !important;
                font-size: 0.86rem !important;
                font-weight: 600 !important;
                margin: 0 0 0.2rem 0 !important;
                padding: 0 !important;
            }
            .cabecera-institucional p.descripcion-institucional {
                color: #64748b !important;
                font-size: 0.81rem !important;
                font-weight: 400 !important;
                line-height: 1.35 !important;
                max-width: 760px;
                margin: 0 auto !important;
                padding: 0 !important;
            }

            /* Títulos de sección */
            .seccion-titulo {
                color: #0f2942 !important;
                font-size: 1.05rem;
                font-weight: 800;
                letter-spacing: 0.02em;
                margin: 0.25rem 0 0.75rem 0;
                padding: 0.25rem 0 0.25rem 0.75rem;
                border-left: 4px solid #b91c1c;
            }

            /* Panel lateral */
            section[data-testid="stSidebar"] {
                background-color: #ffffff;
                border-right: 1px solid #e2e8f0;
            }
            .sidebar-estado-card {
                background: linear-gradient(135deg, #0f2942 0%, #173b5e 100%);
                color: #ffffff;
                border-radius: 8px;
                padding: 0.75rem 0.9rem;
                margin-bottom: 0.75rem;
            }
            .sidebar-estado-top {
                display: flex;
                justify-content: space-between;
                align-items: center;
                margin-bottom: 0.25rem;
            }
            .sidebar-estado-titulo {
                font-size: 0.82rem;
                font-weight: 700;
                letter-spacing: 0.04em;
                text-transform: uppercase;
                color: #cbd5e1;
            }
            .badge-activo {
                background: #16a34a;
                color: #ffffff;
                font-size: 0.72rem;
                font-weight: 700;
                padding: 0.12rem 0.5rem;
                border-radius: 999px;
            }
            .sidebar-version-txt {
                font-size: 1.05rem;
                font-weight: 800;
                color: #ffffff;
            }
            .sidebar-fecha-txt {
                font-size: 0.75rem;
                color: #cbd5e1;
                margin-top: 0.15rem;
            }
            .sidebar-stats-grid {
                display: grid;
                grid-template-columns: repeat(3, 1fr);
                gap: 0.45rem;
                margin-bottom: 0.8rem;
            }
            .sidebar-stat-box {
                background: #f8fafc;
                border: 1px solid #e2e8f0;
                border-radius: 8px;
                padding: 0.5rem 0.35rem;
                text-align: center;
            }
            .sidebar-stat-val {
                color: #0f2942;
                font-size: 1.02rem;
                font-weight: 800;
                line-height: 1.15;
            }
            .sidebar-stat-lbl {
                color: #64748b;
                font-size: 0.68rem;
                font-weight: 600;
                margin-top: 0.15rem;
                line-height: 1.15;
            }
            .regla-item {
                display: flex;
                justify-content: space-between;
                align-items: center;
                padding: 0.34rem 0.6rem;
                margin-bottom: 0.32rem;
                background-color: #f8fafc;
                border: 1px solid #e2e8f0;
                border-radius: 6px;
                font-size: 0.82rem;
                color: #1e293b;
            }
            .regla-pill-si {
                background: #dcfce7;
                color: #166534;
                font-size: 0.72rem;
                font-weight: 700;
                padding: 0.1rem 0.45rem;
                border-radius: 999px;
            }
            .regla-pill-no {
                background: #f1f5f9;
                color: #64748b;
                font-size: 0.72rem;
                font-weight: 700;
                padding: 0.1rem 0.45rem;
                border-radius: 999px;
            }

            /* Zona de carga de archivo */
            .upload-intro {
                display: flex;
                align-items: center;
                gap: 0.85rem;
                padding: 0.65rem 0.9rem;
                background: #f8fafc;
                border: 1px dashed #94a3b8;
                border-radius: 8px;
                margin-bottom: 0.75rem;
            }
            .upload-intro-titulo {
                color: #0f2942;
                font-size: 0.92rem;
                font-weight: 700;
                margin: 0;
            }
            .upload-intro-sub {
                color: #475569;
                font-size: 0.8rem;
                margin: 0.12rem 0 0 0;
            }
            .archivo-cargado-card {
                display: flex;
                align-items: center;
                justify-content: space-between;
                flex-wrap: wrap;
                gap: 0.75rem;
                background: #ffffff;
                border: 1px solid #cbd5e1;
                border-left: 4px solid #15803d;
                border-radius: 8px;
                padding: 0.65rem 1rem;
                margin-top: 0.6rem;
                box-shadow: 0 1px 4px rgba(15, 41, 66, 0.04);
            }
            .archivo-cargado-izq {
                display: flex;
                align-items: center;
                gap: 0.7rem;
            }
            .archivo-cargado-nombre {
                color: #0f2942;
                font-size: 0.92rem;
                font-weight: 700;
            }
            .archivo-cargado-meta {
                color: #64748b;
                font-size: 0.78rem;
            }
            .archivo-cargado-badge {
                background: #dcfce7;
                color: #166534;
                font-size: 0.75rem;
                font-weight: 700;
                padding: 0.2rem 0.6rem;
                border-radius: 999px;
            }

            /* Tarjetas KPI de resultados */
            .kpi-grid {
                display: grid;
                grid-template-columns: repeat(5, minmax(0, 1fr));
                gap: 0.75rem;
                margin: 0.4rem 0 1rem 0;
            }
            .kpi-card {
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-top: 4px solid #0f2942;
                border-radius: 9px;
                padding: 0.8rem 0.95rem;
                box-shadow: 0 1px 6px rgba(15, 41, 66, 0.05);
            }
            .kpi-card.kpi-verde { border-top-color: #15803d; }
            .kpi-card.kpi-naranja { border-top-color: #d97706; }
            .kpi-card.kpi-rojo { border-top-color: #b91c1c; }
            .kpi-card.kpi-azul { border-top-color: #0f2942; }
            .kpi-card.kpi-gris { border-top-color: #475569; }
            .kpi-label {
                color: #64748b;
                font-size: 0.75rem;
                font-weight: 700;
                text-transform: uppercase;
                letter-spacing: 0.03em;
                margin-bottom: 0.25rem;
            }
            .kpi-valor {
                color: #0f2942;
                font-size: 1.55rem;
                font-weight: 800;
                line-height: 1.1;
            }
            .kpi-card.kpi-verde .kpi-valor { color: #15803d; }
            .kpi-card.kpi-naranja .kpi-valor { color: #c2410c; }
            .kpi-card.kpi-rojo .kpi-valor { color: #b91c1c; }
            .kpi-sub {
                color: #64748b;
                font-size: 0.77rem;
                font-weight: 600;
                margin-top: 0.28rem;
            }

            /* Pestañas más legibles */
            button[data-baseweb="tab"] {
                font-weight: 700 !important;
                font-size: 0.88rem !important;
            }

            /* Adaptabilidad a laptops y pantallas medianas/pequeñas */
            @media (max-width: 1024px) {
                .kpi-grid {
                    grid-template-columns: repeat(3, minmax(0, 1fr));
                }
            }
            @media (max-width: 768px) {
                .cabecera-grid {
                    flex-direction: column;
                    gap: 0.6rem;
                }
                .cabecera-logo-box img {
                    height: 46px;
                }
                .cabecera-institucional h1.titulo-institucional {
                    font-size: 1.08rem !important;
                }
                .kpi-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr));
                }
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    logo_mtpe_html = (
        f'<div class="cabecera-logo-box">'
        f'<img src="data:image/png;base64,{logo_mtpe}" alt="Ministerio de Trabajo y Promoción del Empleo" />'
        f"</div>"
        if logo_mtpe
        else ""
    )
    logo_llamkasun_html = (
        f'<div class="cabecera-logo-box">'
        f'<img src="data:image/png;base64,{logo_llamkasun}" alt="Programa Llamkasun Perú" />'
        f"</div>"
        if logo_llamkasun
        else ""
    )

    st.markdown(
        f"""
        <div class="cabecera-institucional">
            <div class="cabecera-grid">
                {logo_mtpe_html}
                <div class="cabecera-centro">
                    <div class="cabecera-badge">PROGRAMA LLAMKASUN PERÚ</div>
                    <h1 class="titulo-institucional">
                        REVISIÓN DE LOS COSTOS UNITARIOS DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA
                    </h1>
                    <p class="subtitulo-ministerio">Ministerio de Trabajo y Promoción del Empleo</p>
                    <p class="descripcion-institucional">
                        Sistema de verificación automatizada de Análisis de Costos Unitarios (ACU)
                        presentados por los Organismos Proponentes frente a la Base Oficial AII.
                    </p>
                </div>
                {logo_llamkasun_html}
            </div>
        </div>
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


def _renderizar_sidebar(info_base: dict) -> None:
    with st.sidebar:
        st.markdown(
            f"""
            <div class="sidebar-estado-card">
                <div class="sidebar-estado-top">
                    <span class="sidebar-estado-titulo">Base Oficial AII</span>
                    <span class="badge-activo">ACTIVA</span>
                </div>
                <div class="sidebar-version-txt">Versión {html.escape(str(info_base['version']))}</div>
                <div class="sidebar-fecha-txt">Actualización: {html.escape(str(info_base['fecha_generacion']))}</div>
            </div>
            <div class="sidebar-stats-grid">
                <div class="sidebar-stat-box">
                    <div class="sidebar-stat-val">{info_base['total_partidas']}</div>
                    <div class="sidebar-stat-lbl">Partidas Oficiales</div>
                </div>
                <div class="sidebar-stat-box">
                    <div class="sidebar-stat-val">{info_base['total_recursos']}</div>
                    <div class="sidebar-stat-lbl">Recursos Catalogados</div>
                </div>
                <div class="sidebar-stat-box">
                    <div class="sidebar-stat-val">{info_base['total_relaciones']}</div>
                    <div class="sidebar-stat-lbl">Relaciones ACU</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.markdown("**Reglas de Comparación (AII)**")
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
            pill_cls = "regla-pill-si" if activo else "regla-pill-no"
            estado_txt = "SÍ" if activo else "NO"
            st.markdown(
                f'<div class="regla-item"><span>{etiqueta}</span><span class="{pill_cls}">{estado_txt}</span></div>',
                unsafe_allow_html=True,
            )

        st.divider()
        st.info(
            "Alcance exclusivo para **Actividades de Intervención Inmediata (AII)**. "
            "Los archivos cargados se procesan en memoria y no se almacenan públicamente."
        )

        if st.button("ℹ️ Acerca del Sistema", use_container_width=True, key="btn_acerca_sidebar"):
            mostrar_acerca_del_sistema(info_base)


def _renderizar_tarjetas_resultados(resumen: dict) -> None:
    total = resumen.get("total_partidas_evaluadas", 0) or 0
    conformes = resumen.get("partidas_conformes", 0) or 0
    observadas = resumen.get("partidas_observadas", 0) or 0
    no_encontradas = resumen.get("partidas_no_encontradas", 0) or 0
    pct_conf = resumen.get("porcentaje_conformidad", 0.0)
    total_obs = resumen.get("total_observaciones", 0) or 0

    pct_obs = round((observadas / total) * 100, 1) if total > 0 else 0.0
    pct_no_enc = round((no_encontradas / total) * 100, 1) if total > 0 else 0.0

    obs_alta = resumen.get("obs_alta", 0)
    obs_media = resumen.get("obs_media", 0)
    obs_baja = resumen.get("obs_baja", 0)

    st.markdown(
        f"""
        <div class="kpi-grid">
            <div class="kpi-card kpi-azul">
                <div class="kpi-label">Partidas Revisadas</div>
                <div class="kpi-valor">{total}</div>
                <div class="kpi-sub">Total evaluado</div>
            </div>
            <div class="kpi-card kpi-verde">
                <div class="kpi-label">Conformes</div>
                <div class="kpi-valor">{conformes}</div>
                <div class="kpi-sub">{pct_conf}% de cumplimiento</div>
            </div>
            <div class="kpi-card kpi-naranja">
                <div class="kpi-label">Observadas</div>
                <div class="kpi-valor">{observadas}</div>
                <div class="kpi-sub">{pct_obs}% del total</div>
            </div>
            <div class="kpi-card kpi-rojo">
                <div class="kpi-label">No Encontradas</div>
                <div class="kpi-valor">{no_encontradas}</div>
                <div class="kpi-sub">{pct_no_enc}% del total</div>
            </div>
            <div class="kpi-card kpi-gris">
                <div class="kpi-label">Observaciones</div>
                <div class="kpi-valor">{total_obs}</div>
                <div class="kpi-sub">Alta: {obs_alta} · Media: {obs_media} · Baja: {obs_baja}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def main() -> None:
    _renderizar_estilos_y_cabecera()

    try:
        info_base = obtener_info_base()
    except Exception as exc:
        st.error(f"No se pudo cargar la Base Oficial AII: {exc}")
        st.stop()

    _renderizar_sidebar(info_base)

    st.markdown(
        '<div class="seccion-titulo">1. CARGA DEL ARCHIVO ACU DEL ORGANISMO PROPONENTE</div>',
        unsafe_allow_html=True,
    )
    with st.container(border=True):
        st.markdown(
            """
            <div class="upload-intro">
                <svg width="34" height="34" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                    <rect x="3" y="2" width="18" height="20" rx="2.5" fill="#15803d"/>
                    <path d="M8 8L12 12M12 12L16 16M16 8L12 12M12 12L8 16" stroke="#ffffff" stroke-width="2" stroke-linecap="round"/>
                </svg>
                <div>
                    <p class="upload-intro-titulo">Seleccione el archivo Excel de Análisis de Costos Unitarios (.xlsx o .xls)</p>
                    <p class="upload-intro-sub">
                        Admite reportes ACU en formato S10 / Llamkasun Perú o tablas estructuradas. No cargue reportes de verificación ya generados.
                    </p>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        archivo_subido = st.file_uploader(
            "Archivo original de Análisis de Costos Unitarios del proyecto AII",
            type=["xlsx", "xls"],
            help="No cargue un reporte REPORTE_VERIFICACION_ACU.xlsx generado previamente; cargue el Excel original de ACU del proyecto AII.",
            label_visibility="collapsed",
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

        tamano_fmt = _formatear_tamano(archivo_subido.size)
        extension = Path(archivo_subido.name).suffix.upper().lstrip(".") or "EXCEL"
        st.markdown(
            f"""
            <div class="archivo-cargado-card">
                <div class="archivo-cargado-izq">
                    <svg width="26" height="26" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                        <rect x="3" y="2" width="18" height="20" rx="2.5" fill="#15803d"/>
                        <path d="M8 8L16 16M16 8L8 16" stroke="#ffffff" stroke-width="2" stroke-linecap="round"/>
                    </svg>
                    <div>
                        <div class="archivo-cargado-nombre">{html.escape(archivo_subido.name)}</div>
                        <div class="archivo-cargado-meta">Tamaño: {tamano_fmt} · Formato: {html.escape(extension)}</div>
                    </div>
                </div>
                <span class="archivo-cargado-badge">Archivo cargado</span>
            </div>
            """,
            unsafe_allow_html=True,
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
            with st.container(border=True):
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
                patrones_buscados=resultado.get("patrones_buscados", []),
                descartes_partidas=resultado.get("descartes_partidas", []),
            )
            st.stop()

        resumen = resultado["resumen"]
        st.divider()
        st.markdown(
            '<div class="seccion-titulo">3. RESULTADOS DE LA REVISIÓN</div>',
            unsafe_allow_html=True,
        )

        _renderizar_tarjetas_resultados(resumen)

        col_dl, col_info_dl = st.columns([1.4, 2.6])
        with col_dl:
            st.download_button(
                label="📥 Descargar REPORTE_VERIFICACION_ACU.xlsx",
                data=resultado["reporte_bytes"],
                file_name="REPORTE_VERIFICACION_ACU.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with col_info_dl:
            st.caption(
                f"Reporte generado el {resumen.get('fecha_revision', '-')} · "
                f"Tiempo de procesamiento: {resumen.get('tiempo_procesamiento_seg', '-')} s · "
                f"Hojas del Excel: RESUMEN, COMPARACION_VISUAL y DIFERENCIAS."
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
            if df_part.empty:
                st.info("No se identificaron partidas en el archivo cargado.")
            else:
                estados = ["Todos"] + sorted(df_part["ESTADO"].unique().tolist())
                filtro_est = st.selectbox("Filtrar por estado:", estados, key="filtro_estado_part")
                df_mostrar = (
                    df_part if filtro_est == "Todos" else df_part[df_part["ESTADO"] == filtro_est]
                )
                estilo_part = df_mostrar.style.map(_estilizar_estado_partida, subset=["ESTADO"])
                st.dataframe(estilo_part, use_container_width=True, hide_index=True)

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

                if "ESTADO_RECURSO" in df_comp_f.columns:
                    estilo_rec = df_comp_f.style.map(
                        _estilizar_estado_recurso, subset=["ESTADO_RECURSO"]
                    )
                    st.dataframe(estilo_rec, use_container_width=True, hide_index=True)
                else:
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

                if "SEVERIDAD" in df_obs_f.columns:
                    estilo_obs = df_obs_f.style.map(_estilizar_severidad, subset=["SEVERIDAD"])
                    st.dataframe(estilo_obs, use_container_width=True, hide_index=True)
                else:
                    st.dataframe(df_obs_f, use_container_width=True, hide_index=True)

        with tab_meta:
            with st.container(border=True):
                m1, m2, m3 = st.columns(3)
                m1.metric("Archivo Evaluado", resumen.get("archivo_proponente", "-"))
                m2.metric("Formato Detectado", resumen.get("formato_detectado", "-"))
                m3.metric("Versión Base Oficial", f"v{resumen.get('version_base', '-')}")
                m4, m5, m6 = st.columns(3)
                m4.metric("Fecha de Revisión", resumen.get("fecha_revision", "-"))
                m5.metric("Tiempo (seg)", resumen.get("tiempo_procesamiento_seg", "-"))
                hojas = resumen.get("hojas_leidas", [])
                m6.metric("Hojas Leídas", ", ".join(hojas) if isinstance(hojas, list) else str(hojas))
            with st.expander("Ver detalle JSON completo", expanded=False):
                st.json(resumen)

    st.divider()
    _, col_acerca, _ = st.columns([2, 1.5, 2])
    with col_acerca:
        if st.button("ℹ️ ACERCA DEL SISTEMA", use_container_width=True, key="btn_acerca_footer"):
            mostrar_acerca_del_sistema(info_base)


if __name__ == "__main__":
    main()
