"""
Módulo generador del reporte Excel REPORTE_VERIFICACION_ACU.xlsx mediante código (openpyxl).
Reproduce la estructura de referencia con tres hojas:
1. RESUMEN
2. COMPARACION_VISUAL (lado a lado: ACU Proyecto vs Base Oficial)
3. DIFERENCIAS
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


COLOR_HEADER_BG = "1F4E78"
COLOR_HEADER_FG = "FFFFFF"
COLOR_SUBHEADER_BG = "D9E1F2"
COLOR_BLOQUE_BG = "EDF2F8"
COLOR_CONFORME_BG = "E2EFDA"
COLOR_CONFORME_FG = "375623"
COLOR_OBSERVADO_BG = "FFF2CC"
COLOR_OBSERVADO_FG = "7F6000"
COLOR_NO_ENC_BG = "FCE4D6"
COLOR_NO_ENC_FG = "C00000"

BORDE_SUAVE = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

FONT_HEADER = Font(name="Calibri", size=10, bold=True, color=COLOR_HEADER_FG)
FILL_HEADER = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
FILL_SUBHEADER = PatternFill(
    start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid"
)
FILL_BLOQUE = PatternFill(start_color=COLOR_BLOQUE_BG, end_color=COLOR_BLOQUE_BG, fill_type="solid")
FONT_TITULO = Font(name="Calibri", size=13, bold=True, color=COLOR_HEADER_BG)
FONT_BOLD = Font(name="Calibri", size=10, bold=True)


def _ajustar_anchos(ws: Any, anchos_fijos: dict[int, int] | None = None, max_ancho: int = 48) -> None:
    for col in ws.columns:
        col_idx = col[0].column
        col_letter = get_column_letter(col_idx)
        if anchos_fijos and col_idx in anchos_fijos:
            ws.column_dimensions[col_letter].width = anchos_fijos[col_idx]
            continue
        max_len = 0
        for celda in col:
            val = "" if celda.value is None else str(celda.value)
            for linea in val.splitlines() or [""]:
                if len(linea) > max_len:
                    max_len = len(linea)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), max_ancho)


def _estilizar_estado(celda: Any, valor: str) -> None:
    v = (valor or "").upper()
    if "CONFORME" in v:
        celda.fill = PatternFill(
            start_color=COLOR_CONFORME_BG, end_color=COLOR_CONFORME_BG, fill_type="solid"
        )
        celda.font = Font(name="Calibri", size=10, bold=True, color=COLOR_CONFORME_FG)
    elif "OBSERVAD" in v or "BAJA" == v or "MEDIA" == v or "ADICIONAL" in v:
        celda.fill = PatternFill(
            start_color=COLOR_OBSERVADO_BG, end_color=COLOR_OBSERVADO_BG, fill_type="solid"
        )
        celda.font = Font(name="Calibri", size=10, bold=True, color=COLOR_OBSERVADO_FG)
    elif "NO ENCONTRADO" in v or "FALTANTE" in v or "ALTA" == v or "CRIT" in v:
        celda.fill = PatternFill(
            start_color=COLOR_NO_ENC_BG, end_color=COLOR_NO_ENC_BG, fill_type="solid"
        )
        celda.font = Font(name="Calibri", size=10, bold=True, color=COLOR_NO_ENC_FG)


def _fmt_num(v: Any, dec: int = 4) -> str:
    if v is None:
        return ""
    if isinstance(v, (int, float)):
        if abs(v - round(v)) < 1e-6:
            return str(int(round(v)))
        return f"{v:.{dec}f}".rstrip("0").rstrip(".")
    return str(v)


def generar_reporte_excel(
    resultado_revision: dict[str, Any], ruta_salida: str | Path | None = None
) -> bytes:
    """
    Genera REPORTE_VERIFICACION_ACU.xlsx con las hojas:
    - RESUMEN
    - COMPARACION_VISUAL
    - DIFERENCIAS
    """
    wb = openpyxl.Workbook()
    resumen = resultado_revision["resumen"]
    partidas = resultado_revision["resultados_partidas"]
    observaciones = resultado_revision["observaciones"]
    comparativo = resultado_revision["comparativo_recursos"]

    obs_por_partida: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for o in observaciones:
        obs_por_partida.setdefault((o["CODIGO_PARTIDA"], o["NOMBRE_PARTIDA"]), []).append(o)

    comp_por_partida: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for c in comparativo:
        comp_por_partida.setdefault((c["CODIGO_PARTIDA"], c["NOMBRE_PARTIDA"]), []).append(c)

    recursos_observados = sum(1 for c in comparativo if c["ESTADO_RECURSO"] != "CONFORME")

    # =========================================================================
    # HOJA 1: RESUMEN
    # =========================================================================
    ws_res = wb.active
    ws_res.title = "RESUMEN"
    ws_res["A1"] = "REPORTE DE VERIFICACIÓN DE ANÁLISIS DE COSTOS UNITARIOS (ACU) - LLAMKASUN PERÚ"
    ws_res["A1"].font = FONT_TITULO
    ws_res.merge_cells("A1:I1")

    ws_res["A2"] = (
        f"Archivo: {resumen.get('archivo_proponente', '-')}  |  "
        f"Base Oficial: BASE_ACU_ESTRUCTURADA.xlsx (v{resumen.get('version_base', '2.1')} - "
        f"{resumen.get('total_partidas_base', 893)} partidas)  |  "
        f"Fecha: {resumen.get('fecha_revision', '-')}"
    )
    ws_res.merge_cells("A2:I2")

    # KPIs en filas 4 y 5
    ws_res["A4"] = "Total Partidas Revisadas"
    ws_res["C4"] = resumen.get("total_partidas_evaluadas", 0)
    ws_res["D4"] = "Partidas Conformes"
    ws_res["F4"] = resumen.get("partidas_conformes", 0)
    ws_res["G4"] = "Partidas Observadas"
    ws_res["I4"] = resumen.get("partidas_observadas", 0)

    ws_res["A5"] = "Total Recursos Comparados"
    ws_res["C5"] = len(comparativo)
    ws_res["D5"] = "Recursos Observados"
    ws_res["F5"] = recursos_observados
    ws_res["G5"] = "Observaciones (Alta/Med/Baja)"
    ws_res["I5"] = (
        f"{resumen.get('obs_alta', 0)} Alta / "
        f"{resumen.get('obs_media', 0)} Med / "
        f"{resumen.get('obs_baja', 0)} Baja"
    )
    for r_kpi in (4, 5):
        for c_kpi in range(1, 10):
            celda = ws_res.cell(row=r_kpi, column=c_kpi)
            celda.font = FONT_BOLD
            celda.fill = FILL_BLOQUE
            celda.border = BORDE_SUAVE

    headers_res = [
        "Número",
        "Código",
        "Nombre de la partida",
        "Estado",
        "Nombre",
        "Unidad",
        "Rendimiento",
        "Recursos",
        "Total de observaciones",
    ]
    fila_hdr_res = 7
    for c_idx, h in enumerate(headers_res, start=1):
        celda = ws_res.cell(row=fila_hdr_res, column=c_idx, value=h)
        celda.font = FONT_HEADER
        celda.fill = FILL_HEADER
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = BORDE_SUAVE

    for idx_p, p in enumerate(partidas, start=1):
        r_idx = fila_hdr_res + idx_p
        clave = (p["CODIGO_PROPONENTE"], p["NOMBRE_PROPONENTE"])
        obs_p = obs_por_partida.get(clave, [])
        cats = {o["CATEGORIA"] for o in obs_p}

        if p["ESTADO"] == "NO ENCONTRADO":
            est_txt = "NO ENCONTRADA"
            st_nom = st_und = st_rend = st_rec = "NO ENCONTRADA"
        else:
            est_txt = "CONFORME" if p["ESTADO"] == "CONFORME" else "OBSERVADA"
            st_nom = "OBSERVADO" if "NOMBRE_PARTIDA" in cats else "CONFORME"
            st_und = "OBSERVADO" if "UNIDAD_PARTIDA" in cats else "CONFORME"
            st_rend = "OBSERVADO" if "RENDIMIENTO" in cats else "CONFORME"
            st_rec = (
                "OBSERVADO"
                if cats.intersection(
                    {
                        "RECURSO_FALTANTE",
                        "RECURSO_ADICIONAL",
                        "CANTIDAD",
                        "CUADRILLA",
                        "UNIDAD_RECURSO",
                        "NOMBRE_RECURSO",
                    }
                )
                else "CONFORME"
            )

        vals = [
            idx_p,
            p["CODIGO_PROPONENTE"],
            p["NOMBRE_PROPONENTE"],
            est_txt,
            st_nom,
            st_und,
            st_rend,
            st_rec,
            p["NUM_OBSERVACIONES"],
        ]
        for c_idx, val in enumerate(vals, start=1):
            celda = ws_res.cell(row=r_idx, column=c_idx, value=val)
            celda.border = BORDE_SUAVE
            if c_idx in (4, 5, 6, 7, 8):
                _estilizar_estado(celda, str(val))

    ws_res.freeze_panes = f"A{fila_hdr_res + 1}"
    ws_res.auto_filter.ref = f"A{fila_hdr_res}:I{ws_res.max_row}"
    _ajustar_anchos(ws_res, anchos_fijos={1: 9, 2: 12, 3: 55, 9: 20})

    # =========================================================================
    # HOJA 2: COMPARACION_VISUAL
    # =========================================================================
    ws_vis = wb.create_sheet("COMPARACION_VISUAL")
    ws_vis["A1"] = "COMPARACIÓN VISUAL LADO A LADO: ACU PROYECTO vs ACU BASE OFICIAL (LLAMKASUN PERÚ)"
    ws_vis["A1"].font = FONT_TITULO
    ws_vis.merge_cells("A1:O1")

    ws_vis["A2"] = "LEYENDA DE RESALTADO:"
    ws_vis["A2"].font = FONT_BOLD
    ws_vis["E2"] = "VERDE: Información Conforme"
    _estilizar_estado(ws_vis["E2"], "CONFORME")
    ws_vis["I2"] = "AMARILLO: Diferencia Menor (Nombre / Unidad)"
    _estilizar_estado(ws_vis["I2"], "OBSERVADO")
    ws_vis["L2"] = "ROJO: Diferencia Técnica (Rendimiento / Cantidad / Cuadrilla / Recurso Adicional o Faltante)"
    _estilizar_estado(ws_vis["L2"], "ALTA")

    fila_actual = 4
    for p in partidas:
        cod_p = p["CODIGO_PROPONENTE"]
        nom_p = p["NOMBRE_PROPONENTE"]
        id_of = p["ID_PARTIDA_OFICIAL"]
        cod_of = p["CODIGO_OFICIAL"]
        nom_of = p["NOMBRE_OFICIAL"]
        metodo = p["METODO_EMPAREJAMIENTO"].replace("_", " ")
        obs_p = obs_por_partida.get((cod_p, nom_p), [])

        # Fila 1 del bloque: encabezado de partida proyecto vs oficial
        ws_vis.cell(row=fila_actual, column=1, value=f"ACU PROYECTO — PARTIDA {cod_p}").font = FONT_HEADER
        ws_vis.cell(
            row=fila_actual,
            column=8,
            value=f"ACU BASE OFICIAL — {id_of} ({cod_of}) [{metodo}]",
        ).font = FONT_HEADER
        ws_vis.cell(row=fila_actual, column=15, value="OBSERVACION").font = FONT_HEADER
        for c_i in range(1, 16):
            if c_i != 7:
                ws_vis.cell(row=fila_actual, column=c_i).fill = FILL_HEADER
        fila_actual += 1

        # Fila 2 del bloque: nombres
        ws_vis.cell(row=fila_actual, column=1, value=f"{cod_p} - {nom_p}").font = FONT_BOLD
        ws_vis.cell(row=fila_actual, column=8, value=f"{cod_of} - {nom_of}").font = FONT_BOLD
        obs_nom = next((o["DETALLE"] for o in obs_p if o["CATEGORIA"] == "NOMBRE_PARTIDA"), "Conforme")
        c_obs_nom = ws_vis.cell(row=fila_actual, column=15, value=obs_nom)
        _estilizar_estado(c_obs_nom, "CONFORME" if obs_nom == "Conforme" else "OBSERVADO")
        fila_actual += 1

        # Fila 3 del bloque: unidad, rendimiento, C.U. directo
        u_p = p["UNIDAD_PROPONENTE"]
        r_p = p["RENDIMIENTO_PROPONENTE"]
        u_r_p = p.get("UNIDAD_RENDIMIENTO_PROPONENTE") or (f"{u_p}/DIA" if u_p else "")
        cu_p = p.get("COSTO_UNITARIO_PROPONENTE")
        ws_vis.cell(
            row=fila_actual,
            column=1,
            value=f"Unidad: {u_p}   |   Rendimiento: {_fmt_num(r_p, 2)} {u_r_p}".strip(),
        )
        if cu_p is not None:
            ws_vis.cell(row=fila_actual, column=4, value=f"C.U. Directo: S/. {cu_p:,.2f}")
        ws_vis.cell(
            row=fila_actual,
            column=8,
            value=f"Unidad: {p['UNIDAD_OFICIAL']}   |   Rendimiento: {_fmt_num(p['RENDIMIENTO_OFICIAL'], 2)}",
        )
        obs_meta = [
            o["DETALLE"]
            for o in obs_p
            if o["CATEGORIA"] in ("UNIDAD_PARTIDA", "RENDIMIENTO", "PARTIDA_NO_OFICIAL")
        ]
        txt_obs_meta = " | ".join(obs_meta) if obs_meta else "Conforme"
        c_obs_m = ws_vis.cell(row=fila_actual, column=15, value=txt_obs_meta)
        _estilizar_estado(c_obs_m, "CONFORME" if txt_obs_meta == "Conforme" else "OBSERVADO")
        fila_actual += 1

        # Fila 4 del bloque: encabezados de recursos
        headers_vis = [
            "Descripción Recurso (Proyecto)",
            "Tipo",
            "Unidad",
            "Cuadrilla",
            "Cantidad",
            "Parcial S/.",
            "",
            "ID Recurso",
            "Descripción Recurso (Base Oficial)",
            "Tipo",
            "Unidad",
            "Cuadrilla",
            "Cantidad",
            "Estado",
            "OBSERVACION",
        ]
        for c_i, h in enumerate(headers_vis, start=1):
            celda = ws_vis.cell(row=fila_actual, column=c_i, value=h)
            if c_i != 7:
                celda.font = FONT_BOLD
                celda.fill = FILL_SUBHEADER
                celda.border = BORDE_SUAVE
        fila_actual += 1

        # Filas de recursos de esta partida
        recs_p = comp_por_partida.get((cod_p, nom_p), [])
        for r in recs_p:
            vals_r = [
                r["RECURSO_PROPONENTE"],
                r.get("TIPO_PROPONENTE", r["TIPO_OFICIAL"]),
                r["UNIDAD_PROPONENTE"],
                r["CUADRILLA_PROPONENTE"],
                r["CANTIDAD_PROPONENTE"],
                r.get("PARCIAL_PROPONENTE"),
                "",
                r["ID_PARTIDA_OFICIAL"] if r["RECURSO_OFICIAL"] != "-" else "-",
                r["RECURSO_OFICIAL"],
                r["TIPO_OFICIAL"],
                r["UNIDAD_OFICIAL"],
                r["CUADRILLA_OFICIAL"],
                r["CANTIDAD_OFICIAL"],
                r["ESTADO_RECURSO"],
                r.get("OBSERVACION_DETALLE", "Conforme"),
            ]
            for c_i, val in enumerate(vals_r, start=1):
                celda = ws_vis.cell(row=fila_actual, column=c_i, value=val)
                if c_i != 7:
                    celda.border = BORDE_SUAVE
            _estilizar_estado(ws_vis.cell(row=fila_actual, column=14), r["ESTADO_RECURSO"])
            _estilizar_estado(
                ws_vis.cell(row=fila_actual, column=15),
                r.get("OBSERVACION_DETALLE", "Conforme"),
            )
            fila_actual += 1

        fila_actual += 1  # Fila en blanco entre partidas

    _ajustar_anchos(
        ws_vis,
        anchos_fijos={1: 42, 2: 14, 3: 9, 4: 10, 5: 10, 6: 12, 7: 3, 8: 12, 9: 42, 10: 14, 11: 9, 12: 10, 13: 10, 14: 15, 15: 38},
    )

    # =========================================================================
    # HOJA 3: DIFERENCIAS
    # =========================================================================
    ws_dif = wb.create_sheet("DIFERENCIAS")
    ws_dif["A1"] = "REGISTRO CONSOLIDADO DE DIFERENCIAS Y OBSERVACIONES TÉCNICAS"
    ws_dif["A1"].font = FONT_TITULO
    ws_dif.merge_cells("A1:H1")

    ws_dif["A2"] = (
        f"Total de diferencias detectadas: {len(observaciones)}   |   "
        f"Archivo analizado: {resumen.get('archivo_proponente', '-')}"
    )
    ws_dif.merge_cells("A2:H2")

    headers_dif = [
        "Código",
        "Partida",
        "Recurso",
        "Campo",
        "Valor Proyecto",
        "Valor Base",
        "Observación",
        "Gravedad",
    ]
    fila_hdr_dif = 4
    for c_i, h in enumerate(headers_dif, start=1):
        celda = ws_dif.cell(row=fila_hdr_dif, column=c_i, value=h)
        celda.font = FONT_HEADER
        celda.fill = FILL_HEADER
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = BORDE_SUAVE

    for idx_o, o in enumerate(observaciones, start=1):
        r_idx = fila_hdr_dif + idx_o
        vals_o = [
            o["CODIGO_PARTIDA"],
            o["NOMBRE_PARTIDA"],
            o["RECURSO"],
            o["CATEGORIA"],
            o["VALOR_PROPONENTE"],
            o["VALOR_OFICIAL"],
            o["DETALLE"],
            o["SEVERIDAD"],
        ]
        for c_i, val in enumerate(vals_o, start=1):
            celda = ws_dif.cell(row=r_idx, column=c_i, value=val)
            celda.border = BORDE_SUAVE
            celda.alignment = Alignment(vertical="top", wrap_text=True)
        _estilizar_estado(ws_dif.cell(row=r_idx, column=8), o["SEVERIDAD"])

    ws_dif.freeze_panes = f"A{fila_hdr_dif + 1}"
    ws_dif.auto_filter.ref = f"A{fila_hdr_dif}:H{ws_dif.max_row}"
    _ajustar_anchos(ws_dif, anchos_fijos={1: 12, 2: 40, 3: 30, 4: 20, 5: 20, 6: 20, 7: 50, 8: 12})

    buffer = io.BytesIO()
    wb.save(buffer)
    contenido_bytes = buffer.getvalue()

    if ruta_salida is not None:
        destino = Path(ruta_salida)
        destino.parent.mkdir(parents=True, exist_ok=True)
        destino.write_bytes(contenido_bytes)

    return contenido_bytes
