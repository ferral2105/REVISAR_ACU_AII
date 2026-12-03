"""
Módulo generador del reporte Excel REPORTE_VERIFICACION_ACU.xlsx mediante código (openpyxl).
No utiliza plantillas ficticias; genera todas las hojas respetando las reglas de SKILL.md.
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

FONT_HEADER = Font(name="Calibri", size=11, bold=True, color=COLOR_HEADER_FG)
FILL_HEADER = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
FONT_TITULO = Font(name="Calibri", size=14, bold=True, color=COLOR_HEADER_BG)
FONT_SECCION = Font(name="Calibri", size=11, bold=True, color=COLOR_HEADER_BG)
FILL_SECCION = PatternFill(
    start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid"
)


def _aplicar_estilo_tabla(ws: Any, headers: list[str], filas: list[list[Any]]) -> None:
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        celda = ws.cell(row=1, column=col_idx)
        celda.font = FONT_HEADER
        celda.fill = FILL_HEADER
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = BORDE_SUAVE

    ws.row_dimensions[1].height = 26

    for fila in filas:
        ws.append(fila)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=len(headers)):
        for celda in row:
            celda.border = BORDE_SUAVE
            celda.alignment = Alignment(vertical="top", wrap_text=True)

    ws.freeze_panes = "A2"
    if ws.max_row >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"

    _ajustar_anchos(ws)


def _ajustar_anchos(ws: Any, max_ancho: int = 52) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for celda in col:
            val = "" if celda.value is None else str(celda.value)
            for linea in val.splitlines() or [""]:
                if len(linea) > max_len:
                    max_len = len(linea)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), max_ancho)


def _estilizar_estado(celda: Any, valor: str) -> None:
    v = (valor or "").upper()
    if "CONFORME" in v:
        celda.fill = PatternFill(
            start_color=COLOR_CONFORME_BG, end_color=COLOR_CONFORME_BG, fill_type="solid"
        )
        celda.font = Font(name="Calibri", bold=True, color=COLOR_CONFORME_FG)
    elif "OBSERVADO" in v or "ADICIONAL" in v or "MEDIA" == v:
        celda.fill = PatternFill(
            start_color=COLOR_OBSERVADO_BG, end_color=COLOR_OBSERVADO_BG, fill_type="solid"
        )
        celda.font = Font(name="Calibri", bold=True, color=COLOR_OBSERVADO_FG)
    elif "NO ENCONTRADO" in v or "FALTANTE" in v or "ALTA" == v:
        celda.fill = PatternFill(
            start_color=COLOR_NO_ENC_BG, end_color=COLOR_NO_ENC_BG, fill_type="solid"
        )
        celda.font = Font(name="Calibri", bold=True, color=COLOR_NO_ENC_FG)


def generar_reporte_excel(
    resultado_revision: dict[str, Any], ruta_salida: str | Path | None = None
) -> bytes:
    """
    Genera REPORTE_VERIFICACION_ACU.xlsx a partir del resultado de motor_revision.
    Retorna los bytes del archivo Excel y opcionalmente lo guarda en ruta_salida.
    """
    wb = openpyxl.Workbook()
    resumen = resultado_revision["resumen"]
    partidas = resultado_revision["resultados_partidas"]
    observaciones = resultado_revision["observaciones"]
    comparativo = resultado_revision["comparativo_recursos"]
    config = resultado_revision["config_aplicada"]

    # Hoja 1: RESUMEN_EJECUTIVO
    ws_res = wb.active
    ws_res.title = "RESUMEN_EJECUTIVO"
    ws_res["A1"] = "REPORTE DE VERIFICACIÓN DE ACU - ACTIVIDADES DE INTERVENCIÓN INMEDIATA (AII)"
    ws_res["A1"].font = FONT_TITULO
    ws_res.merge_cells("A1:D1")
    ws_res.row_dimensions[1].height = 28

    filas_meta = [
        ("Archivo Evaluado", resumen.get("archivo_proponente", "-")),
        ("Formato Detectado", resumen.get("formato_detectado", "-")),
        ("Fecha y Hora de Revisión", resumen.get("fecha_revision", "-")),
        ("Tiempo de Procesamiento (s)", resumen.get("tiempo_procesamiento_seg", 0)),
        ("Versión Base Oficial AII", resumen.get("version_base", "-")),
        ("Total Partidas en Base Oficial", resumen.get("total_partidas_base", 0)),
        ("Total Recursos en Base Oficial", resumen.get("total_recursos_base", 0)),
    ]
    ws_res.append([])
    ws_res.append(["INFORMACIÓN GENERAL", "VALOR"])
    for c in (1, 2):
        ws_res.cell(row=3, column=c).font = FONT_HEADER
        ws_res.cell(row=3, column=c).fill = FILL_HEADER
    for k, v in filas_meta:
        ws_res.append([k, v])

    fila_kpi_inicio = ws_res.max_row + 2
    ws_res.cell(row=fila_kpi_inicio, column=1, value="INDICADORES DE REVISIÓN").font = FONT_HEADER
    ws_res.cell(row=fila_kpi_inicio, column=1).fill = FILL_HEADER
    ws_res.cell(row=fila_kpi_inicio, column=2, value="CANTIDAD").font = FONT_HEADER
    ws_res.cell(row=fila_kpi_inicio, column=2).fill = FILL_HEADER

    kpis = [
        ("Total Partidas Evaluadas", resumen.get("total_partidas_evaluadas", 0)),
        ("Partidas Conformes", resumen.get("partidas_conformes", 0)),
        ("Partidas Observadas", resumen.get("partidas_observadas", 0)),
        ("Partidas No Encontradas en Base Oficial", resumen.get("partidas_no_encontradas", 0)),
        ("Porcentaje de Conformidad (%)", resumen.get("porcentaje_conformidad", 0.0)),
        ("Total Observaciones Detectadas", resumen.get("total_observaciones", 0)),
        ("Observaciones Severidad ALTA", resumen.get("obs_alta", 0)),
        ("Observaciones Severidad MEDIA", resumen.get("obs_media", 0)),
        ("Observaciones Severidad BAJA", resumen.get("obs_baja", 0)),
    ]
    for k, v in kpis:
        ws_res.append([k, v])

    for r in ws_res.iter_rows(min_row=3, max_row=ws_res.max_row, min_col=1, max_col=2):
        for celda in r:
            celda.border = BORDE_SUAVE

    _ajustar_anchos(ws_res)

    # Hoja 2: RESULTADO_PARTIDAS
    ws_part = wb.create_sheet("RESULTADO_PARTIDAS")
    headers_part = [
        "CODIGO_PROPONENTE",
        "NOMBRE_PROPONENTE",
        "UNIDAD_PROPONENTE",
        "RENDIMIENTO_PROPONENTE",
        "ESTADO",
        "ID_PARTIDA_OFICIAL",
        "CODIGO_OFICIAL",
        "NOMBRE_OFICIAL",
        "UNIDAD_OFICIAL",
        "RENDIMIENTO_OFICIAL",
        "METODO_EMPAREJAMIENTO",
        "SIMILITUD",
        "TOTAL_REC_PROPONENTE",
        "TOTAL_REC_OFICIAL",
        "NUM_OBSERVACIONES",
        "RESUMEN_OBSERVACIONES",
    ]
    filas_part = [
        [
            p["CODIGO_PROPONENTE"],
            p["NOMBRE_PROPONENTE"],
            p["UNIDAD_PROPONENTE"],
            p["RENDIMIENTO_PROPONENTE"],
            p["ESTADO"],
            p["ID_PARTIDA_OFICIAL"],
            p["CODIGO_OFICIAL"],
            p["NOMBRE_OFICIAL"],
            p["UNIDAD_OFICIAL"],
            p["RENDIMIENTO_OFICIAL"],
            p["METODO_EMPAREJAMIENTO"],
            p["SIMILITUD"],
            p["TOTAL_RECURSOS_PROPONENTE"],
            p["TOTAL_RECURSOS_OFICIAL"],
            p["NUM_OBSERVACIONES"],
            p["RESUMEN_OBSERVACIONES"],
        ]
        for p in partidas
    ]
    _aplicar_estilo_tabla(ws_part, headers_part, filas_part)
    for r_idx in range(2, ws_part.max_row + 1):
        celda_est = ws_part.cell(row=r_idx, column=5)
        _estilizar_estado(celda_est, str(celda_est.value))

    # Hoja 3: OBSERVACIONES_DETALLADAS
    ws_obs = wb.create_sheet("OBSERVACIONES_DETALLADAS")
    headers_obs = [
        "ID_OBS",
        "CODIGO_PARTIDA",
        "NOMBRE_PARTIDA",
        "SEVERIDAD",
        "CATEGORIA",
        "RECURSO",
        "VALOR_OFICIAL",
        "VALOR_PROPONENTE",
        "DETALLE",
    ]
    filas_obs = [
        [
            o["ID_OBS"],
            o["CODIGO_PARTIDA"],
            o["NOMBRE_PARTIDA"],
            o["SEVERIDAD"],
            o["CATEGORIA"],
            o["RECURSO"],
            o["VALOR_OFICIAL"],
            o["VALOR_PROPONENTE"],
            o["DETALLE"],
        ]
        for o in observaciones
    ]
    _aplicar_estilo_tabla(ws_obs, headers_obs, filas_obs)
    for r_idx in range(2, ws_obs.max_row + 1):
        celda_sev = ws_obs.cell(row=r_idx, column=4)
        _estilizar_estado(celda_sev, str(celda_sev.value))

    # Hoja 4: COMPARATIVO_RECURSOS
    ws_comp = wb.create_sheet("COMPARATIVO_RECURSOS")
    headers_comp = [
        "CODIGO_PARTIDA",
        "NOMBRE_PARTIDA",
        "ID_PARTIDA_OFICIAL",
        "TIPO_OFICIAL",
        "RECURSO_OFICIAL",
        "UNIDAD_OFICIAL",
        "CUADRILLA_OFICIAL",
        "CANTIDAD_OFICIAL",
        "RECURSO_PROPONENTE",
        "UNIDAD_PROPONENTE",
        "CUADRILLA_PROPONENTE",
        "CANTIDAD_PROPONENTE",
        "ESTADO_RECURSO",
    ]
    filas_comp = [
        [
            c["CODIGO_PARTIDA"],
            c["NOMBRE_PARTIDA"],
            c["ID_PARTIDA_OFICIAL"],
            c["TIPO_OFICIAL"],
            c["RECURSO_OFICIAL"],
            c["UNIDAD_OFICIAL"],
            c["CUADRILLA_OFICIAL"],
            c["CANTIDAD_OFICIAL"],
            c["RECURSO_PROPONENTE"],
            c["UNIDAD_PROPONENTE"],
            c["CUADRILLA_PROPONENTE"],
            c["CANTIDAD_PROPONENTE"],
            c["ESTADO_RECURSO"],
        ]
        for c in comparativo
    ]
    _aplicar_estilo_tabla(ws_comp, headers_comp, filas_comp)
    for r_idx in range(2, ws_comp.max_row + 1):
        celda_est = ws_comp.cell(row=r_idx, column=13)
        _estilizar_estado(celda_est, str(celda_est.value))

    # Hoja 5: CONFIGURACION_APLICADA
    ws_cfg = wb.create_sheet("CONFIGURACION_APLICADA")
    headers_cfg = ["PARAMETRO", "VALOR"]
    filas_cfg = [[k, str(v)] for k, v in config.get("raw", {}).items()]
    _aplicar_estilo_tabla(ws_cfg, headers_cfg, filas_cfg)

    buffer = io.BytesIO()
    wb.save(buffer)
    contenido_bytes = buffer.getvalue()

    if ruta_salida is not None:
        destino = Path(ruta_salida)
        destino.parent.mkdir(parents=True, exist_ok=True)
        destino.write_bytes(contenido_bytes)

    return contenido_bytes
