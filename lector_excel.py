"""
Módulo de lectura e identificación de Análisis de Costos Unitarios (ACU) para AII.
Lee la Base Oficial (BASE_ACU_ESTRUCTURADA.xlsx) y los archivos Excel de ACU
presentados por los Organismos Proponentes, incluyendo diagnóstico estructural profundo.
"""

from __future__ import annotations

import io
import re
import unicodedata
from pathlib import Path
from typing import Any, BinaryIO

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter


HOJAS_BASE_REQUERIDAS = ("PARTIDAS", "RECURSOS", "DETALLE_ACU", "CONFIGURACION")

COLUMNAS_PARTIDAS_REQUERIDAS = (
    "ID_PARTIDA",
    "CODIGO",
    "NOMBRE_PARTIDA",
    "NOMBRE_NORMALIZADO",
    "UNIDAD",
    "RENDIMIENTO",
    "UNIDAD_RENDIMIENTO",
    "PARTICIPANTES",
    "EQUIPO_MAQUINARIA",
    "ACTIVO",
)

COLUMNAS_DETALLE_REQUERIDAS = (
    "ID_PARTIDA",
    "ORDEN",
    "ID_RECURSO",
    "TIPO",
    "NOMBRE_RECURSO",
    "UNIDAD",
    "CUADRILLA",
    "CANTIDAD",
    "OBSERVACION",
)


def obtener_ruta_base_oficial(ruta_base: str | Path | None = None) -> Path:
    """Resuelve la ruta a BASE_ACU_ESTRUCTURADA.xlsx usando rutas relativas al proyecto."""
    if ruta_base is not None:
        candidato = Path(ruta_base)
        if candidato.is_file():
            return candidato
        raise FileNotFoundError(f"No se encontró la Base Oficial en: {candidato}")

    raiz = Path(__file__).resolve().parent
    candidatos = [
        raiz / "data" / "BASE_ACU_ESTRUCTURADA.xlsx",
        raiz / "BASE_ACU_ESTRUCTURADA.xlsx",
    ]
    for ruta in candidatos:
        if ruta.is_file():
            return ruta

    raise FileNotFoundError(
        "No se encontró 'BASE_ACU_ESTRUCTURADA.xlsx' en 'data/' ni en la raíz del proyecto."
    )


def normalizar_texto(
    texto: Any,
    ignorar_tildes: bool = True,
    ignorar_mayusculas: bool = True,
    ignorar_espacios: bool = True,
) -> str:
    """Normaliza cadenas de texto según los parámetros de CONFIGURACION de la Base Oficial."""
    if texto is None or (isinstance(texto, float) and pd.isna(texto)):
        return ""

    s = str(texto).strip()
    if not s or s.lower() == "nan":
        return ""

    if ignorar_tildes:
        nfkd = unicodedata.normalize("NFKD", s)
        s = "".join(ch for ch in nfkd if not unicodedata.combining(ch))

    if ignorar_mayusculas:
        s = s.upper()

    if ignorar_espacios:
        s = re.sub(r"\s+", " ", s).strip()

    return s


def _limpiar_token_header(texto: Any) -> str:
    """Normaliza un encabezado de columna eliminando puntuación final y espacios extra."""
    t = normalizar_texto(texto)
    return re.sub(r"[.:/\\\-]+$", "", t).strip()


def normalizar_unidad(unidad: Any) -> str:
    """Normaliza unidades de medida para comparación consistente (ej. m² -> m2, h-h -> hh)."""
    if unidad is None or (isinstance(unidad, float) and pd.isna(unidad)):
        return ""
    u = normalizar_texto(unidad, ignorar_tildes=True, ignorar_mayusculas=False, ignorar_espacios=True)
    u = u.lower()
    u = u.replace("²", "2").replace("³", "3")
    reemplazos = {
        "h-h": "hh",
        "h.h.": "hh",
        "h.h": "hh",
        "h-m": "hm",
        "h.m.": "hm",
        "h.m": "hm",
        "unid": "und",
        "unid.": "und",
        "und.": "und",
        "u": "und",
        "gl": "glb",
        "glb.": "glb",
        "global": "glb",
        "pza": "pza",
        "pz": "pza",
        "% mo": "%mo",
        "%m.o.": "%mo",
        "% m.o.": "%mo",
        "%mo.": "%mo",
        "día": "dia",
        "dias": "dia",
        "meses": "mes",
        "bol": "bls",
        "bolsa": "bls",
        "bls.": "bls",
        "gal": "gal",
        "gln": "gal",
        "kg.": "kg",
        "m.": "m",
        "ml.": "ml",
        "m2.": "m2",
        "m3.": "m3",
    }
    return reemplazos.get(u, u)


def normalizar_tipo_recurso(tipo: Any) -> str:
    """Estandariza el tipo de recurso a las cuatro categorías oficiales AII."""
    t = normalizar_texto(tipo)
    if not t:
        return ""
    if any(k in t for k in ("MANO DE OBRA", "MANO OBRA", "MONC", "PERSONAL")) or t == "MO":
        return "Mano de Obra"
    if any(k in t for k in ("MATERIAL", "INSUMO")) or t in ("MAT", "MT"):
        return "Material"
    if any(k in t for k in ("EQUIPO", "HERRAMIENTA", "MAQUINARIA")) or t == "EQ":
        return "Equipo"
    if any(k in t for k in ("SUBCONTRATO", "SUB-CONTRATO", "SUB CONTRATO", "SERVICIO")) or t == "SC":
        return "Subcontrato"
    return str(tipo).strip()


def _a_float(valor: Any) -> float | None:
    """Convierte valores numéricos con coma o punto decimal a float; None si vacío."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    if isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    s = str(valor).strip()
    if not s or s.lower() in ("nan", "none", "-", "--"):
        return None
    s = s.replace(" ", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    match = re.search(r"-?\d+(?:\.\d+)?", s)
    if not match:
        return None
    try:
        return float(match.group(0))
    except ValueError:
        return None


def _es_si(valor: Any, defecto: bool = True) -> bool:
    if valor is None:
        return defecto
    return normalizar_texto(valor) in ("SI", "SÍ", "YES", "TRUE", "1")


def cargar_base_oficial(ruta_base: str | Path | None = None) -> dict[str, Any]:
    """
    Carga BASE_ACU_ESTRUCTURADA.xlsx y construye índices de búsqueda rápida.
    Verifica la existencia de hojas y columnas requeridas según SKILL.md.
    """
    ruta = obtener_ruta_base_oficial(ruta_base)
    xl = pd.ExcelFile(ruta, engine="openpyxl")

    hojas_faltantes = [h for h in HOJAS_BASE_REQUERIDAS if h not in xl.sheet_names]
    if hojas_faltantes:
        raise ValueError(
            f"La Base Oficial no contiene las hojas requeridas: {', '.join(hojas_faltantes)}"
        )

    df_partidas = pd.read_excel(xl, sheet_name="PARTIDAS")
    df_recursos = pd.read_excel(xl, sheet_name="RECURSOS")
    df_detalle = pd.read_excel(xl, sheet_name="DETALLE_ACU")
    df_config = pd.read_excel(xl, sheet_name="CONFIGURACION")

    cols_p_falt = [c for c in COLUMNAS_PARTIDAS_REQUERIDAS if c not in df_partidas.columns]
    if cols_p_falt:
        raise ValueError(f"Hoja PARTIDAS sin columnas requeridas: {', '.join(cols_p_falt)}")

    cols_d_falt = [c for c in COLUMNAS_DETALLE_REQUERIDAS if c not in df_detalle.columns]
    if cols_d_falt:
        raise ValueError(f"Hoja DETALLE_ACU sin columnas requeridas: {', '.join(cols_d_falt)}")

    config_raw: dict[str, Any] = {}
    for _, row in df_config.iterrows():
        param = str(row.get("PARAMETRO", "")).strip()
        if param and param.lower() != "nan":
            config_raw[param] = row.get("VALOR")

    config = {
        "raw": config_raw,
        "VERSION_BASE": str(config_raw.get("VERSION_BASE", "2.1")),
        "FECHA_GENERACION": str(config_raw.get("FECHA_GENERACION", "")),
        "IGNORAR_TILDES": _es_si(config_raw.get("IGNORAR_TILDES"), True),
        "IGNORAR_MAYUSCULAS": _es_si(config_raw.get("IGNORAR_MAYUSCULAS"), True),
        "IGNORAR_ESPACIOS": _es_si(config_raw.get("IGNORAR_ESPACIOS"), True),
        "COMPARAR_UNIDAD": _es_si(config_raw.get("COMPARAR_UNIDAD"), True),
        "COMPARAR_CUADRILLA": _es_si(config_raw.get("COMPARAR_CUADRILLA"), True),
        "COMPARAR_CANTIDAD": _es_si(config_raw.get("COMPARAR_CANTIDAD"), True),
        "COMPARAR_RENDIMIENTO": _es_si(config_raw.get("COMPARAR_RENDIMIENTO"), True),
        "COMPARAR_PRECIO": _es_si(config_raw.get("COMPARAR_PRECIO"), False),
    }

    partidas_activas = df_partidas[
        df_partidas["ACTIVO"].astype(str).str.upper().str.strip() == "SI"
    ].copy()

    partidas_por_id: dict[str, dict[str, Any]] = {}
    partidas_por_nombre_norm: dict[str, list[dict[str, Any]]] = {}
    partidas_por_codigo: dict[str, list[dict[str, Any]]] = {}

    for _, row in partidas_activas.iterrows():
        id_p = str(row["ID_PARTIDA"]).strip()
        codigo = str(row["CODIGO"]).strip() if pd.notna(row["CODIGO"]) else ""
        nombre = str(row["NOMBRE_PARTIDA"]).strip() if pd.notna(row["NOMBRE_PARTIDA"]) else ""
        nombre_norm = normalizar_texto(
            row["NOMBRE_NORMALIZADO"] if pd.notna(row["NOMBRE_NORMALIZADO"]) else nombre,
            ignorar_tildes=config["IGNORAR_TILDES"],
            ignorar_mayusculas=config["IGNORAR_MAYUSCULAS"],
            ignorar_espacios=config["IGNORAR_ESPACIOS"],
        )
        reg = {
            "ID_PARTIDA": id_p,
            "CODIGO": codigo,
            "NOMBRE_PARTIDA": nombre,
            "NOMBRE_NORMALIZADO": nombre_norm,
            "UNIDAD": str(row["UNIDAD"]).strip() if pd.notna(row["UNIDAD"]) else "",
            "UNIDAD_NORM": normalizar_unidad(row["UNIDAD"]),
            "RENDIMIENTO": _a_float(row["RENDIMIENTO"]),
            "UNIDAD_RENDIMIENTO": (
                str(row["UNIDAD_RENDIMIENTO"]).strip()
                if pd.notna(row["UNIDAD_RENDIMIENTO"])
                else ""
            ),
            "PARTICIPANTES": _a_float(row["PARTICIPANTES"]),
            "EQUIPO_MAQUINARIA": _a_float(row["EQUIPO_MAQUINARIA"]),
        }
        partidas_por_id[id_p] = reg
        partidas_por_nombre_norm.setdefault(nombre_norm, []).append(reg)
        if codigo:
            partidas_por_codigo.setdefault(codigo, []).append(reg)

    detalle_por_partida: dict[str, list[dict[str, Any]]] = {}
    df_detalle_ordenado = df_detalle.sort_values(["ID_PARTIDA", "ORDEN"], kind="stable")
    for _, row in df_detalle_ordenado.iterrows():
        id_p = str(row["ID_PARTIDA"]).strip()
        nombre_rec = str(row["NOMBRE_RECURSO"]).strip() if pd.notna(row["NOMBRE_RECURSO"]) else ""
        rec = {
            "ID_PARTIDA": id_p,
            "ORDEN": int(row["ORDEN"]) if pd.notna(row["ORDEN"]) else 0,
            "ID_RECURSO": str(row["ID_RECURSO"]).strip() if pd.notna(row["ID_RECURSO"]) else "",
            "TIPO": normalizar_tipo_recurso(row["TIPO"]),
            "NOMBRE_RECURSO": nombre_rec,
            "NOMBRE_NORMALIZADO": normalizar_texto(
                nombre_rec,
                ignorar_tildes=config["IGNORAR_TILDES"],
                ignorar_mayusculas=config["IGNORAR_MAYUSCULAS"],
                ignorar_espacios=config["IGNORAR_ESPACIOS"],
            ),
            "UNIDAD": str(row["UNIDAD"]).strip() if pd.notna(row["UNIDAD"]) else "",
            "UNIDAD_NORM": normalizar_unidad(row["UNIDAD"]),
            "CUADRILLA": _a_float(row["CUADRILLA"]),
            "CANTIDAD": _a_float(row["CANTIDAD"]),
            "OBSERVACION": str(row["OBSERVACION"]).strip() if pd.notna(row["OBSERVACION"]) else "",
        }
        detalle_por_partida.setdefault(id_p, []).append(rec)

    return {
        "ruta": str(ruta),
        "config": config,
        "total_partidas": len(partidas_por_id),
        "total_recursos": len(df_recursos),
        "total_relaciones": len(df_detalle),
        "partidas_por_id": partidas_por_id,
        "partidas_por_nombre_norm": partidas_por_nombre_norm,
        "partidas_por_codigo": partidas_por_codigo,
        "detalle_por_partida": detalle_por_partida,
    }


def _leer_hojas_y_metadatos(
    archivo: str | Path | bytes | BinaryIO, nombre_archivo: str | None = None
) -> tuple[dict[str, list[list[Any]]], dict[str, dict[str, Any]]]:
    """
    Lee todas las hojas de un archivo .xlsx o .xls como matrices de valores y
    recopila metadatos completos: filas, columnas, celdas combinadas, filas/columnas
    ocultas y fórmulas detectadas en las primeras 50 filas.
    """
    if isinstance(archivo, (str, Path)):
        ruta = Path(archivo)
        ext = ruta.suffix.lower()
        contenido_bytes = ruta.read_bytes()
    else:
        ext = Path(nombre_archivo or getattr(archivo, "name", "archivo.xlsx")).suffix.lower()
        if isinstance(archivo, bytes):
            contenido_bytes = archivo
        else:
            archivo.seek(0)
            contenido_bytes = archivo.read()

    hojas: dict[str, list[list[Any]]] = {}
    metadatos: dict[str, dict[str, Any]] = {}

    if ext == ".xls":
        xl = pd.ExcelFile(io.BytesIO(contenido_bytes), engine="xlrd")
        for sheet in xl.sheet_names:
            df = pd.read_excel(xl, sheet_name=sheet, header=None)
            matriz = df.where(pd.notna(df), None).values.tolist()
            hojas[sheet] = matriz
            metadatos[sheet] = {
                "filas_totales": len(matriz),
                "columnas_totales": max((len(r) for r in matriz), default=0),
                "celdas_combinadas": [],
                "filas_ocultas": [],
                "columnas_ocultas": [],
                "formulas_muestra": [],
            }
        return hojas, metadatos

    wb_val = openpyxl.load_workbook(io.BytesIO(contenido_bytes), data_only=True, read_only=False)
    wb_frm = openpyxl.load_workbook(io.BytesIO(contenido_bytes), data_only=False, read_only=False)
    try:
        for sheet in wb_val.sheetnames:
            ws_val = wb_val[sheet]
            ws_frm = wb_frm[sheet]
            matriz = [list(row) for row in ws_val.iter_rows(values_only=True)]
            hojas[sheet] = matriz

            combinadas = [str(rng) for rng in ws_val.merged_cells.ranges]
            filas_ocultas = [
                r_idx for r_idx, dim in ws_val.row_dimensions.items() if getattr(dim, "hidden", False)
            ]
            cols_ocultas = [
                col_key
                for col_key, dim in ws_val.column_dimensions.items()
                if getattr(dim, "hidden", False)
            ]

            formulas: list[str] = []
            for r_idx, row_f in enumerate(ws_frm.iter_rows(max_row=50, values_only=True), start=1):
                for c_idx, val_f in enumerate(row_f, start=1):
                    if isinstance(val_f, str) and val_f.startswith("="):
                        coord = f"{get_column_letter(c_idx)}{r_idx}"
                        val_calc = (
                            matriz[r_idx - 1][c_idx - 1]
                            if r_idx - 1 < len(matriz) and c_idx - 1 < len(matriz[r_idx - 1])
                            else None
                        )
                        formulas.append(f"{coord}: {val_f} -> {val_calc}")

            metadatos[sheet] = {
                "filas_totales": ws_val.max_row or len(matriz),
                "columnas_totales": ws_val.max_column or max((len(r) for r in matriz), default=0),
                "celdas_combinadas": combinadas,
                "filas_ocultas": sorted(filas_ocultas),
                "columnas_ocultas": sorted(cols_ocultas),
                "formulas_muestra": formulas[:30],
            }
    finally:
        wb_val.close()
        wb_frm.close()

    return hojas, metadatos


def _intentar_leer_formato_estructurado(
    hojas: dict[str, list[list[Any]]], config: dict[str, Any]
) -> list[dict[str, Any]] | None:
    """
    Detecta si el archivo tiene formato estructurado (hojas PARTIDAS + DETALLE_ACU)
    o formato tabular plano con encabezados explícitos.
    """
    ign_t = config.get("IGNORAR_TILDES", True)
    ign_m = config.get("IGNORAR_MAYUSCULAS", True)
    ign_e = config.get("IGNORAR_ESPACIOS", True)

    nombres_upper = {k.upper().strip(): k for k in hojas}
    if "PARTIDAS" in nombres_upper and "DETALLE_ACU" in nombres_upper:
        m_part = hojas[nombres_upper["PARTIDAS"]]
        m_det = hojas[nombres_upper["DETALLE_ACU"]]
        if len(m_part) > 1 and len(m_det) > 1:
            df_p = pd.DataFrame(m_part[1:], columns=[str(c).strip() for c in m_part[0]])
            df_d = pd.DataFrame(m_det[1:], columns=[str(c).strip() for c in m_det[0]])
            det_map: dict[str, list[dict[str, Any]]] = {}
            for idx, r in df_d.iterrows():
                id_p = str(r.get("ID_PARTIDA", "")).strip()
                n_rec = str(r.get("NOMBRE_RECURSO", "")).strip()
                if not id_p or not n_rec or n_rec.lower() == "nan":
                    continue
                det_map.setdefault(id_p, []).append(
                    {
                        "orden": int(_a_float(r.get("ORDEN")) or (len(det_map.get(id_p, [])) + 1)),
                        "tipo": normalizar_tipo_recurso(r.get("TIPO")),
                        "nombre": n_rec,
                        "nombre_normalizado": normalizar_texto(n_rec, ign_t, ign_m, ign_e),
                        "unidad": str(r.get("UNIDAD", "")).strip()
                        if pd.notna(r.get("UNIDAD"))
                        else "",
                        "unidad_norm": normalizar_unidad(r.get("UNIDAD")),
                        "cuadrilla": _a_float(r.get("CUADRILLA")),
                        "cantidad": _a_float(r.get("CANTIDAD")),
                        "fila_origen": idx + 2,
                    }
                )
            partidas: list[dict[str, Any]] = []
            for idx, r in df_p.iterrows():
                id_p = str(r.get("ID_PARTIDA", "")).strip()
                nombre = str(r.get("NOMBRE_PARTIDA", "")).strip()
                if not nombre or nombre.lower() == "nan":
                    continue
                partidas.append(
                    {
                        "codigo": str(r.get("CODIGO", "")).strip()
                        if pd.notna(r.get("CODIGO"))
                        else "",
                        "nombre": nombre,
                        "nombre_normalizado": normalizar_texto(nombre, ign_t, ign_m, ign_e),
                        "unidad": str(r.get("UNIDAD", "")).strip()
                        if pd.notna(r.get("UNIDAD"))
                        else "",
                        "unidad_norm": normalizar_unidad(r.get("UNIDAD")),
                        "rendimiento": _a_float(r.get("RENDIMIENTO")),
                        "unidad_rendimiento": str(r.get("UNIDAD_RENDIMIENTO", "")).strip()
                        if pd.notna(r.get("UNIDAD_RENDIMIENTO"))
                        else "",
                        "hoja_origen": nombres_upper["PARTIDAS"],
                        "fila_origen": idx + 2,
                        "recursos": det_map.get(id_p, []),
                    }
                )
            if partidas:
                return partidas

    # Intentar detectar tabla plana en cualquier hoja
    for nombre_hoja, matriz in hojas.items():
        for fila_idx, fila in enumerate(matriz[:35]):
            celdas = [_limpiar_token_header(c) for c in fila]
            tiene_partida = any(
                c in ("PARTIDA", "NOMBRE_PARTIDA", "DESCRIPCION PARTIDA", "NOMBRE PARTIDA")
                for c in celdas
            )
            tiene_recurso = any(
                c
                in (
                    "RECURSO",
                    "NOMBRE_RECURSO",
                    "INSUMO",
                    "DESCRIPCION RECURSO",
                    "DESCRIPCION DEL RECURSO",
                )
                for c in celdas
            )
            tiene_cantidad = any(c in ("CANTIDAD", "CANT", "COEFICIENTE", "APORTE") for c in celdas)
            if tiene_partida and tiene_recurso and tiene_cantidad:
                col_map: dict[str, int] = {}
                for i, c in enumerate(celdas):
                    if c in ("CODIGO", "COD", "ITEM", "CODIGO_PARTIDA") and "codigo" not in col_map:
                        col_map["codigo"] = i
                    elif c in (
                        "PARTIDA",
                        "NOMBRE_PARTIDA",
                        "DESCRIPCION PARTIDA",
                        "NOMBRE PARTIDA",
                    ):
                        col_map["partida"] = i
                    elif c in ("UNIDAD_PARTIDA", "UND_PARTIDA", "UNID_PARTIDA"):
                        col_map["unidad_partida"] = i
                    elif c in ("UNIDAD", "UND", "UNID", "UM", "U.M"):
                        if "unidad_1" not in col_map:
                            col_map["unidad_1"] = i
                        else:
                            col_map["unidad_2"] = i
                    elif c in ("UNIDAD_RECURSO", "UND_RECURSO"):
                        col_map["unidad_recurso"] = i
                    elif "RENDIMIENTO" in c and "UNIDAD" not in c:
                        col_map["rendimiento"] = i
                    elif c in ("TIPO", "TIPO_RECURSO", "CLASE", "GRUPO"):
                        col_map["tipo"] = i
                    elif c in (
                        "RECURSO",
                        "NOMBRE_RECURSO",
                        "INSUMO",
                        "DESCRIPCION RECURSO",
                        "DESCRIPCION DEL RECURSO",
                    ):
                        col_map["recurso"] = i
                    elif "CUADRILLA" in c or c in ("CUAD", "CUADR"):
                        col_map["cuadrilla"] = i
                    elif c in ("CANTIDAD", "CANT", "COEFICIENTE", "APORTE"):
                        col_map["cantidad"] = i

                partidas_map: dict[tuple[str, str], dict[str, Any]] = {}
                orden_claves: list[tuple[str, str]] = []
                for r_idx in range(fila_idx + 1, len(matriz)):
                    row = matriz[r_idx]
                    if not row or all(v is None or str(v).strip() == "" for v in row):
                        continue
                    nombre_p = (
                        str(row[col_map["partida"]]).strip()
                        if "partida" in col_map
                        and col_map["partida"] < len(row)
                        and row[col_map["partida"]] is not None
                        else ""
                    )
                    nombre_r = (
                        str(row[col_map["recurso"]]).strip()
                        if "recurso" in col_map
                        and col_map["recurso"] < len(row)
                        and row[col_map["recurso"]] is not None
                        else ""
                    )
                    if not nombre_p or not nombre_r:
                        continue
                    codigo_p = (
                        str(row[col_map["codigo"]]).strip()
                        if "codigo" in col_map
                        and col_map["codigo"] < len(row)
                        and row[col_map["codigo"]] is not None
                        else ""
                    )
                    u_p_idx = col_map.get("unidad_partida", col_map.get("unidad_1"))
                    u_r_idx = col_map.get(
                        "unidad_recurso", col_map.get("unidad_2", col_map.get("unidad_1"))
                    )
                    u_p = (
                        str(row[u_p_idx]).strip()
                        if u_p_idx is not None and u_p_idx < len(row) and row[u_p_idx] is not None
                        else ""
                    )
                    u_r = (
                        str(row[u_r_idx]).strip()
                        if u_r_idx is not None and u_r_idx < len(row) and row[u_r_idx] is not None
                        else ""
                    )
                    rend = (
                        _a_float(row[col_map["rendimiento"]])
                        if "rendimiento" in col_map and col_map["rendimiento"] < len(row)
                        else None
                    )
                    clave = (codigo_p, normalizar_texto(nombre_p, ign_t, ign_m, ign_e))
                    if clave not in partidas_map:
                        partidas_map[clave] = {
                            "codigo": codigo_p,
                            "nombre": nombre_p,
                            "nombre_normalizado": clave[1],
                            "unidad": u_p,
                            "unidad_norm": normalizar_unidad(u_p),
                            "rendimiento": rend,
                            "unidad_rendimiento": f"{u_p}/DIA" if u_p else "",
                            "hoja_origen": nombre_hoja,
                            "fila_origen": r_idx + 1,
                            "recursos": [],
                        }
                        orden_claves.append(clave)
                    tipo_r = (
                        normalizar_tipo_recurso(row[col_map["tipo"]])
                        if "tipo" in col_map and col_map["tipo"] < len(row)
                        else ""
                    )
                    cuadrilla = (
                        _a_float(row[col_map["cuadrilla"]])
                        if "cuadrilla" in col_map and col_map["cuadrilla"] < len(row)
                        else None
                    )
                    cantidad = (
                        _a_float(row[col_map["cantidad"]])
                        if "cantidad" in col_map and col_map["cantidad"] < len(row)
                        else None
                    )
                    partidas_map[clave]["recursos"].append(
                        {
                            "orden": len(partidas_map[clave]["recursos"]) + 1,
                            "tipo": tipo_r,
                            "nombre": nombre_r,
                            "nombre_normalizado": normalizar_texto(nombre_r, ign_t, ign_m, ign_e),
                            "unidad": u_r,
                            "unidad_norm": normalizar_unidad(u_r),
                            "cuadrilla": cuadrilla,
                            "cantidad": cantidad,
                            "fila_origen": r_idx + 1,
                        }
                    )
                if orden_claves:
                    return [partidas_map[k] for k in orden_claves]
    return None


_PATRON_CODIGO_PARTIDA = re.compile(
    r"^(?:[A-Z]{1,4}[\.\-])?\d{1,3}(?:\.\d{1,3}){1,5}\.?$", re.IGNORECASE
)
_PATRON_PARTIDA_INLINE = re.compile(
    r"^(?:PARTIDA\s*[:\-]?\s*)?((?:[A-Z]{1,4}[\.\-])?\d{1,3}(?:\.\d{1,3}){1,5})\.?\s*[\-:]?\s+(.+)$",
    re.IGNORECASE,
)

_SECCIONES_TIPO = {
    "MANO DE OBRA",
    "MATERIALES",
    "MATERIAL",
    "EQUIPOS",
    "EQUIPO",
    "EQUIPOS Y HERRAMIENTAS",
    "EQUIPO Y HERRAMIENTAS",
    "MAQUINARIA Y EQUIPO",
    "HERRAMIENTAS",
    "SUBCONTRATOS",
    "SUB-CONTRATOS",
    "SUB CONTRATOS",
    "SUBCONTRATO",
    "SERVICIOS",
}


def _detectar_columnas_tabla(celdas_str: list[str]) -> dict[str, int] | None:
    """Detecta si una fila corresponde al encabezado de la tabla de recursos."""
    tokens = [_limpiar_token_header(c) for c in celdas_str]

    def es_col_desc(t: str) -> bool:
        return any(
            k in t
            for k in (
                "DESCRIP",
                "RECURSO",
                "INSUMO",
                "ESPECIF",
                "DENOM",
                "CONCEPTO",
                "DETALLE",
                "NOMBRE",
            )
        )

    def es_col_unid(t: str) -> bool:
        return t in {"UNIDAD", "UND", "UNID", "UM", "U.M", "MEDIDA", "U", "UN"} or t.startswith("UNID")

    def es_col_cant(t: str) -> bool:
        return any(k in t for k in ("CANTIDAD", "COEF", "APORTE", "INCIDENCIA")) or t == "CANT"

    def es_col_cuad(t: str) -> bool:
        return "CUADRILLA" in t or t in {"CUAD", "CUADR"}

    def es_col_tipo(t: str) -> bool:
        return t in {"TIPO", "TIPO_RECURSO", "CLASE", "GRUPO", "CATEGORIA"}

    def es_col_cod(t: str) -> bool:
        return t in {"CODIGO", "COD", "INDICE", "ITEM"}

    def es_col_parcial(t: str) -> bool:
        return "PARCIAL" in t

    tiene_desc = any(es_col_desc(t) for t in tokens)
    tiene_unid_o_cant = any(es_col_unid(t) or es_col_cant(t) for t in tokens)
    if not (tiene_desc and tiene_unid_o_cant):
        return None

    cols: dict[str, int] = {}
    for i, t in enumerate(tokens):
        if es_col_desc(t) and "nombre" not in cols:
            cols["nombre"] = i
        elif es_col_unid(t) and "unidad" not in cols:
            cols["unidad"] = i
        elif es_col_cuad(t) and "cuadrilla" not in cols:
            cols["cuadrilla"] = i
        elif es_col_cant(t) and "cantidad" not in cols:
            cols["cantidad"] = i
        elif es_col_tipo(t) and "tipo" not in cols:
            cols["tipo"] = i
        elif es_col_cod(t) and "codigo" not in cols:
            cols["codigo"] = i
        elif es_col_parcial(t) and "parcial" not in cols:
            cols["parcial"] = i
    return cols if "nombre" in cols else None


def _detectar_inicio_partida(
    celdas_str: list[str], cols_tabla: dict[str, int]
) -> tuple[str, str] | None:
    """
    Detecta si una fila representa el encabezado de una nueva Partida ACU.
    Retorna (codigo, nombre) o None.
    """
    no_vacias = [(i, c) for i, c in enumerate(celdas_str) if c]
    if not no_vacias:
        return None

    if _detectar_columnas_tabla(celdas_str) is not None:
        return None

    texto_fila_norm = normalizar_texto(" ".join(c for _, c in no_vacias))
    if any(k in texto_fila_norm for k in ("RENDIMIENTO", "COSTO UNITARIO", "SUBTOTAL", "TOTAL ")):
        return None

    idx_cant = cols_tabla.get("cantidad")
    idx_unid = cols_tabla.get("unidad")
    tiene_datos_recurso = (
        idx_cant is not None
        and idx_unid is not None
        and idx_cant < len(celdas_str)
        and idx_unid < len(celdas_str)
        and bool(celdas_str[idx_unid])
        and _a_float(celdas_str[idx_cant]) is not None
    )

    for pos, (_, val) in enumerate(no_vacias):
        val_norm = normalizar_texto(val)

        # Caso 1: Empieza con "PARTIDA" o "ITEM"
        if re.match(r"^(?:PARTIDA|ITEM)(?:\s*N°|\s*NRO\.?|\s*[:\-]|\s+|$)", val_norm):
            resto = re.sub(
                r"^(?:PARTIDA|ITEM)(?:\s*N°|\s*NRO\.?)?\s*[:\-]?\s*", "", val, flags=re.IGNORECASE
            ).strip()
            if resto:
                m_inl = _PATRON_PARTIDA_INLINE.match(resto)
                if m_inl:
                    return m_inl.group(1).rstrip("."), m_inl.group(2).strip()
                siguientes = [x for _, x in no_vacias[pos + 1 :]]
                if (_PATRON_CODIGO_PARTIDA.match(resto) or re.match(r"^\d{1,3}$", resto)) and siguientes:
                    return resto.rstrip("."), siguientes[0]
                return "", resto
            siguientes = [x for _, x in no_vacias[pos + 1 :]]
            if len(siguientes) >= 2 and (
                _PATRON_CODIGO_PARTIDA.match(siguientes[0]) or re.match(r"^\d{1,3}$", siguientes[0])
            ):
                return siguientes[0].rstrip("."), siguientes[1]
            if len(siguientes) >= 1:
                m2 = _PATRON_PARTIDA_INLINE.match(siguientes[0])
                if m2:
                    return m2.group(1).rstrip("."), m2.group(2).strip()
                return "", siguientes[0]

        # Caso 2: Celda con código jerárquico puro (ej. "01.01" o "01.01.02") seguido de descripción
        if _PATRON_CODIGO_PARTIDA.match(val) and not tiene_datos_recurso:
            siguientes = [x for _, x in no_vacias[pos + 1 :]]
            if siguientes:
                cand_nom = siguientes[0]
                if re.search(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]{3,}", cand_nom) and len(cand_nom) >= 4:
                    return val.rstrip("."), cand_nom

        # Caso 3: Celda combinada "01.01.01 LIMPIEZA MANUAL DE TERRENO" sin palabra "Partida"
        if not tiene_datos_recurso:
            m_inl = _PATRON_PARTIDA_INLINE.match(val)
            if m_inl:
                cod_cand = m_inl.group(1).rstrip(".")
                nom_cand = m_inl.group(2).strip()
                if (
                    "/DIA" not in nom_cand.upper()
                    and re.search(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]{3,}", nom_cand)
                    and len(nom_cand) >= 5
                ):
                    return cod_cand, nom_cand

    return None


def _extraer_rendimiento_y_unidad(celdas_str: list[str], partida_actual: dict[str, Any]) -> bool:
    """
    Extrae rendimiento, unidad y C.U. directo (solo informativo) de la partida,
    incluyendo filas S10 tipo: 'm2/DIA | 20 | EQ. | 20 | Costo unitario directo por : m2 | 108.4351'.
    Retorna True si la fila corresponde a metadatos de rendimiento/unidad.
    """
    texto_norm = normalizar_texto(" ".join(c for c in celdas_str if c))
    es_metadato = False

    # Caso S10: celda con "<unidad>/DIA" (ej. "m2/DIA", "und/DIA", "mes/DIA")
    for c_idx, val in enumerate(celdas_str):
        if not val:
            continue
        m_ud = re.match(r"^([a-zA-Z0-9²³%/]+)\s*/\s*D[IÍ]A$", val.strip(), re.IGNORECASE)
        if m_ud:
            es_metadato = True
            u_raw = m_ud.group(1).strip()
            partida_actual["unidad_rendimiento"] = f"{u_raw}/DIA"
            if not partida_actual["unidad"]:
                partida_actual["unidad"] = u_raw
                partida_actual["unidad_norm"] = normalizar_unidad(u_raw)
            for nxt in celdas_str[c_idx + 1 :]:
                if nxt:
                    num = _a_float(nxt)
                    if num is not None and partida_actual["rendimiento"] is None:
                        partida_actual["rendimiento"] = num
                    break
            break

    # Caso "Costo unitario directo por : m2" | 108.4351
    for c_idx, val in enumerate(celdas_str):
        if not val:
            continue
        m_cu = re.search(
            r"COSTO\s+UNITARIO\s+DIRECTO\s+POR\s*[:\-]?\s*([a-zA-Z0-9²³%/]+)",
            val.strip(),
            re.IGNORECASE,
        )
        if m_cu:
            es_metadato = True
            u_cu = m_cu.group(1).strip()
            partida_actual["unidad"] = u_cu
            partida_actual["unidad_norm"] = normalizar_unidad(u_cu)
            for nxt in celdas_str[c_idx + 1 :]:
                if nxt:
                    num_cu = _a_float(nxt)
                    if num_cu is not None:
                        partida_actual["costo_unitario"] = num_cu
                    break
            break

    if "RENDIMIENTO" in texto_norm or re.search(r"\bREND\.?\b", texto_norm):
        es_metadato = True
        for c_idx, val in enumerate(celdas_str):
            if not val:
                continue
            v_norm = normalizar_texto(val)
            if "RENDIMIENTO" in v_norm or re.search(r"\bREND\.?\b", v_norm):
                candidato = " ".join(c for c in celdas_str[c_idx:] if c)
                m_u = re.search(r"([a-zA-Z0-9²³]+)\s*/\s*D[IÍ]A", candidato, re.IGNORECASE)
                if m_u:
                    u_raw = m_u.group(1).strip()
                    partida_actual["unidad_rendimiento"] = f"{u_raw}/DIA"
                    if not partida_actual["unidad"]:
                        partida_actual["unidad"] = u_raw
                        partida_actual["unidad_norm"] = normalizar_unidad(u_raw)

                sin_unidad_dia = re.sub(
                    r"[a-zA-Z0-9²³]+\s*/\s*D[IÍ]A", " ", candidato, flags=re.IGNORECASE
                )
                m_r = re.search(r"(\d+(?:[.,]\d+)?)", sin_unidad_dia)
                if m_r and partida_actual["rendimiento"] is None:
                    partida_actual["rendimiento"] = _a_float(m_r.group(1))
                break

    if re.search(r"\b(?:UNIDAD|UND\.?\s*[:\-]|U\.M\.?\s*[:\-])\b", texto_norm) and "DESCRIP" not in texto_norm:
        for c_idx, val in enumerate(celdas_str):
            v_norm = normalizar_texto(val)
            if re.match(r"^(?:UNIDAD(?:\s*[:\-]|$)|UND\.?\s*[:\-]|U\.M\.?\s*[:\-])", v_norm):
                es_metadato = True
                resto_u = re.sub(
                    r"^(?:UNIDAD|UND\.?|U\.M\.?)\s*[:\-]?\s*", "", val, flags=re.IGNORECASE
                ).strip()
                if not resto_u:
                    siguientes = [x for x in celdas_str[c_idx + 1 :] if x]
                    resto_u = siguientes[0] if siguientes else ""
                if resto_u and len(resto_u) <= 15 and "RENDIMIENTO" not in normalizar_texto(resto_u):
                    partida_actual["unidad"] = resto_u
                    partida_actual["unidad_norm"] = normalizar_unidad(resto_u)
                break

    return es_metadato


def _detectar_seccion_tipo(celdas_str: list[str]) -> str:
    """Detecta encabezados de sección (Mano de Obra, Materiales, Equipos, Subcontratos)."""
    for val in celdas_str:
        if not val:
            continue
        t = _limpiar_token_header(val)
        if t in _SECCIONES_TIPO:
            return normalizar_tipo_recurso(t)
        t_sin_num = re.sub(r"^\d+[\.\-\s]+", "", t).strip()
        if t_sin_num in _SECCIONES_TIPO:
            return normalizar_tipo_recurso(t_sin_num)
    return ""


def _inferir_tipo_por_recurso(nombre_norm: str, unidad_norm: str) -> str:
    """Fallback para inferir tipo de recurso si no hubo subtítulo de sección."""
    if "%MO" in unidad_norm.upper() or "HERRAMIENTAS MANUALES" in nombre_norm:
        return "Equipo"
    if unidad_norm == "hh" or nombre_norm in ("PARTICIPANTE", "PEON", "OFICIAL", "OPERARIO", "CAPATAZ"):
        return "Mano de Obra"
    if unidad_norm == "hm":
        return "Equipo"
    return ""


def _leer_formato_s10(
    hojas: dict[str, list[list[Any]]], config: dict[str, Any]
) -> tuple[list[dict[str, Any]], list[str]]:
    """
    Extrae partidas y recursos de hojas Excel en formato reporte S10 / Llamkasun Perú.
    Retorna (partidas_validas, descartes_partidas).
    """
    ign_t = config.get("IGNORAR_TILDES", True)
    ign_m = config.get("IGNORAR_MAYUSCULAS", True)
    ign_e = config.get("IGNORAR_ESPACIOS", True)

    partidas_brutas: list[dict[str, Any]] = []
    descartes: list[str] = []

    for nombre_hoja, matriz in hojas.items():
        partida_actual: dict[str, Any] | None = None
        tipo_actual = ""
        cols_tabla: dict[str, int] = {}

        for r_idx, row in enumerate(matriz):
            celdas_str = [str(c).strip() if c is not None else "" for c in row]
            if not any(celdas_str):
                continue

            texto_norm = normalizar_texto(" ".join(c for c in celdas_str if c))

            nuevas_cols = _detectar_columnas_tabla(celdas_str)
            if nuevas_cols is not None:
                cols_tabla = nuevas_cols
                continue

            inicio = _detectar_inicio_partida(celdas_str, cols_tabla)
            if inicio is not None:
                cod, nom = inicio
                if partida_actual is not None:
                    partidas_brutas.append(partida_actual)
                partida_actual = {
                    "codigo": cod,
                    "nombre": nom,
                    "nombre_normalizado": normalizar_texto(nom, ign_t, ign_m, ign_e),
                    "unidad": "",
                    "unidad_norm": "",
                    "rendimiento": None,
                    "unidad_rendimiento": "",
                    "hoja_origen": nombre_hoja,
                    "fila_origen": r_idx + 1,
                    "recursos": [],
                }
                tipo_actual = ""
                continue

            if partida_actual is None:
                continue

            if _extraer_rendimiento_y_unidad(celdas_str, partida_actual):
                continue

            if any(
                k in texto_norm
                for k in ("COSTO UNITARIO DIRECTO", "COSTO DIRECTO", "TOTAL COSTO UNITARIO")
            ):
                tipo_actual = ""
                continue

            sec = _detectar_seccion_tipo(celdas_str)
            if sec:
                idx_cant = cols_tabla.get("cantidad")
                tiene_cant = (
                    idx_cant is not None
                    and idx_cant < len(celdas_str)
                    and _a_float(celdas_str[idx_cant]) is not None
                )
                if not tiene_cant:
                    tipo_actual = sec
                    continue

            if cols_tabla and "nombre" in cols_tabla:
                idx_nom = cols_tabla["nombre"]
                nombre_r = celdas_str[idx_nom] if idx_nom < len(celdas_str) else ""
                if not nombre_r:
                    continue
                n_r_norm = normalizar_texto(nombre_r, ign_t, ign_m, ign_e)
                if any(
                    n_r_norm.startswith(pref)
                    for pref in ("SUBTOTAL", "SUB-TOTAL", "SUB TOTAL", "TOTAL", "COSTO ", "PRECIO ")
                ):
                    continue

                u_r = (
                    celdas_str[cols_tabla["unidad"]]
                    if "unidad" in cols_tabla and cols_tabla["unidad"] < len(celdas_str)
                    else ""
                )
                cuad_r = (
                    _a_float(celdas_str[cols_tabla["cuadrilla"]])
                    if "cuadrilla" in col_map_val(cols_tabla, "cuadrilla", len(celdas_str))
                    else None
                )
                cant_r = (
                    _a_float(celdas_str[cols_tabla["cantidad"]])
                    if "cantidad" in cols_tabla and cols_tabla["cantidad"] < len(celdas_str)
                    else None
                )
                parcial_r = (
                    _a_float(celdas_str[cols_tabla["parcial"]])
                    if "parcial" in cols_tabla and cols_tabla["parcial"] < len(celdas_str)
                    else None
                )
                tipo_r = (
                    normalizar_tipo_recurso(celdas_str[cols_tabla["tipo"]])
                    if "tipo" in cols_tabla and cols_tabla["tipo"] < len(celdas_str)
                    else tipo_actual
                )
                if not tipo_r:
                    tipo_r = _inferir_tipo_por_recurso(n_r_norm, normalizar_unidad(u_r))

                if cant_r is None and cuad_r is None and not u_r:
                    continue

                partida_actual["recursos"].append(
                    {
                        "orden": len(partida_actual["recursos"]) + 1,
                        "tipo": tipo_r,
                        "nombre": nombre_r,
                        "nombre_normalizado": n_r_norm,
                        "unidad": u_r,
                        "unidad_norm": normalizar_unidad(u_r),
                        "cuadrilla": cuad_r,
                        "cantidad": cant_r,
                        "parcial": parcial_r,
                        "fila_origen": r_idx + 1,
                    }
                )

        if partida_actual is not None:
            partidas_brutas.append(partida_actual)

    validas: list[dict[str, Any]] = []
    for p in partidas_brutas:
        if not p["nombre"]:
            descartes.append(f"Hoja '{p['hoja_origen']}' fila {p['fila_origen']}: descartada por nombre vacío.")
        elif not p["recursos"] and p["rendimiento"] is None:
            descartes.append(
                f"Hoja '{p['hoja_origen']}' fila {p['fila_origen']} ('{p['codigo']} {p['nombre']}'): "
                "descartada porque no se extrajeron recursos ni rendimiento."
            )
        else:
            validas.append(p)

    return validas, descartes


def col_map_val(cols_tabla: dict[str, int], key: str, row_len: int) -> list[str]:
    return [key] if key in cols_tabla and cols_tabla[key] < row_len else []


def _construir_diagnostico_hojas(
    hojas: dict[str, list[list[Any]]], metadatos: dict[str, dict[str, Any]]
) -> list[dict[str, Any]]:
    """
    Construye un diagnóstico detallado de cada hoja examinada: primeras 50 filas con
    coordenadas, celdas combinadas, filas/columnas ocultas, fórmulas y posibles encabezados.
    """
    diagnostico: list[dict[str, Any]] = []

    for nombre_h, matriz in hojas.items():
        meta = metadatos.get(nombre_h, {})
        filas_50: list[str] = []
        coords_codigos: list[str] = []
        coords_rendimiento: list[str] = []
        coords_unidad: list[str] = []
        posibles_headers: list[str] = []

        filas_con_datos = 0
        for r_idx, row in enumerate(matriz, start=1):
            celdas_coord: list[str] = []
            celdas_str: list[str] = []
            for c_idx, val in enumerate(row, start=1):
                s = str(val).strip() if val is not None else ""
                celdas_str.append(s)
                if s:
                    coord = f"{get_column_letter(c_idx)}{r_idx}"
                    celdas_coord.append(f"[{coord}] {s}")

                    if _PATRON_CODIGO_PARTIDA.match(s) or _PATRON_PARTIDA_INLINE.match(s):
                        if len(coords_codigos) < 25:
                            coords_codigos.append(f"{coord}: {s[:60]}")

                    s_norm = normalizar_texto(s)
                    if "RENDIMIENTO" in s_norm or "/DIA" in s_norm:
                        if len(coords_rendimiento) < 20:
                            coords_rendimiento.append(f"{coord}: {s[:60]}")
                    if re.match(r"^(?:UNIDAD|UND\.?|U\.M\.?)(?:\s*[:\-]|$)", s_norm):
                        if len(coords_unidad) < 20:
                            coords_unidad.append(f"{coord}: {s[:40]}")

            if celdas_coord:
                filas_con_datos += 1
                if r_idx <= 50:
                    oculta_tag = " (OCULTA)" if r_idx in meta.get("filas_ocultas", []) else ""
                    filas_50.append(f"Fila {r_idx}{oculta_tag}: " + " | ".join(celdas_coord[:10]))

                if _detectar_columnas_tabla(celdas_str) is not None and len(posibles_headers) < 10:
                    posibles_headers.append(f"Fila {r_idx}: " + " | ".join(c for c in celdas_str if c))

        diagnostico.append(
            {
                "hoja": nombre_h,
                "filas_totales": meta.get("filas_totales", len(matriz)),
                "columnas_totales": meta.get("columnas_totales", 0),
                "filas_con_datos": filas_con_datos,
                "celdas_combinadas": len(meta.get("celdas_combinadas", [])),
                "detalle_combinadas": meta.get("celdas_combinadas", [])[:30],
                "filas_ocultas": meta.get("filas_ocultas", []),
                "columnas_ocultas": meta.get("columnas_ocultas", []),
                "formulas_muestra": meta.get("formulas_muestra", []),
                "coords_codigos": coords_codigos,
                "coords_unidad": coords_unidad,
                "coords_rendimiento": coords_rendimiento,
                "posibles_headers_recursos": posibles_headers,
                "primeras_50_filas": filas_50,
            }
        )

    return diagnostico


def construir_vista_previa(partidas: list[dict[str, Any]], max_partidas: int = 5) -> list[dict[str, Any]]:
    """
    Construye una tabla plana de vista previa con las primeras N partidas identificadas
    para validación visual antes de ejecutar la comparación.
    """
    filas: list[dict[str, Any]] = []
    for p in partidas[:max_partidas]:
        recursos = p.get("recursos", [])
        if not recursos:
            filas.append(
                {
                    "Hoja": p.get("hoja_origen", ""),
                    "Código de partida": p.get("codigo", ""),
                    "Descripción": p.get("nombre", ""),
                    "Unidad": p.get("unidad", ""),
                    "Rendimiento": p.get("rendimiento"),
                    "Tipo de recurso": "-",
                    "Nombre del recurso": "(Sin recursos extraídos)",
                    "Unidad del recurso": "-",
                    "Cuadrilla": None,
                    "Cantidad": None,
                }
            )
            continue
        for r in recursos:
            filas.append(
                {
                    "Hoja": p.get("hoja_origen", ""),
                    "Código de partida": p.get("codigo", ""),
                    "Descripción": p.get("nombre", ""),
                    "Unidad": p.get("unidad", ""),
                    "Rendimiento": p.get("rendimiento"),
                    "Tipo de recurso": r.get("tipo", ""),
                    "Nombre del recurso": r.get("nombre", ""),
                    "Unidad del recurso": r.get("unidad", ""),
                    "Cuadrilla": r.get("cuadrilla"),
                    "Cantidad": r.get("cantidad"),
                }
            )
    return filas


def _es_reporte_verificacion(hojas: dict[str, list[list[Any]]]) -> bool:
    """Detecta si el archivo Excel corresponde a un reporte de verificación generado por el sistema."""
    nombres = {normalizar_texto(h) for h in hojas.keys()}
    if {"RESUMEN", "COMPARACION_VISUAL", "DIFERENCIAS"}.issubset(nombres):
        return True
    if {"RESUMEN_EJECUTIVO", "RESULTADO_PARTIDAS", "OBSERVACIONES_DETALLADAS"}.issubset(nombres):
        return True
    return False


def leer_acu_proponente(
    archivo: str | Path | bytes | BinaryIO,
    nombre_archivo: str | None = None,
    config: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """
    Lee el Excel de ACU del Organismo Proponente e identifica todas sus partidas y recursos.
    Distingue entre:
    - ACU_ORIGINAL: archivo original de ACU del proyecto
    - REPORTE_VERIFICACION: reporte de salida generado por el sistema
    - NO_RECONOCIDO: archivo Excel sin estructura ACU reconocible
    """
    cfg = config or {
        "IGNORAR_TILDES": True,
        "IGNORAR_MAYUSCULAS": True,
        "IGNORAR_ESPACIOS": True,
    }
    hojas, metadatos = _leer_hojas_y_metadatos(archivo, nombre_archivo=nombre_archivo)
    diagnostico_hojas = _construir_diagnostico_hojas(hojas, metadatos)

    patrones_buscados = [
        "1. Formato estructurado (hojas PARTIDAS + DETALLE_ACU).",
        "2. Tabla plana con columnas de Partida, Recurso/Insumo y Cantidad/Aporte.",
        "3. Bloques ACU S10/Llamkasun: código jerárquico (01.01, 01.01.02, OE.1.1) o etiqueta 'Partida'/'Item' + Unidad/Rendimiento + tabla de recursos (Descripción/Recurso/Insumo + Unidad/Cantidad).",
    ]

    if _es_reporte_verificacion(hojas):
        return {
            "tipo_archivo": "REPORTE_VERIFICACION",
            "partidas": [],
            "formato_detectado": "REPORTE_VERIFICACION",
            "hojas_leidas": list(hojas.keys()),
            "diagnostico_hojas": diagnostico_hojas,
            "patrones_buscados": patrones_buscados,
            "descartes_partidas": [],
            "vista_previa": [],
            "advertencias": [
                "El archivo cargado corresponde a un reporte de verificación y no a un archivo original de ACU. "
                "Seleccione el Excel presentado por el Organismo Proponente."
            ],
        }

    partidas = _intentar_leer_formato_estructurado(hojas, cfg)
    formato = "ESTRUCTURADO_TABULAR"
    descartes: list[str] = []

    if not partidas:
        partidas, descartes = _leer_formato_s10(hojas, cfg)
        formato = "REPORTE_S10_ACU"

    advertencias: list[str] = []
    if not partidas:
        hojas_str = ", ".join(
            f"'{d['hoja']}' ({d['filas_totales']}x{d['columnas_totales']}, {d['filas_con_datos']} con datos)"
            for d in diagnostico_hojas
        )
        advertencias.append(
            f"No se pudieron identificar partidas ACU en las hojas examinadas: {hojas_str}."
        )

    return {
        "tipo_archivo": "ACU_ORIGINAL" if partidas else "NO_RECONOCIDO",
        "partidas": partidas,
        "formato_detectado": formato if partidas else "NO_RECONOCIDO",
        "hojas_leidas": list(hojas.keys()),
        "diagnostico_hojas": diagnostico_hojas,
        "patrones_buscados": patrones_buscados,
        "descartes_partidas": descartes,
        "vista_previa": construir_vista_previa(partidas, max_partidas=5),
        "advertencias": advertencias,
    }

