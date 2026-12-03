"""
Módulo de lectura e identificación de Análisis de Costos Unitarios (ACU) para AII.
Lee la Base Oficial (BASE_ACU_ESTRUCTURADA.xlsx) y los archivos Excel de ACU
presentados por los Organismos Proponentes (formato tabular o formato S10/Llamkasun).
"""

from __future__ import annotations

import io
import re
import unicodedata
from pathlib import Path
from typing import Any, BinaryIO

import openpyxl
import pandas as pd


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


def _leer_hojas_como_matrices(
    archivo: str | Path | bytes | BinaryIO, nombre_archivo: str | None = None
) -> dict[str, list[list[Any]]]:
    """Lee todas las hojas de un archivo .xlsx o .xls como matrices de valores."""
    if isinstance(archivo, (str, Path)):
        ruta = Path(archivo)
        ext = ruta.suffix.lower()
        contenido: Any = ruta
    else:
        ext = Path(nombre_archivo or getattr(archivo, "name", "archivo.xlsx")).suffix.lower()
        if isinstance(archivo, bytes):
            contenido = io.BytesIO(archivo)
        else:
            archivo.seek(0)
            contenido = io.BytesIO(archivo.read())

    hojas: dict[str, list[list[Any]]] = {}
    if ext == ".xls":
        xl = pd.ExcelFile(contenido, engine="xlrd")
        for sheet in xl.sheet_names:
            df = pd.read_excel(xl, sheet_name=sheet, header=None)
            hojas[sheet] = df.where(pd.notna(df), None).values.tolist()
    else:
        wb = openpyxl.load_workbook(contenido, data_only=True, read_only=True)
        try:
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                hojas[sheet] = [list(row) for row in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    return hojas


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
        for fila_idx, fila in enumerate(matriz[:25]):
            celdas = [normalizar_texto(c) for c in fila]
            tiene_partida = any(
                c in ("PARTIDA", "NOMBRE_PARTIDA", "DESCRIPCION PARTIDA", "NOMBRE PARTIDA")
                for c in celdas
            )
            tiene_recurso = any(
                c in ("RECURSO", "NOMBRE_RECURSO", "INSUMO", "DESCRIPCION RECURSO")
                for c in celdas
            )
            tiene_cantidad = any("CANTIDAD" in c for c in celdas)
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
                    elif c in ("UNIDAD", "UND", "UNID") and "unidad_partida" not in col_map:
                        # Si hay dos columnas UNIDAD, la primera suele ser de partida o recurso
                        if "unidad_1" not in col_map:
                            col_map["unidad_1"] = i
                        else:
                            col_map["unidad_2"] = i
                    elif c in ("UNIDAD_RECURSO", "UND_RECURSO"):
                        col_map["unidad_recurso"] = i
                    elif "RENDIMIENTO" in c and "UNIDAD" not in c:
                        col_map["rendimiento"] = i
                    elif c in ("TIPO", "TIPO_RECURSO"):
                        col_map["tipo"] = i
                    elif c in ("RECURSO", "NOMBRE_RECURSO", "INSUMO", "DESCRIPCION RECURSO"):
                        col_map["recurso"] = i
                    elif "CUADRILLA" in c:
                        col_map["cuadrilla"] = i
                    elif "CANTIDAD" in c:
                        col_map["cantidad"] = i

                partidas_map: dict[tuple[str, str], dict[str, Any]] = {}
                orden_claves: list[tuple[str, str]] = []
                for r_idx in range(fila_idx + 1, len(matriz)):
                    row = matriz[r_idx]
                    if not row or all(v is None or str(v).strip() == "" for v in row):
                        continue
                    nombre_p = (
                        str(row[col_map["partida"]]).strip()
                        if "partida" in col_map and col_map["partida"] < len(row) and row[col_map["partida"]] is not None
                        else ""
                    )
                    nombre_r = (
                        str(row[col_map["recurso"]]).strip()
                        if "recurso" in col_map and col_map["recurso"] < len(row) and row[col_map["recurso"]] is not None
                        else ""
                    )
                    if not nombre_p or not nombre_r:
                        continue
                    codigo_p = (
                        str(row[col_map["codigo"]]).strip()
                        if "codigo" in col_map and col_map["codigo"] < len(row) and row[col_map["codigo"]] is not None
                        else ""
                    )
                    u_p_idx = col_map.get("unidad_partida", col_map.get("unidad_1"))
                    u_r_idx = col_map.get("unidad_recurso", col_map.get("unidad_2", col_map.get("unidad_1")))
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


_PATRON_CODIGO_PARTIDA = re.compile(r"^\d{1,3}(?:\.\d{1,3}){1,4}$")
_PATRON_PARTIDA_INLINE = re.compile(
    r"^(?:PARTIDA\s*[:\-]?\s*)?(\d{1,3}(?:\.\d{1,3}){1,4})\s+(.+)$", re.IGNORECASE
)
_PATRON_RENDIMIENTO = re.compile(
    r"(\d+(?:[.,]\d+)?)\s*([a-zA-Z0-9²³%/]+)?(?:/DIA|X\s*DIA)?", re.IGNORECASE
)


def _leer_formato_s10(
    hojas: dict[str, list[list[Any]]], config: dict[str, Any]
) -> list[dict[str, Any]]:
    """
    Extrae partidas y recursos de hojas Excel en formato reporte S10 / Llamkasun Perú.
    Reconoce bloques encabezados por código/nombre de partida, rendimiento, unidad y
    tablas de recursos agrupadas por Mano de Obra, Materiales, Equipos y Subcontratos.
    """
    ign_t = config.get("IGNORAR_TILDES", True)
    ign_m = config.get("IGNORAR_MAYUSCULAS", True)
    ign_e = config.get("IGNORAR_ESPACIOS", True)

    partidas: list[dict[str, Any]] = []

    for nombre_hoja, matriz in hojas.items():
        partida_actual: dict[str, Any] | None = None
        tipo_actual = ""
        cols_tabla: dict[str, int] = {}

        for r_idx, row in enumerate(matriz):
            celdas_str = [str(c).strip() if c is not None else "" for c in row]
            if not any(celdas_str):
                continue

            texto_fila = " ".join(c for c in celdas_str if c)
            texto_norm = normalizar_texto(texto_fila)

            # Detectar cierre de bloque de partida
            if any(
                k in texto_norm
                for k in ("COSTO UNITARIO DIRECTO", "COSTO DIRECTO", "TOTAL COSTO UNITARIO")
            ):
                cols_tabla = {}
                tipo_actual = ""
                continue

            # Detectar encabezado de nueva Partida
            nueva_partida = None
            for c_idx, val in enumerate(celdas_str):
                if not val:
                    continue
                val_norm = normalizar_texto(val)
                if val_norm.startswith("PARTIDA"):
                    resto = re.sub(r"^PARTIDA\s*[:\-]?\s*", "", val, flags=re.IGNORECASE).strip()
                    m_inl = _PATRON_PARTIDA_INLINE.match(resto)
                    if m_inl:
                        nueva_partida = (m_inl.group(1), m_inl.group(2).strip())
                    else:
                        # Buscar código y nombre en celdas siguientes
                        siguientes = [x for x in celdas_str[c_idx + 1 :] if x]
                        if len(siguientes) >= 2 and _PATRON_CODIGO_PARTIDA.match(siguientes[0]):
                            nueva_partida = (siguientes[0], siguientes[1])
                        elif len(siguientes) >= 1:
                            m2 = _PATRON_PARTIDA_INLINE.match(siguientes[0])
                            if m2:
                                nueva_partida = (m2.group(1), m2.group(2).strip())
                            else:
                                nueva_partida = ("", siguientes[0])
                    break
                if _PATRON_CODIGO_PARTIDA.match(val) and not cols_tabla:
                    siguientes = [x for x in celdas_str[c_idx + 1 :] if x]
                    if siguientes and len(siguientes[0]) > 4:
                        nueva_partida = (val, siguientes[0])
                        break

            if nueva_partida:
                cod, nom = nueva_partida
                if partida_actual is not None:
                    partidas.append(partida_actual)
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
                cols_tabla = {}
                continue

            if partida_actual is None:
                continue

            # Detectar metadatos de Rendimiento y Unidad de partida
            if "RENDIMIENTO" in texto_norm:
                for c_idx, val in enumerate(celdas_str):
                    if not val:
                        continue
                    v_norm = normalizar_texto(val)
                    if "RENDIMIENTO" in v_norm:
                        candidato = " ".join(celdas_str[c_idx:])
                        m_r = re.search(
                            r"(?:MO\.?|EQ\.?|RENDIMIENTO\s*[:\-]?)?\s*(\d+(?:[.,]\d+)?)",
                            candidato,
                            re.IGNORECASE,
                        )
                        if m_r and partida_actual["rendimiento"] is None:
                            partida_actual["rendimiento"] = _a_float(m_r.group(1))
                        m_u = re.search(r"([a-zA-Z0-9²³]+)\s*/\s*DIA", candidato, re.IGNORECASE)
                        if m_u:
                            u_raw = m_u.group(1).strip()
                            partida_actual["unidad_rendimiento"] = f"{u_raw}/DIA"
                            if not partida_actual["unidad"]:
                                partida_actual["unidad"] = u_raw
                                partida_actual["unidad_norm"] = normalizar_unidad(u_raw)
                        break

            if "UNIDAD" in texto_norm and not cols_tabla and "DESCRIPCION" not in texto_norm:
                for c_idx, val in enumerate(celdas_str):
                    if normalizar_texto(val).startswith("UNIDAD"):
                        resto_u = re.sub(r"^UNIDAD\s*[:\-]?\s*", "", val, flags=re.IGNORECASE).strip()
                        if not resto_u:
                            siguientes = [x for x in celdas_str[c_idx + 1 :] if x]
                            resto_u = siguientes[0] if siguientes else ""
                        if resto_u and len(resto_u) <= 12:
                            partida_actual["unidad"] = resto_u
                            partida_actual["unidad_norm"] = normalizar_unidad(resto_u)
                        break

            # Detectar encabezado de tabla de recursos
            celdas_norm = [normalizar_texto(c) for c in celdas_str]
            if any(
                c in ("DESCRIPCION", "RECURSO", "INSUMO", "NOMBRE_RECURSO") for c in celdas_norm
            ) and any(c in ("UNIDAD", "UND", "UNID", "CANTIDAD") for c in celdas_norm):
                cols_tabla = {}
                for i, c in enumerate(celdas_norm):
                    if c in ("DESCRIPCION", "RECURSO", "INSUMO", "NOMBRE_RECURSO"):
                        cols_tabla["nombre"] = i
                    elif c in ("UNIDAD", "UND", "UNID"):
                        cols_tabla["unidad"] = i
                    elif "CUADRILLA" in c:
                        cols_tabla["cuadrilla"] = i
                    elif "CANTIDAD" in c:
                        cols_tabla["cantidad"] = i
                    elif c in ("TIPO", "CLASE"):
                        cols_tabla["tipo"] = i
                continue

            # Detectar subtítulo de sección de recurso
            if len([c for c in celdas_str if c]) <= 2:
                if texto_norm in (
                    "MANO DE OBRA",
                    "MATERIALES",
                    "MATERIAL",
                    "EQUIPOS",
                    "EQUIPO",
                    "EQUIPOS Y HERRAMIENTAS",
                    "SUBCONTRATOS",
                    "SUB-CONTRATOS",
                    "SUBCONTRATO",
                ):
                    tipo_actual = normalizar_tipo_recurso(texto_norm)
                    continue

            # Extraer fila de recurso
            if cols_tabla and "nombre" in cols_tabla:
                idx_nom = cols_tabla["nombre"]
                nombre_r = celdas_str[idx_nom] if idx_nom < len(celdas_str) else ""
                if not nombre_r:
                    continue
                n_r_norm = normalizar_texto(nombre_r, ign_t, ign_m, ign_e)
                if any(
                    n_r_norm.startswith(pref)
                    for pref in ("SUBTOTAL", "SUB-TOTAL", "TOTAL", "COSTO ")
                ):
                    continue
                if n_r_norm in ("MANO DE OBRA", "MATERIALES", "EQUIPOS", "SUBCONTRATOS"):
                    tipo_actual = normalizar_tipo_recurso(n_r_norm)
                    continue

                u_r = (
                    celdas_str[cols_tabla["unidad"]]
                    if "unidad" in cols_tabla and cols_tabla["unidad"] < len(celdas_str)
                    else ""
                )
                cuad_r = (
                    _a_float(celdas_str[cols_tabla["cuadrilla"]])
                    if "cuadrilla" in cols_tabla and cols_tabla["cuadrilla"] < len(celdas_str)
                    else None
                )
                cant_r = (
                    _a_float(celdas_str[cols_tabla["cantidad"]])
                    if "cantidad" in cols_tabla and cols_tabla["cantidad"] < len(celdas_str)
                    else None
                )
                tipo_r = (
                    normalizar_tipo_recurso(celdas_str[cols_tabla["tipo"]])
                    if "tipo" in cols_tabla and cols_tabla["tipo"] < len(celdas_str)
                    else tipo_actual
                )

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
                        "fila_origen": r_idx + 1,
                    }
                )

        if partida_actual is not None:
            partidas.append(partida_actual)

    return [p for p in partidas if p["nombre"] and (p["recursos"] or p["rendimiento"] is not None)]


def leer_acu_proponente(
    archivo: str | Path | bytes | BinaryIO,
    nombre_archivo: str | None = None,
    config: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """
    Lee el Excel de ACU del Organismo Proponente e identifica todas sus partidas y recursos.
    Soporta formato estructurado/tabular y formato reporte S10/Llamkasun Perú.
    """
    cfg = config or {
        "IGNORAR_TILDES": True,
        "IGNORAR_MAYUSCULAS": True,
        "IGNORAR_ESPACIOS": True,
    }
    hojas = _leer_hojas_como_matrices(archivo, nombre_archivo=nombre_archivo)

    partidas = _intentar_leer_formato_estructurado(hojas, cfg)
    formato = "ESTRUCTURADO_TABULAR"
    if not partidas:
        partidas = _leer_formato_s10(hojas, cfg)
        formato = "REPORTE_S10_ACU"

    advertencias: list[str] = []
    if not partidas:
        advertencias.append(
            "No se pudieron identificar partidas ACU en el archivo cargado. "
            "Verifique que contenga encabezados de Partida, Unidad, Rendimiento y Recursos."
        )

    return {
        "partidas": partidas,
        "formato_detectado": formato,
        "hojas_leidas": list(hojas.keys()),
        "advertencias": advertencias,
    }
