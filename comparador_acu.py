"""
Módulo de comparación de Análisis de Costos Unitarios (ACU) para AII.
Compara partidas y recursos del Organismo Proponente contra la Base Oficial
(BASE_ACU_ESTRUCTURADA.xlsx), aplicando los parámetros de CONFIGURACION.
Exclusivo para Actividades de Intervención Inmediata (AII).
"""

from __future__ import annotations

from difflib import SequenceMatcher
from typing import Any

from lector_excel import normalizar_unidad


TOLERANCIA_NUMERICA = 1e-4
UMBRAL_SIMILITUD_PARTIDA = 0.85
UMBRAL_SIMILITUD_CODIGO_PARTIDA = 0.68
UMBRAL_SIMILITUD_RECURSO = 0.86


def _similitud(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


def _son_iguales_num(a: float | None, b: float | None, tol: float = TOLERANCIA_NUMERICA) -> bool:
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    return abs(a - b) <= max(tol, abs(a) * 1e-3)


def _fmt_num(v: float | None) -> str:
    if v is None:
        return "-"
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f"{v:.4f}".rstrip("0").rstrip(".")


def _buscar_partida_oficial(
    partida_prop: dict[str, Any], base_oficial: dict[str, Any]
) -> tuple[dict[str, Any] | None, str, float]:
    """
    Busca la partida correspondiente en la Base Oficial.
    Retorna (partida_oficial, metodo_emparejamiento, similitud).
    """
    nombre_norm = partida_prop.get("nombre_normalizado", "")
    codigo = partida_prop.get("codigo", "").strip()
    unidad_norm = partida_prop.get("unidad_norm", "")

    por_nombre = base_oficial["partidas_por_nombre_norm"]
    if nombre_norm in por_nombre:
        candidatos = por_nombre[nombre_norm]
        if len(candidatos) == 1:
            return candidatos[0], "NOMBRE_EXACTO", 1.0
        for c in candidatos:
            if codigo and c["CODIGO"] == codigo:
                return c, "NOMBRE_Y_CODIGO_EXACTO", 1.0
        for c in candidatos:
            if unidad_norm and c["UNIDAD_NORM"] == unidad_norm:
                return c, "NOMBRE_Y_UNIDAD_EXACTO", 1.0
        return candidatos[0], "NOMBRE_EXACTO", 1.0

    # Búsqueda por código exacto con validación de similitud de nombre
    por_codigo = base_oficial["partidas_por_codigo"]
    if codigo and codigo in por_codigo:
        mejor = None
        mejor_sim = 0.0
        for c in por_codigo[codigo]:
            sim = _similitud(nombre_norm, c["NOMBRE_NORMALIZADO"])
            if sim > mejor_sim:
                mejor_sim = sim
                mejor = c
        if mejor and mejor_sim >= UMBRAL_SIMILITUD_CODIGO_PARTIDA:
            return mejor, "CODIGO_Y_SIMILITUD", mejor_sim

    # Búsqueda por similitud textual en todo el catálogo oficial
    mejor_p = None
    mejor_s = 0.0
    for c in base_oficial["partidas_por_id"].values():
        sim = _similitud(nombre_norm, c["NOMBRE_NORMALIZADO"])
        if sim > mejor_s:
            mejor_s = sim
            mejor_p = c

    if mejor_p and mejor_s >= UMBRAL_SIMILITUD_PARTIDA:
        return mejor_p, "SIMILITUD_NOMBRE", mejor_s

    return None, "NO_ENCONTRADO", 0.0


def _emparejar_recursos(
    recursos_of: list[dict[str, Any]], recursos_prop: list[dict[str, Any]]
) -> tuple[list[tuple[dict[str, Any], dict[str, Any], str]], list[dict[str, Any]], list[dict[str, Any]]]:
    """
    Empareja recursos de la Base Oficial con los del Proponente.
    Retorna (emparejados, faltantes_oficial, adicionales_proponente).
    """
    usados_prop: set[int] = set()
    emparejados: list[tuple[dict[str, Any], dict[str, Any], str]] = []
    faltantes: list[dict[str, Any]] = []

    # 1. Coincidencia exacta por nombre normalizado
    pendientes_of: list[dict[str, Any]] = []
    for r_of in recursos_of:
        encontrado_idx = None
        for idx, r_pr in enumerate(recursos_prop):
            if idx in usados_prop:
                continue
            if r_of["NOMBRE_NORMALIZADO"] == r_pr["nombre_normalizado"]:
                encontrado_idx = idx
                break
        if encontrado_idx is not None:
            usados_prop.add(encontrado_idx)
            emparejados.append((r_of, recursos_prop[encontrado_idx], "EXACTO"))
        else:
            pendientes_of.append(r_of)

    # 2. Coincidencia aproximada para evitar falsos positivos por errores tipográficos menores
    for r_of in pendientes_of:
        mejor_idx = None
        mejor_sim = 0.0
        for idx, r_pr in enumerate(recursos_prop):
            if idx in usados_prop:
                continue
            sim = _similitud(r_of["NOMBRE_NORMALIZADO"], r_pr["nombre_normalizado"])
            if sim > mejor_sim:
                mejor_sim = sim
                mejor_idx = idx
        if mejor_idx is not None and mejor_sim >= UMBRAL_SIMILITUD_RECURSO:
            usados_prop.add(mejor_idx)
            emparejados.append((r_of, recursos_prop[mejor_idx], f"SIMILAR ({mejor_sim:.0%})"))
        else:
            faltantes.append(r_of)

    adicionales = [r_pr for idx, r_pr in enumerate(recursos_prop) if idx not in usados_prop]
    return emparejados, faltantes, adicionales


def comparar_acu_proyecto(
    partidas_proponente: list[dict[str, Any]], base_oficial: dict[str, Any]
) -> dict[str, Any]:
    """
    Ejecuta la comparación completa de las partidas ACU del Organismo Proponente
    frente a la Base Oficial de AII.
    """
    config = base_oficial["config"]
    comparar_unidad = config.get("COMPARAR_UNIDAD", True)
    comparar_cuadrilla = config.get("COMPARAR_CUADRILLA", True)
    comparar_cantidad = config.get("COMPARAR_CANTIDAD", True)
    comparar_rendimiento = config.get("COMPARAR_RENDIMIENTO", True)

    resultados_partidas: list[dict[str, Any]] = []
    observaciones: list[dict[str, Any]] = []
    comparativo_recursos: list[dict[str, Any]] = []

    def agregar_obs(
        cod_p: str,
        nom_p: str,
        severidad: str,
        categoria: str,
        recurso: str,
        val_oficial: str,
        val_prop: str,
        detalle: str,
    ) -> dict[str, Any]:
        obs = {
            "ID_OBS": f"OBS-{len(observaciones) + 1:04d}",
            "CODIGO_PARTIDA": cod_p,
            "NOMBRE_PARTIDA": nom_p,
            "SEVERIDAD": severidad,
            "CATEGORIA": categoria,
            "RECURSO": recurso,
            "VALOR_OFICIAL": val_oficial,
            "VALOR_PROPONENTE": val_prop,
            "DETALLE": detalle,
        }
        observaciones.append(obs)
        return obs

    for p_prop in partidas_proponente:
        cod_p = p_prop.get("codigo", "") or "-"
        nom_p = p_prop.get("nombre", "")
        u_p = p_prop.get("unidad", "")
        u_p_norm = p_prop.get("unidad_norm", "") or normalizar_unidad(u_p)
        rend_p = p_prop.get("rendimiento")
        recursos_p = p_prop.get("recursos", [])

        p_of, metodo, similitud = _buscar_partida_oficial(p_prop, base_oficial)

        if p_of is None:
            obs = agregar_obs(
                cod_p=cod_p,
                nom_p=nom_p,
                severidad="ALTA",
                categoria="PARTIDA_NO_OFICIAL",
                recurso="-",
                val_oficial="No existe en Base Oficial AII",
                val_prop=nom_p,
                detalle="La partida del Organismo Proponente no se encuentra en la Base Oficial de AII.",
            )
            resultados_partidas.append(
                {
                    "CODIGO_PROPONENTE": cod_p,
                    "NOMBRE_PROPONENTE": nom_p,
                    "UNIDAD_PROPONENTE": u_p,
                    "RENDIMIENTO_PROPONENTE": rend_p,
                    "ESTADO": "NO ENCONTRADO",
                    "ID_PARTIDA_OFICIAL": "-",
                    "CODIGO_OFICIAL": "-",
                    "NOMBRE_OFICIAL": "-",
                    "UNIDAD_OFICIAL": "-",
                    "RENDIMIENTO_OFICIAL": None,
                    "METODO_EMPAREJAMIENTO": metodo,
                    "SIMILITUD": 0.0,
                    "TOTAL_RECURSOS_PROPONENTE": len(recursos_p),
                    "TOTAL_RECURSOS_OFICIAL": 0,
                    "NUM_OBSERVACIONES": 1,
                    "RESUMEN_OBSERVACIONES": obs["DETALLE"],
                }
            )
            continue

        obs_partida: list[dict[str, Any]] = []

        if metodo != "NOMBRE_EXACTO" and similitud < 0.999:
            obs_partida.append(
                agregar_obs(
                    cod_p=cod_p,
                    nom_p=nom_p,
                    severidad="BAJA",
                    categoria="NOMBRE_PARTIDA",
                    recurso="-",
                    val_oficial=p_of["NOMBRE_PARTIDA"],
                    val_prop=nom_p,
                    detalle=f"Denominación de partida difiere levemente de la Base Oficial (similitud {similitud:.0%}).",
                )
            )

        # Comparar Unidad de la partida
        if comparar_unidad and u_p_norm and p_of["UNIDAD_NORM"] and u_p_norm != p_of["UNIDAD_NORM"]:
            obs_partida.append(
                agregar_obs(
                    cod_p=cod_p,
                    nom_p=nom_p,
                    severidad="ALTA",
                    categoria="UNIDAD_PARTIDA",
                    recurso="-",
                    val_oficial=p_of["UNIDAD"],
                    val_prop=u_p,
                    detalle=f"Unidad de medida de la partida no coincide: oficial '{p_of['UNIDAD']}', proponente '{u_p}'.",
                )
            )

        # Comparar Rendimiento de la partida
        if comparar_rendimiento:
            rend_of = p_of["RENDIMIENTO"]
            if rend_of is not None and rend_p is None:
                obs_partida.append(
                    agregar_obs(
                        cod_p=cod_p,
                        nom_p=nom_p,
                        severidad="MEDIA",
                        categoria="RENDIMIENTO",
                        recurso="-",
                        val_oficial=_fmt_num(rend_of),
                        val_prop="No especificado",
                        detalle="No se especificó rendimiento en el ACU del proponente.",
                    )
                )
            elif rend_of is not None and rend_p is not None and not _son_iguales_num(rend_of, rend_p):
                obs_partida.append(
                    agregar_obs(
                        cod_p=cod_p,
                        nom_p=nom_p,
                        severidad="ALTA",
                        categoria="RENDIMIENTO",
                        recurso="-",
                        val_oficial=_fmt_num(rend_of),
                        val_prop=_fmt_num(rend_p),
                        detalle=f"Rendimiento difiere de la Base Oficial: oficial {_fmt_num(rend_of)}, proponente {_fmt_num(rend_p)}.",
                    )
                )

        # Comparar Recursos
        recursos_of = base_oficial["detalle_por_partida"].get(p_of["ID_PARTIDA"], [])
        emparejados, faltantes, adicionales = _emparejar_recursos(recursos_of, recursos_p)

        for r_of, r_pr, tipo_match in emparejados:
            diffs_rec: list[str] = []

            if tipo_match != "EXACTO":
                diffs_rec.append(f"Nombre similar ({tipo_match})")
                obs_partida.append(
                    agregar_obs(
                        cod_p=cod_p,
                        nom_p=nom_p,
                        severidad="BAJA",
                        categoria="NOMBRE_RECURSO",
                        recurso=r_of["NOMBRE_RECURSO"],
                        val_oficial=r_of["NOMBRE_RECURSO"],
                        val_prop=r_pr["nombre"],
                        detalle=f"Denominación del recurso difiere levemente ({tipo_match}).",
                    )
                )

            if comparar_unidad and r_pr.get("unidad_norm") and r_of["UNIDAD_NORM"] != r_pr["unidad_norm"]:
                diffs_rec.append("Unidad")
                obs_partida.append(
                    agregar_obs(
                        cod_p=cod_p,
                        nom_p=nom_p,
                        severidad="MEDIA",
                        categoria="UNIDAD_RECURSO",
                        recurso=r_of["NOMBRE_RECURSO"],
                        val_oficial=r_of["UNIDAD"],
                        val_prop=r_pr.get("unidad", ""),
                        detalle=f"Unidad del recurso '{r_of['NOMBRE_RECURSO']}' difiere: oficial '{r_of['UNIDAD']}', proponente '{r_pr.get('unidad', '')}'.",
                    )
                )

            if comparar_cuadrilla:
                c_of = r_of["CUADRILLA"]
                c_pr = r_pr.get("cuadrilla")
                if not _son_iguales_num(c_of, c_pr):
                    if c_of is not None or c_pr is not None:
                        diffs_rec.append("Cuadrilla")
                        obs_partida.append(
                            agregar_obs(
                                cod_p=cod_p,
                                nom_p=nom_p,
                                severidad="MEDIA",
                                categoria="CUADRILLA",
                                recurso=r_of["NOMBRE_RECURSO"],
                                val_oficial=_fmt_num(c_of),
                                val_prop=_fmt_num(c_pr),
                                detalle=f"Cuadrilla de '{r_of['NOMBRE_RECURSO']}' difiere: oficial {_fmt_num(c_of)}, proponente {_fmt_num(c_pr)}.",
                            )
                        )

            if comparar_cantidad:
                q_of = r_of["CANTIDAD"]
                q_pr = r_pr.get("cantidad")
                if not _son_iguales_num(q_of, q_pr):
                    diffs_rec.append("Cantidad")
                    obs_partida.append(
                        agregar_obs(
                            cod_p=cod_p,
                            nom_p=nom_p,
                            severidad="ALTA",
                            categoria="CANTIDAD",
                            recurso=r_of["NOMBRE_RECURSO"],
                            val_oficial=_fmt_num(q_of),
                            val_prop=_fmt_num(q_pr),
                            detalle=f"Cantidad de '{r_of['NOMBRE_RECURSO']}' difiere: oficial {_fmt_num(q_of)}, proponente {_fmt_num(q_pr)}.",
                        )
                    )

            comparativo_recursos.append(
                {
                    "CODIGO_PARTIDA": cod_p,
                    "NOMBRE_PARTIDA": nom_p,
                    "ID_PARTIDA_OFICIAL": p_of["ID_PARTIDA"],
                    "TIPO_OFICIAL": r_of["TIPO"],
                    "RECURSO_OFICIAL": r_of["NOMBRE_RECURSO"],
                    "UNIDAD_OFICIAL": r_of["UNIDAD"],
                    "CUADRILLA_OFICIAL": r_of["CUADRILLA"],
                    "CANTIDAD_OFICIAL": r_of["CANTIDAD"],
                    "RECURSO_PROPONENTE": r_pr["nombre"],
                    "TIPO_PROPONENTE": r_pr.get("tipo", r_of["TIPO"]),
                    "UNIDAD_PROPONENTE": r_pr.get("unidad", ""),
                    "CUADRILLA_PROPONENTE": r_pr.get("cuadrilla"),
                    "CANTIDAD_PROPONENTE": r_pr.get("cantidad"),
                    "PARCIAL_PROPONENTE": r_pr.get("parcial"),
                    "OBSERVACION_DETALLE": "Conforme" if not diffs_rec else f"Observado ({', '.join(diffs_rec)})",
                    "ESTADO_RECURSO": "CONFORME" if not diffs_rec else f"OBSERVADO ({', '.join(diffs_rec)})",
                }
            )

        for r_of in faltantes:
            obs_partida.append(
                agregar_obs(
                    cod_p=cod_p,
                    nom_p=nom_p,
                    severidad="ALTA",
                    categoria="RECURSO_FALTANTE",
                    recurso=r_of["NOMBRE_RECURSO"],
                    val_oficial=f"{r_of['TIPO']} | {r_of['UNIDAD']} | Cant: {_fmt_num(r_of['CANTIDAD'])}",
                    val_prop="Ausente",
                    detalle=f"Falta recurso oficial '{r_of['NOMBRE_RECURSO']}' ({r_of['TIPO']}).",
                )
            )
            comparativo_recursos.append(
                {
                    "CODIGO_PARTIDA": cod_p,
                    "NOMBRE_PARTIDA": nom_p,
                    "ID_PARTIDA_OFICIAL": p_of["ID_PARTIDA"],
                    "TIPO_OFICIAL": r_of["TIPO"],
                    "RECURSO_OFICIAL": r_of["NOMBRE_RECURSO"],
                    "UNIDAD_OFICIAL": r_of["UNIDAD"],
                    "CUADRILLA_OFICIAL": r_of["CUADRILLA"],
                    "CANTIDAD_OFICIAL": r_of["CANTIDAD"],
                    "RECURSO_PROPONENTE": "-",
                    "UNIDAD_PROPONENTE": "-",
                    "CUADRILLA_PROPONENTE": None,
                    "CANTIDAD_PROPONENTE": None,
                    "ESTADO_RECURSO": "FALTANTE",
                }
            )

        for r_pr in adicionales:
            obs_partida.append(
                agregar_obs(
                    cod_p=cod_p,
                    nom_p=nom_p,
                    severidad="MEDIA",
                    categoria="RECURSO_ADICIONAL",
                    recurso=r_pr["nombre"],
                    val_oficial="No previsto en Base Oficial",
                    val_prop=f"{r_pr.get('tipo', '')} | {r_pr.get('unidad', '')} | Cant: {_fmt_num(r_pr.get('cantidad'))}",
                    detalle=f"Recurso adicional no previsto en la Base Oficial: '{r_pr['nombre']}'.",
                )
            )
            comparativo_recursos.append(
                {
                    "CODIGO_PARTIDA": cod_p,
                    "NOMBRE_PARTIDA": nom_p,
                    "ID_PARTIDA_OFICIAL": p_of["ID_PARTIDA"],
                    "TIPO_OFICIAL": r_pr.get("tipo", "-"),
                    "RECURSO_OFICIAL": "-",
                    "UNIDAD_OFICIAL": "-",
                    "CUADRILLA_OFICIAL": None,
                    "CANTIDAD_OFICIAL": None,
                    "RECURSO_PROPONENTE": r_pr["nombre"],
                    "UNIDAD_PROPONENTE": r_pr.get("unidad", ""),
                    "CUADRILLA_PROPONENTE": r_pr.get("cuadrilla"),
                    "CANTIDAD_PROPONENTE": r_pr.get("cantidad"),
                    "ESTADO_RECURSO": "ADICIONAL",
                }
            )

        estado_p = "CONFORME" if len(obs_partida) == 0 else "OBSERVADO"
        resumen_obs = (
            "Sin observaciones."
            if not obs_partida
            else " | ".join(o["DETALLE"] for o in obs_partida[:3])
            + (f" (+{len(obs_partida) - 3} más)" if len(obs_partida) > 3 else "")
        )

        resultados_partidas.append(
            {
                "CODIGO_PROPONENTE": cod_p,
                "NOMBRE_PROPONENTE": nom_p,
                "UNIDAD_PROPONENTE": u_p,
                "RENDIMIENTO_PROPONENTE": rend_p,
                "UNIDAD_RENDIMIENTO_PROPONENTE": p_prop.get("unidad_rendimiento", ""),
                "COSTO_UNITARIO_PROPONENTE": p_prop.get("costo_unitario"),
                "ESTADO": estado_p,
                "ID_PARTIDA_OFICIAL": p_of["ID_PARTIDA"],
                "CODIGO_OFICIAL": p_of["CODIGO"],
                "NOMBRE_OFICIAL": p_of["NOMBRE_PARTIDA"],
                "UNIDAD_OFICIAL": p_of["UNIDAD"],
                "RENDIMIENTO_OFICIAL": p_of["RENDIMIENTO"],
                "METODO_EMPAREJAMIENTO": metodo,
                "SIMILITUD": round(similitud, 4),
                "TOTAL_RECURSOS_PROPONENTE": len(recursos_p),
                "TOTAL_RECURSOS_OFICIAL": len(recursos_of),
                "NUM_OBSERVACIONES": len(obs_partida),
                "RESUMEN_OBSERVACIONES": resumen_obs,
            }
        )

    return {
        "resultados_partidas": resultados_partidas,
        "observaciones": observaciones,
        "comparativo_recursos": comparativo_recursos,
    }

