"""
Motor principal de revisión de Análisis de Costos Unitarios (ACU) para AII.
Orquesta la carga de la Base Oficial, lectura del Excel del Organismo Proponente,
comparación de partidas/recursos y generación de REPORTE_VERIFICACION_ACU.xlsx.
"""

from __future__ import annotations

import time
from datetime import datetime
from pathlib import Path
from typing import Any, BinaryIO

from comparador_acu import comparar_acu_proyecto
from generador_reporte import generar_reporte_excel
from lector_excel import cargar_base_oficial, leer_acu_proponente


def ejecutar_revision(
    archivo_proponente: str | Path | bytes | BinaryIO,
    nombre_archivo: str | None = None,
    ruta_base: str | Path | None = None,
    guardar_en_outputs: bool = False,
) -> dict[str, Any]:
    """
    Ejecuta el proceso completo de verificación de ACU para AII.

    Retorna un diccionario con:
    - resumen: indicadores y metadatos de la revisión
    - resultados_partidas: detalle por partida evaluada
    - observaciones: lista completa de observaciones técnicas
    - comparativo_recursos: matriz oficial vs proponente por recurso
    - config_aplicada: parámetros leídos de CONFIGURACION
    - advertencias: advertencias de lectura si existieran
    - reporte_bytes: bytes de REPORTE_VERIFICACION_ACU.xlsx
    - ruta_reporte: ruta guardada si guardar_en_outputs=True, sino None
    """
    inicio = time.perf_counter()

    base_oficial = cargar_base_oficial(ruta_base=ruta_base)

    nombre_eval = nombre_archivo or (
        Path(archivo_proponente).name
        if isinstance(archivo_proponente, (str, Path))
        else getattr(archivo_proponente, "name", "ACU_PROPONENTE.xlsx")
    )

    lectura = leer_acu_proponente(
        archivo_proponente,
        nombre_archivo=nombre_eval,
        config=base_oficial["config"],
    )

    if not lectura["partidas"]:
        duracion = round(time.perf_counter() - inicio, 3)
        return {
            "lectura_exitosa": False,
            "tipo_archivo": lectura.get("tipo_archivo", "NO_RECONOCIDO"),
            "resumen": {
                "archivo_proponente": nombre_eval,
                "formato_detectado": lectura["formato_detectado"],
                "hojas_leidas": lectura["hojas_leidas"],
                "fecha_revision": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "tiempo_procesamiento_seg": duracion,
                "version_base": base_oficial["config"].get("VERSION_BASE", "2.1"),
                "total_partidas_base": base_oficial["total_partidas"],
                "total_recursos_base": base_oficial["total_recursos"],
                "total_partidas_evaluadas": 0,
            },
            "resultados_partidas": [],
            "observaciones": [],
            "comparativo_recursos": [],
            "config_aplicada": base_oficial["config"],
            "advertencias": lectura["advertencias"],
            "diagnostico_hojas": lectura["diagnostico_hojas"],
            "patrones_buscados": lectura.get("patrones_buscados", []),
            "descartes_partidas": lectura.get("descartes_partidas", []),
            "vista_previa": [],
            "reporte_bytes": None,
            "ruta_reporte": None,
        }

    comparacion = comparar_acu_proyecto(
        partidas_proponente=lectura["partidas"],
        base_oficial=base_oficial,
    )

    resultados_partidas = comparacion["resultados_partidas"]
    observaciones = comparacion["observaciones"]
    comparativo_recursos = comparacion["comparativo_recursos"]

    total_eval = len(resultados_partidas)
    conformes = sum(1 for p in resultados_partidas if p["ESTADO"] == "CONFORME")
    observadas = sum(1 for p in resultados_partidas if p["ESTADO"] == "OBSERVADO")
    no_encontradas = sum(1 for p in resultados_partidas if p["ESTADO"] == "NO ENCONTRADO")
    pct_conformidad = round((conformes / total_eval) * 100, 2) if total_eval > 0 else 0.0

    obs_alta = sum(1 for o in observaciones if o["SEVERIDAD"] == "ALTA")
    obs_media = sum(1 for o in observaciones if o["SEVERIDAD"] == "MEDIA")
    obs_baja = sum(1 for o in observaciones if o["SEVERIDAD"] == "BAJA")

    duracion = round(time.perf_counter() - inicio, 3)

    resumen = {
        "archivo_proponente": nombre_eval,
        "formato_detectado": lectura["formato_detectado"],
        "hojas_leidas": lectura["hojas_leidas"],
        "fecha_revision": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "tiempo_procesamiento_seg": duracion,
        "version_base": base_oficial["config"].get("VERSION_BASE", "2.1"),
        "total_partidas_base": base_oficial["total_partidas"],
        "total_recursos_base": base_oficial["total_recursos"],
        "total_partidas_evaluadas": total_eval,
        "partidas_conformes": conformes,
        "partidas_observadas": observadas,
        "partidas_no_encontradas": no_encontradas,
        "porcentaje_conformidad": pct_conformidad,
        "total_observaciones": len(observaciones),
        "obs_alta": obs_alta,
        "obs_media": obs_media,
        "obs_baja": obs_baja,
    }

    resultado: dict[str, Any] = {
        "lectura_exitosa": True,
        "tipo_archivo": lectura.get("tipo_archivo", "ACU_ORIGINAL"),
        "resumen": resumen,
        "resultados_partidas": resultados_partidas,
        "observaciones": observaciones,
        "comparativo_recursos": comparativo_recursos,
        "config_aplicada": base_oficial["config"],
        "advertencias": lectura["advertencias"],
        "diagnostico_hojas": lectura["diagnostico_hojas"],
        "vista_previa": lectura["vista_previa"],
    }

    ruta_reporte: Path | None = None
    if guardar_en_outputs:
        raiz = Path(__file__).resolve().parent
        ruta_reporte = raiz / "outputs" / "REPORTE_VERIFICACION_ACU.xlsx"

    reporte_bytes = generar_reporte_excel(resultado, ruta_salida=ruta_reporte)
    resultado["reporte_bytes"] = reporte_bytes
    resultado["ruta_reporte"] = str(ruta_reporte) if ruta_reporte else None

    return resultado

