# estructurar_ACU

## Versión

2.1

## Autor

Fer

---

# Descripción

El Skill **estructurar_ACU** convierte automáticamente la Base Oficial de Análisis de Costos Unitarios (ACU) de Llamkasun Perú en una Base de Datos estructurada denominada **BASE_ACU_ESTRUCTURADA.xlsx**.

El archivo generado constituye la Base Oficial que será utilizada por los demás Skills de la plataforma Llamkasun AI.

Este Skill aprovecha el reconocimiento automático de Antigravity para identificar la estructura de los Análisis de Costos Unitarios y organizar la información técnica sin modificar el contenido original.

---

# Objetivo

Generar una Base Oficial estructurada que permita:

- Comparar ACU de proyectos.
- Verificar recursos de cada partida.
- Consultar recursos por partida.
- Generar observaciones técnicas.
- Alimentar procesos de revisión automática.
- Servir como Base Oficial para otros Skills.

---

# Archivo de entrada

Aceptar un único archivo:

- Excel (*.xls)
- Excel (*.xlsx)

Corresponde a la Base Oficial de Análisis de Costos Unitarios (ACU).

---

# Archivo generado

El Skill genera automáticamente:

**BASE_ACU_ESTRUCTURADA.xlsx**

---

# Estructura del archivo generado

## Hoja 1 - PARTIDAS

Contiene la información general de cada partida.

Columnas:

- ID_PARTIDA
- CODIGO
- NOMBRE_PARTIDA
- NOMBRE_NORMALIZADO
- UNIDAD
- RENDIMIENTO
- UNIDAD_RENDIMIENTO
- PARTICIPANTES
- EQUIPO_MAQUINARIA
- ACTIVO

---

## Hoja 2 - RECURSOS

Catálogo único de recursos.

Cada recurso existe una sola vez.

Columnas:

- ID_RECURSO
- TIPO
- NOMBRE_RECURSO
- NOMBRE_NORMALIZADO
- FAMILIA
- ACTIVO

Los identificadores se generan automáticamente según el tipo de recurso.

Ejemplos:

MO000001

MAT000001

EQ000001

SC000001

---

## Hoja 3 - DETALLE_ACU

Relaciona cada partida con todos sus recursos.

Columnas:

- ID_PARTIDA
- ORDEN
- ID_RECURSO
- TIPO
- NOMBRE_RECURSO
- UNIDAD
- CUADRILLA
- CANTIDAD
- OBSERVACION

Cada fila representa un recurso perteneciente a una partida.

---

## Hoja 4 - EQUIVALENCIAS

Tabla destinada a registrar futuras equivalencias entre los nombres utilizados por los organismos proponentes y la Base Oficial.

Inicialmente se genera vacía.

Columnas:

- NOMBRE_PROYECTO
- NOMBRE_OFICIAL

---

## Hoja 5 - CONFIGURACION

Contiene la configuración general utilizada por los futuros Skills.

Registra, entre otros:

- VERSION_BASE
- FECHA_GENERACION
- TOTAL_PARTIDAS
- TOTAL_RECURSOS
- IGNORAR_TILDES
- IGNORAR_MAYUSCULAS
- IGNORAR_ESPACIOS
- COMPARAR_UNIDAD
- COMPARAR_CUADRILLA
- COMPARAR_CANTIDAD
- COMPARAR_RENDIMIENTO
- COMPARAR_PRECIO

---

## Hoja 6 - RESUMEN

Presenta un resumen estadístico del procesamiento.

Incluye:

- Total de Partidas.
- Total de Recursos.
- Total de Relaciones.
- Total Mano de Obra.
- Total Materiales.
- Total Equipos.
- Total Subcontratos.
- Fecha de generación.
- Tiempo de procesamiento.
- Versión de la Base.

---

## Hoja 7 - INDICE_PARTIDAS

Genera un índice resumido de cada partida.

Columnas:

- ID_PARTIDA
- CODIGO
- NOMBRE_PARTIDA
- NOMBRE_NORMALIZADO
- TOTAL_RECURSOS
- TOTAL_MO
- TOTAL_MAT
- TOTAL_EQ
- TOTAL_SC

Esta hoja facilita búsquedas rápidas y será utilizada por los Skills de comparación.

---

# Reglas

El Skill:

- Conserva la información original del ACU.
- Mantiene el orden original de los recursos.
- Conserva nombres, unidades, cantidades, cuadrillas y rendimientos.
- No modifica el archivo original.
- No elimina información.
- No registra precios unitarios.
- No registra parciales.
- No registra totales.
- Genera identificadores únicos para partidas y recursos.

---

# Control de integridad

Antes de finalizar el procesamiento el Skill verifica automáticamente:

- Existencia de todas las hojas.
- Existencia de todas las columnas.
- ID_PARTIDA únicos.
- ID_RECURSO únicos.
- Integridad entre PARTIDAS y DETALLE_ACU.
- Integridad entre RECURSOS y DETALLE_ACU.
- Recursos duplicados.
- Relaciones válidas.
- Totales consistentes.

Las inconsistencias detectadas se registran en el resumen final sin detener el procesamiento.

---

# Flujo de trabajo

Base Oficial ACU

↓

estructurar_ACU

↓

BASE_ACU_ESTRUCTURADA.xlsx

↓

estructurar_ACU_proyecto

↓

verificar_ACU

↓

comparar_presupuesto

↓

comparar_especificaciones

↓

comparar_metrados

↓

dashboard

---

# Uso

1. Abrir Antigravity.
2. Seleccionar el Skill **estructurar_ACU**.
3. Adjuntar la Base Oficial de ACU.
4. Ejecutar el Skill.
5. Revisar el archivo generado **BASE_ACU_ESTRUCTURADA.xlsx**.

---

# Skills dependientes

La Base generada será utilizada por:

- estructurar_ACU_proyecto
- verificar_ACU
- comparar_presupuesto
- comparar_especificaciones
- comparar_metrados
- generar_dashboard
- generar_reportes

---

# Estructura del Skill

estructurar_ACU/

├── SKILL.md

├── README.md

├── CHANGELOG.md

└── output/

  └── BASE_ACU_ESTRUCTURADA.xlsx

---

# Historial

## Versión 2.1

- Se normalizó completamente la estructura de la Base Oficial.
- Se implementó un catálogo único de recursos.
- Se incorporó la tabla DETALLE_ACU.
- Se añadió la hoja INDICE_PARTIDAS.
- Se incorporó la hoja CONFIGURACION.
- Se implementó el control de integridad.
- Se estandarizaron los identificadores de partidas y recursos.
- Se añadieron campos ACTIVO, FAMILIA y OBSERVACION.


---

# Aplicación Web `verificar_ACU` (AII) — Instalación y Ejecución

Aplicación web en **Streamlit** para la revisión automatizada de Análisis de Costos Unitarios (ACU) de **Actividades de Intervención Inmediata (AII)** frente a la Base Oficial `data/BASE_ACU_ESTRUCTURADA.xlsx`.

> **Nota de alcance:** Esta versión es exclusivamente para **Actividades de Intervención Inmediata (AII)**. No incluye reglas de Proyectos de Inversión (PI).

## Estructura del Proyecto

```text
verificar_ACU/
│
├── app.py
├── motor_revision.py
├── comparador_acu.py
├── lector_excel.py
├── generador_reporte.py
│
├── README.md
├── SKILL.md
├── requirements.txt
├── .gitignore
│
├── data/
│   └── BASE_ACU_ESTRUCTURADA.xlsx
│
├── templates/
│
└── outputs/
```

## Instalación Local

```bash
git clone https://github.com/<tu-usuario>/verificar_ACU.git
cd verificar_ACU
python -m venv .venv
# En Windows:
.venv\Scripts\activate
# En Linux/macOS:
# source .venv/bin/activate

pip install -r requirements.txt
```

## Ejecución Local

```bash
streamlit run app.py
```

Luego abrir el navegador en `http://localhost:8501`, cargar el archivo Excel de ACU del Organismo Proponente (`.xlsx` o `.xls`), ejecutar la revisión y descargar `REPORTE_VERIFICACION_ACU.xlsx`.

## Despliegue en Streamlit Community Cloud

- **Repositorio:** `verificar_ACU` (privado)
- **Rama:** `main`
- **Archivo principal:** `app.py`
- **Dependencias:** `requirements.txt`
