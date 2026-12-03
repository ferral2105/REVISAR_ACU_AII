Crear la hoja PARTIDAS.

Cada fila representa una partida.

Crear exactamente las siguientes columnas.

1. ID_PARTIDA

2. CODIGO

3. NOMBRE_PARTIDA

4. NOMBRE_NORMALIZADO

5. UNIDAD

6. RENDIMIENTO

7. UNIDAD_RENDIMIENTO

8. PARTICIPANTES

9. EQUIPO_MAQUINARIA

10. ACTIVO

ACTIVO = SI

Crear la hoja RECURSOS.

Cada recurso deberá existir una sola vez.

Crear exactamente las siguientes columnas.

1. ID_RECURSO

2. TIPO

3. NOMBRE_RECURSO

4. NOMBRE_NORMALIZADO

5. FAMILIA

6. ACTIVO

Si Tipo = Mano de Obra

MO000001

Si Tipo = Material

MAT000001

Si Tipo = Equipo

EQ000001

Si Tipo = Subcontrato

SC000001

FAMILIA

Vacío

ACTIVO = SI

Crear la hoja DETALLE_ACU.

Cada fila representa un recurso perteneciente a una partida.

Crear exactamente las siguientes columnas.

1. ID_PARTIDA

2. ORDEN

3. ID_RECURSO

4. TIPO

5. NOMBRE_RECURSO

6. UNIDAD

7. CUADRILLA

8. CANTIDAD

9. OBSERVACION

OBSERVACION

Vacío

Crear la hoja CONFIGURACION.

Registrar.

VERSION_BASE

2.1

FECHA_GENERACION

(fecha actual)

TOTAL_PARTIDAS

(calculado)

TOTAL_RECURSOS

(calculado)

IGNORAR_TILDES

SI

IGNORAR_MAYUSCULAS

SI

IGNORAR_ESPACIOS

SI

COMPARAR_UNIDAD

SI

COMPARAR_CUADRILLA

SI

COMPARAR_CANTIDAD

SI

COMPARAR_RENDIMIENTO

SI

COMPARAR_PRECIO

NO

CONTROL DE INTEGRIDAD

Antes de generar BASE_ACU_ESTRUCTURADA.xlsx verificar:

✓ Todas las hojas existen.

✓ Todas las columnas existen.

✓ Todos los ID_PARTIDA son únicos.

✓ Todos los ID_RECURSO son únicos.

✓ No existen nombres duplicados dentro del catálogo de recursos.

✓ Todos los registros de DETALLE_ACU tienen un ID_PARTIDA válido.

✓ Todos los registros de DETALLE_ACU tienen un ID_RECURSO válido.

✓ El número de relaciones del DETALLE_ACU coincide con la suma total de recursos extraídos.

✓ Todos los registros ACTIVO tienen valor SI.

Si existe alguna inconsistencia:

Registrar la observación.

Continuar el procesamiento.

RESUMEN FINAL

Mostrar:

• Total Partidas

• Total Recursos

• Total Relaciones

• Total Mano de Obra

• Total Materiales

• Total Equipos

• Total Subcontratos

• Fecha de generación

• Tiempo de procesamiento

• Versión de la Base

• Observaciones

| ID_PARTIDA | CODIGO | NOMBRE_PARTIDA | NOMBRE_NORMALIZADO | TOTAL_RECURSOS | TOTAL_MO | TOTAL_MAT | TOTAL_EQ | TOTAL_SC |
| ---------- | ------ | -------------- | ------------------ | -------------: | -------: | --------: | -------: | -------: |
