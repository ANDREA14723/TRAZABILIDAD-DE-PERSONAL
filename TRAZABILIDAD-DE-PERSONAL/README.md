# FOAC 83 vs Trazabilidad de personal

Aplicación web local (Streamlit) que revisa que coincida el personal del
reporte de novedades **FOAC 83** con la tabla de **Trazabilidad de personal**
del informe mensual SST.

## Qué revisa

- Quién está en el FOAC 83 y falta en la trazabilidad, y al revés.
- Si el **cargo** coincide.
- Si la persona es **NUEVO** o **ANTIGUO** en los dos archivos.
- Posibles registros duplicados en la trazabilidad.
- El total de **días trabajados** de la trazabilidad.

La trazabilidad no trae cédula, así que el cruce se hace por **nombre**. Se
aceptan como la misma persona nombres con las mismas palabras en otro orden,
nombres a los que les falta un apellido y diferencias de tildes, Ñ/N, Z/S y
Y/J. Si el parecido es solo aproximado, la app lo marca para que lo confirmes.

Reglas de comparación:

- Los valores que el ZIPA exporta como `(u'ANTIGUO',)` se leen como `ANTIGUO`.
- El cargo se da por igual si tiene las mismas palabras, sin importar tildes,
  guiones, conectores (de, y, para), palabras repetidas o abreviaturas
  (`AUX TRAFICO` = `AUXILIAR DE TRAFICO`). También se tolera un error de una
  letra en palabras largas (`TARFICO` = `TRAFICO`).

## Instalación (una sola vez)

Necesitas Python 3.10 o superior. En una terminal, dentro de esta carpeta:

```bash
pip install -r requirements.txt
```

## Uso

```bash
streamlit run app_trazabilidad.py
```

1. Sube el Excel del **FOAC 83**.
2. En el informe, copia la tabla de **Trazabilidad de personal** con sus
   encabezados, pégala en un Excel y súbelo (.xlsx o .csv).
3. Pulsa **Comparar**.
4. Revisa las observaciones en pantalla o descarga el reporte en Excel
   (hojas Resumen, Días trabajados y Diferencias).

Todo el procesamiento ocurre en tu computador.

## Importante

No subas a este repositorio archivos Excel o PDF con datos reales de
trabajadores.
