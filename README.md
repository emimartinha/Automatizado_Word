
# Proyecto: Automatizar generación de informes Word

Este pequeño proyecto genera documentos Word a partir de una plantilla
usando la librería `docxtpl` y, opcionalmente, datos por alumno desde
un archivo Excel (`notas.xlsx`).

Dependencias
- pandas
- docxtpl

Archivos esperados
- `plantilla.docx` — plantilla con los tags usados en el código.
- `notas.xlsx` — (opcional) Excel con columnas: `Nombre`, `Matematica`, `Fisica`, `Quimica`.

Uso
1. Instalar dependencias: `pip install pandas docxtpl`
2. Colocar `plantilla.docx` en la misma carpeta.
3. Opcionalmente, añadir `notas.xlsx` con las columnas mencionadas.
4. Ejecutar:

```bash
python main.py
```

Salida
- `informe_generado.docx` — informe con las constantes rellenadas.
- `informe_<Nombre>.docx` — un documento por cada fila del Excel (si existe).

Notas
- Los nombres de columna en el Excel son sensibles a mayúsculas.
- Se añadió manejo simple si falta `notas.xlsx`.

