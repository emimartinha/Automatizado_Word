"""Generador de informes Word desde una plantilla.

Este módulo rellena una plantilla de Word (usando docxtpl) con datos
constantes (nombre, teléfono, correo, fecha) y, opcionalmente, con datos
por alumno leídos desde un archivo Excel (`notas.xlsx`).

Entradas esperadas:
 - `plantilla.docx` : plantilla de Word con los tags compatibles con docxtpl.
 - `notas.xlsx` (opcional) : hoja Excel con columnas exactas: `Nombre`,
     `Matematica`, `Fisica`, `Quimica`.

Salidas:
 - `informe_generado.docx` — informe general con las constantes rellenadas.
 - `informe_<Nombre>.docx` — un documento por cada fila del Excel (si existe).

Dependencias:
 - pandas
 - docxtpl

Notas:
 - Los nombres de las columnas en el Excel son sensibles a mayúsculas.
 - Ejecutar como script: `python main.py`.
"""

import pandas as pd
from datetime import datetime
from docxtpl import DocxTemplate

doc = DocxTemplate("plantilla.docx")

nombre = "Emiliano Martinha"
telefono= "+54 9 11 1234 5678"
correo = "emimartinha@gmail.com"
fecha = datetime.today().strftime("%d/%m/%Y")

constantes = {
    'nombre': nombre,'telefono': telefono,'correo': correo,'fecha': fecha}

doc.render(constantes)
doc.save("informe_generado.docx")
print("Informe generado exitosamente como 'informe_generado.docx'")

# Cargar datos desde un archivo Excel
df = pd.read_excel("notas.xlsx")
print(df)

for indice, fila in df.iterrows():
    contenido = {
        'nombre_alumno': fila['Nombre'],
        'nota_mat': fila['Matematica'],
        'nota_fis': fila['Fisica'],
        'nota_qui': fila['Quimica']
    }
    contenido.update(constantes)
    doc.render(contenido)
    doc.save(f"informe_{fila['Nombre']}.docx")
    