"""
Informe edificio parte 1
"""

#!/usr/bin/env python
# coding: utf-8

# In[8]:


import pandas as pd
from docx import Document
from docx.enum.text import WD_BREAK
import matplotlib.pyplot as plt
from io import BytesIO

# Define the path to the uploaded file
file_path = r"C:\\Users\\HP\\Desktop\\EDIFICIO JUAN BOSCO\\EXPENSAS\\EXPENSAS CON CONCILIACION BANCARIA\\INFOMRE DE ADEUDOS EDIF JB.xlsx"

# Load the Consolidado DataFrame
Consolidado_df = pd.read_excel(file_path, sheet_name="CONSOLIDADO")

# Add a carátula to the document
def add_cover_page(doc, title):
    doc.add_heading(title, level=1)
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

# Add a DataFrame as a table to the document
def add_dataframe_to_doc(doc, df, title):
    doc.add_heading(title, level=2)
    if not df.empty:
        table = doc.add_table(rows=1, cols=len(df.columns))
        table.style = 'Table Grid'
        for i, col_name in enumerate(df.columns):
            table.rows[0].cells[i].text = str(col_name)

        for _, row in df.iterrows():
            cells = table.add_row().cells
            for i, value in enumerate(row):
                cells[i].text = str(value) if pd.notnull(value) else ""
    else:
        doc.add_paragraph("No hay datos disponibles.")
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

# Add a horizontal bar chart to the document
def add_horizontal_bar_chart(doc, df, title):
    doc.add_heading(title, level=2)
    if "Departamento" in df.columns and "Saldo" in df.columns:
        plt.figure(figsize=(12, 10))
        colors = ['red' if saldo < 0 else 'blue' for saldo in df['Saldo']]
        plt.barh(df["Departamento"], df["Saldo"], color=colors)
        plt.title('ESTADO DE DEUDAS POR DEPARTAMENTO\n(En azul no debe al edificio, en rojo tiene deudas con el edificio)', fontsize=14, weight='bold')
        plt.xlabel('Saldo', fontsize=12)
        plt.ylabel('Departamento', fontsize=12)
        plt.axvline(0, color='black', linewidth=0.8)
        plt.grid(axis='x', linestyle='--', alpha=0.7)

        img_stream = BytesIO()
        plt.tight_layout()
        plt.savefig(img_stream, format='png')
        plt.close()

        img_stream.seek(0)
        doc.add_picture(img_stream)
    else:
        doc.add_paragraph("No se encontraron las columnas 'Departamento' y 'Saldo' en el DataFrame.")
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

# Create a Word document
doc = Document()

# Add cover page
add_cover_page(doc, "INFORME JUAN BOSCO")

# Add Consolidado DataFrame as a table
add_dataframe_to_doc(doc, Consolidado_df, "Datos Consolidados")

# Add horizontal bar chart
add_horizontal_bar_chart(doc, Consolidado_df, "Gráfico de Saldo por Departamento")

# Save the document
output_path = r"C:\\Users\\HP\\Desktop\\EDIFICIO JUAN BOSCO\\EXPENSAS\\Reporte_Consolidado.docx"
doc.save(output_path)
print(f"Documento consolidado generado y guardado en: {output_path}")


# In[ ]:






if __name__ == "__main__":
    pass
