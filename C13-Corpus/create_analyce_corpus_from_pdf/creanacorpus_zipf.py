# ---------------------------------------------------
# IMPORTACIÓN DE LIBRERIAS
# ---------------------------------------------------

from pypdf import PdfReader
from collections import Counter
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.drawing.image import Image as XLImage
import pandas as pd
import matplotlib.pyplot as plt
import re

# ---------------------------------------------------
# CONFIGURACIÓN
# ---------------------------------------------------

PDF_FILE = "MADR_13_11_26.pdf"
OUTPUT_EXCEL = "Analisis_corpus_paginas_2_11.xlsx"
ZIPF_IMAGE = "curva_zipf.png"

# ---------------------------------------------------
# 1. EXTRACCIÓN DEL TEXTO
# ---------------------------------------------------

reader = PdfReader(PDF_FILE)

# páginas 2-11 inclusive
# pdfreader empieza a contar desde 0
text = "\n".join(
    page.extract_text() or ""
    for page in reader.pages[1:10]
)

# ---------------------------------------------------
# 2. TOKENIZACIÓN
# ---------------------------------------------------

# la expresión regular reconoce el alfabeto español incluidas 
# letras acentuadas y la ñ
# se ignoran números y signos de puntuación
# se convierte a minúsculas

words = re.findall(
    r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+(?:['’][A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+)?",
    text.lower()
)

# ---------------------------------------------------
# 3. FRECUENCIAS LÉXICAS
# ---------------------------------------------------

token_count = len(words)

word_freq = Counter(words)

type_count = len(word_freq)

# ---------------------------------------------------
# 4. FRECUENCIA DE FRECUENCIAS
# ---------------------------------------------------

freq_of_freq = Counter(word_freq.values())

freq_of_freq_df = pd.DataFrame(
    sorted(freq_of_freq.items()),
    columns=["frecuencia", "numero_de_palabras"]
)

# ---------------------------------------------------
# 5. TABLA GENERAL DE FRECUENCIAS
# ---------------------------------------------------

frequency_df = pd.DataFrame(
    sorted(
        word_freq.items(),
        key=lambda x: (-x[1], x[0])
    ),
    columns=["palabra", "frecuencia"]
)

# ---------------------------------------------------
# 6. PALABRAS CON FRECUENCIA < 10
# ---------------------------------------------------

less_than_10_df = pd.DataFrame(
    sorted(
        [(w, f) for w, f in word_freq.items() if f < 10],
        key=lambda x: (x[1], x[0])
    ),
    columns=["palabra", "frecuencia"]
)

# ---------------------------------------------------
# 7. RESUMEN
# ---------------------------------------------------

summary_df = pd.DataFrame(
    [
        ["Número total de palabras (tokens)", token_count],
        ["Número de formas distintas (types)", type_count],
        [
            "Palabras que aparecen una sola vez",
            freq_of_freq.get(1, 0)
        ]
    ],
    columns=["Métrica", "Valor"]
)

# ---------------------------------------------------
# 8. CURVA DE ZIPF
# ---------------------------------------------------

sorted_frequencies = sorted(
    word_freq.values(),
    reverse=True
)

ranks = list(
    range(
        1,
        len(sorted_frequencies) + 1
    )
)

plt.figure(figsize=(10, 7))

plt.loglog(
    ranks,
    sorted_frequencies,
    marker=".",
    linestyle="none"
)

plt.title("Curva de distribución de Zipf")
plt.xlabel("Rango")
plt.ylabel("Frecuencia")

plt.grid(
    True,
    which="both",
    linestyle="--",
    alpha=0.4
)

plt.tight_layout()
plt.savefig(ZIPF_IMAGE, dpi=300)
plt.close()

# ---------------------------------------------------
# 9. CREACIÓN DEL EXCEL
# ---------------------------------------------------

wb = Workbook()

# Hoja Resumen

ws = wb.active
ws.title = "Resumen"

for row in dataframe_to_rows(
    summary_df,
    index=False,
    header=True
):
    ws.append(row)

# Hoja Frecuencia de palabras

ws_freq = wb.create_sheet(
    "Frecuencia_palabras"
)

for row in dataframe_to_rows(
    frequency_df,
    index=False,
    header=True
):
    ws_freq.append(row)

# Hoja Frecuencia de frecuencias

ws_fof = wb.create_sheet(
    "Frecuencia_frecuencias"
)

for row in dataframe_to_rows(
    freq_of_freq_df,
    index=False,
    header=True
):
    ws_fof.append(row)

# Hoja Palabras < 10

ws_lt10 = wb.create_sheet(
    "Menos_de_10"
)

for row in dataframe_to_rows(
    less_than_10_df,
    index=False,
    header=True
):
    ws_lt10.append(row)

# ---------------------------------------------------
# 10. INSERTAR GRÁFICO ZIPF
# ---------------------------------------------------

ws_zipf = wb.create_sheet(
    "Curva_Zipf"
)

ws_zipf["A1"] = (
    "Curva de distribución de Zipf "
    "(escala logarítmica)"
)

img = XLImage(ZIPF_IMAGE)

ws_zipf.add_image(
    img,
    "A3"
)

# ---------------------------------------------------
# 11. GUARDAR EXCEL
# ---------------------------------------------------

wb.save(OUTPUT_EXCEL)

print("Número total de palabras:", token_count)
print("Número de formas distintas:", type_count)
print("Excel generado:", OUTPUT_EXCEL)
