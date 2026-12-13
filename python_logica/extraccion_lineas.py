import re
import pandas as pd
import pdfplumber



with pdfplumber.open("Diciembre.pdf") as pdf:
  for pagina in pdf.pages:
    texto = pagina.extract_text() or ""
    print(texto)