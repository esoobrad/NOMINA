from openpyxl.styles import PatternFill
import pandas as pd

def generar_excel(df, salida):
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Premios")
        ws = writer.sheets["Premios"]

        verde = PatternFill("solid", fgColor="C6EFCE")
        rojo = PatternFill("solid", fgColor="FFC7CE")

        for fila in range(2, ws.max_row + 1):
            celda = ws[f"D{fila}"]  # viable_premio
            celda.fill = verde if celda.value else rojo
