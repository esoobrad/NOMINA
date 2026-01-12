from parser import cargar_datos
from evaluador import evaluar
from reporte import generar_excel

df = cargar_datos("data/biotime.csv")
df = evaluar(df)

generar_excel(df, "reporte_premios.xlsx")

print("Reporte generado correctamente ✅")
