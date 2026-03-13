import pandas as pd
import glob
import os

# Create output directory if it doesn't exist
os.makedirs("output", exist_ok=True)

# look for CSV files in data directory
files = glob.glob("data/*.csv")

df_list = []

# Read each file and append to list
for file in files:
    data = pd.read_csv(file, sep=",")
    df_list.append(data)

# combine all dataframes into one
df = pd.concat(df_list, ignore_index=True)

# Cleaning data
df.columns = df.columns.str.strip()

# convertir fecha a datetime
df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")

df.dropna(inplace=True)

# KPIs
ventas_totales = df["Ventas"].sum()
ticket_promedio = df["Ventas"].mean()

ventas_region = df.groupby("Region")["Ventas"].sum().reset_index()
ventas_producto = df.groupby("Producto")["Ventas"].sum().reset_index()

# Create Excel report with charts
with pd.ExcelWriter("output/reporte_ventas.xlsx", engine="xlsxwriter") as writer:

    df.to_excel(writer, sheet_name="Datos", index=False)

    kpis = pd.DataFrame({
        "Indicador": ["Ventas Totales", "Ticket Promedio"],
        "Valor": [ventas_totales, ticket_promedio]
    })

    kpis.to_excel(writer, sheet_name="KPIs", index=False)

    ventas_region.to_excel(writer, sheet_name="Ventas por Region", index=False)
    ventas_producto.to_excel(writer, sheet_name="Ventas por Producto", index=False)

    # Access the workbook and worksheets
    workbook = writer.book
    worksheet_region = writer.sheets["Ventas por Region"]
    worksheet_producto = writer.sheets["Ventas por Producto"]

    # Chart for sales by region

    chart_region = workbook.add_chart({'type': 'column'})

    chart_region.add_series({
        'name': 'Ventas por Región',
        'categories': ['Ventas por Region', 1, 0, len(ventas_region), 0],
        'values':     ['Ventas por Region', 1, 1, len(ventas_region), 1],
    })

    chart_region.set_title({'name': 'Ventas por Región'})
    chart_region.set_x_axis({'name': 'Región'})
    chart_region.set_y_axis({'name': 'Ventas'})

    worksheet_region.insert_chart('E2', chart_region)

    # Chart for sales by product
 
    chart_producto = workbook.add_chart({'type': 'column'})

    chart_producto.add_series({
        'name': 'Ventas por Producto',
        'categories': ['Ventas por Producto', 1, 0, len(ventas_producto), 0],
        'values':     ['Ventas por Producto', 1, 1, len(ventas_producto), 1],
    })

    chart_producto.set_title({'name': 'Ventas por Producto'})
    chart_producto.set_x_axis({'name': 'Producto'})
    chart_producto.set_y_axis({'name': 'Ventas'})

    worksheet_producto.insert_chart('E2', chart_producto)

print(" Reporte generado")