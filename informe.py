"""Lee datos/ventas.xlsx, limpia y genera salida/informe_AAAA-MM.xlsx con formato y gráfico.

Uso:  python informe.py            (último mes con datos)
      python informe.py 2026-03    (un mes concreto)
"""
from pathlib import Path
import argparse
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Font, PatternFill

BASE = Path(__file__).parent
ROJO = PatternFill("solid", fgColor="C8102E")


def limpiar(df):
    calidad = {}
    tienda = df["tienda"].str.strip().str.title()
    calidad["Tiendas mal escritas corregidas"] = int((tienda != df["tienda"]).sum())
    df["tienda"] = tienda
    calidad["Filas duplicadas eliminadas"] = int(df.duplicated().sum())
    df = df.drop_duplicates()
    calidad["Importes vacíos recalculados"] = int(df["importe"].isna().sum())
    df["importe"] = df["importe"].fillna(df["unidades"] * df["precio_unitario"])
    df["mes"] = df["fecha"].dt.strftime("%Y-%m")
    return df, calidad


def desglose(df, col):
    t = df.groupby(col)[["importe", "unidades"]].sum().sort_values("importe", ascending=False)
    t["% del total"] = t["importe"] / t["importe"].sum()
    return t.rename(columns={"importe": "ventas (€)"}).reset_index()


def resumen(df, mes, calidad):
    m = df[df["mes"] == mes]
    meses = sorted(df["mes"].unique())
    i = meses.index(mes)
    ventas = m["importe"].sum()
    var = "n/d"
    if i > 0:
        var = ventas / df.loc[df["mes"] == meses[i - 1], "importe"].sum() - 1
    filas = [("Ventas totales (€)", ventas), ("Unidades", int(m["unidades"].sum())),
             ("Nº tickets", len(m)), ("Ticket medio (€)", ventas / len(m)),
             ("Variación vs mes anterior", var), ("", ""), ("Calidad de datos", "")]
    filas += list(calidad.items())
    return pd.DataFrame(filas, columns=["Indicador", "Valor"])


def formatear(ruta):
    wb = load_workbook(ruta)
    for ws in wb.worksheets:
        cab = [c.value for c in ws[1]]
        for c in ws[1]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), ROJO
        for col in ws.columns:
            ancho = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(ancho + 3, 40)
        for fila in ws.iter_rows(min_row=2):
            for c, nombre in zip(fila, cab):
                etiqueta = str(fila[0].value or "") + str(nombre)
                if "€" in etiqueta and isinstance(c.value, (int, float)):
                    c.number_format = '#,##0.00 €'
                elif ("%" in etiqueta or "Variación" in etiqueta) and isinstance(c.value, float):
                    c.number_format = "0.0%"
    ws = wb["Evolución"]
    graf = LineChart()
    graf.title = "Ventas mensuales"
    graf.y_axis.number_format = "#,##0 €"  # el € va en las etiquetas: el título del eje se montaba encima
    graf.add_data(Reference(ws, min_col=2, min_row=1, max_row=ws.max_row), titles_from_data=True)
    graf.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
    # Defaults de openpyxl que Excel pinta mal: ejes ocultos, un color por punto y línea suavizada.
    graf.x_axis.delete = graf.y_axis.delete = False
    graf.varyColors, graf.legend = False, None
    graf.series[0].smooth = False
    graf.series[0].graphicalProperties.line.solidFill = "C8102E"
    ws.add_chart(graf, "D2")
    wb.save(ruta)


def main():
    p = argparse.ArgumentParser(description="Informe mensual de ventas")
    p.add_argument("mes", nargs="?", help="AAAA-MM (por defecto, el último mes con datos)")
    df, calidad = limpiar(pd.read_excel(BASE / "datos" / "ventas.xlsx"))
    mes = p.parse_args().mes or df["mes"].max()
    if mes not in set(df["mes"]):
        raise SystemExit(f"No hay datos de {mes}. Meses disponibles: {', '.join(sorted(df['mes'].unique()))}")
    salida = BASE / "salida" / f"informe_{mes}.xlsx"
    salida.parent.mkdir(exist_ok=True)
    m = df[df["mes"] == mes]
    evol = df.groupby("mes")["importe"].sum().rename("ventas (€)").reset_index()
    with pd.ExcelWriter(salida, engine="openpyxl") as w:
        resumen(df, mes, calidad).to_excel(w, sheet_name="Resumen", index=False)
        desglose(m, "tienda").to_excel(w, sheet_name="Por tienda", index=False)
        desglose(m, "producto").to_excel(w, sheet_name="Por producto", index=False)
        evol.to_excel(w, sheet_name="Evolución", index=False)
    formatear(salida)
    # Datos limpios para el dashboard (Looker Studio / Power BI)
    df.to_csv(BASE / "salida" / "ventas_limpias.csv", index=False, date_format="%Y-%m-%d")
    print(f"Informe generado: {salida}")


if __name__ == "__main__":
    main()
