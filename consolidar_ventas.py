"""
Consolidador de ventas en Excel
Autor: Edisson Prieto Garavito (github.com/Eprieto85)

Qué hace:
1. Lee todos los archivos .xlsx de la carpeta `datos_entrada/` (uno por vendedor o sede).
2. Los limpia: quita filas vacías y duplicadas, unifica fechas escritas de distintas
   formas, corrige espacios y mayúsculas en nombres, ciudades y productos.
3. Calcula el total de cada venta.
4. Genera `salida/reporte_ventas.xlsx` con:
   - Hoja "Datos limpios": todas las ventas unidas y corregidas.
   - Hoja "Resumen": totales por vendedor, por mes y por producto.
   - Un gráfico de barras con las ventas por vendedor.

Uso:
    pip install pandas openpyxl
    python consolidar_ventas.py
"""

from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

CARPETA = Path(__file__).parent
ENTRADA = CARPETA / "datos_entrada"
SALIDA = CARPETA / "salida" / "reporte_ventas.xlsx"


def leer_archivos(carpeta: Path) -> pd.DataFrame:
    """Une todos los Excel de la carpeta y anota de qué archivo vino cada fila."""
    partes = []
    for archivo in sorted(carpeta.glob("*.xlsx")):
        df = pd.read_excel(archivo)
        df["Archivo origen"] = archivo.name
        partes.append(df)
    if not partes:
        raise SystemExit(f"No hay archivos .xlsx en {carpeta}")
    return pd.concat(partes, ignore_index=True)


def limpiar_texto(serie: pd.Series) -> pd.Series:
    """Quita espacios dobles y deja cada palabra con mayúscula inicial."""
    return serie.astype(str).str.split().str.join(" ").str.title()


def limpiar(df: pd.DataFrame) -> pd.DataFrame:
    df = df.dropna(subset=["Producto", "Cantidad"])           # filas vacías
    df = df[df["Producto"].astype(str).str.strip() != ""]
    for col in ["Vendedor", "Ciudad"]:
        df[col] = limpiar_texto(df[col])
    df["Producto"] = df["Producto"].astype(str).str.strip()
    # Fechas escritas como 15/10/2026, 2026-10-15 o 15-10-2026
    df["Fecha"] = pd.to_datetime(df["Fecha"], dayfirst=True, format="mixed", errors="coerce")
    df = df.dropna(subset=["Fecha"])
    df["Cantidad"] = df["Cantidad"].astype(int)
    df["Total"] = df["Cantidad"] * df["Precio unitario"]
    df["Mes"] = df["Fecha"].dt.strftime("%Y-%m")
    antes = len(df)
    df = df.drop_duplicates(subset=["Fecha", "Vendedor", "Producto", "Cantidad", "Precio unitario"])
    print(f"Duplicados eliminados: {antes - len(df)}")
    return df.sort_values("Fecha").reset_index(drop=True)


def resumenes(df: pd.DataFrame) -> dict:
    return {
        "Por vendedor": df.groupby("Vendedor", as_index=False)["Total"].sum().sort_values("Total", ascending=False),
        "Por mes": df.groupby("Mes", as_index=False)["Total"].sum(),
        "Por producto": df.groupby("Producto", as_index=False)
        .agg(Unidades=("Cantidad", "sum"), Total=("Total", "sum"))
        .sort_values("Total", ascending=False),
    }


def guardar(df: pd.DataFrame, tablas: dict, destino: Path) -> None:
    destino.parent.mkdir(exist_ok=True)
    with pd.ExcelWriter(destino, engine="openpyxl") as writer:
        df.drop(columns=["Mes"]).to_excel(writer, sheet_name="Datos limpios", index=False)
        fila = 0
        for titulo, tabla in tablas.items():
            pd.DataFrame([[titulo]]).to_excel(writer, sheet_name="Resumen", startrow=fila, index=False, header=False)
            tabla.to_excel(writer, sheet_name="Resumen", startrow=fila + 1, index=False)
            fila += len(tabla) + 4
    dar_formato(destino, filas_vendedor=len(tablas["Por vendedor"]))


def dar_formato(destino: Path, filas_vendedor: int) -> None:
    wb = load_workbook(destino)
    azul = PatternFill("solid", fgColor="1F4E78")
    for ws in wb.worksheets:
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 20
        for celda in ws[1]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = azul
        for fila in ws.iter_rows():
            for celda in fila:
                if isinstance(celda.value, (int, float)) and celda.column > 1:
                    celda.number_format = '#,##0'
                if hasattr(celda.value, "strftime"):
                    celda.number_format = "dd/mm/yyyy"
    ws = wb["Resumen"]
    grafico = BarChart()
    grafico.title = "Ventas por vendedor (COP)"
    datos = Reference(ws, min_col=2, min_row=2, max_row=2 + filas_vendedor)
    nombres = Reference(ws, min_col=1, min_row=3, max_row=2 + filas_vendedor)
    grafico.add_data(datos, titles_from_data=True)
    grafico.set_categories(nombres)
    grafico.height, grafico.width = 8, 16
    ws.add_chart(grafico, "E2")
    wb.save(destino)


def main() -> None:
    crudo = leer_archivos(ENTRADA)
    print(f"Filas leídas: {len(crudo)} de {crudo['Archivo origen'].nunique()} archivos")
    limpio = limpiar(crudo)
    print(f"Filas limpias: {len(limpio)}")
    guardar(limpio, resumenes(limpio), SALIDA)
    print(f"Reporte creado: {SALIDA}")


if __name__ == "__main__":
    main()
