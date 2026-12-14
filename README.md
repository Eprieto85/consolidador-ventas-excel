# Consolidador de ventas en Excel (Python)

Une varios archivos de Excel (uno por vendedor o sede), **limpia los datos** y genera un **reporte automático** con totales y gráfico. Lo que a mano toma horas, el script lo hace en segundos.

## El problema
Cada vendedor envía su Excel con formatos distintos:
- fechas escritas de varias formas (`15/10/2026`, `2026-10-15`, `15-10-2026`)
- nombres y ciudades con espacios de más o en mayúsculas (`carlos  perez`, `bogota `)
- filas duplicadas y filas vacías

## La solución
`consolidar_ventas.py`:
1. Lee todos los `.xlsx` de `datos_entrada/`.
2. Limpia: quita vacíos y duplicados, unifica fechas, corrige textos.
3. Calcula el total de cada venta.
4. Crea `salida/reporte_ventas.xlsx` con:
   - **Datos limpios**: todas las ventas unidas.
   - **Resumen**: totales por vendedor, por mes y por producto, con gráfico de barras.

Resultado con los datos de ejemplo: 132 filas leídas de 3 archivos → 119 ventas limpias, 10 duplicados eliminados.

## Cómo usarlo
```bash
pip install pandas openpyxl
python consolidar_ventas.py
```

## Se adapta a tu caso
El mismo enfoque sirve para inventarios, nóminas, turnos, facturas o reportes semanales, en Excel o Google Sheets.

---
Hecho por **Edisson Prieto Garavito** · [LinkedIn](https://www.linkedin.com/in/eprietog/) · [Workana](https://www.workana.com/freelancer/72d1829f1419f9cc81199dea17db5205)
Los datos de ejemplo son ficticios.
