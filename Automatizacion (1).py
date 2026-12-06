#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
=============================================================
EJERCICIO: Automatización de Reporte Excel con Python
=============================================================
Objetivo : Generar un reporte Excel profesional automáticamente
           a partir de datos de manufactura por sector.
Librerías: pandas, openpyxl
Salida   : reporte_manufactura.xlsx  (en tu carpeta de OneDrive)
=============================================================
"""

import sys
sys.stdout.reconfigure(encoding='utf-8')   # Necesario en Windows

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter
from datetime import datetime
import os


# ==============================================================
# PASO 1 — GENERAR DATOS DE EJEMPLO
# ==============================================================
# En un caso real reemplazarías esta función por:
#   df = pd.read_excel("mi_archivo.xlsx")
# o
#   df = pd.read_csv("mis_datos.csv")
# ==============================================================

def crear_datos_ejemplo():
    """
    Crea un DataFrame con datos ficticios de manufactura
    por sector, region y anio. En tu proyecto real, aqui
    cargarias tu propio archivo Excel o CSV.
    """
    import numpy as np
    rng = np.random.default_rng(42)   # Semilla fija -> mismos datos siempre

    sectores = [
        "Alimentos y bebidas",
        "Textil y confecciones",
        "Metalurgia",
        "Quimicos y farmaceuticos",
        "Plasticos y caucho",
        "Papel y carton",
        "Muebles y madera",
        "Electronica",
    ]
    regiones = ["Bogota", "Medellin", "Cali", "Barranquilla", "Bucaramanga"]
    anios = [2021, 2022, 2023]

    filas = []
    for anio in anios:
        for sector in sectores:
            for region in regiones:
                empleados      = int(rng.integers(500, 15000))
                produccion     = round(float(rng.uniform(2000, 80000)), 2)
                valor_agregado = round(produccion * rng.uniform(0.25, 0.55), 2)
                consumo        = round(produccion - valor_agregado, 2)
                filas.append({
                    "Anio":               anio,
                    "Sector":             sector,
                    "Region":             region,
                    "Personal_Ocupado":   empleados,
                    "Produccion_MM_COP":  produccion,
                    "Valor_Agregado_MM":  valor_agregado,
                    "Consumo_Interm_MM":  consumo,
                })

    df = pd.DataFrame(filas)
    print(f"OK Datos creados: {len(df):,} filas x {len(df.columns)} columnas")
    return df


# ==============================================================
# PASO 2 — CALCULAR RESUMENES CON PANDAS
# ==============================================================

def calcular_resumenes(df):
    """
    Genera tres resumenes a partir del DataFrame crudo:
      - resumen_sector : totales por sector (todos los anios)
      - resumen_region : totales por region
      - resumen_anual  : evolucion anio a anio
    """
    resumen_sector = (
        df.groupby("Sector")
        .agg(
            Establecimientos=("Personal_Ocupado", "count"),
            Total_Empleados=("Personal_Ocupado", "sum"),
            Produccion_Total=("Produccion_MM_COP", "sum"),
            Valor_Agregado=("Valor_Agregado_MM", "sum"),
        )
        .round(2)
        .sort_values("Total_Empleados", ascending=False)
        .reset_index()
    )

    resumen_region = (
        df.groupby("Region")
        .agg(
            Total_Empleados=("Personal_Ocupado", "sum"),
            Produccion_Total=("Produccion_MM_COP", "sum"),
        )
        .round(2)
        .sort_values("Produccion_Total", ascending=False)
        .reset_index()
    )

    resumen_anual = (
        df.groupby("Anio")
        .agg(
            Total_Empleados=("Personal_Ocupado", "sum"),
            Produccion_Total=("Produccion_MM_COP", "sum"),
        )
        .round(2)
        .reset_index()
    )

    print("OK Resumenes calculados:")
    print(f"  - Por sector: {len(resumen_sector)} sectores")
    print(f"  - Por region: {len(resumen_region)} regiones")
    print(f"  - Por anio:   {len(resumen_anual)} anios")
    return resumen_sector, resumen_region, resumen_anual


# ==============================================================
# PASO 3 — ESTILOS REUTILIZABLES
# ==============================================================

def definir_estilos():
    """
    Devuelve un diccionario con objetos de estilo de openpyxl
    listos para aplicar a celdas.
    """
    NAVY   = "0D2137"
    BLUE   = "0277BD"
    ORANGE = "E65100"
    LIGHT  = "F4F7FC"
    GRAY   = "E8EEF7"
    WHITE  = "FFFFFF"

    estilos = {
        "fill_navy":   PatternFill("solid", fgColor=NAVY),
        "fill_blue":   PatternFill("solid", fgColor=BLUE),
        "fill_orange": PatternFill("solid", fgColor=ORANGE),
        "fill_light":  PatternFill("solid", fgColor=LIGHT),
        "fill_gray":   PatternFill("solid", fgColor=GRAY),

        "font_title":    Font(name="Calibri", size=16, bold=True,   color=WHITE),
        "font_subtitle": Font(name="Calibri", size=11, italic=True, color=LIGHT),
        "font_header":   Font(name="Calibri", size=10, bold=True,   color=WHITE),
        "font_body":     Font(name="Calibri", size=10,              color="1A2F45"),

        "align_center": Alignment(horizontal="center", vertical="center"),
        "align_left":   Alignment(horizontal="left",   vertical="center"),
        "align_right":  Alignment(horizontal="right",  vertical="center"),

        "border_thin": Border(
            left=Side(style="thin",   color="C8D8EC"),
            right=Side(style="thin",  color="C8D8EC"),
            top=Side(style="thin",    color="C8D8EC"),
            bottom=Side(style="thin", color="C8D8EC"),
        ),
    }
    return estilos


# ==============================================================
# PASO 4 — ESCRIBIR UNA HOJA DE DATOS
# ==============================================================

def escribir_hoja_datos(ws, df, titulo, estilos):
    """
    Escribe un DataFrame en la hoja ws con formato completo:
    titulo, encabezados, bandas alternas y fila de totales.
    """
    E = estilos
    n_cols     = len(df.columns)
    ultima_col = get_column_letter(n_cols)

    # Fila 1: Titulo
    ws.merge_cells(f"A1:{ultima_col}1")
    ws["A1"] = titulo
    ws["A1"].fill      = E["fill_navy"]
    ws["A1"].font      = E["font_title"]
    ws["A1"].alignment = E["align_center"]
    ws.row_dimensions[1].height = 30

    # Fila 2: Subtitulo con fecha
    ws.merge_cells(f"A2:{ultima_col}2")
    ws["A2"] = (
        f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  "
        f"{len(df):,} registros"
    )
    ws["A2"].fill      = E["fill_blue"]
    ws["A2"].font      = E["font_subtitle"]
    ws["A2"].alignment = E["align_center"]
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 6

    # Fila 4: Encabezados
    for col_idx, col_name in enumerate(df.columns, start=1):
        c = ws.cell(row=4, column=col_idx, value=col_name)
        c.fill      = E["fill_blue"]
        c.font      = E["font_header"]
        c.alignment = E["align_center"]
        c.border    = E["border_thin"]
    ws.row_dimensions[4].height = 20

    # Filas de datos con bandas alternas
    for fila_idx, fila in enumerate(df.itertuples(index=False), start=5):
        fill_actual = E["fill_light"] if fila_idx % 2 == 0 else PatternFill()
        for col_idx, valor in enumerate(fila, start=1):
            c = ws.cell(row=fila_idx, column=col_idx, value=valor)
            c.fill   = fill_actual
            c.font   = E["font_body"]
            c.border = E["border_thin"]
            if isinstance(valor, (int, float)):
                c.alignment     = E["align_right"]
                c.number_format = '#,##0.00' if isinstance(valor, float) else '#,##0'
            else:
                c.alignment = E["align_left"]

    # Fila de totales
    fila_total = 5 + len(df)
    ws.merge_cells(f"A{fila_total}:B{fila_total}")
    ws[f"A{fila_total}"] = "TOTAL"
    ws[f"A{fila_total}"].fill      = E["fill_orange"]
    ws[f"A{fila_total}"].font      = E["font_title"]
    ws[f"A{fila_total}"].alignment = E["align_center"]

    for col_idx in range(3, n_cols + 1):
        col_letra = get_column_letter(col_idx)
        c = ws.cell(row=fila_total, column=col_idx)
        c.value         = f"=SUM({col_letra}5:{col_letra}{fila_total - 1})"
        c.fill          = E["fill_orange"]
        c.font          = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.border        = E["border_thin"]
        c.alignment     = E["align_right"]
        c.number_format = '#,##0.00'

    # Ajustar anchos automaticamente
    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = max(
            len(str(col_name)),
            df.iloc[:, col_idx - 1].astype(str).str.len().max()
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 30)

    return fila_total


# ==============================================================
# PASO 5 — INSERTAR GRAFICO DE BARRAS
# ==============================================================

def insertar_grafico_barras(ws, fila_datos_inicio, fila_datos_fin,
                             col_etiquetas, col_valores,
                             titulo_grafico, celda_ancla):
    """
    Inserta un grafico de barras horizontales en la hoja ws.
    """
    grafico = BarChart()
    grafico.type     = "bar"
    grafico.grouping = "clustered"
    grafico.title    = titulo_grafico
    grafico.style    = 10
    grafico.width    = 20
    grafico.height   = 14

    datos = Reference(ws,
                      min_col=col_valores,
                      min_row=fila_datos_inicio - 1,
                      max_row=fila_datos_fin)
    grafico.add_data(datos, titles_from_data=True)

    etiquetas = Reference(ws,
                          min_col=col_etiquetas,
                          min_row=fila_datos_inicio,
                          max_row=fila_datos_fin)
    grafico.set_categories(etiquetas)

    ws.add_chart(grafico, celda_ancla)
    print(f"  OK Grafico '{titulo_grafico}' insertado en {ws.title}!{celda_ancla}")


# ==============================================================
# PASO 6 — HOJA DE PORTADA / DASHBOARD
# ==============================================================

def crear_hoja_portada(ws, resumen_sector, resumen_region, resumen_anual, estilos):
    """
    Crea una hoja de portada con titulo, KPIs y top 5 sectores.
    """
    E = estilos

    ws.merge_cells("B2:H2")
    ws["B2"] = "REPORTE DE MANUFACTURA - RESUMEN EJECUTIVO"
    ws["B2"].fill      = E["fill_navy"]
    ws["B2"].font      = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
    ws["B2"].alignment = E["align_center"]
    ws.row_dimensions[2].height = 36

    ws.merge_cells("B3:H3")
    ws["B3"] = f"Generado el {datetime.now().strftime('%d/%m/%Y a las %H:%M')}"
    ws["B3"].fill      = E["fill_blue"]
    ws["B3"].font      = Font(name="Calibri", size=11, italic=True, color="FFFFFF")
    ws["B3"].alignment = E["align_center"]

    # KPIs
    total_emp  = int(resumen_sector["Total_Empleados"].sum())
    total_prod = resumen_sector["Produccion_Total"].sum()
    total_va   = resumen_sector["Valor_Agregado"].sum()

    kpis = [
        ("Total empleados",           f"{total_emp:,}",      "B"),
        ("Produccion total (MM COP)", f"{total_prod:,.0f}",  "D"),
        ("Valor agregado (MM COP)",   f"{total_va:,.0f}",    "F"),
    ]

    for label, valor, col in kpis:
        col2 = chr(ord(col) + 1)
        ws.merge_cells(f"{col}5:{col2}5")
        ws[f"{col}5"] = label
        ws[f"{col}5"].fill      = E["fill_blue"]
        ws[f"{col}5"].font      = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        ws[f"{col}5"].alignment = E["align_center"]
        ws.row_dimensions[5].height = 18

        ws.merge_cells(f"{col}6:{col2}6")
        ws[f"{col}6"] = valor
        ws[f"{col}6"].fill      = E["fill_orange"]
        ws[f"{col}6"].font      = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        ws[f"{col}6"].alignment = E["align_center"]
        ws.row_dimensions[6].height = 28

    # Mini-tabla Top 5
    ws["B8"] = "Top 5 sectores por empleo"
    ws["B8"].font = Font(name="Calibri", size=12, bold=True, color="0D2137")
    ws.row_dimensions[8].height = 20

    for ci, enc in enumerate(["Sector", "Empleados", "Produccion MM"], start=2):
        c = ws.cell(row=9, column=ci, value=enc)
        c.fill = E["fill_navy"];  c.font = E["font_header"]
        c.alignment = E["align_center"];  c.border = E["border_thin"]

    for fi, row in enumerate(resumen_sector.head(5).itertuples(index=False), start=10):
        fill_f = E["fill_light"] if fi % 2 == 0 else PatternFill()
        datos_fila = [row.Sector, int(row.Total_Empleados), round(row.Produccion_Total, 0)]
        for ci, val in enumerate(datos_fila, start=2):
            c = ws.cell(row=fi, column=ci, value=val)
            c.fill = fill_f;  c.font = E["font_body"];  c.border = E["border_thin"]
            c.alignment = E["align_right"] if isinstance(val, (int, float)) else E["align_left"]
            if isinstance(val, (int, float)):
                c.number_format = '#,##0'

    for col_letra, ancho in [("B", 32), ("C", 15), ("D", 18), ("E", 18), ("F", 20), ("G", 20)]:
        ws.column_dimensions[col_letra].width = ancho

    ws.sheet_view.showGridLines = False
    print("  OK Hoja de portada creada")


# ==============================================================
# PASO 7 — FUNCION PRINCIPAL: ORQUESTA TODO EL PROCESO
# ==============================================================

def generar_reporte(ruta_salida=None):
    """
    Funcion principal. Llama a todos los pasos en orden
    y genera el archivo Excel final.
    """
    print("\n" + "="*55)
    print("  INICIANDO GENERACION DE REPORTE EXCEL")
    print("="*55)

    print("\n[1/5] Preparando datos...")
    df = crear_datos_ejemplo()

    print("\n[2/5] Calculando resumenes...")
    resumen_sector, resumen_region, resumen_anual = calcular_resumenes(df)

    print("\n[3/5] Configurando estilos...")
    estilos = definir_estilos()
    print("  OK Estilos definidos")

    print("\n[4/5] Construyendo el Excel...")
    wb = Workbook()

    # Hoja 1 - Portada
    ws_portada = wb.active
    ws_portada.title = "Resumen"
    ws_portada.sheet_view.showGridLines = False
    crear_hoja_portada(ws_portada, resumen_sector, resumen_region, resumen_anual, estilos)

    # Hoja 2 - Datos completos
    ws_datos = wb.create_sheet("Datos Completos")
    escribir_hoja_datos(ws_datos, df, "Datos de Manufactura", estilos)
    print("  OK Hoja 'Datos Completos' escrita")

    # Hoja 3 - Por sector con grafico
    ws_sector = wb.create_sheet("Por Sector")
    fila_total_sector = escribir_hoja_datos(
        ws_sector, resumen_sector, "Resumen por Sector Industrial", estilos
    )
    insertar_grafico_barras(
        ws=ws_sector,
        fila_datos_inicio=5,
        fila_datos_fin=fila_total_sector - 1,
        col_etiquetas=1,
        col_valores=3,
        titulo_grafico="Produccion total por sector (MM COP)",
        celda_ancla="F4"
    )
    print("  OK Hoja 'Por Sector' escrita con grafico")

    # Hoja 4 - Por region
    ws_region = wb.create_sheet("Por Region")
    escribir_hoja_datos(ws_region, resumen_region, "Resumen por Region", estilos)
    print("  OK Hoja 'Por Region' escrita")

    # Hoja 5 - Evolucion anual con grafico
    ws_anual = wb.create_sheet("Evolucion Anual")
    fila_total_anual = escribir_hoja_datos(
        ws_anual, resumen_anual, "Evolucion Anual", estilos
    )
    insertar_grafico_barras(
        ws=ws_anual,
        fila_datos_inicio=5,
        fila_datos_fin=fila_total_anual - 1,
        col_etiquetas=1,
        col_valores=2,
        titulo_grafico="Empleados por anio",
        celda_ancla="E4"
    )
    print("  OK Hoja 'Evolucion Anual' escrita con grafico")

    # Guardar
    print("\n[5/5] Guardando archivo...")
    if ruta_salida is None:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta_salida = f"reporte_manufactura_{timestamp}.xlsx"

    wb.save(ruta_salida)

    tam = os.path.getsize(ruta_salida) / 1024
    print(f"\n{'='*55}")
    print(f"  REPORTE GENERADO EXITOSAMENTE")
    print(f"  Archivo : {ruta_salida}")
    print(f"  Tamano  : {tam:.1f} KB")
    print(f"  Hojas   : Resumen | Datos Completos | Por Sector |")
    print(f"            Por Region | Evolucion Anual")
    print(f"{'='*55}\n")
    return ruta_salida


# ==============================================================
# PUNTO DE ENTRADA
# ==============================================================

if __name__ == "__main__":
    # *** CAMBIA ESTA RUTA A TU CARPETA ***
    # Ejemplo Windows: r"C:\Users\TuNombre\Documents\reporte_manufactura.xlsx"
    # Ejemplo Mac/Linux: "/Users/tunombre/Documents/reporte_manufactura.xlsx"
    # Si dejas None, se guarda en la misma carpeta del script con fecha y hora
    RUTA_SALIDA = None

    generar_reporte(ruta_salida=RUTA_SALIDA)
