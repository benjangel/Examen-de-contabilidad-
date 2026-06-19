#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera la plantilla de Excel "Control de Salario y Horas Extras".

Hojas:
  1. Calculadora  -> tabla con fórmulas y celdas editables resaltadas.
  2. Historial    -> registro de quincenas con cálculo automático.
  3. Dashboard    -> indicadores + gráfico de barras y de líneas.

Moneda: Córdoba nicaragüense (C$). Resultados con 2 decimales.
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, NamedStyle
)
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Estilos y constantes
# ---------------------------------------------------------------------------
MONEDA = '"C$"#,##0.00'          # Formato de moneda en córdobas
DECIMAL = '#,##0.00'             # Número con 2 decimales

COLOR_PRIMARIO = "1F4E78"        # Azul oscuro (encabezados)
COLOR_SECUNDARIO = "2E75B6"      # Azul medio
COLOR_EDITABLE = "FFF2CC"        # Amarillo suave (celdas editables)
COLOR_RESULTADO = "E2EFDA"       # Verde suave (resultados)
COLOR_BANDA = "F2F7FC"           # Azul muy claro (filas alternas)
COLOR_TARJETA = "DDEBF7"         # Azul claro (tarjetas dashboard)

fuente_titulo = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
fuente_subtitulo = Font(name="Calibri", size=11, italic=True, color="595959")
fuente_encabezado = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
fuente_normal = Font(name="Calibri", size=11, color="000000")
fuente_bold = Font(name="Calibri", size=11, bold=True, color="000000")
fuente_total = Font(name="Calibri", size=12, bold=True, color="1F4E78")
fuente_tarjeta_titulo = Font(name="Calibri", size=10, bold=True, color="1F4E78")
fuente_tarjeta_valor = Font(name="Calibri", size=18, bold=True, color="1F4E78")

fill_titulo = PatternFill("solid", fgColor=COLOR_PRIMARIO)
fill_encabezado = PatternFill("solid", fgColor=COLOR_SECUNDARIO)
fill_editable = PatternFill("solid", fgColor=COLOR_EDITABLE)
fill_resultado = PatternFill("solid", fgColor=COLOR_RESULTADO)
fill_banda = PatternFill("solid", fgColor=COLOR_BANDA)
fill_tarjeta = PatternFill("solid", fgColor=COLOR_TARJETA)

centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
izq = Alignment(horizontal="left", vertical="center")
der = Alignment(horizontal="right", vertical="center")

_thin = Side(style="thin", color="BFBFBF")
borde = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

N_FILAS_HIST = 24                # Número de quincenas registrables
HIST_INICIO = 4                  # Primera fila de datos en Historial
HIST_FIN = HIST_INICIO + N_FILAS_HIST - 1


def aplicar_borde(ws, rango):
    for fila in ws[rango]:
        for celda in fila:
            celda.border = borde


# ===========================================================================
# Libro
# ===========================================================================
wb = Workbook()

# ---------------------------------------------------------------------------
# HOJA 1 : CALCULADORA
# ---------------------------------------------------------------------------
ws = wb.active
ws.title = "Calculadora"
ws.sheet_view.showGridLines = False

ws.column_dimensions["A"].width = 3
ws.column_dimensions["B"].width = 30
ws.column_dimensions["C"].width = 22
ws.column_dimensions["D"].width = 3
ws.column_dimensions["E"].width = 40

# Título
ws.merge_cells("B1:C1")
ws["B1"] = "CALCULADORA DE SALARIO Y HORAS EXTRAS"
ws["B1"].font = fuente_titulo
ws["B1"].fill = fill_titulo
ws["B1"].alignment = centro
ws.row_dimensions[1].height = 30

ws.merge_cells("B2:C2")
ws["B2"] = "Ingrese los valores en las celdas resaltadas en amarillo"
ws["B2"].font = fuente_subtitulo
ws["B2"].alignment = centro

# Encabezados de la tabla
ws["B3"] = "Concepto"
ws["C3"] = "Valor"
for c in ("B3", "C3"):
    ws[c].font = fuente_encabezado
    ws[c].fill = fill_encabezado
    ws[c].alignment = centro

# Filas de la tabla -> (etiqueta, fórmula/valor, formato, ¿editable?, ¿resultado?)
filas = [
    ("Salario Mensual",   8320,            MONEDA,  True,  False),
    ("Salario Quincenal", "=C4/2",         MONEDA,  False, False),
    ("Horas Extras",      0,               DECIMAL, True,  False),
    ("Valor Hora Normal", "=C4/240",       MONEDA,  False, False),
    ("Valor Hora Extra",  "=C7*2",         MONEDA,  False, False),
    ("Pago Horas Extras", "=C6*C8",        MONEDA,  False, False),
    ("Total a Recibir",   "=C5+C9",        MONEDA,  False, True),
]

fila = 4
for etiqueta, valor, fmt, editable, resultado in filas:
    cb = ws.cell(row=fila, column=2, value=etiqueta)
    cc = ws.cell(row=fila, column=3, value=valor)
    cb.font = fuente_bold if resultado else fuente_normal
    cb.alignment = izq
    cc.number_format = fmt
    cc.alignment = der
    if editable:
        cc.fill = fill_editable
        cc.font = fuente_bold
    elif resultado:
        cc.fill = fill_resultado
        cc.font = fuente_total
        cb.font = fuente_total
    else:
        cc.font = fuente_normal
    fila += 1

aplicar_borde(ws, "B3:C10")

# Nota lateral de ayuda
ws.merge_cells("E3:E10")
ws["E3"] = (
    "GUÍA RÁPIDA\n\n"
    "• Salario Mensual: edítelo si cambia su sueldo.\n"
    "• Horas Extras: escriba las horas de la quincena.\n\n"
    "Las demás celdas se calculan solas:\n"
    "  - Quincenal = Mensual / 2\n"
    "  - Hora Normal = Mensual / 240\n"
    "  - Hora Extra = Hora Normal x 2\n"
    "  - Pago Extras = Horas x Hora Extra\n"
    "  - Total = Quincenal + Pago Extras"
)
ws["E3"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
ws["E3"].font = Font(name="Calibri", size=10, color="595959")
ws["E3"].fill = PatternFill("solid", fgColor="FBFBFB")
aplicar_borde(ws, "E3:E10")

ws.freeze_panes = "A4"

# ---------------------------------------------------------------------------
# HOJA 2 : HISTORIAL
# ---------------------------------------------------------------------------
hs = wb.create_sheet("Historial")
hs.sheet_view.showGridLines = False

anchos = [22, 15, 15, 14, 20, 20, 18]
for i, w in enumerate(anchos, start=1):
    hs.column_dimensions[get_column_letter(i)].width = w

hs.merge_cells("A1:G1")
hs["A1"] = "HISTORIAL DE QUINCENAS"
hs["A1"].font = fuente_titulo
hs["A1"].fill = fill_titulo
hs["A1"].alignment = centro
hs.row_dimensions[1].height = 28

hs.merge_cells("A2:G2")
hs["A2"] = ("Registre cada quincena en las columnas amarillas. "
            "Los montos se calculan automáticamente desde la hoja Calculadora.")
hs["A2"].font = fuente_subtitulo
hs["A2"].alignment = centro

encabezados = [
    "Período", "Fecha Corte", "Fecha Pago", "Horas Extras",
    "Pago Horas Extras", "Salario Quincenal", "Total Recibido"
]
for col, texto in enumerate(encabezados, start=1):
    c = hs.cell(row=3, column=col, value=texto)
    c.font = fuente_encabezado
    c.fill = fill_encabezado
    c.alignment = centro
hs.row_dimensions[3].height = 30

# Datos de ejemplo (período, fecha corte, fecha pago, horas extras)
ejemplos = [
    ("22 Jun - 7 Jul", "07/07/2026", "10/07/2026", 8),
    ("8 Jul - 21 Jul", "21/07/2026", "24/07/2026", 5),
    ("22 Jul - 7 Ago", "07/08/2026", "11/08/2026", 12),
]

for idx in range(N_FILAS_HIST):
    fila = HIST_INICIO + idx
    # Columnas editables A-D
    if idx < len(ejemplos):
        periodo, corte, pago, horas = ejemplos[idx]
        hs.cell(row=fila, column=1, value=periodo)
        hs.cell(row=fila, column=2, value=corte)
        hs.cell(row=fila, column=3, value=pago)
        hs.cell(row=fila, column=4, value=horas)
    else:
        for col in range(1, 5):
            hs.cell(row=fila, column=col, value=None)

    # Estilo de columnas editables
    for col in range(1, 5):
        c = hs.cell(row=fila, column=col)
        c.fill = fill_editable
        c.border = borde
        c.alignment = centro if col != 1 else izq
        if col == 4:
            c.number_format = DECIMAL

    # E: Pago Horas Extras = Horas * Valor Hora Extra (Calculadora!C8)
    e = hs.cell(row=fila, column=5,
                value=f'=IF($D{fila}="","",$D{fila}*Calculadora!$C$8)')
    # F: Salario Quincenal (Calculadora!C5)
    f = hs.cell(row=fila, column=6,
                value=f'=IF($A{fila}="","",Calculadora!$C$5)')
    # G: Total Recibido = Salario Quincenal + Pago Horas Extras
    g = hs.cell(row=fila, column=7,
                value=f'=IF($A{fila}="","",F{fila}+IF(ISNUMBER(E{fila}),E{fila},0))')
    for c in (e, f, g):
        c.number_format = MONEDA
        c.alignment = der
        c.border = borde
        c.fill = fill_banda if idx % 2 else PatternFill("solid", fgColor="FFFFFF")
    g.font = fuente_bold

# Fila de totales
fila_tot = HIST_FIN + 1
hs.cell(row=fila_tot, column=1, value="TOTALES").font = fuente_total
hs.merge_cells(start_row=fila_tot, start_column=1,
               end_row=fila_tot, end_column=4)
hs.cell(row=fila_tot, column=1).alignment = der
hs.cell(row=fila_tot, column=5,
        value=f"=SUM(E{HIST_INICIO}:E{HIST_FIN})")
hs.cell(row=fila_tot, column=6,
        value=f"=SUM(F{HIST_INICIO}:F{HIST_FIN})")
hs.cell(row=fila_tot, column=7,
        value=f"=SUM(G{HIST_INICIO}:G{HIST_FIN})")
for col in range(5, 8):
    c = hs.cell(row=fila_tot, column=col)
    c.number_format = MONEDA
    c.font = fuente_total
    c.fill = fill_resultado
    c.alignment = der
    c.border = borde
hs.cell(row=fila_tot, column=1).fill = fill_resultado
for col in range(1, 5):
    hs.cell(row=fila_tot, column=col).border = borde
    hs.cell(row=fila_tot, column=col).fill = fill_resultado

hs.freeze_panes = "A4"

# ---------------------------------------------------------------------------
# HOJA 3 : DASHBOARD
# ---------------------------------------------------------------------------
ds = wb.create_sheet("Dashboard")
ds.sheet_view.showGridLines = False

for col, w in zip("ABCDEFGHIJ", [3, 26, 22, 4, 26, 22, 3, 18, 18, 18]):
    ds.column_dimensions[col].width = w

ds.merge_cells("B1:I1")
ds["B1"] = "DASHBOARD - RESUMEN ANUAL"
ds["B1"].font = fuente_titulo
ds["B1"].fill = fill_titulo
ds["B1"].alignment = centro
ds.row_dimensions[1].height = 30

# --- Tarjetas de indicadores ---
def tarjeta(celda_titulo, celda_valor, titulo, formula, fmt):
    t = ds[celda_titulo]
    t.value = titulo
    t.font = fuente_tarjeta_titulo
    t.fill = fill_tarjeta
    t.alignment = centro
    v = ds[celda_valor]
    v.value = formula
    v.font = fuente_tarjeta_valor
    v.fill = fill_tarjeta
    v.alignment = centro
    v.number_format = fmt

# Tarjeta 1: Total ganado en horas extras
ds.merge_cells("B3:C3"); ds.merge_cells("B4:C5")
tarjeta("B3", "B4", "TOTAL GANADO EN HORAS EXTRAS",
        f"=SUM(Historial!E{HIST_INICIO}:E{HIST_FIN})", MONEDA)

# Tarjeta 2: Total recibido en el año
ds.merge_cells("E3:F3"); ds.merge_cells("E4:F5")
tarjeta("E3", "E4", "TOTAL RECIBIDO EN EL AÑO",
        f"=SUM(Historial!G{HIST_INICIO}:G{HIST_FIN})", MONEDA)

# Tarjeta 3: Promedio de horas extras por quincena
ds.merge_cells("H3:I3"); ds.merge_cells("H4:I5")
tarjeta("H3", "H4", "PROMEDIO HORAS EXTRAS / QUINCENA",
        f'=IFERROR(AVERAGEIF(Historial!$A${HIST_INICIO}:$A${HIST_FIN},"<>",'
        f'Historial!$D${HIST_INICIO}:$D${HIST_FIN}),0)', DECIMAL)

for rng in ("B3:C5", "E3:F5", "H3:I5"):
    aplicar_borde(ds, rng)
ds.row_dimensions[4].height = 28
ds.row_dimensions[5].height = 16

# --- Tabla auxiliar para los gráficos (lee del Historial) ---
ds["B8"] = "Datos para gráficos"
ds["B8"].font = fuente_bold
hdr = ["Período", "Horas Extras", "Total Recibido"]
for col, texto in enumerate(hdr, start=2):  # B, C, D
    c = ds.cell(row=9, column=col, value=texto)
    c.font = fuente_encabezado
    c.fill = fill_encabezado
    c.alignment = centro
    c.border = borde

aux_inicio = 10
for idx in range(N_FILAS_HIST):
    fila_aux = aux_inicio + idx
    fila_hist = HIST_INICIO + idx
    cp = ds.cell(row=fila_aux, column=2,
                 value=f'=IF(Historial!A{fila_hist}="","",Historial!A{fila_hist})')
    ch = ds.cell(row=fila_aux, column=3,
                 value=f'=IF(Historial!D{fila_hist}="",0,Historial!D{fila_hist})')
    ct = ds.cell(row=fila_aux, column=4,
                 value=f'=IF(Historial!G{fila_hist}="",0,Historial!G{fila_hist})')
    cp.alignment = izq
    ch.number_format = DECIMAL
    ch.alignment = centro
    ct.number_format = MONEDA
    ct.alignment = der
    for c in (cp, ch, ct):
        c.border = borde
        c.font = fuente_normal
aux_fin = aux_inicio + N_FILAS_HIST - 1

# --- Gráfico de barras: Horas Extras por período ---
bar = BarChart()
bar.type = "col"
bar.title = "Horas Extras por Período"
bar.style = 10
bar.y_axis.title = "Horas"
bar.x_axis.title = "Período"
bar.height = 8
bar.width = 16
datos_h = Reference(ds, min_col=3, min_row=9, max_row=aux_fin)
cats = Reference(ds, min_col=2, min_row=aux_inicio, max_row=aux_fin)
bar.add_data(datos_h, titles_from_data=True)
bar.set_categories(cats)
bar.legend = None
ds.add_chart(bar, "F8")

# --- Gráfico de líneas: Total Recibido por período ---
line = LineChart()
line.title = "Total Recibido por Período"
line.style = 12
line.y_axis.title = "Córdobas (C$)"
line.x_axis.title = "Período"
line.height = 8
line.width = 16
datos_t = Reference(ds, min_col=4, min_row=9, max_row=aux_fin)
line.add_data(datos_t, titles_from_data=True)
line.set_categories(cats)
line.legend = None
ds.add_chart(line, "F25")

# ---------------------------------------------------------------------------
# Guardar
# ---------------------------------------------------------------------------
NOMBRE = "Control_Salario_y_Horas_Extras.xlsx"
wb.save(NOMBRE)
print(f"Archivo generado: {NOMBRE}")
