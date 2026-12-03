"""
O-LEASING · ESTADO DE CUENTA Y CORRIDA FINANCIERA EN UNA SOLA HOJA (FÓRMULAS VIVAS)
===================================================================================
Genera el Estado de Cuenta de cualquier contrato en una sola hoja de Excel con
fórmulas vivas (-IPMT, -PPMT, -PMT, RATE, PV, EDATE, SUM), alineado exactamente
con la contabilidad y con la corrida financiera:

- Corrida de Arrendamiento (Año, Fecha, Periodo, Interés, Capital, Renta, IVA,
  Renta + IVA, Saldo Insoluto que llega a $0.00 al final del plazo).
- Corrida de Valor Residual / Opción de Compra lado a lado (Saldo Inicial VP,
  Interés Residual, Saldo CxC Residual que llega al Residual Pactado).
- Validadores MTI y MFVA en $0.00.
"""

from __future__ import annotations

import datetime
import io
import os
import sys
from typing import Any

import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

if getattr(sys, "frozen", False):
    _BASE_DIR = os.path.dirname(sys.executable)
else:
    _BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

LOGO_PATH = os.path.join(_BASE_DIR, "assets", "logo_plantilla_oleasing.png")

# Paleta corporativa sobria (finanzas ejecutivas, impresión limpia)
C_SLATE_DARK = "1F2933"   # Encabezados de tabla
C_SLATE_MID = "3E4C59"    # Subencabezados / etiquetas secundarias
C_ACCENT = "C24914"       # Acento discreto O-Leasing (regla y títulos de sección)
C_STONE = "F7F7F5"        # Banda suave para resumen / zebra
C_SUBTLE = "F0F2F5"       # Fila de totales / bloque de validadores
C_BORDER = "D1D5DB"       # Borde fino profesional
C_BORDER_DARK = "6B7280"  # Borde inferior de totales
C_NAVY_IN = "102A43"      # Texto de parámetros base

FILL_HDR = PatternFill("solid", fgColor=C_SLATE_DARK)
FILL_SUBHDR = PatternFill("solid", fgColor=C_SLATE_MID)
FILL_STONE = PatternFill("solid", fgColor=C_STONE)
FILL_TOT = PatternFill("solid", fgColor=C_SUBTLE)
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Arial", size=13, bold=True, color=C_SLATE_DARK)
FONT_SUBTITLE = Font(name="Arial", size=9, bold=False, color=C_SLATE_MID)
FONT_SECTION = Font(name="Arial", size=9, bold=True, color=C_ACCENT)
FONT_HDR = Font(name="Arial", size=8, bold=True, color="FFFFFF")
FONT_LBL = Font(name="Arial", size=8, bold=False, color=C_SLATE_MID)
FONT_VAL = Font(name="Arial", size=9, bold=True, color=C_NAVY_IN)
FONT_VAL_REG = Font(name="Arial", size=8, bold=False, color="111827")
FONT_BODY = Font(name="Arial", size=8, bold=False, color="111827")
FONT_BODY_BOLD = Font(name="Arial", size=8, bold=True, color="111827")
FONT_TOT = Font(name="Arial", size=8, bold=True, color=C_SLATE_DARK)

SIDE_THIN = Side(style="thin", color=C_BORDER)
SIDE_MED_ACCENT = Side(style="medium", color=C_ACCENT)
SIDE_TOP_TOT = Side(style="thin", color=C_BORDER_DARK)
SIDE_BOT_TOT = Side(style="double", color=C_SLATE_DARK)

BORDER_CELL = Border(left=SIDE_THIN, right=SIDE_THIN, top=SIDE_THIN, bottom=SIDE_THIN)
BORDER_PARAM = Border(bottom=SIDE_THIN)
BORDER_ACCENT_BOT = Border(bottom=SIDE_MED_ACCENT)
BORDER_TOT = Border(top=SIDE_TOP_TOT, bottom=SIDE_BOT_TOT, left=SIDE_THIN, right=SIDE_THIN)

FMT_CURR = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT2 = "0.00%"
FMT_PCT4 = "0.0000%"
FMT_INT = "#,##0"
FMT_DATE = "dd/mm/yyyy"


def _parse_date(val: Any) -> datetime.date:
    ts = pd.to_datetime(val, errors="coerce")
    if pd.notna(ts):
        return ts.date()
    return datetime.date.today()


def generar_estado_cuenta_excel(
    row: dict[str, Any],
    empresa: str = "LEASY ARRENDAMIENTOS S.A. DE C.V.",
    tasa_iva: float = 0.16,
    filas_cuentas: list[dict[str, str]] | None = None,
) -> io.BytesIO:
    """Genera un Estado de Cuenta profesional en una sola hoja con fórmulas vivas."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Estado de Cuenta"
    ws.views.sheetView[0].showGridLines = False

    id_c = str(row.get("ID_Contrato", "") or "").strip()
    cliente = str(row.get("Cliente", "") or "").strip()
    vehiculo = str(row.get("Vehiculo", "") or "").strip()
    estatus = str(row.get("Estatus", "ACTIVO") or "ACTIVO").strip().upper()
    fa = _parse_date(row.get("Fecha_Alta"))
    pl = max(1, int(row.get("Plazo") or 1))
    fv_raw = pd.to_datetime(row.get("Fecha_Vencimiento"), errors="coerce")
    fv = fv_raw.date() if pd.notna(fv_raw) else (pd.Timestamp(fa) + pd.DateOffset(months=pl)).date()

    valor = float(row.get("Valor_Sin_IVA") or 0.0)
    anticipo = float(row.get("Anticipo_Monto") or 0.0)
    renta = float(row.get("Mensualidad_Sin_IVA") or 0.0)
    residual = float(row.get("Residual_Monto") or 0.0)
    comision = float(row.get("Comision_Monto") or 0.0)

    # -------------------------------------------------------------------------
    # ENCABEZADO CORPORATIVO (Filas 1-3)
    # -------------------------------------------------------------------------
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 16
    ws.row_dimensions[3].height = 14
    ws.row_dimensions[4].height = 8

    ws.merge_cells("A1:L1")
    ws["A1"] = empresa.upper()
    ws["A1"].font = FONT_TITLE
    ws["A1"].alignment = Alignment(vertical="center")

    ws.merge_cells("A2:L2")
    ws["A2"] = f"ESTADO DE CUENTA Y CORRIDA DE ARRENDAMIENTO  |  CONTRATO {id_c}  ·  {cliente}"
    ws["A2"].font = FONT_SUBTITLE
    ws["A2"].alignment = Alignment(vertical="center")

    ws.merge_cells("A3:L3")
    ws["A3"] = f"Bien arrendado: {vehiculo or 'N/A'}  |  Estatus: {estatus}  |  Emisión: {datetime.date.today().strftime('%d/%m/%Y')}"
    ws["A3"].font = Font(name="Arial", size=8, italic=True, color=C_SLATE_MID)

    # Regla de acento bajo encabezado (A3:P3)
    for c_i in range(1, 17):
        ws.cell(3, c_i).border = BORDER_ACCENT_BOT

    if os.path.exists(LOGO_PATH):
        try:
            img = OpenpyxlImage(LOGO_PATH)
            img.width = 128
            img.height = 40
            ws.add_image(img, "N1")
        except Exception:
            pass

    # -------------------------------------------------------------------------
    # BLOQUE 1: CONDICIONES Y PARÁMETROS FINANCIEROS (Filas 5-15, 3 bloques)
    # -------------------------------------------------------------------------
    ws.row_dimensions[5].height = 18
    ws["A5"] = "DATOS DEL ARRENDAMIENTO"
    ws["A5"].font = FONT_SECTION
    ws["F5"] = "VALUACIÓN Y TASA IMPLÍCITA"
    ws["F5"].font = FONT_SECTION
    ws["K5"] = "VALOR RESIDUAL E IMPUESTOS"
    ws["K5"].font = FONT_SECTION

    # Panel Izquierdo (Cols A-D, filas 6-14)
    panel_izq = [
        ("Número de contrato", id_c, "@"),
        ("Cliente", cliente, "@"),
        ("Moneda", "MXN", "@"),
        ("Fecha de cierre / alta", fa, FMT_DATE),
        ("Fecha de vencimiento", fv, FMT_DATE),
        ("Plazo (meses)", pl, FMT_INT),
        ("Valor del equipo (sin IVA)", valor, FMT_CURR),
        ("(-) Anticipo", anticipo, FMT_CURR),
        ("Inversión neta", "=C12-C13", FMT_CURR),
    ]
    # Panel Centro (Cols F-I, filas 6-14)
    # Referencias exactas:
    #   C11 = Plazo, C12 = Valor equipo, C13 = Anticipo, C14 = Inversión Neta
    #   H6  = % Anticipo, H7 = Renta sin IVA (pactada), H8 = Tasa Mensual (RATE)
    #   H9  = Tasa Anual Nominal, H10 = IVA Renta, H11 = Renta + IVA
    #   H12 = % Comisión apertura, H13 = Monto Comisión apertura, H14 = Renta Fórmula (-PMT)
    panel_cen = [
        ("% Anticipo", "=IF(C12>0,C13/C12,0)", FMT_PCT2),
        ("Renta mensual (sin IVA)", renta, FMT_CURR),
        ("Tasa mensual implícita", "=IFERROR(RATE(C11,-H7,C14,-M7),0)", FMT_PCT4),
        ("Tasa anual nominal", "=H8*12", FMT_PCT2),
        ("IVA de la renta (16%)", "=H7*M11", FMT_CURR),
        ("Renta mensual con IVA", "=H7+H10", FMT_CURR),
        ("% Comisión por apertura", "=IF(C12>0,H13/C12,0)", FMT_PCT2),
        ("Comisión por apertura", comision, FMT_CURR),
        ("Renta teórica (-PMT)", "=IFERROR(-PMT(H8,C11,C14,-M7,0),H7)", FMT_CURR),
    ]
    # Panel Derecho (Cols K-P, filas 6-14)
    # Referencias exactas:
    #   M6 = % Residual, M7 = Valor Residual Pactado, M8 = VP Valor Residual
    #   M9 = Pérdida / Dif. Residual (Res - VP), M10 = Tasa IVA (0.16)
    #   M11 = Tasa IVA (wait: let's put Tasa IVA at M11 so H10 = H7*M11!)
    panel_der = [
        ("% Valor residual", "=IF(C12>0,M7/C12,0)", FMT_PCT2),
        ("Valor residual pactado", residual, FMT_CURR),
        ("VP opción de compra", "=IFERROR(-PV(H8,C11,H7,M7)+PV(H8,C11,H7),0)", FMT_CURR),
        ("Rendimiento total residual", "=M7-M8", FMT_CURR),
        ("IVA total del equipo", "=C12*M11", FMT_CURR),
        ("Tasa IVA aplicable", tasa_iva, FMT_PCT2),
        ("IVA pagado del anticipo", "=C13*M11", FMT_CURR),
        ("IVA neto financiado", "=M10-M12", FMT_CURR),
        ("Total rentas contractuales", "=H7*C11", FMT_CURR),
    ]

    for idx in range(9):
        rr = 6 + idx
        ws.row_dimensions[rr].height = 17
        # Izquierda: A:B label, C:D value
        lbl, val, fmt = panel_izq[idx]
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
        ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
        c_l = ws.cell(rr, 1, lbl)
        c_l.font = FONT_BODY_BOLD if idx == 8 else FONT_LBL
        c_v = ws.cell(rr, 3, val)
        c_v.font = FONT_VAL if idx in (5, 6, 7, 8) else FONT_VAL_REG
        c_v.number_format = fmt
        c_v.alignment = Alignment(horizontal="right" if fmt != "@" else "left", vertical="center")
        for ci in range(1, 5):
            ws.cell(rr, ci).border = BORDER_PARAM
            if idx == 8:
                ws.cell(rr, ci).fill = FILL_STONE

        # Centro: F:G label, H:I value
        lbl, val, fmt = panel_cen[idx]
        ws.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=7)
        ws.merge_cells(start_row=rr, start_column=8, end_row=rr, end_column=9)
        c_l = ws.cell(rr, 6, lbl)
        c_l.font = FONT_BODY_BOLD if idx in (1, 2, 5) else FONT_LBL
        c_v = ws.cell(rr, 8, val)
        c_v.font = FONT_VAL if idx in (1, 2, 3, 5) else FONT_VAL_REG
        c_v.number_format = fmt
        c_v.alignment = Alignment(horizontal="right", vertical="center")
        for ci in range(6, 10):
            ws.cell(rr, ci).border = BORDER_PARAM
            if idx in (1, 5):
                ws.cell(rr, ci).fill = FILL_STONE

        # Derecha: K:L label, M:P value
        lbl, val, fmt = panel_der[idx]
        ws.merge_cells(start_row=rr, start_column=11, end_row=rr, end_column=12)
        ws.merge_cells(start_row=rr, start_column=13, end_row=rr, end_column=16)
        c_l = ws.cell(rr, 11, lbl)
        c_l.font = FONT_BODY_BOLD if idx in (1, 2) else FONT_LBL
        c_v = ws.cell(rr, 13, val)
        c_v.font = FONT_VAL if idx in (1, 2, 3) else FONT_VAL_REG
        c_v.number_format = fmt
        c_v.alignment = Alignment(horizontal="right", vertical="center")
        for ci in range(11, 17):
            ws.cell(rr, ci).border = BORDER_PARAM
            if idx in (1, 2):
                ws.cell(rr, ci).fill = FILL_STONE

    ws.row_dimensions[15].height = 10

    # -------------------------------------------------------------------------
    # BLOQUE 2: RESUMEN DE CORRIDA Y VALIDADORES (Filas 16-18)
    # -------------------------------------------------------------------------
    r_tbl_hdr = 20
    r_data_ini = 21
    r_data_fin = r_data_ini + pl - 1

    ws.row_dimensions[16].height = 18
    ws.merge_cells("A16:I16")
    ws["A16"] = "CORRIDA DE ARRENDAMIENTO (FÓRMULAS VIVAS)"
    ws["A16"].font = FONT_SECTION
    ws.merge_cells("K16:P16")
    ws["K16"] = "VALOR RESIDUAL / OPCIÓN DE COMPRA (VALOR PRESENTE)"
    ws["K16"].font = FONT_SECTION

    # Banda de totales superiores + validadores (Filas 17-18)
    ws.row_dimensions[17].height = 16
    ws.row_dimensions[18].height = 18
    ws.row_dimensions[19].height = 6

    res_top = [
        (4, "Total Intereses", f"=SUM(D{r_data_ini}:D{r_data_fin})"),
        (5, "Total Capital", f"=SUM(E{r_data_ini}:E{r_data_fin})"),
        (6, "Total Rentas", f"=SUM(F{r_data_ini}:F{r_data_fin})"),
        (7, "Total IVA", f"=SUM(G{r_data_ini}:G{r_data_fin})"),
        (8, "Total c/ IVA", f"=SUM(H{r_data_ini}:H{r_data_fin})"),
        (9, "Validador MTI", f"=E18+P18-C14"),
        (14, "VP Inicial Res.", f"=N{r_data_ini}"),
        (15, "Int. Residual", f"=SUM(O{r_data_ini}:O{r_data_fin})"),
        (16, "Total CxC Res. (MFVA=0)", f"=N18+O18"),
    ]
    for ci, lbl, form in res_top:
        c1 = ws.cell(17, ci, lbl)
        c1.font = Font(name="Arial", size=7, bold=True, color=C_SLATE_MID)
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.fill = FILL_TOT
        c1.border = BORDER_CELL

        c2 = ws.cell(18, ci, form)
        c2.font = FONT_TOT
        c2.number_format = FMT_CURR
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c2.fill = FILL_STONE
        c2.border = BORDER_CELL

    # Validador MFVA en col M17:M18
    ws.cell(17, 13, "Validador MFVA").font = Font(name="Arial", size=7, bold=True, color=C_SLATE_MID)
    ws.cell(17, 13).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(17, 13).fill = FILL_TOT
    ws.cell(17, 13).border = BORDER_CELL
    ws.cell(18, 13, "=P18-M7").font = FONT_TOT
    ws.cell(18, 13).number_format = FMT_CURR
    ws.cell(18, 13).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(18, 13).fill = FILL_STONE
    ws.cell(18, 13).border = BORDER_CELL

    # -------------------------------------------------------------------------
    # BLOQUE 3: TABLAS LADO A LADO (Fila 20 encabezado, 21..20+Plazo datos)
    # -------------------------------------------------------------------------
    ws.row_dimensions[r_tbl_hdr].height = 24
    hdr_izq = [
        (1, "AÑO"),
        (2, "FECHA"),
        (3, "NUM. RENTA"),
        (4, "INTERÉS"),
        (5, "CAPITAL"),
        (6, "RENTA"),
        (7, "IVA (16%)"),
        (8, "RENTA + IVA"),
        (9, "SALDO INSOLUTO"),
    ]
    hdr_der = [
        (11, "AÑO"),
        (12, "FECHA"),
        (13, "PERIODO"),
        (14, "SALDO INICIAL VP"),
        (15, "INTERÉS RESIDUAL"),
        (16, "SALDO CxC RESIDUAL"),
    ]
    for ci, txt in hdr_izq + hdr_der:
        c = ws.cell(r_tbl_hdr, ci, txt)
        c.fill = FILL_HDR
        c.font = FONT_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_CELL

    for m in range(1, pl + 1):
        rr = r_data_ini + m - 1
        ws.row_dimensions[rr].height = 16
        zebra = FILL_STONE if (m % 2 == 0) else FILL_WHITE

        # --- Izquierda: Corrida de Arrendamiento ---
        ws.cell(rr, 1, f"=YEAR(B{rr})").alignment = Alignment(horizontal="center")
        if m == 1:
            ws.cell(rr, 2, "=$C$9")
        else:
            ws.cell(rr, 2, f"=EDATE(B{rr-1},1)")
        ws.cell(rr, 2).number_format = FMT_DATE
        ws.cell(rr, 2).alignment = Alignment(horizontal="center")

        ws.cell(rr, 3, m if m == 1 else f"=C{rr-1}+1").alignment = Alignment(horizontal="center")
        ws.cell(rr, 3).number_format = FMT_INT

        ws.cell(rr, 4, f"=IFERROR(-IPMT($H$8,C{rr},$C$11,$C$14,-$M$7),0)").number_format = FMT_CURR
        ws.cell(rr, 5, f"=IFERROR(-PPMT($H$8,C{rr},$C$11,$C$14,-$M$7),0)").number_format = FMT_CURR
        ws.cell(rr, 6, f"=D{rr}+E{rr}").number_format = FMT_CURR
        ws.cell(rr, 7, f"=IF(F{rr}>0,F{rr}*$M$11,0)").number_format = FMT_CURR
        ws.cell(rr, 8, f"=F{rr}+G{rr}").number_format = FMT_CURR
        # Saldo insoluto = Inversión Neta - Capital Acumulado - Saldo CxC Residual (llega a $0.00 en el mes final)
        ws.cell(rr, 9, f"=$C$14-SUM($E${r_data_ini}:E{rr})-P{rr}").number_format = FMT_CURR

        # --- Derecha: Corrida Valor Residual (Opción de Compra a VP) ---
        ws.cell(rr, 11, f"=YEAR(L{rr})").alignment = Alignment(horizontal="center")
        ws.cell(rr, 12, f"=B{rr}").number_format = FMT_DATE
        ws.cell(rr, 12).alignment = Alignment(horizontal="center")
        ws.cell(rr, 13, f"=C{rr}").alignment = Alignment(horizontal="center")
        ws.cell(rr, 13).number_format = FMT_INT

        ws.cell(rr, 14, "=$M$8" if m == 1 else f"=P{rr-1}").number_format = FMT_CURR
        ws.cell(rr, 15, f"=N{rr}*$H$8").number_format = FMT_CURR
        ws.cell(rr, 16, f"=IF(M{rr}<=$C$11,N{rr}+O{rr},0)").number_format = FMT_CURR

        for ci in list(range(1, 10)) + list(range(11, 17)):
            c = ws.cell(rr, ci)
            c.font = FONT_BODY
            c.fill = zebra
            c.border = BORDER_CELL

    # Fila de Totales al pie de ambas corridas
    r_tot = r_data_fin + 1
    ws.row_dimensions[r_tot].height = 20
    ws.cell(r_tot, 1, "TOTAL").alignment = Alignment(horizontal="center")
    for ci in (4, 5, 6, 7, 8):
        col_l = get_column_letter(ci)
        ws.cell(r_tot, ci, f"=SUM({col_l}{r_data_ini}:{col_l}{r_data_fin})").number_format = FMT_CURR
    ws.cell(r_tot, 9, f"=I{r_data_fin}").number_format = FMT_CURR

    ws.cell(r_tot, 11, "TOTAL").alignment = Alignment(horizontal="center")
    ws.cell(r_tot, 14, f"=N{r_data_ini}").number_format = FMT_CURR
    ws.cell(r_tot, 15, f"=SUM(O{r_data_ini}:O{r_data_fin})").number_format = FMT_CURR
    ws.cell(r_tot, 16, f"=P{r_data_fin}").number_format = FMT_CURR

    for ci in list(range(1, 10)) + list(range(11, 17)):
        c = ws.cell(r_tot, ci)
        c.font = FONT_TOT
        c.fill = FILL_TOT
        c.border = BORDER_TOT

    # Bloque opcional compacto de Cuentas Contpaqi al pie (misma hoja, 2 columnas de pares)
    if filas_cuentas:
        r_cta_sec = r_tot + 2
        ws.row_dimensions[r_cta_sec].height = 18
        ws.cell(r_cta_sec, 1, "REFERENCIA DE CUENTAS CONTPAQI DEL CONTRATO").font = FONT_SECTION
        r_cta_hdr = r_cta_sec + 1
        ws.row_dimensions[r_cta_hdr].height = 19
        for ci, txt in [(1, "CLAVE"), (2, "CONCEPTO"), (6, "CUENTA CONTPAQI")]:
            c = ws.cell(r_cta_hdr, ci, txt)
            c.fill = FILL_SUBHDR
            c.font = FONT_HDR
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=r_cta_hdr, start_column=2, end_row=r_cta_hdr, end_column=5)
        ws.merge_cells(start_row=r_cta_hdr, start_column=6, end_row=r_cta_hdr, end_column=9)
        for ci in range(1, 10):
            ws.cell(r_cta_hdr, ci).fill = FILL_SUBHDR
            ws.cell(r_cta_hdr, ci).border = BORDER_CELL

        for i_c, fc_row in enumerate(filas_cuentas):
            rr = r_cta_hdr + 1 + i_c
            ws.row_dimensions[rr].height = 16
            ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=5)
            ws.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=9)
            ws.cell(rr, 1, fc_row.get("Clave", "")).alignment = Alignment(horizontal="center")
            ws.cell(rr, 2, fc_row.get("Concepto", ""))
            ws.cell(rr, 6, fc_row.get("Cuenta Contpaqi (detalle)", "")).alignment = Alignment(horizontal="center")
            for ci in range(1, 10):
                c = ws.cell(rr, ci)
                c.font = FONT_BODY
                c.border = BORDER_CELL
                if i_c % 2 == 1:
                    c.fill = FILL_STONE

    # Anchos de columna calibrados para lectura e impresión horizontal
    col_widths = {
        1: 8,   # AÑO
        2: 12,  # FECHA
        3: 10,  # NUM RENTA
        4: 14,  # INTERES
        5: 14,  # CAPITAL
        6: 14,  # RENTA
        7: 13,  # IVA
        8: 15,  # RENTA+IVA
        9: 16,  # SALDO INSOLUTO
        10: 3,  # Separador visual
        11: 8,  # AÑO (Res)
        12: 12, # FECHA (Res)
        13: 11, # PERIODO (Res)
        14: 15, # SALDO INI VP
        15: 15, # INTERES RES
        16: 17, # SALDO CxC RES
    }
    for ci, w in col_widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.freeze_panes = f"A{r_data_ini}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
