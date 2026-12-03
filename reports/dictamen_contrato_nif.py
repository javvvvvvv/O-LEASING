"""
O-LEASING · DICTAMEN TÉCNICO DE CONTRATO Y MATRIZ DE CÁLCULO (NIF D-5)
======================================================================
Genera un libro Excel con fórmulas vivas y una nota técnica escrita para
responder requerimientos de auditoría sobre política de registro y metodología
de cálculo de cualquier contrato de arrendamiento a una fecha de corte dada:

1. 1_Matriz_Calculo: Parámetros, tasa implícita, comisión de apertura, costos
   directos y matriz integrada de inversión neta (fórmulas vivas).
2. 2_Descomposicion_Rentas_Res: Separación matemática entre rentas puras y
   valor residual a valor presente (fórmulas vivas) con amarre a $0.00.
3. 3_Integracion_Contable: Póliza de alta del sistema vs alternativas NIF D-5,
   integración de cuentas 115/125, 208/228 y 114-01/126 al corte, y dictamen
   cuantificado sobre la superposición del rendimiento del residual.
4. 4_Fechas_NIF_y_Conclusion: Criterio de inicio y cierre del devengo (desfase
   entre calendario de cobro y periodo lineal), comparativa periodo anterior vs
   periodo al corte, fundamento NIF D-5 / NIF A-1 y confirmación escrita.
"""

from __future__ import annotations

import datetime
import io
import os
import sqlite3
import sys
from typing import Any

import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from finanzas import calc_amort, calc_rent_amort, calc_res_amort, vp_res

if getattr(sys, "frozen", False):
    _BASE_DIR = os.path.dirname(sys.executable)
else:
    _BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Paleta y estilos institucionales O-Leasing
COLOR_ORANGE = "E65C00"
COLOR_ORANGE_SOFT = "FFF2E6"
COLOR_BLUE_INPUT = "EBF3FA"
COLOR_GREEN_OK = "E8F5E9"
COLOR_RED_WARN = "FFEBEE"
COLOR_YELLOW_HL = "FFF8E1"
COLOR_GRAY_TOT = "E8E8E8"
COLOR_BORDER = "808080"

FILL_ORANGE = PatternFill(start_color=COLOR_ORANGE, end_color=COLOR_ORANGE, fill_type="solid")
FILL_ORANGE_SOFT = PatternFill(start_color=COLOR_ORANGE_SOFT, end_color=COLOR_ORANGE_SOFT, fill_type="solid")
FILL_INPUT = PatternFill(start_color=COLOR_BLUE_INPUT, end_color=COLOR_BLUE_INPUT, fill_type="solid")
FILL_OK = PatternFill(start_color=COLOR_GREEN_OK, end_color=COLOR_GREEN_OK, fill_type="solid")
FILL_WARN = PatternFill(start_color=COLOR_RED_WARN, end_color=COLOR_RED_WARN, fill_type="solid")
FILL_HL = PatternFill(start_color=COLOR_YELLOW_HL, end_color=COLOR_YELLOW_HL, fill_type="solid")
FILL_TOT = PatternFill(start_color=COLOR_GRAY_TOT, end_color=COLOR_GRAY_TOT, fill_type="solid")

FONT_BRAND = Font(name="Calibri", size=14, bold=True, color=COLOR_ORANGE)
FONT_SUBTITLE = Font(name="Calibri", size=10, bold=True, color="222222")
FONT_META = Font(name="Calibri", size=8, bold=False, color="444444")
FONT_SEC_TITLE = Font(name="Calibri", size=10, bold=True, color=COLOR_ORANGE)
FONT_HDR = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
FONT_BODY = Font(name="Calibri", size=9, bold=False, color="000000")
FONT_BODY_BOLD = Font(name="Calibri", size=9, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=9, bold=True, color="003399")
FONT_WARN = Font(name="Calibri", size=9, bold=True, color="B71C1C")
FONT_OK = Font(name="Calibri", size=9, bold=True, color="1B5E20")
FONT_TOT = Font(name="Calibri", size=9, bold=True, color="000000")

BORDER_THIN = Border(
    left=Side(style="thin", color=COLOR_BORDER),
    right=Side(style="thin", color=COLOR_BORDER),
    top=Side(style="thin", color=COLOR_BORDER),
    bottom=Side(style="thin", color=COLOR_BORDER),
)
BORDER_TOT = Border(
    left=Side(style="thin", color=COLOR_BORDER),
    right=Side(style="thin", color=COLOR_BORDER),
    top=Side(style="thin", color=COLOR_BORDER),
    bottom=Side(style="double", color=COLOR_BORDER),
)

FMT_CURRENCY = '$#,##0.00;($#,##0.00);"-"'
FMT_RATE = "0.000000%"
FMT_PCT2 = "0.00%"
FMT_INT = "#,##0"

LOGO_PATH = os.path.join(_BASE_DIR, "assets", "logo_plantilla_oleasing.png")


def _insertar_logo(ws, celda="A1"):
    if os.path.exists(LOGO_PATH):
        try:
            img = OpenpyxlImage(LOGO_PATH)
            img.width = 135
            img.height = 42
            ws.add_image(img, celda)
        except Exception:
            pass


def _estilizar_hdr(ws, row_idx, col_ini, col_fin, altura=26):
    ws.row_dimensions[row_idx].height = altura
    for c in range(col_ini, col_fin + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = FILL_ORANGE
        cell.font = FONT_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN


def _add_months(d: datetime.date, months: int) -> datetime.date:
    m0 = d.month - 1 + months
    y = d.year + m0 // 12
    m = m0 % 12 + 1
    return datetime.date(y, m, 1)


def _obtener_catalogo(db_path: str) -> dict[str, str]:
    default = {
        "ANT_CAP": "119-00-00",
        "CXC_CP": "115-00-00",
        "CXC_LP": "125-00-00",
        "RESIDUAL": "126-00-00",
        "RESIDUAL_CP": "114-01-00",
        "BAJA_INV": "155-01-00",
        "INT_CP": "208-00-00",
        "INT_LP": "228-00-00",
        "PERDIDA_CESION": "500-01-00",
        "ING_INTERESES": "413-00-00",
        "ING_RESIDUAL": "400-01-04",
        "COMISION_PASIVO": "219-01-00",
        "COMISION_GASTO": "420-01-00",
    }
    if not db_path or not os.path.exists(db_path):
        return default
    try:
        conn = sqlite3.connect(db_path)
        df = pd.read_sql("SELECT concepto, cuenta FROM catalogo_cuentas", conn)
        conn.close()
        for _, r in df.iterrows():
            k = str(r["concepto"]).strip()
            v = str(r["cuenta"]).strip()
            if k and v:
                default[k] = v
    except Exception:
        pass
    return default


def cargar_contratos_disponibles(db_path: str) -> pd.DataFrame:
    if not db_path or not os.path.exists(db_path):
        return pd.DataFrame()
    conn = sqlite3.connect(db_path)
    try:
        df = pd.read_sql(
            """
            SELECT ID_Contrato, Cliente, Fecha_Alta, Fecha_Vencimiento, Fecha_Baja,
                   Plazo, Valor_Sin_IVA, Anticipo_Monto, Mensualidad_Sin_IVA,
                   Residual_Monto, Comision_Monto, Tasa_Calculada, VP_Residual, Estatus
            FROM contratos
            ORDER BY ID_Contrato
            """,
            conn,
        )
    except Exception:
        df = pd.read_sql("SELECT * FROM contratos ORDER BY ID_Contrato", conn)
    finally:
        conn.close()
    return df


def calcular_dictamen_contrato(
    con: dict[str, Any],
    fecha_corte: datetime.date,
    costos_directos: float = 0.0,
    desfase_calendario_meses: int = 1,
    db_path: str | None = None,
) -> dict[str, Any]:
    """Calcula todas las cifras exactas de auditoría NIF D-5 para un contrato al corte."""
    id_c = str(con.get("ID_Contrato", "")).strip()
    cliente = str(con.get("Cliente", "") or "").strip()
    fa_ts = pd.to_datetime(con.get("Fecha_Alta"), errors="coerce")
    fa = fa_ts.date() if pd.notna(fa_ts) else datetime.date(fecha_corte.year, 1, 1)
    fv_ts = pd.to_datetime(con.get("Fecha_Vencimiento"), errors="coerce")
    pl = max(1, int(con.get("Plazo") or 1))
    fv = fv_ts.date() if pd.notna(fv_ts) else _add_months(fa, pl)

    valor_bien = float(con.get("Valor_Sin_IVA") or 0.0)
    anticipo = float(con.get("Anticipo_Monto") or 0.0)
    inv_neta_ini = round(valor_bien - anticipo, 2)
    renta = float(con.get("Mensualidad_Sin_IVA") or 0.0)
    residual = float(con.get("Residual_Monto") or 0.0)
    comision = float(con.get("Comision_Monto") or 0.0)
    tasa = round(float(con.get("Tasa_Calculada") or 0.0), 8)

    vpr = float(vp_res(residual, tasa, pl)) if tasa else 0.0
    inv_rentas_ini = inv_neta_ini - vpr

    dfa, icp_ini, ilp_ini, rcp_ini, rlp_ini = calc_amort(
        round(inv_neta_ini, 4), round(renta, 4), round(residual, 4), pl, tasa
    )
    dfr = calc_res_amort(round(vpr, 4), tasa, pl)
    df_rent, icp_rent_ini, ilp_rent_ini, _, _ = calc_rent_amort(
        round(inv_rentas_ini, 4), round(renta, 4), pl, tasa
    )

    # Periodo de devengo según criterio O-Leasing (mc = 1 en mes de alta)
    mc_raw = (fecha_corte.year - fa.year) * 12 + (fecha_corte.month - fa.month) + 1
    mc = max(0, min(pl, mc_raw))
    mc_prev = max(0, min(pl, mc - desfase_calendario_meses))

    def _snapshot(m_eval: int) -> dict[str, float]:
        mr = max(0, pl - m_eval)
        cxc_cp = round(renta * min(12, mr), 2)
        cxc_lp = round(renta * max(0, mr - 12), 2)
        cxc_tot = round(cxc_cp + cxc_lp, 2)

        if m_eval <= 0:
            inv_pend = round(inv_neta_ini, 2)
            saldo_rentas = round(inv_rentas_ini, 2)
            saldo_res_vp = round(vpr, 2)
            int_cp = round(float(dfa.iloc[: min(12, pl)]["Interes"].sum()), 2)
            int_lp = round(float(dfa.iloc[12:]["Interes"].sum()), 2)
            int_rent_pend = round(float(df_rent["Interes"].sum()), 2)
            int_res_pend = round(residual - vpr, 2)
        else:
            idx = m_eval - 1
            inv_pend = round(float(dfa.iloc[idx]["Saldo"]), 2)
            saldo_rentas = round(float(df_rent.iloc[idx]["Saldo"]), 2)
            saldo_res_vp = round(float(dfr.iloc[idx]["Saldo_Fin"]), 2)
            int_cp = round(float(dfa.iloc[m_eval : min(pl, m_eval + 12)]["Interes"].sum()), 2) if m_eval < pl else 0.0
            int_lp = round(float(dfa.iloc[m_eval + 12 : pl]["Interes"].sum()), 2) if m_eval + 12 < pl else 0.0
            int_rent_pend = round(float(df_rent.iloc[m_eval:pl]["Interes"].sum()), 2) if m_eval < pl else 0.0
            int_res_pend = round(residual - saldo_res_vp, 2)

        int_tot_sis = round(int_cp + int_lp, 2)
        res_cp = saldo_res_vp if mr <= 12 else 0.0
        res_lp = 0.0 if mr <= 12 else saldo_res_vp

        saldo_contractual_bruto = round(cxc_tot + residual, 2)
        subtotal_contable_sis = round(cxc_tot - int_tot_sis + saldo_res_vp, 2)
        superposicion_res = round(int_res_pend, 2)
        dif_subtotal_vs_inv = round(subtotal_contable_sis - inv_pend, 2)

        return {
            "periodo": m_eval,
            "meses_restantes": mr,
            "cxc_cp": cxc_cp,
            "cxc_lp": cxc_lp,
            "cxc_tot": cxc_tot,
            "int_cp": int_cp,
            "int_lp": int_lp,
            "int_tot_sis": int_tot_sis,
            "int_rent_pend": int_rent_pend,
            "int_res_pend": int_res_pend,
            "res_cp": round(res_cp, 2),
            "res_lp": round(res_lp, 2),
            "saldo_res_vp": saldo_res_vp,
            "saldo_rentas_vp": saldo_rentas,
            "inv_neta_pend": inv_pend,
            "saldo_contractual_bruto": saldo_contractual_bruto,
            "subtotal_contable_sis": subtotal_contable_sis,
            "superposicion_res": superposicion_res,
            "dif_subtotal_vs_inv": dif_subtotal_vs_inv,
        }

    snap_corte = _snapshot(mc)
    snap_prev = _snapshot(mc_prev)
    cat = _obtener_catalogo(db_path or "")

    return {
        "id_contrato": id_c,
        "cliente": cliente,
        "estatus": str(con.get("Estatus", "") or ""),
        "fecha_alta": fa,
        "fecha_vencimiento": fv,
        "fecha_corte": fecha_corte,
        "plazo": pl,
        "valor_bien": round(valor_bien, 2),
        "anticipo": round(anticipo, 2),
        "inv_neta_ini": inv_neta_ini,
        "renta": round(renta, 2),
        "residual": round(residual, 2),
        "comision": round(comision, 2),
        "costos_directos": round(float(costos_directos or 0.0), 2),
        "tasa_mensual": tasa,
        "tasa_anual_nom": tasa * 12.0,
        "tir_anual_efec": ((1.0 + tasa) ** 12 - 1.0) if tasa else 0.0,
        "vp_residual_ini": round(vpr, 2),
        "rendimiento_res_tot": round(residual - vpr, 2),
        "inv_rentas_ini": round(inv_rentas_ini, 2),
        "icp_ini": round(float(icp_ini), 2),
        "ilp_ini": round(float(ilp_ini), 2),
        "rcp_ini": round(float(rcp_ini), 2),
        "rlp_ini": round(float(rlp_ini), 2),
        "icp_rent_ini": round(float(icp_rent_ini), 2),
        "ilp_rent_ini": round(float(ilp_rent_ini), 2),
        "mc": mc,
        "mc_prev": mc_prev,
        "desfase_calendario_meses": desfase_calendario_meses,
        "snap_corte": snap_corte,
        "snap_prev": snap_prev,
        "dfa": dfa,
        "dfr": dfr,
        "df_rent": df_rent,
        "catalogo": cat,
    }


def generar_excel_dictamen_nif(calc: dict[str, Any], empresa: str = "LEASY ARRENDAMIENTOS S.A. DE C.V.") -> io.BytesIO:
    """Construye el libro Excel de 4 hojas con fórmulas vivas de auditoría NIF D-5."""
    wb = openpyxl.Workbook()
    id_c = calc["id_contrato"]
    pl = calc["plazo"]
    fa = calc["fecha_alta"]
    fc = calc["fecha_corte"]
    mc = calc["mc"]
    mc_prev = calc["mc_prev"]
    desfase = calc["desfase_calendario_meses"]
    cat = calc["catalogo"]

    # =========================================================================
    # HOJA 1: 1_Matriz_Calculo (Parámetros + Matriz Integrada con fórmulas vivas)
    # =========================================================================
    ws1 = wb.active
    ws1.title = "1_Matriz_Calculo"
    ws1.views.sheetView[0].showGridLines = True
    _insertar_logo(ws1, "A1")

    ws1.merge_cells("C1:K1")
    ws1["C1"] = empresa
    ws1["C1"].font = FONT_BRAND
    ws1.merge_cells("C2:K2")
    ws1["C2"] = f"MATRIZ DE CÁLCULO FINANCIERO DEL CONTRATO {id_c} — {calc['cliente']}"
    ws1["C2"].font = FONT_SUBTITLE
    ws1.merge_cells("C3:K3")
    ws1["C3"] = f"Fecha de corte: {fc.strftime('%d/%m/%Y')} | Periodicidad: Mensual | Base normativa: NIF D-5 Arrendamientos"
    ws1["C3"].font = FONT_META

    # Bloque A: Parámetros del contrato (Col A-C izquierda, Col E-G derecha)
    ws1["A5"] = "1. PARÁMETROS CONTRACTUALES Y BASE FINANCIERA (Celdas azules = datos de entrada; resto = fórmulas vivas)"
    ws1["A5"].font = FONT_SEC_TITLE

    params_izq = [
        ("Número de contrato", id_c, "@", True),
        ("Valor del bien (sin IVA)", calc["valor_bien"], FMT_CURRENCY, True),
        ("Anticipo / Pago inicial", calc["anticipo"], FMT_CURRENCY, True),
        ("Inversión neta inicial", "=B7-B8", FMT_CURRENCY, False),
        ("Renta mensual (sin IVA)", calc["renta"], FMT_CURRENCY, True),
        ("Plazo contractual (meses)", pl, FMT_INT, True),
        ("Valor residual pactado (nominal)", calc["residual"], FMT_CURRENCY, True),
        ("Tasa mensual implícita (fórmula)", "=RATE(B11,-B10,B9,-B12)", FMT_RATE, False),
        ("Tasa anual nominal", "=B13*12", FMT_PCT2, False),
        ("TIR anual efectiva", "=(1+B13)^12-1", FMT_PCT2, False),
    ]
    params_der = [
        ("Fecha de alta / comienzo", fa.strftime("%Y-%m-%d"), "@", True),
        ("Fecha de corte evaluada", fc.strftime("%Y-%m-%d"), "@", True),
        ("Periodo de devengo al corte (mc)", mc, FMT_INT, True),
        ("Parcialidad contractual del mes", mc_prev, FMT_INT, True),
        ("Valor presente del residual (VP)", "=B12/((1+B13)^B11)", FMT_CURRENCY, False),
        ("Inversión cubierta por rentas", "=B9-F10", FMT_CURRENCY, False),
        ("Rentas totales contractuales", "=B10*B11", FMT_CURRENCY, False),
        ("Inversión bruta (Rentas + Residual)", "=F12+B12", FMT_CURRENCY, False),
        ("Rendimiento financiero total", "=F13-B9", FMT_CURRENCY, False),
        ("Rendimiento atribuible al residual", "=B12-F10", FMT_CURRENCY, False),
    ]

    for idx, (lbl, val, fmt, is_in) in enumerate(params_izq, start=6):
        c_l = ws1.cell(idx, 1, lbl)
        c_l.font = FONT_BODY_BOLD
        c_l.border = BORDER_THIN
        c_v = ws1.cell(idx, 2, val)
        c_v.font = FONT_INPUT if is_in else FONT_BODY_BOLD
        c_v.fill = FILL_INPUT if is_in else FILL_ORANGE_SOFT
        c_v.number_format = fmt
        c_v.alignment = Alignment(horizontal="right" if fmt != "@" else "center")
        c_v.border = BORDER_THIN

    for idx, (lbl, val, fmt, is_in) in enumerate(params_der, start=6):
        c_l = ws1.cell(idx, 5, lbl)
        c_l.font = FONT_BODY_BOLD
        c_l.border = BORDER_THIN
        c_v = ws1.cell(idx, 6, val)
        c_v.font = FONT_INPUT if is_in else FONT_BODY_BOLD
        c_v.fill = FILL_INPUT if is_in else FILL_ORANGE_SOFT
        c_v.number_format = fmt
        c_v.alignment = Alignment(horizontal="right" if fmt != "@" else "center")
        c_v.border = BORDER_THIN

    # Bloque B: Comisión de apertura y costos directos iniciales
    ws1["A17"] = "2. TRATAMIENTO DE COMISIÓN DE APERTURA Y COSTOS DIRECTOS INICIALES"
    ws1["A17"].font = FONT_SEC_TITLE
    hdr_b = ["Concepto", "Importe ($)", "Incluye en Inv. Neta", "Tratamiento actual en O-Leasing y referencia NIF D-5"]
    for ci, h in enumerate(hdr_b, 1):
        ws1.cell(18, ci, h)
    ws1.merge_cells("D18:K18")
    _estilizar_hdr(ws1, 18, 1, 11, 22)

    filas_b = [
        (
            "Comisión por apertura",
            calc["comision"],
            "NO",
            "Se reconoce inicialmente como pasivo diferido y se amortiza en línea recta durante el plazo (Comisión / Plazo) a ingresos (420-01). No se descuenta de la inversión neta ni modifica la tasa implícita. Referencia: NIF D-5 p. 44.3.1 / NIF D-1.",
        ),
        (
            "Costos directos iniciales",
            calc["costos_directos"],
            "NO (0 en BD)",
            "Conforme a NIF D-5 p. 44.3.1, en arrendadores no fabricantes/distribuidores los costos directos iniciales incrementan la inversión neta y reducen la tasa implícita. En O-Leasing no se capitalizan costos directos iniciales en el cálculo de la tabla; cualquier gasto de originación se controla fuera de la tabla de amortización.",
        ),
    ]
    for off, (nom, imp, inc, nota) in enumerate(filas_b, start=19):
        ws1.row_dimensions[off].height = 34
        ws1.cell(off, 1, nom).font = FONT_BODY_BOLD
        c_imp = ws1.cell(off, 2, imp)
        c_imp.number_format = FMT_CURRENCY
        c_imp.font = FONT_INPUT
        c_imp.fill = FILL_INPUT
        ws1.cell(off, 3, inc).alignment = Alignment(horizontal="center")
        ws1.cell(off, 3).font = FONT_BODY_BOLD
        ws1.merge_cells(start_row=off, start_column=4, end_row=off, end_column=11)
        c_n = ws1.cell(off, 4, nota)
        c_n.font = FONT_BODY
        c_n.alignment = Alignment(wrap_text=True, vertical="center")
        for ci in range(1, 12):
            ws1.cell(off, ci).border = BORDER_THIN

    # Bloque C: Matriz Integrada de Inversión Neta (Fórmulas Vivas)
    ws1["A22"] = "3. MATRIZ INTEGRADA DE INVERSIÓN NETA (CALENDARIO, RENDIMIENTO, RECUPERACIÓN Y SALDOS — FÓRMULAS VIVAS)"
    ws1["A22"].font = FONT_SEC_TITLE
    hdr_c = [
        "Periodo",
        "Mes Devengo (Sistema)",
        "Fecha Pago Contractual",
        "Estatus al Corte",
        "Saldo Inicial Inv. Neta",
        "Renta Mensual",
        "Rendimiento Financiero",
        "Recuperación Inversión",
        "Saldo Final Inv. Neta",
        "Rentas Pendientes (115+125)",
        "Interés Pendiente (208+228)",
    ]
    r_hdr1 = 23
    for ci, h in enumerate(hdr_c, 1):
        ws1.cell(r_hdr1, ci, h)
    _estilizar_hdr(ws1, r_hdr1, 1, len(hdr_c), 28)

    r_ini1 = 24
    r_fin1 = r_ini1 + pl - 1
    for m in range(1, pl + 1):
        r_cur = r_ini1 + m - 1
        mes_dev = _add_months(fa, m - 1)
        fecha_pago = _add_months(fa, m - 1 + desfase)

        ws1.cell(r_cur, 1, m).alignment = Alignment(horizontal="center")
        ws1.cell(r_cur, 2, mes_dev.strftime("%Y-%m")).alignment = Alignment(horizontal="center")
        ws1.cell(r_cur, 3, fecha_pago.strftime("%d/%m/%Y")).alignment = Alignment(horizontal="center")
        ws1.cell(r_cur, 4, f'=IF(A{r_cur}<=$F$8,"DEVENGADO","PENDIENTE")').alignment = Alignment(horizontal="center")

        # Saldo Inicial
        if m == 1:
            ws1.cell(r_cur, 5, "=$B$9")
        else:
            ws1.cell(r_cur, 5, f"=I{r_cur-1}")
        # Renta Mensual
        ws1.cell(r_cur, 6, "=$B$10")
        # Rendimiento Financiero (Interés sobre saldo total de inversión neta)
        ws1.cell(r_cur, 7, f"=E{r_cur}*$B$13")
        # Recuperación de Inversión (Capital)
        ws1.cell(r_cur, 8, f"=F{r_cur}-G{r_cur}")
        # Saldo Final Inv. Neta (al mes pl converge exactamente al Residual Nominal $B$12)
        ws1.cell(r_cur, 9, f"=E{r_cur}-H{r_cur}")
        # Rentas pendientes (115 + 125)
        ws1.cell(r_cur, 10, f"=$B$10*($B$11-A{r_cur})")
        # Intereses pendientes de devengar (208 + 228 en el sistema)
        if m < pl:
            ws1.cell(r_cur, 11, f"=SUM(G{r_cur+1}:$G${r_fin1})")
        else:
            ws1.cell(r_cur, 11, 0.0)

        es_corte = m == mc
        es_prev = m == mc_prev and mc_prev != mc
        for ci in range(1, 12):
            c = ws1.cell(r_cur, ci)
            c.font = FONT_BODY_BOLD if (es_corte or es_prev) else FONT_BODY
            c.border = BORDER_THIN
            if es_corte:
                c.fill = FILL_HL
            elif es_prev:
                c.fill = FILL_INPUT
            if ci >= 5:
                c.number_format = FMT_CURRENCY

    # Fila de Totales Hoja 1
    r_tot1 = r_fin1 + 1
    ws1.cell(r_tot1, 1, "TOTAL").alignment = Alignment(horizontal="center")
    ws1.cell(r_tot1, 6, f"=SUM(F{r_ini1}:F{r_fin1})").number_format = FMT_CURRENCY
    ws1.cell(r_tot1, 7, f"=SUM(G{r_ini1}:G{r_fin1})").number_format = FMT_CURRENCY
    ws1.cell(r_tot1, 8, f"=SUM(H{r_ini1}:H{r_fin1})").number_format = FMT_CURRENCY
    ws1.cell(r_tot1, 9, f"=I{r_fin1}").number_format = FMT_CURRENCY
    for ci in range(1, 12):
        c = ws1.cell(r_tot1, ci)
        c.fill = FILL_TOT
        c.font = FONT_TOT
        c.border = BORDER_TOT

    # =========================================================================
    # HOJA 2: 2_Descomposicion_Rentas_Res (Rentas Puras vs Residual VP — Fórmulas Vivas)
    # =========================================================================
    ws2 = wb.create_sheet("2_Descomposicion_Rentas_Res")
    ws2.views.sheetView[0].showGridLines = True
    _insertar_logo(ws2, "A1")

    ws2.merge_cells("C1:M1")
    ws2["C1"] = empresa
    ws2["C1"].font = FONT_BRAND
    ws2.merge_cells("C2:M2")
    ws2["C2"] = f"DESCOMPOSICIÓN MATEMÁTICA: RENTAS PURAS vs. VALOR RESIDUAL A VALOR PRESENTE — CONTRATO {id_c}"
    ws2["C2"].font = FONT_SUBTITLE
    ws2.merge_cells("C3:M3")
    ws2["C3"] = "Demuestra con fórmulas vivas que la Matriz Integrada = Rentas Puras + Valor Residual a VP (diferencia $0.00 en cada periodo)"
    ws2["C3"].font = FONT_META

    hdr2 = [
        "Periodo",
        "Mes Devengo",
        "Saldo Ini Rentas",
        "Renta Mensual",
        "Interés Rentas",
        "Capital Rentas",
        "Saldo Fin Rentas",
        "Saldo Ini VP Residual",
        "Rendimiento Residual",
        "Saldo Fin VP Residual",
        "Amarre Saldo (Dif $0)",
        "Amarre Interés (Dif $0)",
        "Rend. Pendiente Residual (Superposición)",
    ]
    r_hdr2 = 5
    for ci, h in enumerate(hdr2, 1):
        ws2.cell(r_hdr2, ci, h)
    _estilizar_hdr(ws2, r_hdr2, 1, len(hdr2), 30)

    r_ini2 = 6
    r_fin2 = r_ini2 + pl - 1
    for m in range(1, pl + 1):
        r2 = r_ini2 + m - 1
        r1 = r_ini1 + m - 1
        ws2.cell(r2, 1, f"='1_Matriz_Calculo'!A{r1}").alignment = Alignment(horizontal="center")
        ws2.cell(r2, 2, f"='1_Matriz_Calculo'!B{r1}").alignment = Alignment(horizontal="center")

        # Bloque Rentas Puras
        ws2.cell(r2, 3, "='1_Matriz_Calculo'!$F$11" if m == 1 else f"=G{r2-1}")
        ws2.cell(r2, 4, "='1_Matriz_Calculo'!$B$10")
        ws2.cell(r2, 5, f"=C{r2}*'1_Matriz_Calculo'!$B$13")
        ws2.cell(r2, 6, f"=D{r2}-E{r2}")
        ws2.cell(r2, 7, f"=C{r2}-F{r2}")

        # Bloque Valor Residual a Valor Presente
        ws2.cell(r2, 8, "='1_Matriz_Calculo'!$F$10" if m == 1 else f"=J{r2-1}")
        ws2.cell(r2, 9, f"=H{r2}*'1_Matriz_Calculo'!$B$13")
        ws2.cell(r2, 10, f"=H{r2}+I{r2}")

        # Amarres matemáticos y cuantificación exacta de superposición del residual
        ws2.cell(r2, 11, f"=(G{r2}+J{r2})-'1_Matriz_Calculo'!I{r1}")
        ws2.cell(r2, 12, f"=(E{r2}+I{r2})-'1_Matriz_Calculo'!G{r1}")
        ws2.cell(r2, 13, f"='1_Matriz_Calculo'!$B$12-J{r2}")

        es_corte = m == mc
        for ci in range(1, 14):
            c = ws2.cell(r2, ci)
            c.font = FONT_BODY_BOLD if es_corte else FONT_BODY
            c.border = BORDER_THIN
            if es_corte:
                c.fill = FILL_HL
            if ci >= 3:
                c.number_format = FMT_CURRENCY

    r_tot2 = r_fin2 + 1
    ws2.cell(r_tot2, 1, "TOTAL").alignment = Alignment(horizontal="center")
    for ci in (4, 5, 6, 9):
        col_l = get_column_letter(ci)
        ws2.cell(r_tot2, ci, f"=SUM({col_l}{r_ini2}:{col_l}{r_fin2})").number_format = FMT_CURRENCY
    ws2.cell(r_tot2, 7, f"=G{r_fin2}").number_format = FMT_CURRENCY
    ws2.cell(r_tot2, 10, f"=J{r_fin2}").number_format = FMT_CURRENCY
    ws2.cell(r_tot2, 11, f"=MAX(K{r_ini2}:K{r_fin2})").number_format = FMT_CURRENCY
    ws2.cell(r_tot2, 12, f"=MAX(L{r_ini2}:L{r_fin2})").number_format = FMT_CURRENCY
    for ci in range(1, 14):
        c = ws2.cell(r_tot2, ci)
        c.fill = FILL_TOT
        c.font = FONT_TOT
        c.border = BORDER_TOT

    # =========================================================================
    # HOJA 3: 3_Integracion_Contable (Póliza Alta, Saldos al Corte y Superposición)
    # =========================================================================
    ws3 = wb.create_sheet("3_Integracion_Contable")
    ws3.views.sheetView[0].showGridLines = True
    _insertar_logo(ws3, "A1")

    ws3.merge_cells("C1:G1")
    ws3["C1"] = empresa
    ws3["C1"].font = FONT_BRAND
    ws3.merge_cells("C2:G2")
    ws3["C2"] = f"INTEGRACIÓN CONTABLE, PÓLIZA DE ALTA Y DICTAMEN DE SUPERPOSICIÓN — CONTRATO {id_c}"
    ws3["C2"].font = FONT_SUBTITLE
    ws3.merge_cells("C3:G3")
    ws3["C3"] = f"Saldos integrados al corte {fc.strftime('%d/%m/%Y')} (Periodo {mc}) con fórmulas vivas"
    ws3["C3"].font = FONT_META

    # Sección 1: Póliza de Alta del sistema (pol_inicial)
    ws3["A5"] = "1. PÓLIZA DE ALTA REGISTRADA POR EL SISTEMA (pol_inicial) Y SUS CONTRAPARTIDAS"
    ws3["A5"].font = FONT_SEC_TITLE
    hdr3_1 = ["Cuenta", "Concepto Contable", "Cargo ($)", "Abono ($)", "Base de Valuación y Observación Técnica"]
    for ci, h in enumerate(hdr3_1, 1):
        ws3.cell(6, ci, h)
    ws3.merge_cells("E6:G6")
    _estilizar_hdr(ws3, 6, 1, 7, 24)

    r_m12_end = min(r_fin1, r_ini1 + 11)
    r_m13_ini = r_ini1 + 12
    f_int_cp_ini = f"=SUM('1_Matriz_Calculo'!G{r_ini1}:G{r_m12_end})"
    f_int_lp_ini = f"=SUM('1_Matriz_Calculo'!G{r_m13_ini}:G{r_fin1})" if pl > 12 else 0.0

    pol_alta_rows = [
        (cat["ANT_CAP"], f"Anticipo {id_c}", "='1_Matriz_Calculo'!B8", 0.0, "Anticipo aplicado contra el valor del activo arrendado."),
        (cat["CXC_CP"], f"Rentas por cobrar CP (12m) {id_c}", "='1_Matriz_Calculo'!B10*MIN(12,'1_Matriz_Calculo'!B11)", 0.0, "Valor nominal de las primeras 12 rentas sin descontar."),
        (cat["CXC_LP"], f"Rentas por cobrar LP (>12m) {id_c}", "='1_Matriz_Calculo'!B10*MAX(0,'1_Matriz_Calculo'!B11-12)", 0.0, "Valor nominal de las rentas remanentes (>12 meses)."),
        (cat["RESIDUAL"], f"Valor Residual a VP {id_c}", "='1_Matriz_Calculo'!F10", 0.0, "Valuado a Valor Presente (Residual / (1+i)^n), NO a valor nominal."),
        (cat["PERDIDA_CESION"], f"Ajuste / Pérdida Cesión (Diferencia Residual) {id_c}", "='1_Matriz_Calculo'!B12-'1_Matriz_Calculo'!F10", 0.0, "ATENCIÓN: Cuadre generado porque 208+228 incluye el rendimiento del residual (Residual - VP), mientras 126 entra a VP."),
        (cat["BAJA_INV"], f"Baja de activo en arrendamiento {id_c}", 0.0, "='1_Matriz_Calculo'!B7", "Valor total del bien sin IVA (Inversión Neta + Anticipo)."),
        (cat["INT_CP"], f"Intereses por devengar CP (12m) {id_c}", 0.0, f_int_cp_ini, "Suma intereses meses 1-12 de Matriz Integrada (SÍ incluye rendimiento del residual)."),
        (cat["INT_LP"], f"Intereses por devengar LP (>12m) {id_c}", 0.0, f_int_lp_ini, "Suma intereses meses 13+ de Matriz Integrada (SÍ incluye rendimiento del residual)."),
    ]
    r_pa_ini = 7
    for off, (cta, conc, car, abo, obs) in enumerate(pol_alta_rows):
        rr = r_pa_ini + off
        ws3.row_dimensions[rr].height = 24
        ws3.cell(rr, 1, cta).alignment = Alignment(horizontal="center")
        ws3.cell(rr, 2, conc)
        ws3.cell(rr, 3, car).number_format = FMT_CURRENCY
        ws3.cell(rr, 4, abo).number_format = FMT_CURRENCY
        ws3.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=7)
        ws3.cell(rr, 5, obs).alignment = Alignment(wrap_text=True, vertical="center")
        es_plug = off == 4
        for ci in range(1, 8):
            c = ws3.cell(rr, ci)
            c.font = FONT_WARN if es_plug else FONT_BODY
            c.border = BORDER_THIN
            if es_plug:
                c.fill = FILL_WARN

    r_pa_fin = r_pa_ini + len(pol_alta_rows) - 1
    r_pa_tot = r_pa_fin + 1
    ws3.cell(r_pa_tot, 2, "SUMAS IGUALES PÓLIZA DE ALTA")
    ws3.cell(r_pa_tot, 3, f"=SUM(C{r_pa_ini}:C{r_pa_fin})").number_format = FMT_CURRENCY
    ws3.cell(r_pa_tot, 4, f"=SUM(D{r_pa_ini}:D{r_pa_fin})").number_format = FMT_CURRENCY
    ws3.merge_cells(start_row=r_pa_tot, start_column=5, end_row=r_pa_tot, end_column=7)
    ws3.cell(r_pa_tot, 5, f'=IF(ABS(C{r_pa_tot}-D{r_pa_tot})<0.01,"CUADRADA ($0.00)","DESCUADRE")')
    for ci in range(1, 8):
        c = ws3.cell(r_pa_tot, ci)
        c.fill = FILL_TOT
        c.font = FONT_TOT
        c.border = BORDER_TOT

    # Sección 2: Integración de Saldos al Corte (115/125, 208/228, 114-01/126)
    r_s2 = r_pa_tot + 2
    ws3.cell(r_s2, 1, f"2. DETERMINACIÓN DE SALDOS AL CORTE ({fc.strftime('%d/%m/%Y')} — PERIODO {mc}) Y ANÁLISIS DE SUPERPOSICIÓN").font = FONT_SEC_TITLE
    hdr3_2 = ["Cuenta", "Rubro Contable", "Saldo Sistema ($)", "Base de Cálculo y Criterio de Valuación"]
    r_h32 = r_s2 + 1
    for ci, h in enumerate(hdr3_2, 1):
        ws3.cell(r_h32, ci, h)
    ws3.merge_cells(start_row=r_h32, start_column=4, end_row=r_h32, end_column=7)
    _estilizar_hdr(ws3, r_h32, 1, 7, 24)

    # Fórmulas dinámicas al corte (periodo mc)
    r1_mc = r_ini1 + max(1, mc) - 1
    r2_mc = r_ini2 + max(1, mc) - 1
    f_115 = "='1_Matriz_Calculo'!B10*MIN(12,MAX(0,'1_Matriz_Calculo'!B11-'1_Matriz_Calculo'!F8))"
    f_125 = "='1_Matriz_Calculo'!B10*MAX(0,'1_Matriz_Calculo'!B11-'1_Matriz_Calculo'!F8-12)"
    if mc < pl:
        r_cp_ini = r_ini1 + mc
        r_cp_fin = min(r_fin1, r_ini1 + mc + 11)
        f_208 = f"=SUM('1_Matriz_Calculo'!G{r_cp_ini}:G{r_cp_fin})"
        if mc + 12 < pl:
            f_228 = f"=SUM('1_Matriz_Calculo'!G{r_ini1 + mc + 12}:G{r_fin1})"
        else:
            f_228 = 0.0
        f_int_rent_pend = f"=SUM('2_Descomposicion_Rentas_Res'!E{r_ini2 + mc}:E{r_fin2})"
    else:
        f_208 = 0.0
        f_228 = 0.0
        f_int_rent_pend = 0.0

    f_res_vp_corte = f"='2_Descomposicion_Rentas_Res'!J{r2_mc}" if mc > 0 else "='1_Matriz_Calculo'!F10"
    f_114 = f"=IF(('1_Matriz_Calculo'!B11-'1_Matriz_Calculo'!F8)<=12,{f_res_vp_corte[1:]},0)"
    f_126 = f"=IF(('1_Matriz_Calculo'!B11-'1_Matriz_Calculo'!F8)>12,{f_res_vp_corte[1:]},0)"

    saldos_rows = [
        ("115-00", "Rentas por cobrar Corto Plazo (<=12m)", f_115, "Renta mensual × min(12, meses restantes). Valor nominal sin descontar."),
        ("125-00", "Rentas por cobrar Largo Plazo (>12m)", f_125, "Renta mensual × max(0, meses restantes - 12). Valor nominal sin descontar."),
        ("208-00", "Intereses por devengar Corto Plazo (<=12m)", f_208, "Suma de intereses meses mc+1 a mc+12 de Matriz Integrada. SÍ INCLUYE rendimiento atribuible al residual."),
        ("228-00", "Intereses por devengar Largo Plazo (>12m)", f_228, "Suma de intereses meses mc+13 a plazo de Matriz Integrada. SÍ INCLUYE rendimiento atribuible al residual."),
        ("114-01", "Valor Residual Corto Plazo (<=12m)", f_114, "Valor Presente acumulado al corte (VP inicial + rendimientos devengados en 400-01-04) si restan <=12m."),
        ("126-00", "Valor Residual Largo Plazo (>12m)", f_126, "Valor Presente acumulado al corte (VP inicial + rendimientos devengados en 400-01-04) si restan >12m."),
    ]
    r_sc_ini = r_h32 + 1
    for off, (cta, nom, form, desc) in enumerate(saldos_rows):
        rr = r_sc_ini + off
        ws3.row_dimensions[rr].height = 24
        ws3.cell(rr, 1, cta).alignment = Alignment(horizontal="center")
        ws3.cell(rr, 2, nom)
        ws3.cell(rr, 3, form).number_format = FMT_CURRENCY
        ws3.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=7)
        ws3.cell(rr, 4, desc).alignment = Alignment(wrap_text=True, vertical="center")
        for ci in range(1, 8):
            c = ws3.cell(rr, ci)
            c.font = FONT_BODY_BOLD if ci <= 3 else FONT_BODY
            c.border = BORDER_THIN

    r_115, r_125, r_208, r_228, r_114, r_126 = [r_sc_ini + i for i in range(6)]

    # Sección 3: Confirmación matemática de la superposición
    r_s3 = r_126 + 2
    ws3.cell(r_s3, 1, "3. DICTAMEN DE SUPERPOSICIÓN: CONFIRMACIÓN MEDIANTE INTEGRACIÓN DEL REGISTRO").font = FONT_SEC_TITLE
    r_h33 = r_s3 + 1
    for ci, h in enumerate(["Concepto de Integración", "Fórmula / Relación", "Importe ($)", "Interpretación Técnica"], 1):
        ws3.cell(r_h33, ci, h)
    ws3.merge_cells(start_row=r_h33, start_column=4, end_row=r_h33, end_column=7)
    _estilizar_hdr(ws3, r_h33, 1, 7, 24)

    r_inv_real = r_h33 + 1
    f_inv_real = f"='1_Matriz_Calculo'!I{r1_mc}" if mc > 0 else "='1_Matriz_Calculo'!B9"
    f_rent_vp = f"='2_Descomposicion_Rentas_Res'!G{r2_mc}" if mc > 0 else "='1_Matriz_Calculo'!F11"
    f_sup = f"='1_Matriz_Calculo'!B12-(C{r_114}+C{r_126})"

    diag_rows = [
        ("Inversión Neta Pendiente Real (NIF D-5)", "VP Rentas + VP Residual", f_inv_real, "Saldo real pendiente de recuperar según Matriz Integrada.", FILL_OK, FONT_OK),
        ("   (+) Componente Rentas a Valor Presente", "Saldo Fin Rentas Puras", f_rent_vp, "Capital de rentas pendiente de recuperar.", None, FONT_BODY),
        ("   (+) Componente Residual a Valor Presente", "114-01 + 126-00", f"=C{r_114}+C{r_126}", "VP acumulado del residual al corte.", None, FONT_BODY),
        ("Subtotal Contable Registrado en Sistema", "(115+125) - (208+228) + (114-01+126)", f"=(C{r_115}+C{r_125})-(C{r_208}+C{r_228})+(C{r_114}+C{r_126})", "Importe neto que arrojan las cuentas de balance tal como las registra el sistema.", FILL_HL, FONT_BODY_BOLD),
        ("DIFERENCIA (Subtotal Contable - Inv. Neta Real)", "Subtotal - Inversión Neta", f"=C{r_inv_real+3}-C{r_inv_real}", "SE CONFIRMA SUPERPOSICIÓN: subestima la inversión neta exactamente en el rendimiento pendiente del residual.", FILL_WARN, FONT_WARN),
        ("Rendimiento Pendiente del Residual (208/228 vs 114/126)", "Residual Nominal - VP Acumulado", f_sup, "Coincide al centavo con la diferencia anterior: se resta en 208+228 y además falta por acumular en 114-01/126.", FILL_WARN, FONT_WARN),
        ("Rendimiento Pendiente Exclusivo de Rentas", "Suma Interés Rentas Puras", f_int_rent_pend, "Si 208+228 solo incluyera rentas (o si 126/114-01 se llevara a nominal), la diferencia desaparece ($0.00).", FILL_OK, FONT_OK),
    ]
    for off, (nom, rel, form, interp, fill, fnt) in enumerate(diag_rows):
        rr = r_inv_real + off
        ws3.row_dimensions[rr].height = 24
        ws3.cell(rr, 1, nom)
        ws3.cell(rr, 2, rel)
        ws3.cell(rr, 3, form).number_format = FMT_CURRENCY
        ws3.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=7)
        ws3.cell(rr, 4, interp).alignment = Alignment(wrap_text=True, vertical="center")
        for ci in range(1, 8):
            c = ws3.cell(rr, ci)
            c.font = fnt
            c.border = BORDER_THIN
            if fill:
                c.fill = fill

    # =========================================================================
    # HOJA 4: 4_Fechas_NIF_y_Conclusion (Criterio Fechas, NIF D-5 y Confirmación)
    # =========================================================================
    ws4 = wb.create_sheet("4_Fechas_NIF_y_Conclusion")
    ws4.views.sheetView[0].showGridLines = True
    _insertar_logo(ws4, "A1")

    ws4.merge_cells("C1:G1")
    ws4["C1"] = empresa
    ws4["C1"].font = FONT_BRAND
    ws4.merge_cells("C2:G2")
    ws4["C2"] = f"CRITERIO DE FECHAS, FUNDAMENTO NIF D-5 Y CONCLUSIÓN AL CORTE — CONTRATO {id_c}"
    ws4["C2"].font = FONT_SUBTITLE
    ws4.merge_cells("C3:G3")
    ws4["C3"] = f"Corte al {fc.strftime('%d/%m/%Y')} | Alcance: política de registro y metodología de cálculo"
    ws4["C3"].font = FONT_META

    # Sección 1: Comparativa Periodo Anterior (mc_prev) vs Periodo al Corte (mc)
    ws4["A5"] = f"1. IMPACTO DEL CRITERIO DE FECHAS: PARCIALIDAD CONTRACTUAL (PERIODO {mc_prev}) vs. DEVENGO AL CORTE (PERIODO {mc})"
    ws4["A5"].font = FONT_SEC_TITLE
    hdr4_1 = ["Concepto", f"Periodo {mc_prev} (Parcialidad)", f"Periodo {mc} (Devengo al Corte)", "Variación ($)", "Explicación del Criterio"]
    for ci, h in enumerate(hdr4_1, 1):
        ws4.cell(6, ci, h)
    ws4.merge_cells("E6:G6")
    _estilizar_hdr(ws4, 6, 1, 7, 26)

    r1_prev = r_ini1 + max(1, mc_prev) - 1
    r2_prev = r_ini2 + max(1, mc_prev) - 1
    f_prev_cxc = f"='1_Matriz_Calculo'!J{r1_prev}" if mc_prev > 0 else "='1_Matriz_Calculo'!F12"
    f_cur_cxc = f"='1_Matriz_Calculo'!J{r1_mc}" if mc > 0 else "='1_Matriz_Calculo'!F12"
    f_prev_int = f"='1_Matriz_Calculo'!K{r1_prev}" if mc_prev > 0 else "='1_Matriz_Calculo'!F14"
    f_cur_int = f"='1_Matriz_Calculo'!K{r1_mc}" if mc > 0 else "='1_Matriz_Calculo'!F14"
    f_prev_res = f"='2_Descomposicion_Rentas_Res'!J{r2_prev}" if mc_prev > 0 else "='1_Matriz_Calculo'!F10"
    f_cur_res = f"='2_Descomposicion_Rentas_Res'!J{r2_mc}" if mc > 0 else "='1_Matriz_Calculo'!F10"
    f_prev_inv = f"='1_Matriz_Calculo'!I{r1_prev}" if mc_prev > 0 else "='1_Matriz_Calculo'!B9"
    f_cur_inv = f"='1_Matriz_Calculo'!I{r1_mc}" if mc > 0 else "='1_Matriz_Calculo'!B9"

    comp_fechas = [
        ("Rentas pendientes por cobrar (115+125)", f_prev_cxc, f_cur_cxc, "1 renta adicional devengada al cierre del mes de corte."),
        ("Intereses pendientes de devengar (208+228)", f_prev_int, f_cur_int, "Rendimiento financiero devengado en el mes de corte."),
        ("Valor residual a VP acumulado (114-01+126)", f_prev_res, f_cur_res, "Acrecentamiento mensual del valor presente del residual."),
        ("Inversión neta pendiente real (NIF D-5)", f_prev_inv, f_cur_inv, "Reducción neta de capital del periodo devengado al corte."),
    ]
    for off, (nom, fp_f, fc_f, exp) in enumerate(comp_fechas, start=7):
        ws4.row_dimensions[off].height = 22
        ws4.cell(off, 1, nom)
        ws4.cell(off, 2, fp_f).number_format = FMT_CURRENCY
        ws4.cell(off, 3, fc_f).number_format = FMT_CURRENCY
        ws4.cell(off, 4, f"=C{off}-B{off}").number_format = FMT_CURRENCY
        ws4.merge_cells(start_row=off, start_column=5, end_row=off, end_column=7)
        ws4.cell(off, 5, exp).alignment = Alignment(wrap_text=True, vertical="center")
        for ci in range(1, 8):
            c = ws4.cell(off, ci)
            c.font = FONT_BODY_BOLD if ci in (1, 3, 4) else FONT_BODY
            c.border = BORDER_THIN

    # Sección 2: Fundamento Normativo NIF
    ws4["A12"] = "2. FUNDAMENTO NORMATIVO EN NIF APLICABLE (EDICIÓN Y PÁRRAFOS)"
    ws4["A12"].font = FONT_SEC_TITLE
    hdr4_2 = ["Norma / Edición", "Párrafos", "Aplicación al Criterio de Inicio, Cierre del Devengo y Medición"]
    for ci, h in enumerate(hdr4_2, 1):
        ws4.cell(13, ci, h)
    ws4.merge_cells("C13:G13")
    _estilizar_hdr(ws4, 13, 1, 7, 22)

    nif_rows = [
        ("NIF D-5 Arrendamientos (CINIF, eds. 2019-2026)", "31.1, 44.1 y 44.2", "Inicio del devengo en la fecha de comienzo (puesta a disposición del activo subyacente). En esa fecha el arrendador reconoce la cuenta por cobrar por un importe igual a la inversión neta en el arrendamiento."),
        ("NIF D-5 Arrendamientos (CINIF, eds. 2019-2026)", "44.3.1", "Medición inicial de la inversión neta a la tasa implícita del arrendamiento (pagos por arrendamiento + valor residual descontados a VP). Costos directos iniciales se incluyen en la medición inicial para arrendadores no fabricantes."),
        ("NIF D-5 Arrendamientos (CINIF, eds. 2019-2026)", "44.4.1 y 44.4.3", "Medición posterior: los ingresos financieros se reconocen a lo largo del plazo reflejando una tasa de rendimiento periódica constante sobre la inversión financiera neta pendiente; los pagos reducen inversión bruta e intereses por devengar."),
        ("NIF A-1 Marco Conceptual (CINIF, eds. 2023-2026; antes NIF A-2)", "Cap. 20, párrs. 23.1 a 23.7", "Postulado de Devengación Contable: el rendimiento financiero y la amortización del mes calendario que concluye al cierre del mes de corte deben reconocerse en ese cierre, con independencia de que la exigibilidad de cobro o facturación venza el día 1 del mes siguiente."),
    ]
    for off, (norma, parr, texto) in enumerate(nif_rows, start=14):
        ws4.row_dimensions[off].height = 36
        ws4.cell(off, 1, norma).font = FONT_BODY_BOLD
        ws4.cell(off, 2, parr).alignment = Alignment(horizontal="center", vertical="center")
        ws4.cell(off, 2).font = FONT_BODY_BOLD
        ws4.merge_cells(start_row=off, start_column=3, end_row=off, end_column=7)
        ws4.cell(off, 3, texto).alignment = Alignment(wrap_text=True, vertical="center")
        ws4.cell(off, 3).font = FONT_BODY
        for ci in range(1, 8):
            ws4.cell(off, ci).border = BORDER_THIN

    # Sección 3: Puente de Confirmación Escrita al Corte
    ws4["A19"] = f"3. CONFIRMACIÓN NUMÉRICA Y PUENTE DE CONCILIACIÓN AL {fc.strftime('%d/%m/%Y')} (PERIODO {mc})"
    ws4["A19"].font = FONT_SEC_TITLE
    hdr4_3 = ["Elemento Confirmado", "Importe ($)", "Cálculo Puente / Trazabilidad"]
    for ci, h in enumerate(hdr4_3, 1):
        ws4.cell(20, ci, h)
    ws4.merge_cells("C20:G20")
    _estilizar_hdr(ws4, 20, 1, 7, 22)

    puente_rows = [
        ("A. Saldo Contractual Bruto (Rentas pendientes + Residual Nominal)", f"=('3_Integracion_Contable'!C{r_115}+'3_Integracion_Contable'!C{r_125})+'1_Matriz_Calculo'!B12", "115 + 125 + Valor Residual Pactado Nominal."),
        ("B. (-) Rendimiento Financiero Pendiente Total (Rentas + Residual)", f"=-('3_Integracion_Contable'!C{r_208}+'3_Integracion_Contable'!C{r_228})", "Suma de 208 + 228 del sistema (incluye rendimiento de rentas y del residual)."),
        ("   · Desglose: Rendimiento Pendiente de Rentas", f"=-'3_Integracion_Contable'!C{r_inv_real+6}", "Intereses futuros exclusivamente atribuibles a rentas puras."),
        ("   · Desglose: Rendimiento Pendiente del Residual", f"=-'3_Integracion_Contable'!C{r_inv_real+5}", "Residual Nominal - VP Acumulado del Residual al corte."),
        ("C. (=) Inversión Neta Pendiente de Recuperar (NIF D-5)", "=B21+B22", "Composición: VP Rentas Pendientes + VP Residual Acumulado."),
        ("   · Composición: Rentas Pendientes a Valor Presente", f"='3_Integracion_Contable'!C{r_inv_real+1}", "Saldo Fin de Rentas Puras al corte."),
        ("   · Composición: Valor Residual a Valor Presente Acumulado", f"='3_Integracion_Contable'!C{r_inv_real+2}", "Saldo en 114-01 + 126-00 al corte."),
        ("D. (-) Efecto Superposición del Residual (Duplicidad 208/228 vs 114/126)", f"=-'3_Integracion_Contable'!C{r_inv_real+5}", "Diferencia explicada: rendimiento pendiente del residual restado en 208/228 y ausente en 114-01/126 (VP)."),
        ("E. (=) Subtotal Contable Registrado [(115+125)-(208+228)+(114-01+126)]", "=B25+B28", "Conecta exactamente al centavo con el subtotal contable registrado en balanza/sistema."),
    ]
    for off, (lbl, form, traza) in enumerate(puente_rows, start=21):
        ws4.row_dimensions[off].height = 22
        ws4.cell(off, 1, lbl)
        ws4.cell(off, 2, form).number_format = FMT_CURRENCY
        ws4.merge_cells(start_row=off, start_column=3, end_row=off, end_column=7)
        ws4.cell(off, 3, traza).alignment = Alignment(wrap_text=True, vertical="center")
        es_tot = off in (21, 25, 29)
        es_warn = off == 28
        for ci in range(1, 8):
            c = ws4.cell(off, ci)
            c.border = BORDER_TOT if es_tot else BORDER_THIN
            if es_warn:
                c.fill = FILL_WARN
                c.font = FONT_WARN
            elif es_tot:
                c.fill = FILL_TOT if off != 25 else FILL_OK
                c.font = FONT_OK if off == 25 else FONT_TOT
            else:
                c.font = FONT_BODY

    # Ajuste de anchos de columna para las 4 hojas
    widths = {
        ws1: {1: 28, 2: 18, 3: 18, 4: 16, 5: 30, 6: 18, 7: 18, 8: 18, 9: 18, 10: 20, 11: 20},
        ws2: {1: 10, 2: 13, 3: 17, 4: 15, 5: 15, 6: 15, 7: 17, 8: 18, 9: 17, 10: 18, 11: 17, 12: 17, 13: 22},
        ws3: {1: 18, 2: 34, 3: 18, 4: 18, 5: 22, 6: 22, 7: 22},
        ws4: {1: 36, 2: 20, 3: 22, 4: 18, 5: 22, 6: 22, 7: 22},
    }
    for ws_i, w_map in widths.items():
        for col_i, w_val in w_map.items():
            ws_i.column_dimensions[get_column_letter(col_i)].width = w_val

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def generar_nota_escrita_nif(calc: dict[str, Any], empresa: str = "LEASY ARRENDAMIENTOS S.A. DE C.V.") -> str:
    """Genera la confirmación técnica por escrito lista para entregar a auditoría."""
    sc = calc["snap_corte"]
    sp = calc["snap_prev"]
    fc_s = calc["fecha_corte"].strftime("%d/%m/%Y")
    fa_s = calc["fecha_alta"].strftime("%d/%m/%Y")
    id_c = calc["id_contrato"]
    mc = calc["mc"]
    mc_prev = calc["mc_prev"]
    dif_periodo_inv = round(sc["inv_neta_pend"] - sp["inv_neta_pend"], 2)

    return f"""# RESPUESTA TÉCNICA — POLÍTICA DE REGISTRO Y METODOLOGÍA DE CÁLCULO (NIF D-5)

**Entidad:** {empresa}
**Contrato:** {id_c} — {calc['cliente']}
**Fecha de alta / comienzo:** {fa_s} | **Plazo:** {calc['plazo']} meses (mensual)
**Fecha de corte:** {fc_s} (Periodo lineal de devengo: {mc}; Parcialidad contractual del mes: {mc_prev})

---

## 1. Matriz de cálculo financiero y tratamiento de conceptos

- **Valor del bien (sin IVA):** ${calc['valor_bien']:,.2f}
- **Anticipo / pago inicial:** ${calc['anticipo']:,.2f}
- **Inversión neta inicial:** ${calc['inv_neta_ini']:,.2f}
- **Renta mensual (sin IVA):** ${calc['renta']:,.2f} × {calc['plazo']} meses = ${calc['renta'] * calc['plazo']:,.2f}
- **Valor residual pactado (nominal):** ${calc['residual']:,.2f} (Valor presente inicial: ${calc['vp_residual_ini']:,.2f})
- **Tasa implícita mensual:** {calc['tasa_mensual'] * 100:.6f}% | **Tasa anual nominal:** {calc['tasa_anual_nom'] * 100:.2f}% | **TIR anual efectiva:** {calc['tir_anual_efec'] * 100:.2f}%
- **Comisión de apertura (${calc['comision']:,.2f}):** Se difiere en pasivo y se amortiza en línea recta durante el plazo hacia la cuenta `420-01`. No se descuenta de la inversión neta ni modifica la tasa implícita del contrato.
- **Costos directos iniciales (${calc['costos_directos']:,.2f}):** Conforme a NIF D-5 párrafo 44.3.1, en arrendadores no fabricantes/distribuidores los costos directos iniciales deben incluirse en la medición inicial de la inversión neta. En el modelo operativo actual no existen costos directos capitalizados en la tabla de amortización.

---

## 2. Integración contable y dictamen sobre la superposición del residual

### Determinación de saldos al {fc_s} (Periodo {mc})
- **115-00 (CP) y 125-00 (LP) — Rentas por cobrar:** `${sc['cxc_cp']:,.2f}` (CP) + `${sc['cxc_lp']:,.2f}` (LP) = **`${sc['cxc_tot']:,.2f}`**, determinadas a valor nominal sin descontar (`Renta × meses restantes`, segregando los próximos 12 meses en CP y el excedente en LP).
- **208-00 (CP) y 228-00 (LP) — Intereses pendientes de devengar:** `${sc['int_cp']:,.2f}` (CP) + `${sc['int_lp']:,.2f}` (LP) = **`${sc['int_tot_sis']:,.2f}`**. **Se precisa que SÍ incluyen el rendimiento financiero atribuible al valor residual**, dado que la tabla integrada calcula el interés sobre el saldo total de la inversión neta (rentas + residual).
- **114-01 (CP) y 126-00 (LP) — Valor residual:** `${sc['res_cp']:,.2f}` (CP) + `${sc['res_lp']:,.2f}` (LP) = **`${sc['saldo_res_vp']:,.2f}`**. Su base de valuación es **Valor Presente acumulado** (inicia en `${calc['vp_residual_ini']:,.2f}` y mensualmente reconoce su rendimiento cargando a `126-00`/`114-01` con abono a `400-01-04` hasta alcanzar `${calc['residual']:,.2f}` al vencimiento).

### Dictamen sobre la superposición identificada
**SE CONFIRMA LA SUPERPOSICIÓN.**
1. En la póliza de alta del sistema (`pol_inicial`), `208+228` registra el rendimiento financiero total del contrato (que incluye `${calc['rendimiento_res_tot']:,.2f}` del residual), mientras que `126-00` se carga a valor presente (`${calc['vp_residual_ini']:,.2f}`), generando un cargo de cuadre en `Pérdida/Ajuste de Cesión` por exactamente `${calc['rendimiento_res_tot']:,.2f}`.
2. Al corte del {fc_s}, el rendimiento financiero pendiente del residual asciende a **`${sc['superposicion_res']:,.2f}`** (`${calc['residual']:,.2f} - ${sc['saldo_res_vp']:,.2f}`). Dicho importe se resta simultáneamente en `208+228` y falta por acumular en `114-01+126`, por lo que el subtotal contable registrado subestima la inversión neta real en exactamente **`-${sc['superposicion_res']:,.2f}`**.
3. Para eliminar la superposición bajo NIF D-5 existen dos alternativas equivalentes: (a) registrar `126/114-01` a valor nominal (`${calc['residual']:,.2f}`) manteniendo en `208/228` el rendimiento total, o (b) mantener `126/114-01` a valor presente acumulado (`${sc['saldo_res_vp']:,.2f}`) y limitar `208/228` exclusivamente al rendimiento pendiente de rentas (`${sc['int_rent_pend']:,.2f}`).

---

## 3. Criterio de fechas, fundamento NIF y confirmación al corte

### Criterio de inicio y cierre del devengo
En el sistema, el periodo `1` de devengo corresponde al mes calendario de la fecha de alta (`{fa_s}`), calculando el periodo al corte como `mc = (año_corte - año_alta)*12 + (mes_corte - mes_alta) + 1 = {mc}`. Cuando el calendario contractual fija el vencimiento de cobro al día 1 del mes siguiente, al cierre del `{fc_s}` han transcurrido **{mc} meses completos de devengo**, aunque la parcialidad {mc} sea exigible de cobro el día 1 del mes posterior (y la parcialidad {mc_prev} haya vencido el día 1 del mes de corte).

- **Fundamento normativo:**
  - **NIF D-5 *Arrendamientos*** (CINIF, ediciones 2019–2026): párrafos **31.1** (fecha de comienzo = puesta a disposición del activo), **44.1 y 44.2** (reconocimiento inicial de la inversión neta), **44.3.1** (medición a tasa implícita e inclusión de costos directos iniciales), y **44.4.1 / 44.4.3** (devengo periódico constante sobre la inversión neta pendiente).
  - **NIF A-1 *Marco Conceptual*** (CINIF, ediciones 2023–2026; antes NIF A-2), Capítulo 20 **Devengación Contable**, párrafos **23.1 a 23.7**: el devengo del mes calendario debe reconocerse al cierre de dicho periodo con independencia de la fecha de cobro o facturación.

### Confirmación escrita al {fc_s} (Periodo {mc})
1. **Inversión neta pendiente de recuperar al {fc_s}:** **`${sc['inv_neta_pend']:,.2f}`**
2. **Composición entre rentas y residual:**
   - Rentas pendientes a valor presente: **`${sc['saldo_rentas_vp']:,.2f}`**
   - Valor residual a valor presente acumulado: **`${sc['saldo_res_vp']:,.2f}`**
   - Suma verificada: **`${sc['saldo_rentas_vp'] + sc['saldo_res_vp']:,.2f}`**
3. **Rendimiento financiero pendiente de devengar:** **`${sc['int_tot_sis']:,.2f}`**
   - Atribuible a rentas puras: `${sc['int_rent_pend']:,.2f}`
   - Atribuible al valor residual: `${sc['int_res_pend']:,.2f}`
4. **Cálculo puente (Saldo Contractual Bruto -> Inversión Neta -> Subtotal Contable):**
   - Saldo contractual bruto (`115+125` `${sc['cxc_tot']:,.2f}` + Residual nominal `${calc['residual']:,.2f}`): **`${sc['saldo_contractual_bruto']:,.2f}`**
   - `(-)` Rendimiento financiero pendiente total (`208+228`): **`-${sc['int_tot_sis']:,.2f}`**
   - `(=)` **Inversión neta pendiente real (NIF D-5):** **`${sc['inv_neta_pend']:,.2f}`**
   - `(-)` Efecto de superposición del residual (rendimiento pendiente del residual): **`-${sc['superposicion_res']:,.2f}`**
   - `(=)` **Subtotal contable registrado `[(115+125) - (208+228) + (114-01+126)]`:** **`${sc['subtotal_contable_sis']:,.2f}`**
5. **Diferencias identificadas y cuantificadas:**
   - **Superposición del rendimiento del residual:** **`-${sc['superposicion_res']:,.2f}`** en balance (y cargo inicial a `Pérdida de Cesión` de `${calc['rendimiento_res_tot']:,.2f}` en la póliza de alta).
   - **Desfase de 1 periodo entre parcialidad contractual ({mc_prev}) y devengo lineal ({mc}):** variación de **`${dif_periodo_inv:,.2f}`** en inversión neta (`${sp['inv_neta_pend']:,.2f}` en periodo {mc_prev} vs `${sc['inv_neta_pend']:,.2f}` en periodo {mc}), derivada de reconocer el devengo completo al cierre de mes conforme a NIF A-1 / NIF D-5.
"""


def render_dictamen_contrato_nif(db_path: str | None = None):
    """Interfaz Streamlit para generar el Dictamen Técnico NIF D-5 de cualquier contrato."""
    import streamlit as st

    if not db_path:
        db_path = st.session_state.get("_active_db_path") or os.path.join(_BASE_DIR, "leasing.db")

    st.title("Dictamen Técnico de Contrato y Matriz NIF D-5")
    st.caption(
        "Genera la matriz de cálculo en Excel con fórmulas vivas, la integración de póliza de alta y saldos al corte "
        "(115/125, 208/228, 114-01/126), el diagnóstico de superposición del residual y la confirmación escrita NIF D-5."
    )

    df_con = cargar_contratos_disponibles(db_path)
    if df_con.empty:
        st.warning("No se encontraron contratos en la base de datos activa.")
        return

    opciones = [
        f"{r['ID_Contrato']} — {r['Cliente']} (Alta: {r['Fecha_Alta']} | Plazo: {r['Plazo']}m)"
        for _, r in df_con.iterrows()
    ]
    c1, c2, c3 = st.columns([3, 1.3, 1.2])
    sel_idx = c1.selectbox("Contrato a dictaminar", range(len(opciones)), format_func=lambda i: opciones[i])
    fecha_corte = c2.date_input("Fecha de corte", value=datetime.date(2026, 9, 30))
    desfase = c3.number_input("Desfase calendario pago (meses)", min_value=0, max_value=2, value=1, step=1)

    c4, c5 = st.columns([1.5, 2.5])
    costos_dir = c4.number_input("Costos directos iniciales ($)", min_value=0.0, value=0.0, step=100.0)
    empresa = c5.text_input("Razón social en encabezado", value="LEASY ARRENDAMIENTOS S.A. DE C.V.")

    con_dict = df_con.iloc[sel_idx].to_dict()
    calc = calcular_dictamen_contrato(
        con_dict,
        fecha_corte=fecha_corte,
        costos_directos=costos_dir,
        desfase_calendario_meses=int(desfase),
        db_path=db_path,
    )
    sc = calc["snap_corte"]

    st.divider()
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Inversión Neta Pendiente (NIF D-5)", f"${sc['inv_neta_pend']:,.2f}", f"Periodo {calc['mc']} / {calc['plazo']}")
    k2.metric("Subtotal Contable Sistema", f"${sc['subtotal_contable_sis']:,.2f}")
    k3.metric("Superposición Residual (Dif.)", f"${sc['dif_subtotal_vs_inv']:,.2f}")
    k4.metric("Rendimiento Pendiente Total", f"${sc['int_tot_sis']:,.2f}")

    if abs(sc["superposicion_res"]) > 0.01:
        st.error(
            f"SE CONFIRMA SUPERPOSICIÓN DE ${sc['superposicion_res']:,.2f}: "
            f"208+228 (${sc['int_tot_sis']:,.2f}) incluye el rendimiento pendiente del residual (${sc['int_res_pend']:,.2f}), "
            f"mientras 114-01+126 (${sc['saldo_res_vp']:,.2f}) está valuado a valor presente y no a valor nominal (${calc['residual']:,.2f})."
        )
    else:
        st.success("Sin superposición pendiente del residual al corte.")

    excel_buf = generar_excel_dictamen_nif(calc, empresa=empresa)
    nota_md = generar_nota_escrita_nif(calc, empresa=empresa)

    d1, d2 = st.columns(2)
    fname_base = f"Dictamen_NIF_D5_{calc['id_contrato']}_{fecha_corte.strftime('%Y%m%d')}"
    d1.download_button(
        "Descargar Matriz y Dictamen en Excel (Fórmulas Vivas)",
        data=excel_buf.getvalue(),
        file_name=f"{fname_base}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )
    d2.download_button(
        "Descargar Respuesta Escrita NIF D-5 (.md)",
        data=nota_md.encode("utf-8"),
        file_name=f"{fname_base}.md",
        mime="text/markdown",
        width="stretch",
    )

    t1, t2, t3 = st.tabs(["Confirmación Escrita", "Puente e Integración", "Matriz Integrada"])
    with t1:
        st.markdown(nota_md)
    with t2:
        df_puente = pd.DataFrame([
            {"Concepto": "Saldo Contractual Bruto (115+125 + Residual Nominal)", "Importe ($)": sc["saldo_contractual_bruto"]},
            {"Concepto": "(-) Rendimiento Financiero Pendiente Total (208+228)", "Importe ($)": -sc["int_tot_sis"]},
            {"Concepto": "(=) Inversión Neta Pendiente Real (NIF D-5)", "Importe ($)": sc["inv_neta_pend"]},
            {"Concepto": "   · Componente Rentas a VP", "Importe ($)": sc["saldo_rentas_vp"]},
            {"Concepto": "   · Componente Residual a VP Acumulado (114-01+126)", "Importe ($)": sc["saldo_res_vp"]},
            {"Concepto": "(-) Superposición del Residual (Residual Nominal - VP Acumulado)", "Importe ($)": -sc["superposicion_res"]},
            {"Concepto": "(=) Subtotal Contable Registrado [(115+125)-(208+228)+(114-01+126)]", "Importe ($)": sc["subtotal_contable_sis"]},
        ])
        st.dataframe(df_puente, hide_index=True, width="stretch")
    with t3:
        st.dataframe(calc["dfa"], hide_index=True, width="stretch")
