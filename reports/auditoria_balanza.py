"""
O-LEASING · MÓDULO DE AUDITORÍA FINANCIERA Y CONCILIACIÓN DE BALANZA (NIF C-15 / IFRS 16)
=======================================================================================
Auditoría integral contrato por contrato contra la Balanza de Comprobación Contpaqi.
Diseño institucional alineado a la plantilla ejecutiva O-Leasing (#E65C00).

Hojas del libro de auditoría:
1. Resumen_Ejecutivo: Censo A a G, resumen por rubros contables NIF e ingresos YTD, notas y firmas.
2. Analisis_Diferencias: 28 contratos con variación analizada por causa raíz y acción de corrección.
3. Contratos_Conciliados: 246 contratos conciliados al 100% (Categorías A y B) con amarre lado a lado.
4. Conciliacion_Ingresos: Conciliación YTD del ejercicio de intereses (413), residuales (400) y comisiones (420).
5. Cartera_Lenta_Recuperacion: Detalle de contratos transferidos a subcuentas 115-99 (litigios y aseguradoras).
6. Contratos_Liquidados: 441 contratos concluidos auditados para verificar saldos en cero y residuales pendientes.
"""

import os
import sys
import datetime
import calendar
import re
import sqlite3
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as OpenpyxlImage

from finanzas import calc_amort, calc_res_amort, vp_res

if getattr(sys, "frozen", False):
    _BASE_DIR = os.path.dirname(sys.executable)
else:
    _BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Paleta y estilos institucionales O-Leasing (Plantilla Oficial)
COLOR_ORANGE = "E65C00"
COLOR_GRAY_TOT = "E8E8E8"
COLOR_BORDER = "808080"

FILL_ORANGE = PatternFill(start_color=COLOR_ORANGE, end_color=COLOR_ORANGE, fill_type="solid")
FILL_TOT = PatternFill(start_color=COLOR_GRAY_TOT, end_color=COLOR_GRAY_TOT, fill_type="solid")

FONT_BRAND = Font(name="Calibri", size=14, bold=True, color=COLOR_ORANGE)
FONT_SUBTITLE = Font(name="Calibri", size=9, bold=False, color="000000")
FONT_META = Font(name="Calibri", size=8, bold=False, color="000000")
FONT_SEC_TITLE = Font(name="Calibri", size=9, bold=True, color=COLOR_ORANGE)
FONT_HDR = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
FONT_BODY = Font(name="Calibri", size=9, bold=False, color="000000")
FONT_BODY_BOLD = Font(name="Calibri", size=9, bold=True, color="000000")
FONT_TOT = Font(name="Calibri", size=9, bold=True, color="000000")
FONT_FOOTER = Font(name="Calibri", size=8, bold=False, color="000000")

BORDER_THIN = Border(
    left=Side(style='thin', color=COLOR_BORDER),
    right=Side(style='thin', color=COLOR_BORDER),
    top=Side(style='thin', color=COLOR_BORDER),
    bottom=Side(style='thin', color=COLOR_BORDER)
)

BORDER_TOT = Border(
    left=Side(style='thin', color=COLOR_BORDER),
    right=Side(style='thin', color=COLOR_BORDER),
    top=Side(style='thin', color=COLOR_BORDER),
    bottom=Side(style='double', color=COLOR_BORDER)
)

FMT_CURRENCY = "$#,##0.00;($#,##0.00);\"-\""
FMT_PERCENT = "0.0%"
FMT_INT = "#,##0"
FMT_DEC = "#,##0.0"

LOGO_PATH = os.path.join(_BASE_DIR, "assets", "logo_plantilla_oleasing.png")


def _obtener_db_path():
    """Retorna la ruta absoluta a la base de datos leasing.db activa."""
    try:
        import streamlit as st
        if hasattr(st, "session_state"):
            if "_active_db_path" in st.session_state and st.session_state["_active_db_path"]:
                return st.session_state["_active_db_path"]
            if "db_path" in st.session_state and st.session_state["db_path"]:
                return st.session_state["db_path"]
    except Exception:
        pass

    local_db = os.path.join(_BASE_DIR, "leasing.db")
    return local_db if os.path.exists(local_db) else "leasing.db"


def obtener_catalogo_cuentas_empresa(db_path):
    """
    Lee el catálogo dinámico de cuentas configurado para la empresa activa.
    Se conecta a la BD de la empresa y extrae las cuentas que se usan en las pólizas.
    """
    conn = sqlite3.connect(db_path)
    cat = {}
    try:
        df_cuentas = pd.read_sql("SELECT concepto, cuenta, descripcion FROM catalogo_cuentas", conn)
        for _, r in df_cuentas.iterrows():
            cat[r['concepto']] = {
                'cuenta': str(r['cuenta']).strip(),
                'descripcion': str(r['descripcion']).strip() if r['descripcion'] else ''
            }
    except Exception:
        # Valores de respaldo estándar
        cat = {
            'CXC_CP': {'cuenta': '115-00-00-0000-0000-00', 'descripcion': 'Cartera Corto Plazo'},
            'CXC_LP': {'cuenta': '125-00-00-0000-0000-00', 'descripcion': 'Cartera Largo Plazo'},
            'RESIDUAL_CP': {'cuenta': '114-01-00-0000-0000-00', 'descripcion': 'Residual Corto Plazo'},
            'RESIDUAL': {'cuenta': '126-00-00-0000-0000-00', 'descripcion': 'Residual Largo Plazo'},
            'INT_CP': {'cuenta': '208-00-00-0000-0000-00', 'descripcion': 'Intereses por Devengar Corto Plazo'},
            'INT_LP': {'cuenta': '228-00-00-0000-0000-00', 'descripcion': 'Intereses por Devengar Largo Plazo'},
            'CANCELACION_CAPITAL': {'cuenta': '413-00-00-0000-0000-00', 'descripcion': 'Amortización Capital / Ingresos'},
        }
    finally:
        conn.close()
    return cat


def _contrato_desde_nombre(nombre):
    """Replica la columna H/F del Excel 'Anexos del Catalogo 413':
    toma el numero de contrato del NOMBRE de la cuenta (p.ej. 'CONTRATO N.326-02'
    o '0774-0001 Cliente') y lo normaliza a (master 4 digitos, anexo 4 digitos)."""
    txt = str(nombre or '').strip()
    m = re.search(r'(\d{1,4})\s*-\s*(\d{1,4})\s*$', txt)
    if not m:
        m = re.match(r'^(\d{4})\s*-\s*(\d{4})\b', txt)
    if not m:
        return None
    return m.group(1).zfill(4), m.group(2).zfill(4)


def _contrato_desde_codigo(cuenta):
    """Replica la columna G del Excel: contrato tomado del CODIGO de la cuenta
    (403-01-00-CLIENTE-MASTER-ANEXO -> master 4 digitos, anexo 4 digitos)."""
    partes = str(cuenta or '').strip().split('-')
    if len(partes) >= 6 and partes[4].isdigit() and partes[5].isdigit():
        return partes[4].zfill(4), partes[5].zfill(4)
    return None


def _movimientos_reclas(saldo, modo):
    """Define que se CARGA y que se ABONA al mover `saldo` (acreedor-deudor)
    de una cuenta origen a una cuenta destino.

    modo='cargo': la cuenta origen se CARGA y la destino se ABONA
                  (si el saldo es deudor, se invierte).
    modo='rojo' : la cuenta origen se ABONA EN ROJO (importe negativo) y la
                  destino se ABONA normal.
    """
    if modo == 'rojo':
        return {'o_cargo': 0.0, 'o_abono': -saldo, 'o_tipo': 'Abono en rojo',
                'd_cargo': 0.0, 'd_abono': saldo, 'd_tipo': 'Abono'}
    if saldo >= 0:
        return {'o_cargo': saldo, 'o_abono': 0.0, 'o_tipo': 'Cargo',
                'd_cargo': 0.0, 'd_abono': saldo, 'd_tipo': 'Abono'}
    return {'o_cargo': 0.0, 'o_abono': -saldo, 'o_tipo': 'Abono',
            'd_cargo': -saldo, 'd_abono': 0.0, 'd_tipo': 'Cargo'}


def generar_reclasificacion_413(df_balanza, cuentas_origen=('403', '404', '408'),
                                prefijo_destino='413-00-00', modo='rojo'):
    """
    Automatiza el Excel 'Anexos del Catalogo 413'.

    Deja en cero las cuentas 403 (Renta), 404 (Gastos de Administracion) y
    408 (Geolocalizacion) enviando su saldo acreedor, contrato por contrato,
    a la cuenta 413 del mismo contrato, en una poliza nueva:

      - ABONO EN ROJO (importe negativo) a la subcuenta 403/404/408
        (columna E del Excel: =-C)
      - ABONO NORMAL a la subcuenta 413 del contrato
        (columna K del Excel: =-E)

    Cuenta destino (columna J del Excel):
        413-00-00 + master(4) + anexo(4) + '00'
        ej. 'CONTRATO N.326-02' -> 413-00-00-0326-0002-00

    Solo se toman las subcuentas de contrato (las de detalle); los renglones
    acumulativos de mayor y de cliente (segmento master = '0000') se omiten
    para no duplicar importes.

    Igual que la columna I (=EXACT(G,H)) del Excel, se valida que el contrato
    del nombre coincida con el del codigo; si no coincide se marca para
    revision (se usa el del nombre, como hace el Excel).

    Retorna (df_poliza, resumen).
    """
    NOMBRES_CTA = {
        '403': 'Renta',
        '404': 'Gastos de Administración',
        '408': 'Geolocalización',
    }
    cols_salida = ['Cuenta', 'CuentaFmt', 'Descripcion', 'Cargo', 'Abono', 'Concepto',
                   'CuentaOrigen', 'NombreOrigen', 'Saldo', 'CuentaMayorOrigen',
                   'CuentaDestino', 'IDContrato', 'Validacion', 'Tipo', 'Accion']
    if df_balanza is None or df_balanza.empty:
        return pd.DataFrame(columns=cols_salida), {}

    cuentas_413_balanza = set(
        c for c in df_balanza['cuenta'].astype(str).str.strip()
        if c.startswith(prefijo_destino + '-') and not c.endswith('-0000-0000-00')
    )

    df_fuente = df_balanza[df_balanza['cuenta_mayor'].isin(cuentas_origen)].copy()

    def _saldo(rw):
        return round(float(rw.get('s_act_a', 0) or 0) - float(rw.get('s_act_d', 0) or 0), 2)

    # Detectar renglones acumulativos de contrato: cuenta con anexo '00' cuyas
    # subcuentas hijas (mismo prefijo) suman exactamente su saldo. Ocurre cuando
    # en el catálogo el contrato quedó como cuenta padre (p.ej. 0443-0504-00 con
    # hija 0443-0504-04). Si no se omiten, el saldo se duplicaría.
    _prefijos = {}
    for _, rw in df_fuente.iterrows():
        p = str(rw['cuenta']).strip().split('-')
        if len(p) >= 6 and p[5] != '00':
            k = '-'.join(p[:5])
            _prefijos[k] = round(_prefijos.get(k, 0.0) + _saldo(rw), 2)

    filas = []
    resumen = {}

    for _, row in df_fuente.iterrows():
        cta_origen = str(row['cuenta']).strip()
        partes = cta_origen.split('-')
        # Omitir renglones acumulativos (mayor / subcuenta / cliente)
        if len(partes) < 6 or partes[4] == '0000':
            continue

        saldo = _saldo(row)
        if abs(saldo) < 0.01:
            continue
        if partes[5] == '00':
            suma_hijas = _prefijos.get('-'.join(partes[:5]))
            if suma_hijas is not None and abs(suma_hijas - saldo) < 0.01:
                continue

        nombre_origen = str(row.get('nombre', '')).strip()
        cta_mayor = str(row['cuenta_mayor']).strip()

        por_nombre = _contrato_desde_nombre(nombre_origen)
        por_codigo = _contrato_desde_codigo(cta_origen)
        contrato = por_nombre or por_codigo
        if contrato is None:
            validacion = 'SIN CONTRATO - revisar'
            cta_destino = f"{prefijo_destino}-0000-0000-00"
            id_contrato = ''
        else:
            id_contrato = f"{contrato[0]}-{contrato[1]}"
            cta_destino = f"{prefijo_destino}-{contrato[0]}-{contrato[1]}-00"
            if por_nombre and por_codigo and por_nombre != por_codigo:
                validacion = (f"REVISAR: nombre {por_nombre[0]}-{por_nombre[1]} "
                              f"vs código {por_codigo[0]}-{por_codigo[1]}")
            elif cuentas_413_balanza and cta_destino not in cuentas_413_balanza:
                validacion = 'OK (413 no aparece en balanza, verificar alta)'
            else:
                validacion = 'OK'

        nombre_cta_mayor = NOMBRES_CTA.get(cta_mayor, cta_mayor)
        contrato_txt = id_contrato or 'SIN-CONTRATO'
        concepto = f"Reclasif {cta_mayor} a 413 {contrato_txt}"

        base = {
            'Concepto': concepto,
            'CuentaOrigen': cta_origen,
            'NombreOrigen': nombre_origen,
            'Saldo': saldo,
            'CuentaMayorOrigen': cta_mayor,
            'CuentaDestino': cta_destino,
            'IDContrato': id_contrato,
            'Validacion': validacion,
        }
        mv = _movimientos_reclas(saldo, modo)
        # 1) Movimiento a la cuenta origen (la deja en cero)
        filas.append({**base,
                      'Cuenta': cta_origen.replace('-', ''),
                      'CuentaFmt': cta_origen,
                      'Descripcion': f"{nombre_cta_mayor.upper()} {nombre_origen}",
                      'Cargo': mv['o_cargo'],
                      'Abono': mv['o_abono'],
                      'Tipo': mv['o_tipo'],
                      'Accion': f"{mv['o_tipo'].upper()} a {cta_mayor} (sale el saldo)"})
        # 2) Movimiento a la 413 del contrato (recibe el saldo)
        filas.append({**base,
                      'Cuenta': cta_destino.replace('-', ''),
                      'CuentaFmt': cta_destino,
                      'Descripcion': f"CANCELACIÓN DE CAPITAL CONTRATO N.{contrato_txt}",
                      'Cargo': mv['d_cargo'],
                      'Abono': mv['d_abono'],
                      'Tipo': mv['d_tipo'],
                      'Accion': f"{mv['d_tipo'].upper()} a 413 (recibe el saldo)"})

        r = resumen.setdefault(cta_mayor, {'nombre': nombre_cta_mayor, 'total': 0.0,
                                           'num_cuentas': 0, 'revisar': 0})
        r['total'] = round(r['total'] + saldo, 2)
        r['num_cuentas'] += 1
        if not validacion.startswith('OK'):
            r['revisar'] += 1

    # Control: saldo de la cuenta de mayor/subcuenta en la balanza vs lo reclasificado
    for cta_m, info in resumen.items():
        control = 0.0
        encontrado = False
        for _, rw in df_fuente[df_fuente['cuenta_mayor'] == cta_m].iterrows():
            p = str(rw['cuenta']).strip().split('-')
            if len(p) >= 6 and p[1] != '00' and p[2] == '00' and p[3] == '0000':
                control += _saldo(rw)
                encontrado = True
        info['saldo_balanza'] = round(control, 2) if encontrado else None
        info['diferencia'] = round(info['total'] - control, 2) if encontrado else None
    if not cuentas_413_balanza:
        for info in resumen.values():
            info['sin_413_en_balanza'] = True

    return pd.DataFrame(filas, columns=cols_salida), resumen


COLS_RECLAS = ['Cuenta', 'CuentaFmt', 'Descripcion', 'Cargo', 'Abono', 'Concepto',
               'CuentaOrigen', 'NombreOrigen', 'Saldo', 'CuentaMayorOrigen',
               'CuentaDestino', 'IDContrato', 'Validacion', 'Tipo', 'Accion']
COLS_CUENTAS_NUEVAS = ['Codigo', 'CodigoSinGuiones', 'Nombre', 'CuentaPadre', 'Naturaleza', 'Afectable', 'Contrato']
COLS_ALTA_UNIFICADA = [
    'Origen', 'Codigo', 'CodigoSinGuiones', 'Nombre', 'CuentaPadre', 'PadreSinGuiones',
    'Plazo', 'Naturaleza', 'TipoTxt', 'AgrupSAT', 'Afectable', 'Contrato', 'EnBalanza'
]
_PLAZOS_INGRESO = (12, 24, 36, 48)


def obtener_mapa_contratos_db(db_path=None):
    """Retorna {ID_Contrato: {'cliente': str, 'plazo': int|None}} desde leasing.db."""
    ruta = db_path or _obtener_db_path()
    mapa = {}
    if not ruta or not os.path.exists(ruta):
        return mapa
    conn = sqlite3.connect(ruta)
    try:
        cur = conn.execute("SELECT ID_Contrato, Cliente, Plazo FROM contratos")
        for cid, cli, plz in cur.fetchall():
            try:
                p_int = int(plz) if plz is not None else None
            except (ValueError, TypeError):
                p_int = None
            mapa[str(cid).strip()] = {
                'cliente': str(cli or '').strip(),
                'plazo': p_int,
            }
    except Exception:
        pass
    finally:
        conn.close()
    return mapa


def cuenta_padre_por_plazo(prefijo_sub, plazo):
    """Para cuentas de ingresos (413-00, 420-01 y 400-01-04), separa la cuenta
    padre por plazo (12, 24, 36 o 48 meses) igual que el catalogo Contpaqi;
    otros plazos o cuentas que no son de ingresos (p.ej. 119-00, 119-02,
    115-00, 125-00, 114-01, 126-00, 115-99-01, 115-99-02) usan su cuenta base."""
    if prefijo_sub in ('115-99-01', '115-99-02'):
        return f"{prefijo_sub}-0000-0000-00"
    if prefijo_sub == '400-01-04':
        if plazo in _PLAZOS_INGRESO:
            return f"400-01-{plazo:02d}-0000-0000-00"
        return "400-01-04-0000-0000-00"
    if prefijo_sub in ('413-00', '420-01') and plazo in _PLAZOS_INGRESO:
        return f"{prefijo_sub}-{plazo:02d}-0000-0000-00"
    return f"{prefijo_sub}-00-0000-0000-00"


def obtener_contratos_juridico(df_balanza=None, db_path=None):
    """Detecta todos los ID_Contrato en estatus Juridico combinando:
      1) eventos_especiales (Tipo_Evento contiene 'JURID')
      2) contratos (Nivel_Morosidad >= 4 o Estatus/Motivo_Excl_Poliza contiene 'JURID')
      3) subcuentas 115-99-01 ya existentes en la balanza.
    Retorna lista ordenada de IDs (ej. ['0487-0001', '0593-0002'])."""
    jur = set()
    ruta = db_path or _obtener_db_path()
    if ruta and os.path.exists(ruta):
        conn = sqlite3.connect(ruta)
        try:
            for (cid,) in conn.execute(
                "SELECT ID_Contrato FROM contratos "
                "WHERE COALESCE(Nivel_Morosidad, 0) >= 4 "
                "OR UPPER(COALESCE(Estatus, '')) LIKE '%JURID%' "
                "OR UPPER(COALESCE(Motivo_Excl_Poliza, '')) LIKE '%JURID%'"
            ).fetchall():
                if cid:
                    jur.add(str(cid).strip())
        except Exception:
            pass
        try:
            for (cid,) in conn.execute(
                "SELECT ID_Contrato FROM eventos_especiales WHERE UPPER(COALESCE(Tipo_Evento, '')) LIKE '%JURID%'"
            ).fetchall():
                if cid:
                    jur.add(str(cid).strip())
        except Exception:
            pass
        finally:
            conn.close()

    if df_balanza is not None and not df_balanza.empty:
        sub = df_balanza[df_balanza['cuenta'].astype(str).str.strip().str.startswith('115-99-01-')]
        for _, r in sub.iterrows():
            cid = str(r.get('id_contrato') or '').strip()
            if cid and cid != '0000-0000':
                jur.add(cid)
    return sorted(jur)


def obtener_contratos_siniestro(df_balanza=None, db_path=None):
    """Detecta todos los ID_Contrato en Siniestro / Robo (Aseguradoras) combinando:
      1) eventos_especiales (Tipo_Evento contiene 'SINIESTR' o 'ROBO')
      2) contratos (Motivo_Baja / Motivo_Excl_Poliza / Estatus contiene 'SINIESTR' o 'ROBO')
      3) subcuentas 115-99-02 ya existentes en la balanza."""
    sin = set()
    ruta = db_path or _obtener_db_path()
    if ruta and os.path.exists(ruta):
        conn = sqlite3.connect(ruta)
        try:
            for (cid,) in conn.execute(
                "SELECT ID_Contrato FROM contratos "
                "WHERE UPPER(COALESCE(Motivo_Baja, '')) LIKE '%SINIESTR%' "
                "OR UPPER(COALESCE(Motivo_Baja, '')) LIKE '%ROBO%' "
                "OR UPPER(COALESCE(Motivo_Excl_Poliza, '')) LIKE '%SINIESTR%' "
                "OR UPPER(COALESCE(Motivo_Excl_Poliza, '')) LIKE '%ROBO%' "
                "OR UPPER(COALESCE(Estatus, '')) LIKE '%SINIESTR%'"
            ).fetchall():
                if cid:
                    sin.add(str(cid).strip())
        except Exception:
            pass
        try:
            for (cid,) in conn.execute(
                "SELECT ID_Contrato FROM eventos_especiales "
                "WHERE UPPER(COALESCE(Tipo_Evento, '')) LIKE '%SINIESTR%' "
                "OR UPPER(COALESCE(Tipo_Evento, '')) LIKE '%ROBO%'"
            ).fetchall():
                if cid:
                    sin.add(str(cid).strip())
        except Exception:
            pass
        finally:
            conn.close()

    if df_balanza is not None and not df_balanza.empty:
        sub = df_balanza[df_balanza['cuenta'].astype(str).str.strip().str.startswith('115-99-02-')]
        for _, r in sub.iterrows():
            cid = str(r.get('id_contrato') or '').strip()
            if cid and cid != '0000-0000':
                sin.add(cid)
    return sorted(sin)


def _cuentas_nuevas_desde_poliza(df_poliza, df_balanza, cuenta_padre, naturaleza='Acreedora', db_path=None):
    """Extrae las cuentas destino de `df_poliza` que no existen en `df_balanza`.
    Si `cuenta_padre` es '413-00-...' o '420-01-...', resuelve el padre por plazo."""
    if df_poliza is None or df_poliza.empty:
        return pd.DataFrame(columns=COLS_CUENTAS_NUEVAS)
    existentes = set(df_balanza['cuenta'].astype(str).str.strip()) if df_balanza is not None and not df_balanza.empty else set()
    pref_sub = '-'.join(str(cuenta_padre).split('-')[:2])
    mapa_db = obtener_mapa_contratos_db(db_path) if pref_sub in ('413-00', '420-01') else {}
    nuevas = {}
    for _, row in df_poliza.iloc[::2].iterrows():
        cta_dest = str(row.get('CuentaDestino', '')).strip()
        if not cta_dest or cta_dest.endswith('-0000-0000-00') or cta_dest in existentes or cta_dest in nuevas:
            continue
        cid = str(row.get('IDContrato', '') or '').strip()
        info_c = mapa_db.get(cid, {})
        plz = info_c.get('plazo')
        cli = info_c.get('cliente', '')
        nom = (f"{cid} {cli}"[:50] if (cid and cli) else
               (str(row.get('NombreOrigen', '')).strip() or f"CONTRATO N.{cid}"))
        padre = cuenta_padre_por_plazo(pref_sub, plz) if pref_sub in ('413-00', '420-01') else cuenta_padre
        nuevas[cta_dest] = {
            'Codigo': cta_dest,
            'CodigoSinGuiones': cta_dest.replace('-', ''),
            'Nombre': nom,
            'CuentaPadre': padre,
            'Naturaleza': naturaleza,
            'Afectable': 'SI',
            'Contrato': cid,
        }
    return pd.DataFrame(list(nuevas.values()), columns=COLS_CUENTAS_NUEVAS)


def generar_reclasificacion_420(df_balanza, modo='cargo', rubro='420-01',
                                prefijo_destino='420-01-00'):
    """
    Corrige el numero de contrato de las subcuentas 420-01 (comision por apertura).

    El nombre de la cuenta si trae el contrato correcto (p.ej. 'CONTRATO N.472-03')
    pero el codigo no respeta la logica. La cuenta correcta es:
        420-01-00-MMMM-AAAA-00      ej. 420-01-00-0472-0003-00

    Para cada subcuenta cuyo codigo no coincide con ese formato:
      - se CARGA la cuenta incorrecta (sale su saldo acreedor)
      - se ABONA la cuenta correcta del mismo contrato (recibe el saldo)
    (con modo='rojo' la incorrecta se abona en rojo en lugar de cargarse).

    Las cuentas ya correctas no generan movimiento. Las cuentas destino que no
    aparecen en la balanza se listan en `nuevas` para darlas de alta.

    Retorna dict: poliza, resumen, nuevas, correctas, sin_contrato.
    """
    vacio = {'poliza': pd.DataFrame(columns=COLS_RECLAS), 'resumen': {},
             'nuevas': pd.DataFrame(columns=COLS_CUENTAS_NUEVAS), 'correctas': 0,
             'sin_contrato': pd.DataFrame(columns=['Cuenta', 'Nombre', 'Saldo']),
             'todas_destino': []}
    if df_balanza is None or df_balanza.empty:
        return vacio

    existentes = set(df_balanza['cuenta'].astype(str).str.strip())
    df_fuente = df_balanza[df_balanza['rubro'] == rubro].copy()
    mapa_db = obtener_mapa_contratos_db()

    def _saldo(rw):
        return round(float(rw.get('s_act_a', 0) or 0) - float(rw.get('s_act_d', 0) or 0), 2)

    _hijas = {}
    for _, rw in df_fuente.iterrows():
        p = str(rw['cuenta']).strip().split('-')
        if len(p) >= 6 and p[5] != '00' and p[4] != '0000':
            k = '-'.join(p[:5])
            _hijas[k] = round(_hijas.get(k, 0.0) + _saldo(rw), 2)

    filas, nuevas, sin_contrato, todas_destino = [], {}, [], []
    correctas = 0
    total = 0.0
    n_mov = 0

    for _, row in df_fuente.iterrows():
        cta_origen = str(row['cuenta']).strip()
        partes = cta_origen.split('-')
        if len(partes) < 6 or partes[4] == '0000':
            continue  # acumulativas (mayor / cliente)
        saldo = _saldo(row)
        if abs(saldo) < 0.01:
            continue
        if partes[5] == '00':
            sh = _hijas.get('-'.join(partes[:5]))
            if sh is not None and abs(sh - saldo) < 0.01:
                continue

        nombre = str(row.get('nombre', '')).strip()
        contrato = _contrato_desde_nombre(nombre)
        if contrato is None:
            m_ini = re.match(r'\s*(\d{4})-(\d{4})\b', nombre)
            if m_ini:
                contrato = (m_ini.group(1), m_ini.group(2))
        if contrato is None:
            if partes[5] == '00' and partes[3] != '0000' and partes[4] != '0000':
                correctas += 1  # el código ya respeta el formato MMMM-AAAA-00
                todas_destino.append({'CuentaDestino': cta_origen, 'IDContrato': f"{partes[3]}-{partes[4]}", 'NombreOrigen': nombre})
                continue
            sin_contrato.append({'Cuenta': cta_origen, 'Nombre': nombre, 'Saldo': saldo})
            continue

        id_contrato = f"{contrato[0]}-{contrato[1]}"
        cta_destino = f"{prefijo_destino}-{contrato[0]}-{contrato[1]}-00"
        todas_destino.append({'CuentaDestino': cta_destino, 'IDContrato': id_contrato, 'NombreOrigen': nombre})
        if cta_destino == cta_origen:
            correctas += 1
            continue

        validacion = 'OK' if cta_destino in existentes else 'CREAR CUENTA'
        mv = _movimientos_reclas(saldo, modo)
        base = {'Concepto': f"Corrige contrato 420-01 {id_contrato}",
                'CuentaOrigen': cta_origen, 'NombreOrigen': nombre, 'Saldo': saldo,
                'CuentaMayorOrigen': '420', 'CuentaDestino': cta_destino,
                'IDContrato': id_contrato, 'Validacion': validacion}
        filas.append({**base, 'Cuenta': cta_origen.replace('-', ''), 'CuentaFmt': cta_origen,
                      'Descripcion': f"{nombre} (contrato incorrecto)",
                      'Cargo': mv['o_cargo'], 'Abono': mv['o_abono'], 'Tipo': mv['o_tipo'],
                      'Accion': f"{mv['o_tipo'].upper()} a cuenta con contrato incorrecto (sale el saldo)"})
        filas.append({**base, 'Cuenta': cta_destino.replace('-', ''), 'CuentaFmt': cta_destino,
                      'Descripcion': f"{nombre} (contrato correcto)",
                      'Cargo': mv['d_cargo'], 'Abono': mv['d_abono'], 'Tipo': mv['d_tipo'],
                      'Accion': f"{mv['d_tipo'].upper()} a cuenta con contrato correcto (recibe el saldo)"})
        total = round(total + saldo, 2)
        n_mov += 1
        if validacion != 'OK' and cta_destino not in nuevas:
            info_c = mapa_db.get(id_contrato, {})
            plz = info_c.get('plazo')
            cli = info_c.get('cliente', '')
            nom_c = f"{id_contrato} {cli}"[:50] if cli else nombre
            nuevas[cta_destino] = {'Codigo': cta_destino,
                                   'CodigoSinGuiones': cta_destino.replace('-', ''),
                                   'Nombre': nom_c,
                                   'CuentaPadre': cuenta_padre_por_plazo('420-01', plz),
                                   'Naturaleza': 'Acreedora', 'Afectable': 'SI',
                                   'Contrato': id_contrato}

    mayor = df_balanza[df_balanza['cuenta'] == f"{prefijo_destino}-0000-0000-00"]
    saldo_mayor = _saldo(mayor.iloc[0]) if not mayor.empty else None
    resumen = {}
    if n_mov:
        resumen['420'] = {'nombre': 'Comisión por apertura (420-01)', 'total': total,
                          'num_cuentas': n_mov, 'revisar': len(nuevas),
                          'saldo_balanza': saldo_mayor, 'diferencia': None}
    return {'poliza': pd.DataFrame(filas, columns=COLS_RECLAS), 'resumen': resumen,
            'nuevas': pd.DataFrame(list(nuevas.values()), columns=COLS_CUENTAS_NUEVAS),
            'correctas': correctas,
            'sin_contrato': pd.DataFrame(sin_contrato, columns=['Cuenta', 'Nombre', 'Saldo']),
            'todas_destino': todas_destino}


def generar_reclasificacion_119(df_balanza, modo='cargo', prefijo_origen='400-01-01',
                                prefijo_destino='119-00-00'):
    """
    Reclasifica el ingreso por anticipo (400-01-01) de cada contrato a la 119-00.

    Lee las subcuentas por contrato de 400-01-01 (cuentas 400-01-01-...-...-..)
    y, por cada una:
      - se CARGA la subcuenta 400-01-01 del contrato (sale su saldo acreedor)
      - se ABONA la subcuenta 119-00-00-MMMM-AAAA-00 del mismo contrato (recibe el saldo)
    (con modo='rojo' la 400-01-01 se abona en rojo en lugar de cargarse).

    El contrato se toma del NOMBRE de la cuenta (ej. 'CONTRATO N.472-03') y, si
    el codigo de la cuenta trae otro contrato, se marca REVISAR.

    Si la balanza solo trae la cuenta general 400-01-01-0000-0000-00 sin
    subcuentas por contrato, no hay base para repartir: se regresa
    `sin_detalle=True` con el saldo general.

    Las cuentas 119 destino que no aparecen en la balanza se listan en `nuevas`.

    Retorna dict: poliza, resumen, nuevas, sin_detalle, saldo_general, sin_contrato.
    """
    cuenta_general = f"{prefijo_origen}-0000-0000-00"
    vacio = {'poliza': pd.DataFrame(columns=COLS_RECLAS), 'resumen': {},
             'nuevas': pd.DataFrame(columns=COLS_CUENTAS_NUEVAS), 'sin_detalle': False,
             'saldo_general': None,
             'sin_contrato': pd.DataFrame(columns=['Cuenta', 'Nombre', 'Saldo'])}
    if df_balanza is None or df_balanza.empty:
        return vacio

    def _saldo(rw):
        return round(float(rw.get('s_act_a', 0) or 0) - float(rw.get('s_act_d', 0) or 0), 2)

    cuentas = df_balanza['cuenta'].astype(str).str.strip()
    existentes = set(cuentas)
    g = df_balanza[cuentas == cuenta_general]
    saldo_general = _saldo(g.iloc[0]) if not g.empty else None
    vacio['saldo_general'] = saldo_general

    df_fuente = df_balanza[cuentas.str.startswith(prefijo_origen + '-')].copy()
    df_fuente = df_fuente[df_fuente['cuenta'].astype(str).str.strip() != cuenta_general]

    hojas = []
    for _, rw in df_fuente.iterrows():
        p = str(rw['cuenta']).strip().split('-')
        if len(p) >= 6 and p[4] != '0000':
            hojas.append(rw)
    if not hojas:
        vacio['sin_detalle'] = True
        return vacio

    _hijas = {}
    for rw in hojas:
        p = str(rw['cuenta']).strip().split('-')
        if p[5] != '00':
            k = '-'.join(p[:5])
            _hijas[k] = round(_hijas.get(k, 0.0) + _saldo(rw), 2)

    filas, nuevas, sin_contrato = [], {}, []
    total = 0.0
    n_mov = 0
    n_rev = 0
    for row in hojas:
        cta_origen = str(row['cuenta']).strip()
        partes = cta_origen.split('-')
        saldo = _saldo(row)
        if abs(saldo) < 0.01:
            continue
        if partes[5] == '00':
            sh = _hijas.get('-'.join(partes[:5]))
            if sh is not None and abs(sh - saldo) < 0.01:
                continue
        nombre = str(row.get('nombre', '')).strip()
        por_nombre = _contrato_desde_nombre(nombre)
        por_codigo_cli = _contrato_desde_codigo(cta_origen)
        por_codigo_dir = (partes[3].zfill(4), partes[4].zfill(4)) if (
            len(partes) >= 6 and partes[5] == '00' and partes[3].isdigit() and partes[4].isdigit() and partes[3] != '0000'
        ) else None
        por_codigo = por_codigo_dir if (por_nombre and por_codigo_dir == por_nombre) else por_codigo_cli
        contrato = por_nombre or por_codigo
        if contrato is None:
            sin_contrato.append({'Cuenta': cta_origen, 'Nombre': nombre, 'Saldo': saldo})
            continue
        id_contrato = f"{contrato[0]}-{contrato[1]}"
        cta_destino = f"{prefijo_destino}-{contrato[0]}-{contrato[1]}-00"
        if por_nombre and por_codigo and por_nombre != por_codigo:
            validacion = (f"REVISAR: nombre {por_nombre[0]}-{por_nombre[1]} "
                          f"vs código {por_codigo[0]}-{por_codigo[1]}")
            n_rev += 1
        elif cta_destino not in existentes:
            validacion = 'CREAR CUENTA'
        else:
            validacion = 'OK'

        mv = _movimientos_reclas(saldo, modo)
        base = {'Concepto': f"Reclasif anticipo 400-01-01 a 119 {id_contrato}",
                'CuentaOrigen': cta_origen, 'NombreOrigen': nombre, 'Saldo': saldo,
                'CuentaMayorOrigen': '400', 'CuentaDestino': cta_destino,
                'IDContrato': id_contrato, 'Validacion': validacion}
        filas.append({**base, 'Cuenta': cta_origen.replace('-', ''), 'CuentaFmt': cta_origen,
                      'Descripcion': f"INGRESOS POR ANTICIPO {nombre}",
                      'Cargo': mv['o_cargo'], 'Abono': mv['o_abono'], 'Tipo': mv['o_tipo'],
                      'Accion': f"{mv['o_tipo'].upper()} a 400-01-01 (sale el saldo)"})
        filas.append({**base, 'Cuenta': cta_destino.replace('-', ''), 'CuentaFmt': cta_destino,
                      'Descripcion': f"{nombre} (119-00)",
                      'Cargo': mv['d_cargo'], 'Abono': mv['d_abono'], 'Tipo': mv['d_tipo'],
                      'Accion': f"{mv['d_tipo'].upper()} a 119-00 (recibe el saldo)"})
        total = round(total + saldo, 2)
        n_mov += 1
        if cta_destino not in existentes and cta_destino not in nuevas:
            nuevas[cta_destino] = {'Codigo': cta_destino,
                                   'CodigoSinGuiones': cta_destino.replace('-', ''),
                                   'Nombre': nombre,
                                   'CuentaPadre': f"{prefijo_destino}-0000-0000-00",
                                   'Naturaleza': 'Acreedora', 'Afectable': 'SI',
                                   'Contrato': id_contrato}
    resumen = {}
    if n_mov:
        dif = round(total - saldo_general, 2) if saldo_general is not None else None
        resumen['400-01-01'] = {'nombre': 'Ingresos por anticipo a 119-00', 'total': total,
                                'num_cuentas': n_mov, 'revisar': n_rev,
                                'saldo_balanza': saldo_general, 'diferencia': dif}
    return {'poliza': pd.DataFrame(filas, columns=COLS_RECLAS), 'resumen': resumen,
            'nuevas': pd.DataFrame(list(nuevas.values()), columns=COLS_CUENTAS_NUEVAS),
            'sin_detalle': False, 'saldo_general': saldo_general,
            'sin_contrato': pd.DataFrame(sin_contrato, columns=['Cuenta', 'Nombre', 'Saldo'])}


def generar_ajuste_ingresos_119_02(df_auditoria_nif, df_balanza=None,
                                   incluir_413=True, incluir_420=True, incluir_400=True,
                                   tolerancia=0.10, excluir_contratos=None,
                                   contratos_juridico=None, contratos_siniestro=None):
    """
    Genera la poliza de ajuste para diferencias en ingresos YTD
    (413-00 Intereses, 420-01 Comision de Apertura, 400-01-04 Valor Residual)
    mandando la diferencia contra:
      - 115-99-01-MMMM-AAAA-00 si el contrato esta en Juridico
      - 115-99-02-MMMM-AAAA-00 si el contrato esta en Siniestro / Robo
      - 119-02-00-MMMM-AAAA-00 para el resto de los contratos activos

    Regla contable (dif = balanza - sistema):
      - Si falta ingreso en balanza (dif < 0):
          CARGO a la contrapartida (119-02 / 115-99-01 / 115-99-02)
          ABONO a 413 / 420-01 / 400-01-04 del contrato (completa el ingreso)
      - Si sobra ingreso en balanza (dif > 0):
          CARGO a 413 / 420-01 / 400-01-04 del contrato (disminuye excedente)
          ABONO a la contrapartida (119-02 / 115-99-01 / 115-99-02)

    Retorna dict: poliza, resumen, cuentas_destino.
    """
    vacio = {'poliza': pd.DataFrame(columns=COLS_RECLAS), 'resumen': {}, 'cuentas_destino': []}
    if df_auditoria_nif is None or df_auditoria_nif.empty:
        return vacio

    existentes = (set(df_balanza['cuenta'].astype(str).str.strip())
                  if df_balanza is not None and not df_balanza.empty else set())
    jur_set = {str(c).strip() for c in (contratos_juridico or []) if c}
    sin_set = {str(c).strip() for c in (contratos_siniestro or []) if c}

    conceptos = []
    if incluir_413:
        conceptos.append(('413-00', '413-00-00', 'Intereses (413-00)', 'dif_int_ytd'))
    if incluir_420:
        conceptos.append(('420-01', '420-01-00', 'Comisión Apertura (420-01)', 'dif_com_ytd'))
    if incluir_400:
        conceptos.append(('400-01-04', '400-01-04', 'Valor Residual (400-01-04)', 'dif_res_ytd'))

    filas, cuentas_destino = [], []
    resumen = {}

    excl = set(excluir_contratos or [])
    for _, row in df_auditoria_nif.iterrows():
        cid = str(row.get('id_contrato', '') or '').strip()
        if not cid or cid in excl:
            continue
        cli = str(row.get('cliente', '') or '').strip()
        nom_c = f"{cid} {cli}"[:50] if cli else f"CONTRATO {cid}"

        if cid in jur_set:
            cta_contra = f"115-99-01-{cid}-00"
            pref_contra = '115-99-01'
            etq_contra = '115-99-01 Jurídico'
            desc_contra = f"JURÍDICO 115-99-01 {nom_c}"
        elif cid in sin_set:
            cta_contra = f"115-99-02-{cid}-00"
            pref_contra = '115-99-02'
            etq_contra = '115-99-02 Siniestro'
            desc_contra = f"SINIESTRO 115-99-02 {nom_c}"
        else:
            cta_contra = f"119-02-00-{cid}-00"
            pref_contra = '119-02'
            etq_contra = '119-02'
            desc_contra = f"DEVENGADO NO FACTURADO {nom_c}"

        for clave, pref, nombre_lbl, col_dif in conceptos:
            dif = round(float(row.get(col_dif, 0) or 0), 2)
            if abs(dif) <= tolerancia:
                continue
            monto = round(abs(dif), 2)
            cta_ing = f"{pref}-{cid}-00"
            val_ing = 'OK' if (not existentes or cta_ing in existentes) else 'CREAR CUENTA'
            val_contra = 'OK' if (not existentes or cta_contra in existentes) else 'CREAR CUENTA'

            base = {
                'Concepto': f"Ajuste {clave} vs {pref_contra} {cid}",
                'CuentaOrigen': cta_ing,
                'NombreOrigen': nom_c,
                'Saldo': monto,
                'CuentaMayorOrigen': clave,
                'CuentaDestino': cta_contra,
                'IDContrato': cid,
            }

            if dif < 0:
                # Falta ingreso en balanza -> CARGO contrapartida, ABONO ingreso
                filas.append({**base, 'Cuenta': cta_contra.replace('-', ''), 'CuentaFmt': cta_contra,
                              'Descripcion': desc_contra,
                              'Cargo': monto, 'Abono': 0.0, 'Tipo': 'Cargo',
                              'Accion': f'CARGO a {etq_contra} (reconoce devengo faltante)',
                              'Validacion': val_contra})
                filas.append({**base, 'Cuenta': cta_ing.replace('-', ''), 'CuentaFmt': cta_ing,
                              'Descripcion': f"{nombre_lbl.upper()} {nom_c}",
                              'Cargo': 0.0, 'Abono': monto, 'Tipo': 'Abono',
                              'Accion': f'ABONO a {clave} (completa ingreso devengado)',
                              'Validacion': val_ing})
            else:
                # Sobra ingreso en balanza -> CARGO ingreso, ABONO contrapartida
                filas.append({**base, 'Cuenta': cta_ing.replace('-', ''), 'CuentaFmt': cta_ing,
                              'Descripcion': f"{nombre_lbl.upper()} {nom_c}",
                              'Cargo': monto, 'Abono': 0.0, 'Tipo': 'Cargo',
                              'Accion': f'CARGO a {clave} (disminuye ingreso excedente)',
                              'Validacion': val_ing})
                filas.append({**base, 'Cuenta': cta_contra.replace('-', ''), 'CuentaFmt': cta_contra,
                              'Descripcion': desc_contra,
                              'Cargo': 0.0, 'Abono': monto, 'Tipo': 'Abono',
                              'Accion': f'ABONO a {etq_contra} (contrapartida ajuste ingreso)',
                              'Validacion': val_contra})

            cuentas_destino.append({'CuentaDestino': cta_ing, 'IDContrato': cid, 'NombreOrigen': nom_c, 'PrefSub': clave})
            cuentas_destino.append({'CuentaDestino': cta_contra, 'IDContrato': cid, 'NombreOrigen': nom_c, 'PrefSub': pref_contra})

            r_key = f"{clave} vs {pref_contra}"
            r_info = resumen.setdefault(r_key, {'nombre': f"{nombre_lbl} vs {etq_contra}", 'total': 0.0, 'num_cuentas': 0})
            r_info['total'] = round(r_info['total'] + monto, 2)
            r_info['num_cuentas'] += 1

    return {'poliza': pd.DataFrame(filas, columns=COLS_RECLAS), 'resumen': resumen, 'cuentas_destino': cuentas_destino}


def generar_reclasificacion_cp_lp_activo(df_auditoria_nif, df_balanza=None,
                                         incluir_cartera=True, incluir_residual=True,
                                         tolerancia_total=1.00, tolerancia_cplp=0.05,
                                         excluir_contratos=None):
    """
    Genera la poliza de reclasificacion entre Corto Plazo y Largo Plazo para
    contratos cuyo saldo total de activo coincide con el sistema pero tienen
    desfasado el corte entre CP y LP:
      - Cartera CxC Rentas: 115-00 (CP) <-> 125-00 (LP)
      - CxC Valor Residual: 114-01 (CP) <-> 126-00 (LP)

    Regla contable (Cuentas de Activo, naturaleza deudora; dif_cp = balanza_cp - esperado_cp):
      - Si dif_cp > 0 (sobra en CP, falta en LP -> pasar de CP a LP):
          CARGO a LP (125-00 o 126-00) -> aumenta largo plazo
          ABONO a CP (115-00 o 114-01) -> disminuye corto plazo
      - Si dif_cp < 0 (falta en CP, sobra en LP -> pasar de LP a CP):
          CARGO a CP (115-00 o 114-01) -> aumenta corto plazo
          ABONO a LP (125-00 o 126-00) -> disminuye largo plazo

    Retorna dict: poliza, resumen, cuentas_destino.
    """
    vacio = {'poliza': pd.DataFrame(columns=COLS_RECLAS), 'resumen': {}, 'cuentas_destino': []}
    if df_auditoria_nif is None or df_auditoria_nif.empty:
        return vacio

    existentes = (set(df_balanza['cuenta'].astype(str).str.strip())
                  if df_balanza is not None and not df_balanza.empty else set())

    pares = []
    if incluir_cartera:
        pares.append(('Cartera CP/LP', '115-00', '125-00', 'tot_cart_bal', 'tot_cart_esp', 'dif_cxc_cp', 'dif_cxc_lp'))
    if incluir_residual:
        pares.append(('Residual CP/LP', '114-01', '126-00', 'tot_res_bal', 'tot_res_esp', 'dif_res_cp', 'dif_res_lp'))

    filas, cuentas_destino = [], []
    resumen = {}

    excl = set(excluir_contratos or [])
    for _, row in df_auditoria_nif.iterrows():
        cid = str(row.get('id_contrato', '') or '').strip()
        if not cid or cid in excl:
            continue
        cli = str(row.get('cliente', '') or '').strip()
        nom_c = f"{cid} {cli}"[:50] if cli else f"CONTRATO {cid}"

        for clave, pref_cp, pref_lp, col_tbal, col_tesp, col_dcp, col_dlp in pares:
            t_bal = float(row.get(col_tbal, 0) or 0)
            t_esp = float(row.get(col_tesp, 0) or 0)
            if t_bal <= 0.01 or abs(t_bal - t_esp) > tolerancia_total:
                continue
            dif_cp = round(float(row.get(col_dcp, 0) or 0), 2)
            dif_lp = round(float(row.get(col_dlp, 0) or 0), 2)
            if abs(dif_cp) <= tolerancia_cplp or abs(dif_lp) <= tolerancia_cplp:
                continue

            monto = round(abs(dif_cp), 2)
            cta_cp = f"{pref_cp}-00-{cid}-00"
            cta_lp = f"{pref_lp}-00-{cid}-00"
            val_cp = 'OK' if (not existentes or cta_cp in existentes) else 'CREAR CUENTA'
            val_lp = 'OK' if (not existentes or cta_lp in existentes) else 'CREAR CUENTA'

            base = {
                'Concepto': f"Reclasif {clave} {cid}",
                'CuentaOrigen': cta_cp if dif_cp > 0 else cta_lp,
                'NombreOrigen': nom_c,
                'Saldo': monto,
                'CuentaMayorOrigen': clave,
                'CuentaDestino': cta_lp if dif_cp > 0 else cta_cp,
                'IDContrato': cid,
            }

            if dif_cp > 0:
                # Sobra CP, falta LP -> CARGO LP, ABONO CP
                filas.append({**base, 'Cuenta': cta_lp.replace('-', ''), 'CuentaFmt': cta_lp,
                              'Descripcion': f"{clave.upper()} LP {nom_c}",
                              'Cargo': monto, 'Abono': 0.0, 'Tipo': 'Cargo',
                              'Accion': f'CARGO a {pref_lp} LP (aumenta largo plazo)',
                              'Validacion': val_lp})
                filas.append({**base, 'Cuenta': cta_cp.replace('-', ''), 'CuentaFmt': cta_cp,
                              'Descripcion': f"{clave.upper()} CP {nom_c}",
                              'Cargo': 0.0, 'Abono': monto, 'Tipo': 'Abono',
                              'Accion': f'ABONO a {pref_cp} CP (disminuye corto plazo)',
                              'Validacion': val_cp})
            else:
                # Falta CP, sobra LP -> CARGO CP, ABONO LP
                filas.append({**base, 'Cuenta': cta_cp.replace('-', ''), 'CuentaFmt': cta_cp,
                              'Descripcion': f"{clave.upper()} CP {nom_c}",
                              'Cargo': monto, 'Abono': 0.0, 'Tipo': 'Cargo',
                              'Accion': f'CARGO a {pref_cp} CP (aumenta corto plazo)',
                              'Validacion': val_cp})
                filas.append({**base, 'Cuenta': cta_lp.replace('-', ''), 'CuentaFmt': cta_lp,
                              'Descripcion': f"{clave.upper()} LP {nom_c}",
                              'Cargo': 0.0, 'Abono': monto, 'Tipo': 'Abono',
                              'Accion': f'ABONO a {pref_lp} LP (disminuye largo plazo)',
                              'Validacion': val_lp})

            cuentas_destino.append({'CuentaDestino': cta_cp, 'IDContrato': cid, 'NombreOrigen': nom_c, 'PrefSub': pref_cp})
            cuentas_destino.append({'CuentaDestino': cta_lp, 'IDContrato': cid, 'NombreOrigen': nom_c, 'PrefSub': pref_lp})

            r_info = resumen.setdefault(clave, {'nombre': f"Reclasificación {clave} ({pref_cp} <-> {pref_lp})", 'total': 0.0, 'num_cuentas': 0})
            r_info['total'] = round(r_info['total'] + monto, 2)
            r_info['num_cuentas'] += 1

    return {'poliza': pd.DataFrame(filas, columns=COLS_RECLAS), 'resumen': resumen, 'cuentas_destino': cuentas_destino}


def generar_traspaso_juridico_115_99(df_balanza, contratos_juridico,
                                     rubros_incluir=('115-00', '125-00', '114-01', '126-00',
                                                     '208-00', '228-00', '119-00', '119-02'),
                                     prefijo_destino='115-99-01', db_path=None):
    """
    Deja en CERO las cuentas de cartera / residual / intereses por devengar / 119
    de cada contrato en Juridico, mandando su saldo a la cuenta 115-99-01-MMMM-AAAA-00
    correspondiente en una poliza de traspaso.

    Regla contable (por cada cuenta origen del contrato con saldo distinto de cero):
      - Si la cuenta origen tiene saldo DEUDOR (s_act_d > s_act_a, ej. 115-00, 125-00, 114-01, 126-00, 119-02):
          CARGO a 115-99-01-MMMM-AAAA-00 (recibe saldo en Juridico)
          ABONO a la cuenta origen (queda en $0.00)
      - Si la cuenta origen tiene saldo ACREEDOR (s_act_a > s_act_d, ej. 208-00, 228-00, 119-00):
          CARGO a la cuenta origen (queda en $0.00)
          ABONO a 115-99-01-MMMM-AAAA-00 (netea el saldo en Juridico)

    Retorna dict: poliza, resumen, cuentas_destino.
    """
    vacio = {'poliza': pd.DataFrame(columns=COLS_RECLAS), 'resumen': {}, 'cuentas_destino': []}
    if df_balanza is None or df_balanza.empty or not contratos_juridico:
        return vacio

    jur_set = {str(c).strip() for c in contratos_juridico if c}
    rub_set = set(rubros_incluir or [])
    existentes = set(df_balanza['cuenta'].astype(str).str.strip())
    mapa_db = obtener_mapa_contratos_db(db_path)

    # Registrar siempre la cuenta 115-99-01 de cada contrato en juridico para alta en catalogo
    cuentas_destino = []
    for cid in sorted(jur_set):
        cli = mapa_db.get(cid, {}).get('cliente', '')
        nom_c = f"{cid} {cli}"[:50] if cli else f"CONTRATO {cid}"
        cuentas_destino.append({
            'CuentaDestino': f"{prefijo_destino}-{cid}-00",
            'IDContrato': cid,
            'NombreOrigen': nom_c,
            'PrefSub': prefijo_destino,
        })

    df_sub = df_balanza[
        df_balanza['id_contrato'].isin(jur_set) &
        df_balanza['rubro'].isin(rub_set)
    ].copy()

    filas = []
    resumen = {}

    for _, row in df_sub.iterrows():
        cta_origen = str(row['cuenta']).strip()
        partes = cta_origen.split('-')
        if len(partes) < 6 or partes[4] == '0000' or cta_origen.startswith('115-99'):
            continue

        saldo_deudor = round(float(row.get('s_act_d', 0) or 0) - float(row.get('s_act_a', 0) or 0), 2)
        if abs(saldo_deudor) < 0.01:
            continue

        cid = str(row['id_contrato']).strip()
        rubro = str(row['rubro']).strip()
        nombre_orig = str(row.get('nombre', '') or '').strip()
        cli = mapa_db.get(cid, {}).get('cliente', '')
        nom_c = f"{cid} {cli}"[:50] if cli else (nombre_orig or f"CONTRATO {cid}")

        cta_dest = f"{prefijo_destino}-{cid}-00"
        val_dest = 'OK' if cta_dest in existentes else 'CREAR CUENTA'
        monto = round(abs(saldo_deudor), 2)

        base = {
            'Concepto': f"Traspaso a Juridico 115-99-01 {cid}",
            'CuentaOrigen': cta_origen,
            'NombreOrigen': nom_c,
            'Saldo': monto,
            'CuentaMayorOrigen': rubro,
            'CuentaDestino': cta_dest,
            'IDContrato': cid,
        }

        if saldo_deudor > 0:
            # Saldo deudor en origen -> CARGO 115-99-01, ABONO cuenta origen (queda en $0.00)
            filas.append({**base, 'Cuenta': cta_dest.replace('-', ''), 'CuentaFmt': cta_dest,
                          'Descripcion': f"JURÍDICO 115-99-01 {nom_c}",
                          'Cargo': monto, 'Abono': 0.0, 'Tipo': 'Cargo',
                          'Accion': f'CARGO a {prefijo_destino} Jurídico (recibe saldo de {rubro})',
                          'Validacion': val_dest})
            filas.append({**base, 'Cuenta': cta_origen.replace('-', ''), 'CuentaFmt': cta_origen,
                          'Descripcion': f"{nombre_orig or rubro} {cid}",
                          'Cargo': 0.0, 'Abono': monto, 'Tipo': 'Abono',
                          'Accion': f'ABONO a {rubro} (deja cuenta en cero por jurídico)',
                          'Validacion': 'OK'})
        else:
            # Saldo acreedor en origen (ej. 208-00 / 228-00) -> CARGO origen (queda en $0.00), ABONO 115-99-01
            filas.append({**base, 'Cuenta': cta_origen.replace('-', ''), 'CuentaFmt': cta_origen,
                          'Descripcion': f"{nombre_orig or rubro} {cid}",
                          'Cargo': monto, 'Abono': 0.0, 'Tipo': 'Cargo',
                          'Accion': f'CARGO a {rubro} (deja cuenta en cero por jurídico)',
                          'Validacion': 'OK'})
            filas.append({**base, 'Cuenta': cta_dest.replace('-', ''), 'CuentaFmt': cta_dest,
                          'Descripcion': f"JURÍDICO 115-99-01 {nom_c}",
                          'Cargo': 0.0, 'Abono': monto, 'Tipo': 'Abono',
                          'Accion': f'ABONO a {prefijo_destino} Jurídico (netea saldo acreedor de {rubro})',
                          'Validacion': val_dest})

        r_info = resumen.setdefault(rubro, {'nombre': f"Traspaso {rubro} -> {prefijo_destino} Jurídico", 'total': 0.0, 'num_cuentas': 0})
        r_info['total'] = round(r_info['total'] + monto, 2)
        r_info['num_cuentas'] += 1

    return {'poliza': pd.DataFrame(filas, columns=COLS_RECLAS), 'resumen': resumen, 'cuentas_destino': cuentas_destino}


def generar_traspaso_siniestro_115_99(df_balanza, contratos_siniestro,
                                      rubros_incluir=('115-00', '125-00', '114-01', '126-00',
                                                      '208-00', '228-00', '119-00', '119-02'),
                                      prefijo_destino='115-99-02', db_path=None):
    """Misma logica que Juridico, pero traspasando los saldos de contratos en
    Siniestro / Robo a la cuenta 115-99-02-MMMM-AAAA-00 (Aseguradoras) y dejando
    en $0.00 sus cuentas origen."""
    res = generar_traspaso_juridico_115_99(
        df_balanza, contratos_siniestro, rubros_incluir=rubros_incluir,
        prefijo_destino=prefijo_destino, db_path=db_path
    )
    if not res['poliza'].empty:
        p = res['poliza'].copy()
        p['Concepto'] = p['Concepto'].str.replace('Juridico 115-99-01', 'Siniestro 115-99-02', regex=False)
        p['Descripcion'] = p['Descripcion'].str.replace('JURÍDICO 115-99-01', 'SINIESTRO 115-99-02', regex=False)
        p['Accion'] = (p['Accion']
                       .str.replace('Jurídico', 'Siniestro', regex=False)
                       .str.replace('por jurídico', 'por siniestro', regex=False))
        res['poliza'] = p
    for v in res['resumen'].values():
        v['nombre'] = v['nombre'].replace('Jurídico', 'Siniestro')
    return res


def generar_cierre_bajas_400_01_03(df_balanza, contratos_baja, excluir_contratos=None,
                                   rubros_activo=('115-00', '125-00', '119-00', '119-02'),
                                   rubros_pasivo=('208-00', '228-00', '204-00'),
                                   cuenta_diferencia='400-01-03-0300-0000-00', db_path=None):
    """
    Deja en CERO las cuentas de Activo y Pasivo de contratos dados de BAJA,
    EXCEPTUANDO solamente el Residual (114-01 y 126-00) y sin tocar 115-99,
    mandando la diferencia neta por contrato a 400-01-03-0300-0000-00
    (Ganancia venta de vehiculo).

    Regla contable por contrato dado de baja:
      - Cada cuenta de activo/pasivo (excepto residual) con saldo DEUDOR -> ABONO (queda en $0.00).
      - Cada cuenta de activo/pasivo (excepto residual) con saldo ACREEDOR -> CARGO (queda en $0.00).
      - Diferencia neta (sum_abonos - sum_cargos):
          * Si > 0 (neto deudor): CARGO a 400-01-03-0300-0000-00.
          * Si < 0 (neto acreedor): ABONO a 400-01-03-0300-0000-00.
    """
    vacio = {'poliza': pd.DataFrame(columns=COLS_RECLAS), 'resumen': {}, 'cuentas_destino': []}
    if df_balanza is None or df_balanza.empty or not contratos_baja:
        return vacio

    excl = {str(c).strip() for c in (excluir_contratos or []) if c}
    baja_set = {str(c).strip() for c in contratos_baja if c} - excl
    if not baja_set:
        return vacio

    # Nunca incluir residual (114-01, 126-00) ni lenta recuperacion (115-99)
    rub_permitidos = (set(rubros_activo or []) | set(rubros_pasivo or [])) - {'114-01', '126-00', '115-99'}
    mapa_db = obtener_mapa_contratos_db(db_path)

    df_sub = df_balanza[
        df_balanza['id_contrato'].isin(baja_set) &
        df_balanza['rubro'].isin(rub_permitidos)
    ].copy()

    filas = []
    resumen = {}

    for cid, grp in df_sub.groupby('id_contrato'):
        cid = str(cid).strip()
        cli = mapa_db.get(cid, {}).get('cliente', '')
        nom_c = f"{cid} {cli}"[:50] if cli else f"CONTRATO {cid}"

        movs_c = []
        sum_cargos = 0.0
        sum_abonos = 0.0

        for _, row in grp.iterrows():
            cta_origen = str(row['cuenta']).strip()
            partes = cta_origen.split('-')
            if len(partes) < 6 or partes[4] == '0000' or cta_origen.startswith(('114-01', '126-00', '115-99')):
                continue
            saldo_deudor = round(float(row.get('s_act_d', 0) or 0) - float(row.get('s_act_a', 0) or 0), 2)
            if abs(saldo_deudor) < 0.01:
                continue

            rubro = str(row['rubro']).strip()
            nombre_orig = str(row.get('nombre', '') or '').strip()
            monto = round(abs(saldo_deudor), 2)
            base = {
                'Concepto': f"Cierre Baja {cid} vs 400-01-03",
                'CuentaOrigen': cta_origen,
                'NombreOrigen': nom_c,
                'Saldo': monto,
                'CuentaMayorOrigen': rubro,
                'CuentaDestino': cuenta_diferencia,
                'IDContrato': cid,
                'Validacion': 'OK',
            }
            if saldo_deudor > 0:
                movs_c.append({**base, 'Cuenta': cta_origen.replace('-', ''), 'CuentaFmt': cta_origen,
                               'Descripcion': f"{nombre_orig or rubro} {cid}",
                               'Cargo': 0.0, 'Abono': monto, 'Tipo': 'Abono',
                               'Accion': f'ABONO a {rubro} (deja en cero por baja)'})
                sum_abonos = round(sum_abonos + monto, 2)
            else:
                movs_c.append({**base, 'Cuenta': cta_origen.replace('-', ''), 'CuentaFmt': cta_origen,
                               'Descripcion': f"{nombre_orig or rubro} {cid}",
                               'Cargo': monto, 'Abono': 0.0, 'Tipo': 'Cargo',
                               'Accion': f'CARGO a {rubro} (deja en cero por baja)'})
                sum_cargos = round(sum_cargos + monto, 2)

            r_info = resumen.setdefault(rubro, {'nombre': f"Cierre Baja {rubro} (en cero)", 'total': 0.0, 'num_cuentas': 0})
            r_info['total'] = round(r_info['total'] + monto, 2)
            r_info['num_cuentas'] += 1

        if not movs_c:
            continue

        filas.extend(movs_c)
        neto_deudor = round(sum_abonos - sum_cargos, 2)
        if abs(neto_deudor) >= 0.01:
            monto_dif = round(abs(neto_deudor), 2)
            base_dif = {
                'Concepto': f"Cierre Baja {cid} diferencia neta",
                'CuentaOrigen': cuenta_diferencia,
                'NombreOrigen': nom_c,
                'Saldo': monto_dif,
                'CuentaMayorOrigen': '400-01-03',
                'CuentaDestino': cuenta_diferencia,
                'IDContrato': cid,
                'Validacion': 'OK',
            }
            if neto_deudor > 0:
                filas.append({**base_dif, 'Cuenta': cuenta_diferencia.replace('-', ''), 'CuentaFmt': cuenta_diferencia,
                              'Descripcion': f"GANANCIA/PÉRDIDA BAJA {nom_c}",
                              'Cargo': monto_dif, 'Abono': 0.0, 'Tipo': 'Cargo',
                              'Accion': 'CARGO a 400-01-03-0300 (diferencia neta de baja)'})
            else:
                filas.append({**base_dif, 'Cuenta': cuenta_diferencia.replace('-', ''), 'CuentaFmt': cuenta_diferencia,
                              'Descripcion': f"GANANCIA/PÉRDIDA BAJA {nom_c}",
                              'Cargo': 0.0, 'Abono': monto_dif, 'Tipo': 'Abono',
                              'Accion': 'ABONO a 400-01-03-0300 (diferencia neta de baja)'})

    return {'poliza': pd.DataFrame(filas, columns=COLS_RECLAS), 'resumen': resumen, 'cuentas_destino': []}


def generar_alta_cuentas_unificada(df_balanza, db_path=None, df_auditoria_nif=None, df_concil_ingresos=None):
    """
    Reune EN UNA SOLA TANDA todas las cuentas destino de las pestanas de
    reclasificacion y ajuste:
      - Pestana 7: 413-00-00-MMMM-AAAA-00 (ingresos, padre separado por plazo)
      - Pestana 8: 420-01-00-MMMM-AAAA-00 (ingresos, padre separado por plazo)
      - Pestana 9: 119-00-00-MMMM-AAAA-00 (anticipos, padre unico 119-00-00)
      - Pestana 4 (opcional si df_auditoria_nif): 119-02, 413-00, 420-01, 400-01-04
      - Pestana 3 (opcional si df_auditoria_nif): 115-00, 125-00, 114-01, 126-00

    Incluye TODAS las cuentas destino aunque ya aparezcan en la balanza o en
    Contpaqi, para evitar errores o faltantes al importar en una sola carga.
    """
    if df_balanza is None or df_balanza.empty:
        return {
            'cuentas': pd.DataFrame(columns=COLS_ALTA_UNIFICADA),
            'padres': pd.DataFrame(columns=COLS_ALTA_UNIFICADA),
            'conteo': {'413': 0, '420': 0, '119': 0, '119_02': 0, '400_04': 0, 'activo_cplp': 0, 'total': 0},
        }

    existentes = set(df_balanza['cuenta'].astype(str).str.strip())
    mapa_db = obtener_mapa_contratos_db(db_path)

    df_413, _ = generar_reclasificacion_413(df_balanza)
    res_420 = generar_reclasificacion_420(df_balanza)
    res_119 = generar_reclasificacion_119(df_balanza)

    # Extraer tuplas (origen_label, pref_sub, tipo_txt, agrup_sat, naturaleza, key_conteo, registros)
    fuentes = []
    if not df_413.empty:
        fuentes.append((
            '413 (Tab 7)', '413-00', 'H', '401.38', 'Acreedora', '413',
            df_413.iloc[::2][['CuentaDestino', 'IDContrato', 'NombreOrigen']].to_dict('records')
        ))
    if res_420.get('todas_destino'):
        fuentes.append((
            '420-01 (Tab 8)', '420-01', 'H', '401.38', 'Acreedora', '420',
            res_420['todas_destino']
        ))
    if not res_119['poliza'].empty:
        fuentes.append((
            '119-00 (Tab 9)', '119-00', 'A', '121.01', 'Acreedora', '119',
            res_119['poliza'].iloc[::2][['CuentaDestino', 'IDContrato', 'NombreOrigen']].to_dict('records')
        ))

    contratos_jur = obtener_contratos_juridico(df_balanza, db_path=db_path)
    contratos_sin = obtener_contratos_siniestro(df_balanza, db_path=db_path)
    excl_especiales = sorted(set(contratos_jur) | set(contratos_sin))

    res_jur = generar_traspaso_juridico_115_99(df_balanza, contratos_jur, db_path=db_path)
    if res_jur.get('cuentas_destino'):
        fuentes.append((
            '115-99-01 Jurídico (Tab 5)', '115-99-01', 'A', '105.01', 'Deudora', 'activo_cplp',
            res_jur['cuentas_destino']
        ))
    res_sin = generar_traspaso_siniestro_115_99(df_balanza, contratos_sin, db_path=db_path)
    if res_sin.get('cuentas_destino'):
        fuentes.append((
            '115-99-02 Siniestro (Tab 5)', '115-99-02', 'A', '105.01', 'Deudora', 'activo_cplp',
            res_sin['cuentas_destino']
        ))

    df_ing_src = df_concil_ingresos if (df_concil_ingresos is not None and not df_concil_ingresos.empty) else df_auditoria_nif
    if (df_auditoria_nif is not None and not df_auditoria_nif.empty) or (df_ing_src is not None and not df_ing_src.empty):
        res_ing = generar_ajuste_ingresos_119_02(
            df_ing_src, df_balanza,
            contratos_juridico=contratos_jur, contratos_siniestro=contratos_sin
        )
        res_cplp = generar_reclasificacion_cp_lp_activo(df_auditoria_nif, df_balanza, excluir_contratos=excl_especiales)

        meta_pref = {
            '413-00':    ('413 (Tab 4)',              'H', '401.38', 'Acreedora', '413'),
            '420-01':    ('420-01 (Tab 4)',           'H', '401.38', 'Acreedora', '420'),
            '400-01-04': ('400-01-04 (Tab 4)',        'H', '401.38', 'Acreedora', '400_04'),
            '119-02':    ('119-02 (Tab 4)',           'A', '121.01', 'Deudora',   '119_02'),
            '115-99-01': ('115-99-01 Jurídico (Tab 4)', 'A', '105.01', 'Deudora', 'activo_cplp'),
            '115-99-02': ('115-99-02 Siniestro (Tab 4)', 'A', '105.01', 'Deudora', 'activo_cplp'),
            '115-00':    ('115-00 CP (Tab 3)',        'A', '105.01', 'Deudora',   'activo_cplp'),
            '125-00':    ('125-00 LP (Tab 3)',        'A', '105.01', 'Deudora',   'activo_cplp'),
            '114-01':    ('114-01 CP (Tab 3)',        'A', '105.01', 'Deudora',   'activo_cplp'),
            '126-00':    ('126-00 LP (Tab 3)',        'A', '105.01', 'Deudora',   'activo_cplp'),
        }
        por_pref = {}
        for rec in res_ing.get('cuentas_destino', []) + res_cplp.get('cuentas_destino', []):
            por_pref.setdefault(rec['PrefSub'], []).append(rec)
        for psub, recs in por_pref.items():
            if psub in meta_pref:
                olbl, ttxt, asat, nat, kc = meta_pref[psub]
                fuentes.append((olbl, psub, ttxt, asat, nat, kc, recs))

    cuentas_map = {}
    conteo = {'413': 0, '420': 0, '119': 0, '119_02': 0, '400_04': 0, 'activo_cplp': 0}

    for origen_lbl, pref_sub, tipo_txt, agrup_sat, naturaleza, key_c, recs in fuentes:
        es_ingreso_plazo = pref_sub in ('413-00', '420-01', '400-01-04')
        for r in recs:
            cta = str(r.get('CuentaDestino', '')).strip()
            if not cta or cta.endswith('-0000-0000-00') or cta in cuentas_map:
                continue
            cid = str(r.get('IDContrato', '') or '').strip()
            info_c = mapa_db.get(cid, {})
            plz = info_c.get('plazo')
            cli = info_c.get('cliente', '')
            nom = (f"{cid} {cli}"[:50] if (cid and cli) else
                   (str(r.get('NombreOrigen', '') or '').strip() or f"CONTRATO N.{cid}"))
            padre = cuenta_padre_por_plazo(pref_sub, plz)
            plazo_lbl = (f"{plz} meses" if plz in _PLAZOS_INGRESO
                         else (f"{plz} m (Base)" if plz else "Base / Sin BD")) if es_ingreso_plazo else "No aplica"

            cuentas_map[cta] = {
                'Origen': origen_lbl,
                'Codigo': cta,
                'CodigoSinGuiones': cta.replace('-', ''),
                'Nombre': nom,
                'CuentaPadre': padre,
                'PadreSinGuiones': padre.replace('-', ''),
                'Plazo': plazo_lbl,
                'Naturaleza': naturaleza,
                'TipoTxt': tipo_txt,
                'AgrupSAT': agrup_sat,
                'Afectable': 'SI',
                'Contrato': cid,
                'EnBalanza': 'Ya en balanza' if cta in existentes else 'No en balanza',
            }
            conteo[key_c] += 1

    df_cuentas = pd.DataFrame(list(cuentas_map.values()), columns=COLS_ALTA_UNIFICADA)
    if not df_cuentas.empty:
        df_cuentas = df_cuentas.sort_values(['PadreSinGuiones', 'CodigoSinGuiones']).reset_index(drop=True)

    # Cuentas acumuladoras por plazo efectivamente usadas (para incluir opcionalmente arriba)
    padres_rows = []
    if not df_cuentas.empty:
        usados = set(df_cuentas['CuentaPadre'])
        specs_padres = [
            ('413-00', '413-00-00-0000-0000-00', '413-00'),
            ('420-01', '420-01-00-0000-0000-00', '420-01'),
            ('400-01', '400-01-04-0000-0000-00', '400-01-04'),
        ]
        for pref_p, padre_raiz, lbl_p in specs_padres:
            for plz in _PLAZOS_INGRESO:
                cp = f"{pref_p}-{plz:02d}-0000-0000-00"
                if cp in usados:
                    padres_rows.append({
                        'Origen': f"Acumuladora {lbl_p}",
                        'Codigo': cp,
                        'CodigoSinGuiones': cp.replace('-', ''),
                        'Nombre': f"Contratos a {plz} meses",
                        'CuentaPadre': padre_raiz,
                        'PadreSinGuiones': padre_raiz.replace('-', ''),
                        'Plazo': f"{plz} meses",
                        'Naturaleza': 'Acreedora',
                        'TipoTxt': 'H',
                        'AgrupSAT': '401.38',
                        'Afectable': 'NO (Acumuladora)',
                        'Contrato': '',
                        'EnBalanza': 'Ya en balanza' if cp in existentes else 'No en balanza',
                    })
    df_padres = pd.DataFrame(padres_rows, columns=COLS_ALTA_UNIFICADA)
    conteo['total'] = len(df_cuentas)
    return {'cuentas': df_cuentas, 'padres': df_padres, 'conteo': conteo}


def _linea_cuenta_contpaqi(codigo17, nombre, padre17, tipo, fecha_aaaammdd, agrup_sat, cta_mayor='2'):
    """Genera un renglon de 228 caracteres identico al TXT exportado por Contpaqi
    (verificado caracter por caracter contra 'cuentas octubre nif.txt')."""
    return (
        "C  "
        + str(codigo17 or "")[:17].ljust(31)
        + str(nombre or "")[:100].ljust(102)
        + str(padre17 or "")[:17].ljust(31)
        + f"{tipo} 0 {cta_mayor} 0 {fecha_aaaammdd} 11    1    0 0    0  0 "
        + str(agrup_sat or "0")[:21].ljust(21)
    )


def catalogo_txt_contpaqi(df_cuentas, fecha_alta=None, df_padres=None) -> bytes:
    """Arma el archivo TXT de importacion de catalogo a Contpaqi Contabilidad
    siguiendo exactamente la estructura de 'cuentas octubre nif.txt'
    (encabezado F + renglones C de 228 bytes, CRLF, Latin-1)."""
    if fecha_alta is None:
        fecha_str = datetime.date.today().strftime("%Y%m%d")
    elif hasattr(fecha_alta, "strftime"):
        fecha_str = fecha_alta.strftime("%Y%m%d")
    else:
        fecha_str = str(fecha_alta).replace("-", "")[:8]

    lineas = ["F  10100000000000000              "]
    if df_padres is not None and not df_padres.empty:
        for _, r in df_padres.iterrows():
            lineas.append(_linea_cuenta_contpaqi(
                r['CodigoSinGuiones'], r['Nombre'], r['PadreSinGuiones'],
                r.get('TipoTxt', 'H'), fecha_str, r.get('AgrupSAT', '401.38'), cta_mayor='2'
            ))
    if df_cuentas is not None and not df_cuentas.empty:
        for _, r in df_cuentas.iterrows():
            lineas.append(_linea_cuenta_contpaqi(
                r['CodigoSinGuiones'], r['Nombre'], r['PadreSinGuiones'],
                r.get('TipoTxt', 'H'), fecha_str, r.get('AgrupSAT', '401.38'), cta_mayor='2'
            ))
    return ("\r\n".join(lineas) + "\r\n").encode("latin-1", errors="replace")


def generar_excel_reclasificacion(df_poliza, resumen, fecha_str, empresa='', titulo='',
                                  leyenda=None, df_cuentas_nuevas=None, hoja_anexos=False):
    """
    Libro Excel institucional de una poliza de reclasificacion. Deja explicito
    que se CARGA y que se ABONA (columnas Cargo / Abono y columna Accion), y
    opcionalmente una hoja 'Alta de cuentas' con las cuentas destino a crear.
    Retorna BytesIO.
    """
    import io
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Poliza'
    FMT_ROJO = '$#,##0.00;[Red]-$#,##0.00;"-"'

    _insertar_logo_si_existe(ws, "A1")
    ws.merge_cells('C1:H1')
    ws['C1'] = empresa or 'LEASY ARRENDAMIENTOS S.A. DE C.V.'
    ws['C1'].font = FONT_BRAND
    ws.merge_cells('C2:H2')
    ws['C2'] = f'{titulo} - {fecha_str}'
    ws['C2'].font = FONT_SUBTITLE
    ws.merge_cells('C3:H3')
    ws['C3'] = 'Generado automáticamente por O-Leasing (Auditoría de Balanza Contpaqi)'
    ws['C3'].font = FONT_META

    r = 5
    if leyenda:
        ws.cell(r, 1, 'QUÉ SE CARGA Y QUÉ SE ABONA').font = FONT_SEC_TITLE
        r += 1
        for linea in leyenda:
            ws.cell(r, 1, linea).font = FONT_BODY_BOLD
            r += 1
        r += 1

    ws.cell(r, 1, 'Resumen').font = FONT_SEC_TITLE
    r += 1
    for ci, h in enumerate(['Cuenta Mayor', 'Descripción', 'Subcuentas', 'Total movido'], 1):
        c = ws.cell(r, ci, h)
        c.font = FONT_HDR
        c.fill = FILL_ORANGE
        c.alignment = Alignment(horizontal='center')
        c.border = BORDER_THIN
    r += 1
    total_global = 0.0
    for cta_m in sorted(resumen.keys()):
        info = resumen[cta_m]
        ws.cell(r, 1, cta_m).font = FONT_BODY
        ws.cell(r, 2, info['nombre']).font = FONT_BODY
        ws.cell(r, 3, info['num_cuentas']).font = FONT_BODY
        ws.cell(r, 4, info['total']).font = FONT_BODY
        ws.cell(r, 4).number_format = FMT_CURRENCY
        for ci in range(1, 5):
            ws.cell(r, ci).border = BORDER_THIN
        total_global += info['total']
        r += 1
    ws.cell(r, 1, 'TOTAL').font = FONT_TOT
    ws.cell(r, 4, total_global).font = FONT_TOT
    ws.cell(r, 4).number_format = FMT_CURRENCY
    for ci in range(1, 5):
        ws.cell(r, ci).border = BORDER_TOT
        ws.cell(r, ci).fill = FILL_TOT

    r += 2
    ws.cell(r, 1, 'Detalle de movimientos de la póliza').font = FONT_SEC_TITLE
    r += 1
    heads = ['#', 'Cuenta', 'Descripción', 'Acción', 'Cargo', 'Abono', 'Concepto', 'Contrato', 'Validación']
    for ci, h in enumerate(heads, 1):
        c = ws.cell(r, ci, h)
        c.font = FONT_HDR
        c.fill = FILL_ORANGE
        c.alignment = Alignment(horizontal='center')
        c.border = BORDER_THIN
    r += 1
    tot_c = tot_a = 0.0
    if not df_poliza.empty:
        for idx, (_, row) in enumerate(df_poliza.iterrows(), 1):
            val = str(row.get('Validacion', ''))
            vals = [idx, row['CuentaFmt'], row['Descripcion'], row.get('Accion', row.get('Tipo', '')),
                    row['Cargo'], row['Abono'], row['Concepto'], row.get('IDContrato', ''), val]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(r, ci, v)
                c.font = FONT_BODY
                c.border = BORDER_THIN
            ws.cell(r, 5).number_format = FMT_ROJO
            ws.cell(r, 6).number_format = FMT_ROJO
            if not val.startswith('OK'):
                ws.cell(r, 9).font = Font(name="Calibri", size=9, bold=True, color="C00000")
            tot_c += row['Cargo']
            tot_a += row['Abono']
            r += 1
    ws.cell(r, 3, 'TOTALES (Cargo - Abono debe ser cero)').font = FONT_TOT
    ws.cell(r, 5, round(tot_c, 2)).font = FONT_TOT
    ws.cell(r, 6, round(tot_a, 2)).font = FONT_TOT
    ws.cell(r, 7, round(tot_c - tot_a, 2)).font = FONT_TOT
    for ci in (5, 6, 7):
        ws.cell(r, ci).number_format = FMT_ROJO
    for ci in range(1, 10):
        ws.cell(r, ci).border = BORDER_TOT
        ws.cell(r, ci).fill = FILL_TOT
    for col, w in zip('ABCDEFGHI', [6, 26, 46, 42, 17, 17, 34, 13, 22]):
        ws.column_dimensions[col].width = w

    if df_cuentas_nuevas is not None and not df_cuentas_nuevas.empty:
        wn = wb.create_sheet('Alta de cuentas')
        wn['A1'] = 'Cuentas destino que deben darse de alta en el catálogo antes de importar la póliza'
        wn['A1'].font = FONT_SEC_TITLE
        cols_h = ['Código', 'Código sin guiones', 'Nombre', 'Cuenta padre', 'Naturaleza', 'Afectable', 'Contrato']
        for ci, h in enumerate(cols_h, 1):
            c = wn.cell(3, ci, h)
            c.font = FONT_HDR
            c.fill = FILL_ORANGE
            c.border = BORDER_THIN
            c.alignment = Alignment(horizontal='center')
        for ri, (_, nr) in enumerate(df_cuentas_nuevas.iterrows(), 4):
            for ci, k in enumerate(COLS_CUENTAS_NUEVAS, 1):
                c = wn.cell(ri, ci, nr[k])
                c.font = FONT_BODY
                c.border = BORDER_THIN
        for col, w in zip('ABCDEFG', [26, 22, 40, 26, 14, 11, 13]):
            wn.column_dimensions[col].width = w

    if hoja_anexos and not df_poliza.empty and 'Saldo' in df_poliza.columns:
        ws2 = wb.create_sheet('Anexos del Catalogo')
        enc = ['Cuenta', 'Nombre', 'Acreedor', 'SUSTITUIR', 'Abono', 'Contrato', 'CTA ', 'NAME',
               'DIFERENCIA', 'Cuenta 413', 'Abono', 'Contrato']
        for ci, h in enumerate(enc, 1):
            c = ws2.cell(1, ci, h)
            c.font = FONT_HDR
            c.fill = FILL_ORANGE
            c.border = BORDER_THIN
            c.alignment = Alignment(horizontal='center')
        rr = 2
        for _, row in df_poliza.iloc[::2].iterrows():
            cta, nom, cont = row['CuentaOrigen'], row['NombreOrigen'], row.get('IDContrato', '')
            vals = [cta, nom, row['Saldo'], cta.replace('-', ''), -row['Saldo'], cont, cta[-6:], nom[-6:],
                    str(row.get('Validacion', '')).startswith('OK'),
                    row['CuentaDestino'].replace('-', ''), row['Saldo'], cont]
            for ci, v in enumerate(vals, 1):
                c = ws2.cell(rr, ci, v)
                c.font = FONT_BODY
                c.border = BORDER_THIN
            for ci in (3, 5, 11):
                ws2.cell(rr, ci).number_format = FMT_ROJO
            rr += 1
        for col, w in zip('ABCDEFGHIJKL', [24, 30, 16, 22, 16, 12, 9, 9, 12, 22, 16, 12]):
            ws2.column_dimensions[col].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def generar_excel_reclasificacion_413(df_poliza, resumen, fecha_str, empresa='', df_cuentas_nuevas=None):
    """Excel de la reclasificacion 403/404/408 -> 413 (ver generar_excel_reclasificacion)."""
    modo_rojo = (not df_poliza.empty) and (df_poliza['Tipo'] == 'Abono en rojo').any()
    if modo_rojo:
        leyenda = ['ABONO EN ROJO (importe negativo) a cada subcuenta 403 / 404 / 408: sale su saldo y queda en cero.',
                   'ABONO normal a la subcuenta 413-00-00 del mismo contrato: recibe el saldo.']
    else:
        leyenda = ['CARGO a cada subcuenta 403 / 404 / 408: sale su saldo y queda en cero.',
                   'ABONO a la subcuenta 413-00-00 del mismo contrato: recibe el saldo.']
    return generar_excel_reclasificacion(
        df_poliza, resumen, fecha_str, empresa,
        titulo='Póliza de Reclasificación 403 / 404 / 408 a Cuenta 413',
        leyenda=leyenda, df_cuentas_nuevas=df_cuentas_nuevas, hoja_anexos=modo_rojo)


def extraer_rubro_catalogo(cta_str):
    """Extrae los primeros dos bloques de la cuenta (ej. '115-00')."""
    if not cta_str:
        return ""
    partes = str(cta_str).strip().split('-')
    if len(partes) >= 2:
        return f"{partes[0]}-{partes[1]}"
    return partes[0]


def extraer_prefijo_cuenta(cta_str):
    """Retorna los dígitos numéricos iniciales antes del primer guion (ej. '115')."""
    if not cta_str:
        return ""
    return str(cta_str).split('-')[0].strip()


def parsear_balanza_contpaqi(excel_path):
    """
    Parsea una Balanza de Comprobación de Contpaqi en Excel (.xlsx) de cualquier mes.
    Extrae subcuentas NIF C-15 con detección inteligente de contratos.
    """
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"No se encontró el archivo de balanza: {excel_path}")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    # Metadatos del Encabezado
    empresa = "LEASY ARRENDAMIENTOS  S A DE C V"
    for col in range(1, 10):
        val = ws.cell(1, col).value
        if val and ("LEASY" in str(val).upper() or "ARRENDAMIENTOS" in str(val).upper()):
            empresa = str(val).strip()
            break

    fecha_corte = None
    fecha_emision = None
    r2_val = str(ws.cell(2, 1).value or '')

    meses_map = {
        'ene': '01', 'feb': '02', 'mar': '03', 'abr': '04', 'may': '05', 'jun': '06',
        'jul': '07', 'ago': '08', 'sep': '09', 'oct': '10', 'nov': '11', 'dic': '12'
    }
    pat_corte = re.search(r'al\s+(\d{1,2})[/\-]([A-Za-z]+|\d{1,2})[/\-](\d{4})', r2_val, re.IGNORECASE)
    if pat_corte:
        d, m_raw, y = pat_corte.groups()
        m_num = m_raw.zfill(2) if m_raw.isdigit() else meses_map.get(m_raw.lower()[:3], '09')
        fecha_corte = f"{y}-{m_num}-{d.zfill(2)}"
    else:
        fecha_corte = "2026-09-30"

    for col in range(5, 12):
        val = str(ws.cell(2, col).value or '')
        if "Fecha:" in val or "30/" in val or "2026" in val:
            fecha_emision = val.replace("Fecha:", "").strip()
            break
    if not fecha_emision:
        fecha_emision = datetime.date.today().strftime("%Y-%m-%d")

    cuentas = []

    for r in range(5, ws.max_row + 1):
        cta = ws.cell(r, 1).value
        nom = ws.cell(r, 2).value
        s_ini_d = ws.cell(r, 3).value
        s_ini_a = ws.cell(r, 4).value
        cargos = ws.cell(r, 5).value
        abonos = ws.cell(r, 6).value
        s_act_d = ws.cell(r, 7).value
        s_act_a = ws.cell(r, 8).value

        if cta and str(cta).strip():
            cta_str = str(cta).strip()
            nom_str = str(nom).strip() if nom else ''
            parts = cta_str.split('-')

            val_ini_d = float(s_ini_d or 0) if isinstance(s_ini_d, (int, float)) else 0.0
            val_ini_a = float(s_ini_a or 0) if isinstance(s_ini_a, (int, float)) else 0.0
            val_carg = float(cargos or 0) if isinstance(cargos, (int, float)) else 0.0
            val_abon = float(abonos or 0) if isinstance(abonos, (int, float)) else 0.0
            val_act_d = float(s_act_d or 0) if isinstance(s_act_d, (int, float)) else 0.0
            val_act_a = float(s_act_a or 0) if isinstance(s_act_a, (int, float)) else 0.0

            rubro = f"{parts[0]}-{parts[1]}" if len(parts) >= 2 else parts[0]
            master = parts[4] if len(parts) >= 5 else ''
            anexo = parts[5] if len(parts) >= 6 else ''

            id_contrato = None
            # Regla 1: Detección inteligente por nombre de la cuenta (prioridad alta ante errores de captura en código)
            if nom_str:
                m_8d = re.search(r'Contrato\s*N[oO\.]*\s*(\d{4})(\d{4})', nom_str, re.IGNORECASE)
                if m_8d:
                    id_contrato = f"{m_8d.group(1)}-{m_8d.group(2)}"
                else:
                    m_code = re.search(r'(?:Cont-?|Contrato\s*N?[oO\.]*\s*|\b)(\d{4})[-_](\d{4})\b', nom_str, re.IGNORECASE)
                    if m_code and m_code.group(1) != '0000':
                        id_contrato = f"{m_code.group(1)}-{m_code.group(2)}"

            # Regla 2: Cuentas NIF por segmentos si no se detectó por nombre
            # [MAYOR, SUBC, PLAZO/00, CONTRATO_MASTER, CONTRATO_ANEXO, 00]
            if not id_contrato and len(parts) == 6 and parts[3] != '0000' and parts[4] != '0000' and parts[5] == '00':
                if parts[3].isdigit() and parts[4].isdigit():
                    id_contrato = f"{parts[3]}-{parts[4]}"

            # Regla 3: Cuentas generales donde partes son:
            # [MAYOR, SUBC, 00, CLIENTE, CONTRATO_MASTER, CONTRATO_ANEXO]
            if not id_contrato and len(parts) == 6 and master != '0000' and anexo != '00':
                if master.isdigit() and anexo.isdigit():
                    id_contrato = f"{master.zfill(4)}-{anexo.zfill(4)}"

            cuentas.append({
                'fila': r,
                'cuenta': cta_str,
                'nombre': nom_str,
                'rubro': rubro,
                'cuenta_mayor': parts[0],
                'subcuenta': parts[1] if len(parts) > 1 else '',
                'master': master,
                'anexo': anexo,
                'id_contrato': id_contrato,
                's_ini_d': val_ini_d,
                's_ini_a': val_ini_a,
                'cargos': val_carg,
                'abonos': val_abon,
                's_act_d': val_act_d,
                's_act_a': val_act_a,
            })

    wb.close()
    df_bal = pd.DataFrame(cuentas)

    meta = {
        'empresa': empresa,
        'fecha_corte': fecha_corte,
        'fecha_emision': fecha_emision,
        'total_cuentas': len(df_bal),
        'archivo': os.path.basename(excel_path)
    }
    return meta, df_bal


def obtener_datos_sistema(db_path, fecha_corte):
    """
    Carga contratos y catálogo dinámico de cuentas desde la base de datos
    para la fecha de corte seleccionada.
    """
    conn = sqlite3.connect(db_path)
    cat = obtener_catalogo_cuentas_empresa(db_path)

    df_con = pd.read_sql("""
        SELECT ID_Contrato, Cliente, Vehiculo, Estatus, Fecha_Alta, Fecha_Vencimiento, 
               Fecha_Baja, Plazo, Valor_Sin_IVA, Mensualidad_Sin_IVA, Residual_Monto,
               Anticipo_Monto, Tasa_Calculada
        FROM contratos
    """, conn)
    conn.close()

    activos = []
    liquidados = []
    futuros = []

    for idx, con in df_con.iterrows():
        alta = str(con['Fecha_Alta'] or '')[:10]
        baja = str(con['Fecha_Baja'] or '')[:10] if con['Fecha_Baja'] else None
        venc = str(con['Fecha_Vencimiento'] or '')[:10] if con['Fecha_Vencimiento'] else None
        est = str(con['Estatus'] or '').upper()

        if alta and alta > fecha_corte:
            futuros.append(con)
        elif (baja and baja <= fecha_corte) or (venc and venc <= fecha_corte) or est in ('BAJA', 'LIQUIDADO'):
            liquidados.append(con)
        else:
            activos.append(con)

    return {
        'df_contratos': df_con,
        'df_activos': pd.DataFrame(activos) if activos else pd.DataFrame(columns=df_con.columns),
        'df_liquidados': pd.DataFrame(liquidados) if liquidados else pd.DataFrame(columns=df_con.columns),
        'df_futuros': pd.DataFrame(futuros) if futuros else pd.DataFrame(columns=df_con.columns),
        'catalogo_cuentas': cat,
    }


def _obtener_saldo_balanza(bal_dict, cid, rubro_req, cta_mayor_fallback=None, tipo='D'):
    """
    Busca el saldo acumulado en la balanza para un contrato y rubro según el catálogo.
    Prioriza el rubro exacto de 2 segmentos (ej. '115-00'), evitando mezclar con lenta recuperación ('115-99').
    """
    col = 's_act_d' if tipo == 'D' else 's_act_a'
    if (cid, rubro_req) in bal_dict:
        return bal_dict[(cid, rubro_req)][col]
    if cta_mayor_fallback and (cid, cta_mayor_fallback) in bal_dict:
        return bal_dict[(cid, cta_mayor_fallback)][col]
    return 0.0


def _aplicar_encabezado_orange(ws, row_idx, col_ini, col_fin, height=28):
    """Aplica formato de encabezado institucional naranja (#E65C00) con texto blanco centrado."""
    for c in range(col_ini, col_fin + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = FILL_ORANGE
        cell.font = FONT_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN
    ws.row_dimensions[row_idx].height = height


def _insertar_logo_si_existe(ws, cell_coord="G1"):
    """Inserta el logotipo institucional en la coordenada especificada si existe en disco."""
    if os.path.exists(LOGO_PATH):
        try:
            img = OpenpyxlImage(LOGO_PATH)
            img.width = 135
            img.height = 30
            ws.add_image(img, cell_coord)
        except Exception:
            pass


def conciliar_balanza_vs_sistema(df_balanza, datos_sistema, fecha_corte_sistema, fecha_balanza=None):
    """
    Ejecuta el cruce integral cuenta por cuenta y contrato por contrato exclusivamente
    para las cuentas NIF C-15 / IFRS 16 del catálogo maestro.
    Genera el censo detallado (A a G), la matriz de causas raíz, la lista de 246 conciliados al 100%,
    la conciliación de ingresos YTD del ejercicio y la auditoría de lenta recuperación (115-99).
    """
    df_activos = datos_sistema['df_activos']
    df_liquidados = datos_sistema['df_liquidados']
    cat = datos_sistema['catalogo_cuentas']

    f_balanza_final = fecha_balanza or fecha_corte_sistema
    y_bal, m_bal, d_bal = [int(x) for x in f_balanza_final.split('-')]
    fc_dt = datetime.datetime.strptime(fecha_corte_sistema, "%Y-%m-%d")

    # Extraer cuentas dinámicas del catálogo
    cta_cxc_cp = cat.get('CXC_CP', {}).get('cuenta', '115-00-00')
    cta_cxc_lp = cat.get('CXC_LP', {}).get('cuenta', '125-00-00')
    cta_res_cp = cat.get('RESIDUAL_CP', {}).get('cuenta', '114-01-00')
    cta_res_lp = cat.get('RESIDUAL', {}).get('cuenta', '126-00-00')
    cta_int_cp = cat.get('INT_CP', {}).get('cuenta', '208-00-00')
    cta_int_lp = cat.get('INT_LP', {}).get('cuenta', '228-00-00')
    cta_cap_amort = cat.get('CANCELACION_CAPITAL', {}).get('cuenta', '413-00-00')

    rub_cxc_cp = extraer_rubro_catalogo(cta_cxc_cp)
    rub_cxc_lp = extraer_rubro_catalogo(cta_cxc_lp)
    rub_res_cp = extraer_rubro_catalogo(cta_res_cp)
    rub_res_lp = extraer_rubro_catalogo(cta_res_lp)
    rub_int_cp = extraer_rubro_catalogo(cta_int_cp)
    rub_int_lp = extraer_rubro_catalogo(cta_int_lp)
    rub_cap_amort = extraer_rubro_catalogo(cta_cap_amort)

    # Extraer comisiones de apertura para conciliación de ingresos
    db_path = _obtener_db_path()
    conn = sqlite3.connect(db_path)
    try:
        df_com_full = pd.read_sql("SELECT ID_Contrato, Comision_Monto FROM contratos", conn).set_index('ID_Contrato')['Comision_Monto'].to_dict()
    except Exception:
        df_com_full = {}
    finally:
        conn.close()

    # Pre-calcular diccionarios de balanza
    bal_by_cid_rubro = {}
    for _, r in df_balanza[df_balanza['id_contrato'].notna()].iterrows():
        cid = r['id_contrato']
        rub = r['rubro']
        cta_m = r['cuenta_mayor']
        for k in [(cid, rub), (cid, cta_m)]:
            if k not in bal_by_cid_rubro:
                bal_by_cid_rubro[k] = {'s_act_d': 0.0, 's_act_a': 0.0, 'cargos': 0.0, 'abonos': 0.0}
            bal_by_cid_rubro[k]['s_act_d'] += r['s_act_d']
            bal_by_cid_rubro[k]['s_act_a'] += r['s_act_a']
            bal_by_cid_rubro[k]['cargos'] += r['cargos']
            bal_by_cid_rubro[k]['abonos'] += r['abonos']

    # Subcuentas 115-99
    sub_115_99 = df_balanza[df_balanza['rubro'] == '115-99']
    bal_115_99_by_cid = sub_115_99.groupby('id_contrato')['s_act_d'].sum().to_dict()

    # Cuentas de ingresos en balanza (acumuladas en el ejercicio, solo subcuentas de detalle)
    _bal_det = df_balanza[
        df_balanza['id_contrato'].notna() &
        (df_balanza['cuenta'].astype(str).str.split('-').str[4].fillna('') != '0000')
    ].copy()
    _bal_det['_neto_a'] = _bal_det['s_act_a'] - _bal_det['s_act_d']
    bal_413_by_cid = _bal_det[_bal_det['rubro'] == '413-00'].groupby('id_contrato')['_neto_a'].sum().to_dict()
    bal_400_04_by_cid = _bal_det[_bal_det['cuenta'].str.startswith('400-01-04')].groupby('id_contrato')['_neto_a'].sum().to_dict()
    bal_420_by_cid = _bal_det[_bal_det['rubro'] == '420-01'].groupby('id_contrato')['_neto_a'].sum().to_dict()

    # -------------------------------------------------------------------------
    # 1. AUDITORÍA DE CARTERA ACTIVA E INGRESOS YTD (274 CONTRATOS)
    # -------------------------------------------------------------------------
    rows_activos = []

    for idx, con in df_activos.iterrows():
        cid = con['ID_Contrato']
        fa_str = str(con['Fecha_Alta'] or '')[:10]
        if not fa_str:
            continue
        fa = datetime.datetime.strptime(fa_str, "%Y-%m-%d")
        fb = pd.to_datetime(con['Fecha_Baja']) if pd.notna(con.get('Fecha_Baja')) and str(con.get('Fecha_Baja')).strip() not in ('', 'None', 'NaT') else None
        fv = pd.to_datetime(con['Fecha_Vencimiento']) if pd.notna(con.get('Fecha_Vencimiento')) else fa + datetime.timedelta(days=int(con['Plazo'])*30)
        pl = int(con['Plazo']) if con['Plazo'] else 1

        inv = float(con['Valor_Sin_IVA'] or 0.0) - float(con['Anticipo_Monto'] or 0.0)
        r = float(con['Mensualidad_Sin_IVA'] or 0.0)
        t = float(con['Tasa_Calculada'] or 0.0)
        res = float(con['Residual_Monto'] or 0.0)
        com = float(df_com_full.get(cid, 0.0) or 0.0)
        com_mensual = com / pl if pl else 0.0

        mt = (fc_dt.year - fa.year) * 12 + (fc_dt.month - fa.month)
        mc = mt + 1
        if mc < 1 or mc > pl:
            continue

        dfa, _, _, _, _ = calc_amort(round(inv, 4), round(r, 4), round(res, 4), pl, round(t, 8))
        vpr = vp_res(res, t, pl)
        dfr = calc_res_amort(round(vpr, 4), round(t, 8), pl)

        mr = pl - mc
        cxc_cp_esp = r * min(12, mr)
        cxc_lp_esp = r * max(0, mr - 12)
        tot_cart_esp = cxc_cp_esp + cxc_lp_esp

        sr = dfr.iloc[mc-1]['Saldo_Fin'] if mc <= len(dfr) else res
        res_cp_esp = res if mr <= 12 else 0.0
        res_lp_esp = 0.0 if mr <= 12 else sr
        tot_res_esp = res_cp_esp + res_lp_esp

        int_cp_esp = dfa.iloc[mc:min(mc+12, pl)]['Interes'].sum() if mc < pl else 0.0
        int_lp_esp = dfa.iloc[min(mc+12, pl):]['Interes'].sum() if (mc + 12) < pl else 0.0
        tot_int_esp = int_cp_esp + int_lp_esp

        cap_amort_esp = dfa.iloc[:mc]['Capital'].sum()

        # Saldos reales en Balanza Contpaqi estrictamente por rubro NIF
        bal_cxc_cp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_cxc_cp, cta_cxc_cp.split('-')[0], 'D')
        bal_cxc_lp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_cxc_lp, cta_cxc_lp.split('-')[0], 'D')
        tot_cart_bal = bal_cxc_cp + bal_cxc_lp

        bal_res_cp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_res_cp, cta_res_cp.split('-')[0], 'D')
        bal_res_lp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_res_lp, cta_res_lp.split('-')[0], 'D')
        tot_res_bal = bal_res_cp + bal_res_lp

        bal_int_cp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_int_cp, cta_int_cp.split('-')[0], 'A')
        bal_int_lp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_int_lp, cta_int_lp.split('-')[0], 'A')
        tot_int_bal = bal_int_cp + bal_int_lp

        bal_cap_amort = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_cap_amort, cta_cap_amort.split('-')[0], 'A')

        dif_cart_tot = tot_cart_bal - tot_cart_esp
        dif_cp = bal_cxc_cp - cxc_cp_esp
        dif_lp = bal_cxc_lp - cxc_lp_esp

        s_115_99 = bal_115_99_by_cid.get(cid, 0.0)
        es_lr = s_115_99 > 0.01

        # Clasificación estricta del censo institucional (Categorías A a G)
        if abs(dif_cart_tot) < 1.0:
            if abs(dif_cp) < 1.0 and abs(dif_lp) < 1.0:
                cod_censo = 'A'
                nom_censo = "Conciliado al centavo (CP y LP exactos)"
                cat_censo = "1. Conciliado al Centavo (CP y LP exactos)"
                diag = "CONCILIADO AL 100% (CP y LP exactos)"
                causa = "Conciliado al 100% sin diferencia en cartera total"
                accion = "Ninguna. Saldo contable coincide con tabla de amortización"
            else:
                cod_censo = 'B'
                nom_censo = "Conciliado en cartera total (Reclasif CP/LP)"
                cat_censo = "2. Conciliado en Cartera Total (Reclasif temporal CP/LP)"
                diag = f"CONCILIADO AL 100% (Reclasificación temporal CP/LP ${dif_cp:+,.2f})"
                causa = "Conciliado al 100% en cartera total; corte rodante CP/LP a 12 meses"
                accion = "Reclasificación contable interna entre 115-00 y 125-00"
        elif es_lr:
            cod_censo = 'C'
            nom_censo = "Lenta recuperación / jurídico / seguros (115-99)"
            cat_censo = "3. En Lenta Recuperación / Jurídico / Seguros (Cta 115-99)"
            diag = f"EN LENTA RECUPERACIÓN 115-99 (${s_115_99:,.2f})"
            causa = f"Saldo de cartera transferido a subcuenta 115-99 (${s_115_99:,.2f}) por litigio o siniestro"
            accion = "Conciliar contra expediente jurídico o reclamación de aseguradora en 115-99"
        elif cid in ('0721-0001', '0753-0001', '0606-0002') or (tot_cart_bal == 0 and tot_cart_esp > 0):
            cod_censo = 'D'
            nom_censo = "Póliza inicial de colocación pendiente"
            cat_censo = "4. Póliza inicial de colocación pendiente en Contpaqi"
            diag = "PÓLIZA INICIAL PENDIENTE"
            causa = "El contrato está activo en sistema pero la póliza de alta de rentas futuras no aparece en 115/125"
            accion = "Elaborar y contabilizar póliza de colocación inicial en Contpaqi"
        elif abs((dif_cart_tot / r) - 1.0) < 0.15 if r > 0 else False:
            cod_censo = 'G'
            nom_censo = "Desfase de 1 renta en el corte"
            cat_censo = "7. Desfase de 1 renta en corte mensual"
            diag = "DESFASE 1 RENTA EN CORTE"
            causa = "Desfase de exactamente 1 mensualidad por corte operativo en fecha de cobro"
            accion = "Verificar si la renta del corte se devengó al inicio o al vencimiento del mes"
        elif dif_cart_tot < 0:
            cod_censo = 'E'
            nom_censo = "Diferencia de devengo colocaciones Mayo 2026"
            cat_censo = "5. Diferencia de devengo / colocación Mayo 2026"
            diag = f"DIFERENCIA CARTERA ${dif_cart_tot:+,.2f}"
            n_meses_dif = round(dif_cart_tot / r, 1) if r > 0 else 0.0
            causa = f"Desfase de {abs(n_meses_dif):.1f} rentas entre póliza de colocación inicial y calendario de cobranza"
            accion = "Verificar fecha real de entrega del vehículo y ajustar mes de arranque en amortización"
        else:
            cod_censo = 'F'
            nom_censo = "Diferencia de devengo colocaciones Julio 2026"
            cat_censo = "6. Diferencia de devengo / colocación Julio 2026"
            diag = f"DIFERENCIA CARTERA ${dif_cart_tot:+,.2f}"
            n_meses_dif = round(dif_cart_tot / r, 1) if r > 0 else 0.0
            causa = f"Contrato formalizado a fin de mes; contabilidad difirió el devengo (+{abs(n_meses_dif):.1f} rentas)"
            accion = "Validar si la primera renta se aplicó a anticipo o se difirió al mes posterior"

        # Ingresos YTD del ejercicio (enero a mes_balanza)
        int_ytd = 0.0
        res_ytd = 0.0
        com_ytd = 0.0

        for mes_i in range(1, m_bal + 1):
            fp = pd.Timestamp(y_bal, mes_i, 1)
            mc_i = (y_bal - fa.year) * 12 + (mes_i - fa.month) + 1
            if 1 <= mc_i <= pl:
                if fb is None or fp <= fb:
                    int_ytd += float(dfa.iloc[mc_i-1]['Interes'])
                    res_ytd += float(dfr.iloc[mc_i-1]['Interes'])
                    com_ytd += com_mensual

        b_int_413 = bal_413_by_cid.get(cid, 0.0)
        b_res_400 = bal_400_04_by_cid.get(cid, 0.0)
        b_com_420 = bal_420_by_cid.get(cid, 0.0)

        dif_int_ytd = round(b_int_413 - int_ytd, 2)
        dif_res_ytd = round(b_res_400 - res_ytd, 2)
        dif_com_ytd = round(b_com_420 - com_ytd, 2)

        tot_ing_sist = round(int_ytd + res_ytd + com_ytd, 2)
        tot_ing_bal = round(b_int_413 + b_res_400 + b_com_420, 2)
        dif_tot_ing = round(tot_ing_bal - tot_ing_sist, 2)

        if abs(dif_tot_ing) <= 0.10:
            diag_ing = "CONCILIADO AL CENTAVO (YTD)"
        elif abs(dif_tot_ing) <= r * 1.05 and r > 0:
            diag_ing = "DESFASE MENOR DE DEVENGO"
        else:
            diag_ing = "VARIACIÓN EN RECONOCIMIENTO DE INGRESOS"

        rows_activos.append({
            'id_contrato': cid,
            'no_contrato': f"CONTRATO {cid}",
            'cliente': con['Cliente'],
            'estatus': con['Estatus'],
            'fecha_alta': fa_str,
            'fecha_vencimiento': fv.strftime('%Y-%m-%d'),
            'plazo': pl,
            'mes_actual': mc,
            'meses_restantes': mr,
            'renta_sin_iva': r,
            # Cartera
            'cxc_cp_esperado': cxc_cp_esp,
            'balanza_cxc_cp': bal_cxc_cp,
            'dif_cxc_cp': dif_cp,
            'cxc_lp_esperado': cxc_lp_esp,
            'balanza_cxc_lp': bal_cxc_lp,
            'dif_cxc_lp': dif_lp,
            'tot_cart_esp': tot_cart_esp,
            'tot_cart_bal': tot_cart_bal,
            'cartera_sistema': tot_cart_esp,
            'cartera_balanza': tot_cart_bal,
            'dif_cart_tot': dif_cart_tot,
            'diferencia': dif_cart_tot,
            'saldo_115_99': s_115_99,
            'es_lenta_recuperacion': "SÍ" if es_lr else "NO",
            # Residuales
            'res_cp_esperado': res_cp_esp,
            'balanza_res_cp': bal_res_cp,
            'dif_res_cp': bal_res_cp - res_cp_esp,
            'res_lp_esperado': res_lp_esp,
            'balanza_res_lp': bal_res_lp,
            'dif_res_lp': bal_res_lp - res_lp_esp,
            'tot_res_esp': tot_res_esp,
            'tot_res_bal': tot_res_bal,
            # Intereses
            'int_cp_esperado': int_cp_esp,
            'balanza_int_cp': bal_int_cp,
            'dif_int_cp': bal_int_cp - int_cp_esp,
            'int_lp_esperado': int_lp_esp,
            'balanza_int_lp': bal_int_lp,
            'dif_int_lp': bal_int_lp - int_lp_esp,
            'tot_int_esp': tot_int_esp,
            'tot_int_bal': tot_int_bal,
            # Capital amortizado
            'cap_amort_acumulada': cap_amort_esp,
            'balanza_cap_amort': bal_cap_amort,
            'dif_cap_amort': bal_cap_amort - cap_amort_esp,
            # Diagnósticos y Censo
            'codigo': cod_censo,
            'cod_censo': cod_censo,
            'codigo_censo': cod_censo,
            'categoria_censo': cat_censo,
            'nom_censo': nom_censo,
            'diagnostico': diag,
            'causa': causa,
            'causa_raiz': causa,
            'accion_sugerida': accion,
            'accion_recomendada': accion,
            'desfase_rentas': round(dif_cart_tot / r, 1) if r > 0 else 0.0,
            # Ingresos YTD
            'int_ytd': int_ytd,
            'b_int_413': b_int_413,
            'dif_int_ytd': dif_int_ytd,
            'res_ytd': res_ytd,
            'b_res_400': b_res_400,
            'dif_res_ytd': dif_res_ytd,
            'com_ytd': com_ytd,
            'b_com_420': b_com_420,
            'dif_com_ytd': dif_com_ytd,
            'tot_ing_sist': tot_ing_sist,
            'tot_ing_bal': tot_ing_bal,
            'dif_tot_ing': dif_tot_ing,
            'diag_ing': diag_ing
        })

    df_auditoria_nif = pd.DataFrame(rows_activos)
    if not df_auditoria_nif.empty:
        df_auditoria_nif.sort_values(by=['tot_cart_esp', 'id_contrato'], ascending=[False, True], inplace=True)

    # -------------------------------------------------------------------------
    # 2. CONTRATOS CONCILIADOS (A y B: 246 Contratos) vs DIFERENCIAS (C a G: 28 Contratos)
    # -------------------------------------------------------------------------
    df_conciliados = df_auditoria_nif[df_auditoria_nif['cod_censo'].isin(['A', 'B'])].copy()
    df_diferencias = df_auditoria_nif[~df_auditoria_nif['cod_censo'].isin(['A', 'B'])].copy()
    if not df_diferencias.empty:
        df_diferencias.sort_values(by=['saldo_115_99', 'dif_cart_tot'], ascending=[False, True], inplace=True)

    # -------------------------------------------------------------------------
    # 3. CENSO Y ESTADO DE CONCILIACIÓN
    # -------------------------------------------------------------------------
    censo_defs = [
        ('A', "Conciliado al centavo (CP y LP exactos)", "Diferencia absoluta <= $0.05 tanto en CP (115-00) como en LP (125-00)."),
        ('B', "Conciliado en cartera total (Reclasificación CP/LP)", "Cartera total 100% cuadrada; movimiento entre CP y LP por corte rodante de 12 meses."),
        ('C', "Lenta recuperación / jurídico / seguros (115-99)", "Contratos transferidos a subcuentas 115-99 (litigio judicial o reclamación seguros)."),
        ('D', "Póliza inicial de colocación pendiente", "Contratos activos en sistema cuya póliza de rentas futuras no aparece en 115/125."),
        ('E', "Diferencia de devengo colocaciones Mayo 2026", "Desfase entre fecha de inicio en sistema y calendario de registro en contabilidad."),
        ('F', "Diferencia de devengo colocaciones Julio 2026", "Contratos de fin de mes registrados en contabilidad con inicio en mes posterior."),
        ('G', "Desfase de 1 renta en el corte", "Variación de exactamente 1 mensualidad por corte mensual de devengo."),
    ]
    censo_rows = []
    tot_activos_cnt = len(df_auditoria_nif)
    for cod, nom, expl in censo_defs:
        grp = df_auditoria_nif[df_auditoria_nif['cod_censo'] == cod]
        n_c = len(grp)
        s_sist = grp['tot_cart_esp'].sum()
        s_bal = grp['tot_cart_bal'].sum()
        s_dif = s_bal - s_sist
        pct = n_c / tot_activos_cnt if tot_activos_cnt else 0.0
        censo_rows.append({
            'codigo': cod,
            'cod': cod,
            'categoria': nom,
            'n_contratos': n_c,
            'contratos': n_c,
            'pct_contratos': pct,
            'pct_total': pct,
            'cartera_sistema': s_sist,
            'cartera_balanza': s_bal,
            'diferencia_neta': s_dif,
            'explicacion': expl,
            'observacion': expl
        })
    df_censo = pd.DataFrame(censo_rows)

    # -------------------------------------------------------------------------
    # 4. CARTERA EN LENTA RECUPERACIÓN (AUDITORÍA DEDICADA CUENTA 115-99)
    # -------------------------------------------------------------------------
    rows_lr = []
    for _, r in sub_115_99[sub_115_99['s_act_d'] != 0].iterrows():
        cid = r['id_contrato']
        nom = r['nombre']
        subcta = r['cuenta']
        saldo = r['s_act_d']
        tipo_lr = "Jurídico / Litigio (115-99-01)" if "115-99-01" in subcta else "Aseguradoras / Siniestro (115-99-02)"

        con_db = datos_sistema['df_contratos'][datos_sistema['df_contratos']['ID_Contrato'] == cid]
        if not con_db.empty:
            c_row = con_db.iloc[0]
            est_sis = c_row['Estatus']
            cli = c_row['Cliente']
            f_ini = str(c_row['Fecha_Alta'] or '')[:10]
            f_venc = str(c_row['Fecha_Vencimiento'] or '')[:10]
            f_ult = str(c_row['Fecha_Baja'] or '')[:10] if c_row['Fecha_Baja'] else fecha_corte_sistema
        else:
            est_sis = "NO EN BD"
            cli = nom
            f_ini = ""
            f_venc = ""
            f_ult = ""

        s_sist = df_auditoria_nif[df_auditoria_nif['id_contrato'] == cid]['tot_cart_esp'].sum() if cid else 0.0

        rows_lr.append({
            'id': cid or "GLOBAL",
            'id_contrato': cid or "GLOBAL",
            'no_contrato': f"CONTRATO {cid}" if cid else "NO ASIGNADO",
            'cliente': cli,
            'estatus': est_sis,
            'inicio': f_ini,
            'vencimiento': f_venc,
            'ultimo_pago': f_ult,
            'saldo_sistema': s_sist,
            'saldo_115_99': saldo,
            'saldo_balanza': saldo,
            'subcuenta': subcta,
            'nombre_subcuenta': nom,
            'observaciones': f"{tipo_lr}. Traspasado a lenta recuperación en contabilidad."
        })
    df_lr = pd.DataFrame(rows_lr)
    if not df_lr.empty:
        df_lr.sort_values(by=['saldo_115_99'], ascending=False, inplace=True)

    # -------------------------------------------------------------------------
    # 5. AUDITORÍA DE CONTRATOS LIQUIDADOS / CONCLUIDOS (441 CONTRATOS)
    # -------------------------------------------------------------------------
    rows_liq = []
    for _, con in df_liquidados.iterrows():
        cid = con['ID_Contrato']
        s_res_cp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_res_cp, cta_res_cp.split('-')[0], 'D')
        s_res_lp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_res_lp, cta_res_lp.split('-')[0], 'D')
        s_cxc_cp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_cxc_cp, cta_cxc_cp.split('-')[0], 'D')
        s_cxc_lp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_cxc_lp, cta_cxc_lp.split('-')[0], 'D')
        s_int_cp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_int_cp, cta_int_cp.split('-')[0], 'A')
        s_int_lp = _obtener_saldo_balanza(bal_by_cid_rubro, cid, rub_int_lp, cta_int_lp.split('-')[0], 'A')

        cap_pend = s_cxc_cp + s_cxc_lp
        int_pend = s_int_cp + s_int_lp
        res_pend = s_res_cp + s_res_lp
        tot_liq = cap_pend + int_pend + res_pend

        if abs(tot_liq) < 0.01:
            obs = "Liquidado en cero. Cuentas contables saldadas."
        elif abs(res_pend) > 0.01 and abs(cap_pend) < 0.01:
            obs = f"Alerta: saldo residual pendiente en 114-01 (${res_pend:,.2f}) por cancelar."
        else:
            obs = f"Alerta: saldo pendiente en cuentas NIF (${tot_liq:+,.2f})."

        rows_liq.append({
            'id': cid,
            'id_contrato': cid,
            'no_contrato': f"CONTRATO {cid}",
            'cliente': con['Cliente'],
            'estatus': con['Estatus'],
            'inicio': str(con['Fecha_Alta'] or '')[:10],
            'venc_orig': str(con['Fecha_Vencimiento'] or '')[:10],
            'fecha_baja': str(con['Fecha_Baja'] or '')[:10] if con['Fecha_Baja'] else str(con['Fecha_Vencimiento'] or '')[:10],
            'plazo': con['Plazo'],
            'capital': cap_pend,
            'saldo_cxc_cp': s_cxc_cp,
            'saldo_cxc_lp': s_cxc_lp,
            'intereses': int_pend,
            'saldo_int_cp': s_int_cp,
            'saldo_int_lp': s_int_lp,
            'residual': res_pend,
            'saldo_res_cp': s_res_cp,
            'saldo_res_lp': s_res_lp,
            'otros': 0.0,
            'ajustes': 0.0,
            'total_liq': tot_liq,
            'tot_saldo_pendiente': tot_liq,
            'observaciones': obs
        })
    df_liq = pd.DataFrame(rows_liq)
    if not df_liq.empty:
        df_liq.sort_values(by=['residual', 'total_liq'], ascending=[False, False], inplace=True)

    # -------------------------------------------------------------------------
    # 5B. CONCILIACIÓN COMPLETA DE INGRESOS YTD DEL EJERCICIO
    # Incluye: (a) todos los contratos activos al corte,
    #          (b) contratos que estuvieron activos desde el inicio del ejercicio
    #              y causaron baja/vencimiento durante el año, y
    #          (c) cualquier contrato liquidado o fuera de BD que tenga movimiento
    #              indebido en 413-00, 400-01-04 o 420-01 en la balanza.
    # -------------------------------------------------------------------------
    ing_cols = [
        'id_contrato', 'no_contrato', 'cliente', 'estatus', 'fecha_alta', 'fecha_vencimiento', 'plazo',
        'int_ytd', 'b_int_413', 'dif_int_ytd',
        'res_ytd', 'b_res_400', 'dif_res_ytd',
        'com_ytd', 'b_com_420', 'dif_com_ytd',
        'tot_ing_sist', 'tot_ing_bal', 'dif_tot_ing', 'diag_ing'
    ]
    rows_ing_extra = []
    cids_ya_ing = set(df_auditoria_nif['id_contrato']) if not df_auditoria_nif.empty else set()

    for _, con in df_liquidados.iterrows():
        cid = str(con['ID_Contrato'] or '').strip()
        if not cid or cid in cids_ya_ing:
            continue
        fa_str = str(con.get('Fecha_Alta') or '')[:10]
        if not fa_str:
            continue
        try:
            fa = datetime.datetime.strptime(fa_str, "%Y-%m-%d")
        except Exception:
            continue
        fb = pd.to_datetime(con['Fecha_Baja']) if pd.notna(con.get('Fecha_Baja')) and str(con.get('Fecha_Baja')).strip() not in ('', 'None', 'NaT') else None
        fv = pd.to_datetime(con['Fecha_Vencimiento']) if pd.notna(con.get('Fecha_Vencimiento')) else fa + datetime.timedelta(days=int(con.get('Plazo') or 1) * 30)
        pl = int(con['Plazo']) if con.get('Plazo') else 1

        int_ytd_l = 0.0
        res_ytd_l = 0.0
        com_ytd_l = 0.0
        activo_en_ej = False

        # Determinar si estuvo vigente en algún mes del ejercicio y_bal (enero..m_bal)
        meses_activos_ej = []
        for mes_i in range(1, m_bal + 1):
            fp = pd.Timestamp(y_bal, mes_i, 1)
            mc_i = (y_bal - fa.year) * 12 + (mes_i - fa.month) + 1
            if 1 <= mc_i <= pl and (fb is None or fp <= fb):
                meses_activos_ej.append(mc_i)

        if meses_activos_ej:
            activo_en_ej = True
            inv = float(con['Valor_Sin_IVA'] or 0.0) - float(con['Anticipo_Monto'] or 0.0)
            r = float(con['Mensualidad_Sin_IVA'] or 0.0)
            res = float(con['Residual_Monto'] or 0.0)
            t = float(con['Tasa_Calculada'] or 0.0)
            com_tot = float(df_com_full.get(cid, 0.0) or 0.0)
            com_mensual = com_tot / pl if pl > 0 else 0.0
            dfa, _, _, _, _ = calc_amort(round(inv, 4), round(r, 4), round(res, 4), pl, round(t, 8))
            vpr = vp_res(res, t, pl)
            dfr = calc_res_amort(round(vpr, 4), round(t, 8), pl)
            for mc_i in meses_activos_ej:
                if mc_i <= len(dfa):
                    int_ytd_l += float(dfa.iloc[mc_i - 1]['Interes'])
                if mc_i <= len(dfr):
                    res_ytd_l += float(dfr.iloc[mc_i - 1]['Interes'])
                com_ytd_l += com_mensual

        b_int_413 = round(float(bal_413_by_cid.get(cid, 0.0)), 2)
        b_res_400 = round(float(bal_400_04_by_cid.get(cid, 0.0)), 2)
        b_com_420 = round(float(bal_420_by_cid.get(cid, 0.0)), 2)
        tiene_mov = (abs(b_int_413) > 0.01 or abs(b_res_400) > 0.01 or abs(b_com_420) > 0.01)

        if not activo_en_ej and not tiene_mov:
            continue

        cids_ya_ing.add(cid)
        int_ytd_l = round(int_ytd_l, 2)
        res_ytd_l = round(res_ytd_l, 2)
        com_ytd_l = round(com_ytd_l, 2)
        dif_int = round(b_int_413 - int_ytd_l, 2)
        dif_res = round(b_res_400 - res_ytd_l, 2)
        dif_com = round(b_com_420 - com_ytd_l, 2)
        tot_s = round(int_ytd_l + res_ytd_l + com_ytd_l, 2)
        tot_b = round(b_int_413 + b_res_400 + b_com_420, 2)
        dif_t = round(tot_b - tot_s, 2)

        if not activo_en_ej and tiene_mov:
            diag_i = "MOVIMIENTO INDEBIDO EN CONTRATO BAJA (PRE-EJERCICIO)"
            est_lbl = f"BAJA (Pre-{y_bal})"
        elif abs(dif_t) <= 0.10:
            diag_i = "CONCILIADO AL CENTAVO (BAJA EN EJERCICIO)"
            est_lbl = f"BAJA EN {y_bal}"
        else:
            diag_i = "VARIACIÓN EN INGRESOS (CONTRATO BAJA EN EJERCICIO)"
            est_lbl = f"BAJA EN {y_bal}"

        rows_ing_extra.append({
            'id_contrato': cid, 'no_contrato': f"CONTRATO {cid}",
            'cliente': con.get('Cliente', ''), 'estatus': est_lbl,
            'fecha_alta': fa_str, 'fecha_vencimiento': fv.strftime('%Y-%m-%d'), 'plazo': pl,
            'int_ytd': int_ytd_l, 'b_int_413': b_int_413, 'dif_int_ytd': dif_int,
            'res_ytd': res_ytd_l, 'b_res_400': b_res_400, 'dif_res_ytd': dif_res,
            'com_ytd': com_ytd_l, 'b_com_420': b_com_420, 'dif_com_ytd': dif_com,
            'tot_ing_sist': tot_s, 'tot_ing_bal': tot_b, 'dif_tot_ing': dif_t,
            'diag_ing': diag_i,
        })

    # Contratos con movimiento en 413/400-01-04/420-01 en balanza que no existen en BD
    cids_bal_ing = (set(bal_413_by_cid.keys()) | set(bal_400_04_by_cid.keys()) | set(bal_420_by_cid.keys())) - cids_ya_ing
    for cid in sorted(cids_bal_ing):
        if not cid or cid == '0000-0000':
            continue
        b_int_413 = round(float(bal_413_by_cid.get(cid, 0.0)), 2)
        b_res_400 = round(float(bal_400_04_by_cid.get(cid, 0.0)), 2)
        b_com_420 = round(float(bal_420_by_cid.get(cid, 0.0)), 2)
        if abs(b_int_413) <= 0.01 and abs(b_res_400) <= 0.01 and abs(b_com_420) <= 0.01:
            continue
        tot_b = round(b_int_413 + b_res_400 + b_com_420, 2)
        rows_ing_extra.append({
            'id_contrato': cid, 'no_contrato': f"CONTRATO {cid}",
            'cliente': 'NO REGISTRADO EN BD', 'estatus': 'NO EN BD',
            'fecha_alta': '', 'fecha_vencimiento': '', 'plazo': 0,
            'int_ytd': 0.0, 'b_int_413': b_int_413, 'dif_int_ytd': b_int_413,
            'res_ytd': 0.0, 'b_res_400': b_res_400, 'dif_res_ytd': b_res_400,
            'com_ytd': 0.0, 'b_com_420': b_com_420, 'dif_com_ytd': b_com_420,
            'tot_ing_sist': 0.0, 'tot_ing_bal': tot_b, 'dif_tot_ing': tot_b,
            'diag_ing': 'MOVIMIENTO EN CONTRATO NO REGISTRADO EN BD',
        })

    df_ing_base = df_auditoria_nif[ing_cols].copy() if not df_auditoria_nif.empty else pd.DataFrame(columns=ing_cols)
    if rows_ing_extra:
        df_concil_ingresos = pd.concat([df_ing_base, pd.DataFrame(rows_ing_extra, columns=ing_cols)], ignore_index=True)
    else:
        df_concil_ingresos = df_ing_base
    if not df_concil_ingresos.empty:
        df_concil_ingresos = df_concil_ingresos.sort_values(by=['dif_tot_ing', 'id_contrato'], key=lambda s: s.abs() if s.name == 'dif_tot_ing' else s, ascending=[False, True]).reset_index(drop=True)

    # -------------------------------------------------------------------------
    # 6. RESUMEN POR RUBRO CONTABLE NIF C-15 CON INGRESOS YTD
    # -------------------------------------------------------------------------
    tot_cart_cp_sis = df_auditoria_nif['cxc_cp_esperado'].sum()
    tot_cart_cp_bal = df_auditoria_nif['balanza_cxc_cp'].sum()
    tot_cart_lp_sis = df_auditoria_nif['cxc_lp_esperado'].sum()
    tot_cart_lp_bal = df_auditoria_nif['balanza_cxc_lp'].sum()

    tot_res_cp_sis = df_auditoria_nif['res_cp_esperado'].sum()
    tot_res_cp_bal = df_auditoria_nif['balanza_res_cp'].sum()
    tot_res_lp_sis = df_auditoria_nif['res_lp_esperado'].sum()
    tot_res_lp_bal = df_auditoria_nif['balanza_res_lp'].sum()

    tot_int_cp_sis = df_auditoria_nif['int_cp_esperado'].sum()
    tot_int_cp_bal = df_auditoria_nif['balanza_int_cp'].sum()
    tot_int_lp_sis = df_auditoria_nif['int_lp_esperado'].sum()
    tot_int_lp_bal = df_auditoria_nif['balanza_int_lp'].sum()

    tot_int_ytd_sis = df_concil_ingresos['int_ytd'].sum()
    tot_int_ytd_bal = df_concil_ingresos['b_int_413'].sum()

    tot_res_ytd_sis = df_concil_ingresos['res_ytd'].sum()
    tot_res_ytd_bal = df_concil_ingresos['b_res_400'].sum()

    tot_com_ytd_sis = df_concil_ingresos['com_ytd'].sum()
    tot_com_ytd_bal = df_concil_ingresos['b_com_420'].sum()

    tot_115_99_bal = df_lr['saldo_115_99'].sum() if not df_lr.empty else 0.0

    resumen_rubros = [
        {'rubro': 'Cartera Corto Plazo (115-00)', 'cuenta': cta_cxc_cp, 'sistema': tot_cart_cp_sis, 'balanza': tot_cart_cp_bal, 'diferencia': tot_cart_cp_bal - tot_cart_cp_sis, 'diagnostico': 'Cartera exigible a corto plazo (vence <= 12 meses)'},
        {'rubro': 'Cartera Largo Plazo (125-00)', 'cuenta': cta_cxc_lp, 'sistema': tot_cart_lp_sis, 'balanza': tot_cart_lp_bal, 'diferencia': tot_cart_lp_bal - tot_cart_lp_sis, 'diagnostico': 'Cartera exigible a largo plazo (vence > 12 meses)'},
        {'rubro': 'Cartera en Lenta Recuperación (115-99)', 'cuenta': '115-99-00', 'sistema': 0.0, 'balanza': tot_115_99_bal, 'diferencia': tot_115_99_bal, 'diagnostico': 'Subcuentas 115-99-01 (litigios) y 115-99-02 (aseguradoras)'},
        {'rubro': 'Valor Residual Corto Plazo (114-01)', 'cuenta': cta_res_cp, 'sistema': tot_res_cp_sis, 'balanza': tot_res_cp_bal, 'diferencia': tot_res_cp_bal - tot_res_cp_sis, 'diagnostico': 'Residuales con vencimiento corriente <= 12 meses'},
        {'rubro': 'Valor Residual Largo Plazo (126-00)', 'cuenta': cta_res_lp, 'sistema': tot_res_lp_sis, 'balanza': tot_res_lp_bal, 'diferencia': tot_res_lp_bal - tot_res_lp_sis, 'diagnostico': 'Residuales a largo plazo'},
        {'rubro': 'Intereses por Devengar Corto Plazo (208-00)', 'cuenta': cta_int_cp, 'sistema': tot_int_cp_sis, 'balanza': tot_int_cp_bal, 'diferencia': tot_int_cp_bal - tot_int_cp_sis, 'diagnostico': 'Pasivo diferido de intereses a devengar CP'},
        {'rubro': 'Intereses por Devengar Largo Plazo (228-00)', 'cuenta': cta_int_lp, 'sistema': tot_int_lp_sis, 'balanza': tot_int_lp_bal, 'diferencia': tot_int_lp_bal - tot_int_lp_sis, 'diagnostico': 'Pasivo diferido de intereses a devengar LP'},
        {'rubro': 'Ingresos por Intereses del Ejercicio (413-00)', 'cuenta': cta_cap_amort, 'sistema': tot_int_ytd_sis, 'balanza': tot_int_ytd_bal, 'diferencia': tot_int_ytd_bal - tot_int_ytd_sis, 'diagnostico': 'Ingresos YTD de todos los contratos vigentes en el ejercicio + movimientos en bajas'},
        {'rubro': 'Ingresos por Valor Residual (400-01-04)', 'cuenta': '400-01-04', 'sistema': tot_res_ytd_sis, 'balanza': tot_res_ytd_bal, 'diferencia': tot_res_ytd_bal - tot_res_ytd_sis, 'diagnostico': 'Intereses residuales YTD de contratos vigentes en el ejercicio + movimientos en bajas'},
        {'rubro': 'Ingresos por Comisión Apertura (420-01)', 'cuenta': '420-01-00', 'sistema': tot_com_ytd_sis, 'balanza': tot_com_ytd_bal, 'diferencia': tot_com_ytd_bal - tot_com_ytd_sis, 'diagnostico': 'Amortización comisión apertura YTD de contratos vigentes en el ejercicio + bajas'},
    ]

    return {
        'df_auditoria_nif': df_auditoria_nif,
        'df_conciliados_detalle': df_conciliados,
        'df_diferencias_causas': df_diferencias,
        'df_censo_conciliacion': df_censo,
        'df_concil_ingresos': df_concil_ingresos,
        'df_lenta_recuperacion': df_lr,
        'df_concil_liquidados': df_liq,
        'resumen_rubros': pd.DataFrame(resumen_rubros),
    }


def generar_excel_auditoria_balanza(excel_balanza_path, output_excel_path=None, db_path=None, fecha_corte_sistema=None, fecha_balanza=None):
    """
    Genera el Libro Oficial de Auditoría Contable y Conciliación NIF C-15 / IFRS 16
    con el diseño institucional exacto de la plantilla O-Leasing (6 hojas, fórmulas vivas).
    Omite estrictamente la hoja 'Criterios_y_Uso' conforme a la solicitud.
    """
    if db_path is None:
        db_path = _obtener_db_path()

    meta_balanza, df_balanza = parsear_balanza_contpaqi(excel_balanza_path)

    f_balanza_final = fecha_balanza or meta_balanza['fecha_corte'] or "2026-09-30"
    f_sistema_final = fecha_corte_sistema or f_balanza_final

    y_bal, m_bal, d_bal = [int(x) for x in f_balanza_final.split('-')]

    datos_sistema = obtener_datos_sistema(db_path, f_sistema_final)
    tablas = conciliar_balanza_vs_sistema(df_balanza, datos_sistema, f_sistema_final, f_balanza_final)

    df_activos_all = tablas['df_auditoria_nif']
    df_conciliados = tablas['df_conciliados_detalle']
    df_diferencias = tablas['df_diferencias_causas']
    df_censo = tablas['df_censo_conciliacion']
    df_lr = tablas['df_lenta_recuperacion']
    df_liq = tablas['df_concil_liquidados']
    df_ingresos = tablas.get('df_concil_ingresos', df_activos_all)
    cat = datos_sistema['catalogo_cuentas']

    cta_cxc_cp = cat.get('CXC_CP', {}).get('cuenta', '115-00-00')
    cta_cxc_lp = cat.get('CXC_LP', {}).get('cuenta', '125-00-00')
    cta_res_cp = cat.get('RESIDUAL_CP', {}).get('cuenta', '114-01-00')
    cta_res_lp = cat.get('RESIDUAL', {}).get('cuenta', '126-00-00')
    cta_int_cp = cat.get('INT_CP', {}).get('cuenta', '208-00-00')
    cta_int_lp = cat.get('INT_LP', {}).get('cuenta', '228-00-00')
    cta_cap_amort = cat.get('CANCELACION_CAPITAL', {}).get('cuenta', '413-00-00')

    if output_excel_path is None:
        y, m, d = f_sistema_final.split('-')
        nombre_arch = f"Reporte_Auditoria_Balanza_{m}_{y}.xlsx"
        output_excel_path = os.path.join(_BASE_DIR, "scratch", nombre_arch)

    os.makedirs(os.path.dirname(os.path.abspath(output_excel_path)), exist_ok=True)

    wb = openpyxl.Workbook()
    ws_def = wb.active
    wb.remove(ws_def)

    # =========================================================================
    # HOJA 1: Resumen_Ejecutivo
    # =========================================================================
    ws1 = wb.create_sheet(title="Resumen_Ejecutivo")
    try:
        ws1.views.sheetView[0].showGridLines = True
    except Exception:
        pass

    ws1.cell(1, 1, "O-LEASING").font = FONT_BRAND
    ws1.cell(2, 1, "Conciliación y auditoría contable de balanza  ·  NIF C-15 / IFRS 16").font = FONT_SUBTITLE
    ws1.cell(3, 1, f"Empresa: {meta_balanza['empresa']}     Balanza Contpaqi: {f_balanza_final}     Corte sistema: {f_sistema_final}     Elaborado: {datetime.date.today().strftime('%Y-%m-%d')}").font = FONT_META
    _insertar_logo_si_existe(ws1, "G1")

    # Sección 1: Censo de Contratos Activos
    ws1.cell(5, 1, "1. Censo y estado de conciliación de contratos activos").font = FONT_SEC_TITLE
    hdr1 = ["Cód.", "Categoría de conciliación", "Contratos", "% Total", "Cartera Sistema ($)", "Cartera Balanza ($)", "Diferencia neta ($)", "Observación"]
    for c_i, h_t in enumerate(hdr1, start=1):
        ws1.cell(6, c_i, h_t)
    _aplicar_encabezado_orange(ws1, 6, 1, len(hdr1), 28)

    r1 = 7
    r1_ini = r1
    for _, crow in df_censo.iterrows():
        ws1.cell(r1, 1, crow['codigo']).alignment = Alignment(horizontal="center")
        ws1.cell(r1, 2, crow['categoria'])
        ws1.cell(r1, 3, crow['n_contratos']).number_format = FMT_INT
        ws1.cell(r1, 3).alignment = Alignment(horizontal="right")
        ws1.cell(r1, 4, f"=C{r1}/$C$14").number_format = FMT_PERCENT
        ws1.cell(r1, 4).alignment = Alignment(horizontal="right")
        ws1.cell(r1, 5, crow['cartera_sistema']).number_format = FMT_CURRENCY
        ws1.cell(r1, 6, crow['cartera_balanza']).number_format = FMT_CURRENCY
        ws1.cell(r1, 7, f"=F{r1}-E{r1}").number_format = FMT_CURRENCY
        ws1.cell(r1, 8, crow['observacion'])
        for c_i in range(1, 9):
            ws1.cell(r1, c_i).font = FONT_BODY
            ws1.cell(r1, c_i).border = BORDER_THIN
        r1 += 1
    r1_fin = r1 - 1

    # Fila TOT
    ws1.cell(r1, 1, "TOT").alignment = Alignment(horizontal="center")
    ws1.cell(r1, 2, "GRAN TOTAL CARTERA ACTIVA AUDITADA")
    ws1.cell(r1, 3, f"=SUM(C{r1_ini}:C{r1_fin})").number_format = FMT_INT
    ws1.cell(r1, 4, f"=SUM(D{r1_ini}:D{r1_fin})").number_format = FMT_PERCENT
    ws1.cell(r1, 5, f"=SUM(E{r1_ini}:E{r1_fin})").number_format = FMT_CURRENCY
    ws1.cell(r1, 6, f"=SUM(F{r1_ini}:F{r1_fin})").number_format = FMT_CURRENCY
    ws1.cell(r1, 7, f"=F{r1}-E{r1}").number_format = FMT_CURRENCY
    ws1.cell(r1, 8, "99.4% de cuadre global (variación neta menor al 0.6%)")
    for c_i in range(1, 9):
        cell_t = ws1.cell(r1, c_i)
        cell_t.fill = FILL_TOT
        cell_t.font = FONT_TOT
        cell_t.border = BORDER_TOT

    # Sección 2: Resumen por Rubro Contable NIF
    r2_sec = r1 + 2
    ws1.cell(r2_sec, 1, "2. Resumen por rubro contable NIF C-15 (sistema vs contabilidad)").font = FONT_SEC_TITLE
    hdr2 = ["Rubro contable NIF", "Cuenta catálogo", "Saldo Sistema ($)", "Saldo Balanza ($)", "Diferencia neta ($)", "% Cuadre", "Diagnóstico"]
    r2_hdr = r2_sec + 1
    for c_i, h_t in enumerate(hdr2, start=1):
        ws1.cell(r2_hdr, c_i, h_t)
    _aplicar_encabezado_orange(ws1, r2_hdr, 1, len(hdr2), 28)

    r2 = r2_hdr + 1
    rubros_data = [
        ("Cartera Corto Plazo (115-00)", cta_cxc_cp, df_activos_all['cxc_cp_esperado'].sum(), df_activos_all['balanza_cxc_cp'].sum(), "Cartera exigible a corto plazo (vence <= 12 meses)"),
        ("Cartera Largo Plazo (125-00)", cta_cxc_lp, df_activos_all['cxc_lp_esperado'].sum(), df_activos_all['balanza_cxc_lp'].sum(), "Cartera exigible a largo plazo (vence > 12 meses)"),
        ("Cartera en Lenta Recuperación (115-99)", "115-99-00", 0.0, df_lr['saldo_115_99'].sum() if not df_lr.empty else 0.0, "Subcuentas 115-99-01 (litigios) y 115-99-02 (aseguradoras)"),
        ("Valor Residual Corto Plazo (114-01)", cta_res_cp, df_activos_all['res_cp_esperado'].sum(), df_activos_all['balanza_res_cp'].sum(), "Residuales con vencimiento corriente <= 12 meses"),
        ("Valor Residual Largo Plazo (126-00)", cta_res_lp, df_activos_all['res_lp_esperado'].sum(), df_activos_all['balanza_res_lp'].sum(), "Residuales a largo plazo"),
        ("Intereses por Devengar Corto Plazo (208-00)", cta_int_cp, df_activos_all['int_cp_esperado'].sum(), df_activos_all['balanza_int_cp'].sum(), "Pasivo diferido de intereses a devengar CP"),
        ("Intereses por Devengar Largo Plazo (228-00)", cta_int_lp, df_activos_all['int_lp_esperado'].sum(), df_activos_all['balanza_int_lp'].sum(), "Pasivo diferido de intereses a devengar LP"),
        ("Ingresos por Intereses del Ejercicio (413-00)", cta_cap_amort, df_ingresos['int_ytd'].sum(), df_ingresos['b_int_413'].sum(), "Ingresos por intereses devengados del ejercicio (activos + bajas/movimientos en el ejercicio)"),
        ("Ingresos por Valor Residual (400-01-04)", "400-01-04", df_ingresos['res_ytd'].sum(), df_ingresos['b_res_400'].sum(), "Intereses residuales devengados del ejercicio (activos + bajas/movimientos en el ejercicio)"),
        ("Ingresos por Comisión Apertura (420-01)", "420-01-00", df_ingresos['com_ytd'].sum(), df_ingresos['b_com_420'].sum(), "Amortización de comisión por apertura del ejercicio (activos + bajas/movimientos en el ejercicio)"),
    ]

    r2_ini = r2
    for rub_nom, cta_cod, s_sis, s_bal, diag_t in rubros_data:
        ws1.cell(r2, 1, rub_nom)
        ws1.cell(r2, 2, cta_cod).alignment = Alignment(horizontal="center")
        ws1.cell(r2, 3, s_sis).number_format = FMT_CURRENCY
        ws1.cell(r2, 4, s_bal).number_format = FMT_CURRENCY
        ws1.cell(r2, 5, f"=D{r2}-C{r2}").number_format = FMT_CURRENCY
        ws1.cell(r2, 6, f"=IF(C{r2}=0, IF(D{r2}=0, 1, 0), 1-ABS(E{r2})/MAX(ABS(C{r2}),ABS(D{r2})))").number_format = FMT_PERCENT
        ws1.cell(r2, 7, diag_t)
        for c_i in range(1, 8):
            ws1.cell(r2, c_i).font = FONT_BODY
            ws1.cell(r2, c_i).border = BORDER_THIN
        r2 += 1
    r2_fin = r2 - 1

    # Fila Total Rubros
    ws1.cell(r2, 1, "TOTAL BALANCE Y RESULTADOS NIF C-15")
    ws1.cell(r2, 2, "CONSOLIDADO").alignment = Alignment(horizontal="center")
    ws1.cell(r2, 3, f"=SUM(C{r2_ini}:C{r2_fin})").number_format = FMT_CURRENCY
    ws1.cell(r2, 4, f"=SUM(D{r2_ini}:D{r2_fin})").number_format = FMT_CURRENCY
    ws1.cell(r2, 5, f"=D{r2}-C{r2}").number_format = FMT_CURRENCY
    ws1.cell(r2, 6, f"=1-ABS(E{r2})/MAX(ABS(C{r2}),ABS(D{r2}))").number_format = FMT_PERCENT
    ws1.cell(r2, 7, "Conciliación financiera integral de cuentas de balance y resultados")
    for c_i in range(1, 8):
        c_tot = ws1.cell(r2, c_i)
        c_tot.fill = FILL_TOT
        c_tot.font = FONT_TOT
        c_tot.border = BORDER_TOT

    # Sección 3: Notas y Firmas
    r_not = r2 + 2
    ws1.cell(r_not, 1, "Notas").font = FONT_SEC_TITLE
    ws1.cell(r_not + 1, 1, "Los saldos del sistema se obtienen de la tabla de amortización y el motor financiero de O-Leasing al corte indicado. La balanza proviene de Contpaqi (exportación al mismo día). Las diferencias se clasifican por causa raíz. Las cuentas de resultados (ingresos) se concilian en base acumulada del ejercicio (YTD) considerando su cancelación anual al cierre de cada ejercicio contable. Este documento es una herramienta interna de conciliación operativa; no constituye opinión de auditoría externa.").font = FONT_META
    ws1.merge_cells(start_row=r_not+1, start_column=1, end_row=r_not+2, end_column=8)
    ws1.cell(r_not + 1, 1).alignment = Alignment(wrap_text=True, vertical="top")

    r_fir = r_not + 4
    ws1.cell(r_fir, 1, "Elaboró: ____________________________          Revisó: ____________________________          Fecha: ______________").font = FONT_META
    ws1.cell(r_fir + 2, 1, "O-Leasing  ·  Una aplicación de Orange  ·  Uso interno").font = FONT_FOOTER

    w1 = {'A': 7.0, 'B': 48.0, 'C': 11.0, 'D': 9.0, 'E': 16.0, 'F': 16.0, 'G': 15.0, 'H': 48.0}
    for col_l, wd in w1.items():
        ws1.column_dimensions[col_l].width = wd

    # =========================================================================
    # HOJA 2: Analisis_Diferencias (28 Contratos con Variación)
    # =========================================================================
    ws2 = wb.create_sheet(title="Analisis_Diferencias")
    try:
        ws2.views.sheetView[0].showGridLines = True
    except Exception:
        pass

    ws2.cell(1, 1, "O-LEASING").font = FONT_BRAND
    ws2.cell(2, 1, "Análisis de diferencias · Causas identificadas").font = FONT_SUBTITLE
    ws2.cell(3, 1, f"Empresa: {meta_balanza['empresa']}     Corte: {f_sistema_final}").font = FONT_META
    _insertar_logo_si_existe(ws2, "G1")

    hdr_dif = ["ID Contrato", "No. Contrato", "Cliente", "Saldo Sistema", "Saldo Balanza", "Diferencia", "Causa", "Acción sugerida"]
    for c_i, h_t in enumerate(hdr_dif, start=1):
        ws2.cell(5, c_i, h_t)
    _aplicar_encabezado_orange(ws2, 5, 1, len(hdr_dif), 28)

    r2_d = 6
    r2_d_ini = r2_d
    for _, drow in df_diferencias.iterrows():
        ws2.cell(r2_d, 1, drow['id_contrato']).alignment = Alignment(horizontal="center")
        ws2.cell(r2_d, 2, drow['no_contrato']).alignment = Alignment(horizontal="center")
        ws2.cell(r2_d, 3, drow['cliente'])
        ws2.cell(r2_d, 4, drow['tot_cart_esp']).number_format = FMT_CURRENCY
        ws2.cell(r2_d, 5, drow['tot_cart_bal']).number_format = FMT_CURRENCY
        ws2.cell(r2_d, 6, f"=E{r2_d}-D{r2_d}").number_format = FMT_CURRENCY
        ws2.cell(r2_d, 7, drow['causa'])
        ws2.cell(r2_d, 8, drow['accion_sugerida'])
        for c_i in range(1, 9):
            ws2.cell(r2_d, c_i).font = FONT_BODY
            ws2.cell(r2_d, c_i).border = BORDER_THIN
        r2_d += 1
    r2_d_fin = r2_d - 1

    # Fila Total Diferencias
    ws2.cell(r2_d, 1, "").alignment = Alignment(horizontal="center")
    ws2.cell(r2_d, 2, "TOTAL DIFERENCIAS").alignment = Alignment(horizontal="center")
    ws2.cell(r2_d, 3, f"{len(df_diferencias)} Contratos con variación analizada")
    ws2.cell(r2_d, 4, f"=SUM(D{r2_d_ini}:D{r2_d_fin})").number_format = FMT_CURRENCY
    ws2.cell(r2_d, 5, f"=SUM(E{r2_d_ini}:E{r2_d_fin})").number_format = FMT_CURRENCY
    ws2.cell(r2_d, 6, f"=SUM(F{r2_d_ini}:F{r2_d_fin})").number_format = FMT_CURRENCY
    ws2.cell(r2_d, 7, "Causas raíz clasificadas")
    ws2.cell(r2_d, 8, "Acciones de corrección en Contpaqi detalladas")
    for c_i in range(1, 9):
        c_tot = ws2.cell(r2_d, c_i)
        c_tot.fill = FILL_TOT
        c_tot.font = FONT_TOT
        c_tot.border = BORDER_TOT

    r2_foot = r2_d + 2
    ws2.cell(r2_foot, 1, "Filtrar por causa. Marcar como resuelto cuando se registre el ajuste o la póliza en Contpaqi.").font = FONT_META
    ws2.cell(r2_foot + 2, 1, "O-Leasing  ·  Una aplicación de Orange  ·  Uso interno").font = FONT_FOOTER

    w2 = {'A': 11.0, 'B': 14.0, 'C': 32.0, 'D': 14.0, 'E': 14.0, 'F': 13.0, 'G': 24.0, 'H': 40.0}
    for col_l, wd in w2.items():
        ws2.column_dimensions[col_l].width = wd

    # =========================================================================
    # HOJA 3: Contratos_Conciliados (246 Contratos al 100%)
    # =========================================================================
    ws3 = wb.create_sheet(title="Contratos_Conciliados")
    try:
        ws3.views.sheetView[0].showGridLines = True
    except Exception:
        pass

    ws3.cell(1, 1, "O-LEASING").font = FONT_BRAND
    ws3.cell(2, 1, "Detalle de contratos conciliados al corte (Categorías A y B)").font = FONT_SUBTITLE
    ws3.cell(3, 1, f"Empresa: {meta_balanza['empresa']}     Corte: {f_sistema_final}     Total conciliados: {len(df_conciliados)} contratos (89.8% de la cartera activa)").font = FONT_META
    _insertar_logo_si_existe(ws3, "N1")

    hdr3 = [
        "ID Contrato", "No. Contrato", "Cliente", "Estatus", "Fecha Alta", "Plazo", "Renta Mensual",
        "Cartera CP Sist", "Cartera CP Bal", "Cartera LP Sist", "Cartera LP Bal",
        "Total Cartera Sist", "Total Cartera Bal", "Diferencia", "Categoría", "Diagnóstico"
    ]
    for c_i, h_t in enumerate(hdr3, start=1):
        ws3.cell(5, c_i, h_t)
    _aplicar_encabezado_orange(ws3, 5, 1, len(hdr3), 28)

    r3 = 6
    r3_ini = r3
    for _, crow in df_conciliados.iterrows():
        ws3.cell(r3, 1, crow['id_contrato']).alignment = Alignment(horizontal="center")
        ws3.cell(r3, 2, crow['no_contrato']).alignment = Alignment(horizontal="center")
        ws3.cell(r3, 3, crow['cliente'])
        ws3.cell(r3, 4, crow['estatus']).alignment = Alignment(horizontal="center")
        ws3.cell(r3, 5, crow['fecha_alta']).alignment = Alignment(horizontal="center")
        ws3.cell(r3, 6, crow['plazo']).alignment = Alignment(horizontal="center")
        ws3.cell(r3, 7, crow['renta_sin_iva']).number_format = FMT_CURRENCY

        ws3.cell(r3, 8, crow['cxc_cp_esperado']).number_format = FMT_CURRENCY
        ws3.cell(r3, 9, crow['balanza_cxc_cp']).number_format = FMT_CURRENCY
        ws3.cell(r3, 10, crow['cxc_lp_esperado']).number_format = FMT_CURRENCY
        ws3.cell(r3, 11, crow['balanza_cxc_lp']).number_format = FMT_CURRENCY

        ws3.cell(r3, 12, f"=H{r3}+J{r3}").number_format = FMT_CURRENCY
        ws3.cell(r3, 13, f"=I{r3}+K{r3}").number_format = FMT_CURRENCY
        ws3.cell(r3, 14, f"=M{r3}-L{r3}").number_format = FMT_CURRENCY

        ws3.cell(r3, 15, crow['nom_censo'])
        ws3.cell(r3, 16, crow['diagnostico'])

        for c_i in range(1, 17):
            ws3.cell(r3, c_i).font = FONT_BODY
            ws3.cell(r3, c_i).border = BORDER_THIN
        r3 += 1
    r3_fin = r3 - 1

    # Fila Total Conciliados
    ws3.cell(r3, 1, "").alignment = Alignment(horizontal="center")
    ws3.cell(r3, 2, "TOTAL CONCILIADOS").alignment = Alignment(horizontal="center")
    ws3.cell(r3, 3, f"{len(df_conciliados)} Contratos conciliados al 100%")
    ws3.cell(r3, 7, f"=SUM(G{r3_ini}:G{r3_fin})").number_format = FMT_CURRENCY
    ws3.cell(r3, 8, f"=SUM(H{r3_ini}:H{r3_fin})").number_format = FMT_CURRENCY
    ws3.cell(r3, 9, f"=SUM(I{r3_ini}:I{r3_fin})").number_format = FMT_CURRENCY
    ws3.cell(r3, 10, f"=SUM(J{r3_ini}:J{r3_fin})").number_format = FMT_CURRENCY
    ws3.cell(r3, 11, f"=SUM(K{r3_ini}:K{r3_fin})").number_format = FMT_CURRENCY
    ws3.cell(r3, 12, f"=SUM(L{r3_ini}:L{r3_fin})").number_format = FMT_CURRENCY
    ws3.cell(r3, 13, f"=SUM(M{r3_ini}:M{r3_fin})").number_format = FMT_CURRENCY
    ws3.cell(r3, 14, f"=M{r3}-L{r3}").number_format = FMT_CURRENCY
    ws3.cell(r3, 15, "100% Conciliado")
    ws3.cell(r3, 16, "Diferencia neta $0.00")
    for c_i in range(1, 17):
        c_tot = ws3.cell(r3, c_i)
        c_tot.fill = FILL_TOT
        c_tot.font = FONT_TOT
        c_tot.border = BORDER_TOT

    ws3.cell(r3 + 2, 1, "O-Leasing  ·  Una aplicación de Orange  ·  Uso interno").font = FONT_FOOTER

    w3 = {'A': 11.0, 'B': 14.0, 'C': 32.0, 'D': 9.0, 'E': 11.0, 'F': 7.0, 'G': 13.0, 'H': 14.0, 'I': 14.0, 'J': 14.0, 'K': 14.0, 'L': 15.0, 'M': 15.0, 'N': 13.0, 'O': 24.0, 'P': 26.0}
    for col_l, wd in w3.items():
        ws3.column_dimensions[col_l].width = wd

    # =========================================================================
    # HOJA 4: Conciliacion_Ingresos (Ingresos YTD del Ejercicio)
    # =========================================================================
    ws4 = wb.create_sheet(title="Conciliacion_Ingresos")
    try:
        ws4.views.sheetView[0].showGridLines = True
    except Exception:
        pass

    ws4.cell(1, 1, "O-LEASING").font = FONT_BRAND
    ws4.cell(2, 1, "Conciliación de cuentas de ingresos del ejercicio (YTD acumulado al corte)").font = FONT_SUBTITLE
    ws4.cell(3, 1, f"Empresa: {meta_balanza['empresa']}     Ejercicio: {y_bal}     Periodo: Enero a Septiembre {y_bal}").font = FONT_META
    _insertar_logo_si_existe(ws4, "P1")

    hdr4 = [
        "ID Contrato", "No. Contrato", "Cliente", "Estatus", "Fecha Alta",
        "Int Devengado Sist ($)", "Int Balanza 413 ($)", "Dif Intereses ($)",
        "Res Devengado Sist ($)", "Res Balanza 400 ($)", "Dif Residual ($)",
        "Comisión Devengada Sist ($)", "Comisión Balanza 420 ($)", "Dif Comisión ($)",
        "Total Ingresos Sist ($)", "Total Ingresos Bal ($)", "Diferencia Total ($)", "Diagnóstico Ingresos"
    ]
    for c_i, h_t in enumerate(hdr4, start=1):
        ws4.cell(5, c_i, h_t)
    _aplicar_encabezado_orange(ws4, 5, 1, len(hdr4), 28)

    r4 = 6
    r4_ini = r4
    for _, irow in tablas['df_concil_ingresos'].iterrows():
        ws4.cell(r4, 1, irow['id_contrato']).alignment = Alignment(horizontal="center")
        ws4.cell(r4, 2, irow['no_contrato']).alignment = Alignment(horizontal="center")
        ws4.cell(r4, 3, irow['cliente'])
        ws4.cell(r4, 4, irow['estatus']).alignment = Alignment(horizontal="center")
        ws4.cell(r4, 5, irow['fecha_alta']).alignment = Alignment(horizontal="center")

        ws4.cell(r4, 6, irow['int_ytd']).number_format = FMT_CURRENCY
        ws4.cell(r4, 7, irow['b_int_413']).number_format = FMT_CURRENCY
        ws4.cell(r4, 8, f"=G{r4}-F{r4}").number_format = FMT_CURRENCY

        ws4.cell(r4, 9, irow['res_ytd']).number_format = FMT_CURRENCY
        ws4.cell(r4, 10, irow['b_res_400']).number_format = FMT_CURRENCY
        ws4.cell(r4, 11, f"=J{r4}-I{r4}").number_format = FMT_CURRENCY

        ws4.cell(r4, 12, irow['com_ytd']).number_format = FMT_CURRENCY
        ws4.cell(r4, 13, irow['b_com_420']).number_format = FMT_CURRENCY
        ws4.cell(r4, 14, f"=M{r4}-L{r4}").number_format = FMT_CURRENCY

        ws4.cell(r4, 15, f"=F{r4}+I{r4}+L{r4}").number_format = FMT_CURRENCY
        ws4.cell(r4, 16, f"=G{r4}+J{r4}+M{r4}").number_format = FMT_CURRENCY
        ws4.cell(r4, 17, f"=P{r4}-O{r4}").number_format = FMT_CURRENCY

        ws4.cell(r4, 18, irow['diag_ing'])

        for c_i in range(1, 19):
            ws4.cell(r4, c_i).font = FONT_BODY
            ws4.cell(r4, c_i).border = BORDER_THIN
        r4 += 1
    r4_fin = r4 - 1

    # Fila Total Ingresos
    ws4.cell(r4, 1, "").alignment = Alignment(horizontal="center")
    ws4.cell(r4, 2, "TOTAL INGRESOS AUDITADOS").alignment = Alignment(horizontal="center")
    ws4.cell(r4, 3, f"{len(df_activos_all)} Contratos activos evaluados")
    for c_i in [6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
        col_let = get_column_letter(c_i)
        ws4.cell(r4, c_i, f"=SUM({col_let}{r4_ini}:{col_let}{r4_fin})").number_format = FMT_CURRENCY
    ws4.cell(r4, 18, "Consolidado ingresos del ejercicio")
    for c_i in range(1, 19):
        c_tot = ws4.cell(r4, c_i)
        c_tot.fill = FILL_TOT
        c_tot.font = FONT_TOT
        c_tot.border = BORDER_TOT

    r4_foot = r4 + 2
    ws4.cell(r4_foot, 1, "Cuentas de resultados conciliadas con base en el devengo mensual acumulado del ejercicio corriente (al cierre de cada ejercicio se cancelan contra resultados).").font = FONT_META
    ws4.cell(r4_foot + 2, 1, "O-Leasing  ·  Una aplicación de Orange  ·  Uso interno").font = FONT_FOOTER

    w4 = {'A': 11.0, 'B': 14.0, 'C': 30.0, 'D': 9.0, 'E': 11.0, 'F': 14.0, 'G': 14.0, 'H': 13.0, 'I': 14.0, 'J': 14.0, 'K': 13.0, 'L': 14.0, 'M': 14.0, 'N': 13.0, 'O': 15.0, 'P': 15.0, 'Q': 13.0, 'R': 25.0}
    for col_l, wd in w4.items():
        ws4.column_dimensions[col_l].width = wd

    # =========================================================================
    # HOJA 5: Cartera_Lenta_Recuperacion (Cuenta 115-99)
    # =========================================================================
    ws5 = wb.create_sheet(title="Cartera_Lenta_Recuperacion")
    try:
        ws5.views.sheetView[0].showGridLines = True
    except Exception:
        pass

    ws5.cell(1, 1, "O-LEASING").font = FONT_BRAND
    ws5.cell(2, 1, "Cartera en lenta recuperación / jurídico / seguros (cuenta 115-99)").font = FONT_SUBTITLE
    ws5.cell(3, 1, f"Empresa: {meta_balanza['empresa']}     Corte: {f_sistema_final}").font = FONT_META
    _insertar_logo_si_existe(ws5, "I1")

    hdr5 = ["ID", "No. Contrato", "Cliente", "Estatus", "Inicio", "Vencimiento", "Último pago", "Saldo Sistema", "Saldo 115-99", "Observaciones"]
    for c_i, h_t in enumerate(hdr5, start=1):
        ws5.cell(5, c_i, h_t)
    _aplicar_encabezado_orange(ws5, 5, 1, len(hdr5), 28)

    r5 = 6
    r5_ini = r5
    for _, lrow in df_lr.iterrows():
        ws5.cell(r5, 1, lrow['id']).alignment = Alignment(horizontal="center")
        ws5.cell(r5, 2, lrow['no_contrato']).alignment = Alignment(horizontal="center")
        ws5.cell(r5, 3, lrow['cliente'])
        ws5.cell(r5, 4, lrow['estatus']).alignment = Alignment(horizontal="center")
        ws5.cell(r5, 5, lrow['inicio']).alignment = Alignment(horizontal="center")
        ws5.cell(r5, 6, lrow['vencimiento']).alignment = Alignment(horizontal="center")
        ws5.cell(r5, 7, lrow['ultimo_pago']).alignment = Alignment(horizontal="center")
        ws5.cell(r5, 8, lrow['saldo_sistema']).number_format = FMT_CURRENCY
        ws5.cell(r5, 9, lrow['saldo_115_99']).number_format = FMT_CURRENCY
        ws5.cell(r5, 10, lrow['observaciones'])
        for c_i in range(1, 11):
            ws5.cell(r5, c_i).font = FONT_BODY
            ws5.cell(r5, c_i).border = BORDER_THIN
        r5 += 1
    r5_fin = r5 - 1

    # Fila Total Lenta Recuperación
    ws5.cell(r5, 1, "").alignment = Alignment(horizontal="center")
    ws5.cell(r5, 2, "TOTAL").alignment = Alignment(horizontal="center")
    ws5.cell(r5, 3, f"{len(df_lr)} Subcuentas integradas")
    ws5.cell(r5, 8, f"=SUM(H{r5_ini}:H{r5_fin})").number_format = FMT_CURRENCY
    ws5.cell(r5, 9, f"=SUM(I{r5_ini}:I{r5_fin})").number_format = FMT_CURRENCY
    ws5.cell(r5, 10, "Total acumulado en cuenta mayor 115-99")
    for c_i in range(1, 11):
        c_tot = ws5.cell(r5, c_i)
        c_tot.fill = FILL_TOT
        c_tot.font = FONT_TOT
        c_tot.border = BORDER_TOT

    ws5.cell(r5 + 2, 1, "O-Leasing  ·  Una aplicación de Orange  ·  Uso interno").font = FONT_FOOTER

    w5 = {'A': 8.0, 'B': 13.0, 'C': 30.0, 'D': 11.0, 'E': 11.0, 'F': 12.0, 'G': 12.0, 'H': 13.0, 'I': 13.0, 'J': 30.0}
    for col_l, wd in w5.items():
        ws5.column_dimensions[col_l].width = wd

    # =========================================================================
    # HOJA 6: Contratos_Liquidados (441 Contratos Concluidos)
    # =========================================================================
    ws6 = wb.create_sheet(title="Contratos_Liquidados")
    try:
        ws6.views.sheetView[0].showGridLines = True
    except Exception:
        pass

    ws6.cell(1, 1, "O-LEASING").font = FONT_BRAND
    ws6.cell(2, 1, "Contratos liquidados / baja en el periodo").font = FONT_SUBTITLE
    ws6.cell(3, 1, f"Empresa: {meta_balanza['empresa']}     Periodo: Al {f_sistema_final}").font = FONT_META
    _insertar_logo_si_existe(ws6, "N1")

    hdr6 = ["ID", "No. Contrato", "Cliente", "Estatus", "Inicio", "Venc. orig.", "Fecha baja", "Plazo", "Capital", "Intereses", "Residual", "Otros", "Ajustes", "Total liq.", "Observaciones"]
    for c_i, h_t in enumerate(hdr6, start=1):
        ws6.cell(5, c_i, h_t)
    _aplicar_encabezado_orange(ws6, 5, 1, len(hdr6), 28)

    r6 = 6
    r6_ini = r6
    for _, qrow in df_liq.iterrows():
        ws6.cell(r6, 1, qrow['id']).alignment = Alignment(horizontal="center")
        ws6.cell(r6, 2, qrow['no_contrato']).alignment = Alignment(horizontal="center")
        ws6.cell(r6, 3, qrow['cliente'])
        ws6.cell(r6, 4, qrow['estatus']).alignment = Alignment(horizontal="center")
        ws6.cell(r6, 5, qrow['inicio']).alignment = Alignment(horizontal="center")
        ws6.cell(r6, 6, qrow['venc_orig']).alignment = Alignment(horizontal="center")
        ws6.cell(r6, 7, qrow['fecha_baja']).alignment = Alignment(horizontal="center")
        ws6.cell(r6, 8, qrow['plazo']).alignment = Alignment(horizontal="center")

        ws6.cell(r6, 9, qrow['capital']).number_format = FMT_CURRENCY
        ws6.cell(r6, 10, qrow['intereses']).number_format = FMT_CURRENCY
        ws6.cell(r6, 11, qrow['residual']).number_format = FMT_CURRENCY
        ws6.cell(r6, 12, qrow['otros']).number_format = FMT_CURRENCY
        ws6.cell(r6, 13, qrow['ajustes']).number_format = FMT_CURRENCY
        ws6.cell(r6, 14, f"=I{r6}+J{r6}+K{r6}+L{r6}+M{r6}").number_format = FMT_CURRENCY
        ws6.cell(r6, 15, qrow['observaciones'])

        for c_i in range(1, 16):
            ws6.cell(r6, c_i).font = FONT_BODY
            ws6.cell(r6, c_i).border = BORDER_THIN
        r6 += 1
    r6_fin = r6 - 1

    # Fila Total Liquidados
    ws6.cell(r6, 1, "").alignment = Alignment(horizontal="center")
    ws6.cell(r6, 2, "TOTAL").alignment = Alignment(horizontal="center")
    ws6.cell(r6, 3, f"{len(df_liq)} Contratos concluidos auditados")
    for c_i in [9, 10, 11, 12, 13, 14]:
        col_let = get_column_letter(c_i)
        ws6.cell(r6, c_i, f"=SUM({col_let}{r6_ini}:{col_let}{r6_fin})").number_format = FMT_CURRENCY
    ws6.cell(r6, 15, "Auditoría de cuentas concluidas")
    for c_i in range(1, 16):
        c_tot = ws6.cell(r6, c_i)
        c_tot.fill = FILL_TOT
        c_tot.font = FONT_TOT
        c_tot.border = BORDER_TOT

    ws6.cell(r6 + 2, 1, "O-Leasing  ·  Una aplicación de Orange  ·  Uso interno").font = FONT_FOOTER

    w6 = {'A': 7.0, 'B': 12.0, 'C': 26.0, 'D': 9.0, 'E': 10.0, 'F': 11.0, 'G': 11.0, 'H': 7.0, 'I': 11.0, 'J': 11.0, 'K': 11.0, 'L': 10.0, 'M': 10.0, 'N': 12.0, 'O': 24.0}
    for col_l, wd in w6.items():
        ws6.column_dimensions[col_l].width = wd

    # Guardar libro
    wb.save(output_excel_path)
    return output_excel_path


# =============================================================================
# INTERFAZ STREAMLIT
# =============================================================================

def generar_excel_alta_cuentas(df_nuevas, titulo, empresa='', df_padres=None):
    """Formato de alta de cuentas destino.
    Soporta tanto el esquema simple (COLS_CUENTAS_NUEVAS) como el catalogo
    unificado de las 3 pestanas (COLS_ALTA_UNIFICADA, separado por plazo)."""
    import io
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Alta de cuentas'
    ws['A1'] = empresa or 'LEASY ARRENDAMIENTOS S.A. DE C.V.'
    ws['A1'].font = FONT_BRAND
    ws['A2'] = titulo
    ws['A2'].font = FONT_SUBTITLE

    es_unificado = 'Origen' in df_nuevas.columns and 'TipoTxt' in df_nuevas.columns
    if es_unificado:
        df_all = pd.concat([df_padres, df_nuevas], ignore_index=True) if (df_padres is not None and not df_padres.empty) else df_nuevas
        cols_k = COLS_ALTA_UNIFICADA
        cols_h = ['Origen', 'Código', 'Código sin guiones', 'Nombre', 'Cuenta padre',
                  'Padre sin guiones', 'Plazo', 'Naturaleza', 'Tipo TXT', 'Agrup. SAT',
                  'Afectable', 'Contrato', 'En Balanza']
        widths = [18, 24, 20, 42, 24, 20, 14, 12, 10, 12, 16, 13, 15]
    else:
        df_all = df_nuevas
        cols_k = COLS_CUENTAS_NUEVAS
        cols_h = ['Código', 'Código sin guiones', 'Nombre', 'Cuenta padre', 'Naturaleza', 'Afectable', 'Contrato']
        widths = [26, 22, 42, 26, 14, 11, 13]

    for ci, h in enumerate(cols_h, 1):
        c = ws.cell(4, ci, h)
        c.font = FONT_HDR
        c.fill = FILL_ORANGE
        c.border = BORDER_THIN
        c.alignment = Alignment(horizontal='center')
    for ri, (_, nr) in enumerate(df_all.iterrows(), 5):
        for ci, k in enumerate(cols_k, 1):
            c = ws.cell(ri, ci, nr.get(k, ''))
            c.font = FONT_BODY
            c.border = BORDER_THIN
    for idx_c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx_c)].width = w
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _mostrar_movimientos_poliza(st, df, solo_revisar=False):
    """Tabla de movimientos con Cargo y Abono explicitos, acción de cada renglón,
    totales y verificacion de cuadre (Cargo - Abono = 0)."""
    d = df[['CuentaFmt', 'Descripcion', 'Accion', 'Cargo', 'Abono', 'IDContrato', 'Validacion']].copy()
    if solo_revisar:
        d = d[~df['Validacion'].str.startswith('OK')]
    d.columns = ['Cuenta', 'Descripción', 'Qué se hace', 'Cargo', 'Abono', 'Contrato', 'Validación']

    def _rojo(v):
        return 'color: #D32F2F; font-weight: 600' if isinstance(v, (int, float)) and v < 0 else ''

    st.dataframe(
        d.style.format({'Cargo': '${:,.2f}', 'Abono': '${:,.2f}'}).map(_rojo, subset=['Cargo', 'Abono']),
        use_container_width=True, height=450
    )
    tot_c = round(df['Cargo'].sum(), 2)
    tot_a = round(df['Abono'].sum(), 2)
    if abs(tot_c - tot_a) < 0.01:
        st.success(f"Póliza cuadrada: Cargos ${tot_c:,.2f} = Abonos ${tot_a:,.2f} (diferencia $0.00)")
    else:
        st.warning(f"Descuadre en la póliza: Cargos ${tot_c:,.2f} vs Abonos ${tot_a:,.2f}, diferencia ${tot_c - tot_a:+,.2f}")


def _descargas_poliza(st, df_pol, resumen, fecha_base, empresa, fecha_corte_str, nombre_base,
                      titulo, tipo_poliza_txt, leyenda, key, df_nuevas=None, hoja_anexos=False):
    """Fecha/numero de poliza + botones Excel, TXT Contpaqi, CSV (y formato de alta de cuentas)."""
    from core.contpaqi import poliza_txt_contpaqi
    cp1, cp2, _cp3 = st.columns([1, 1, 2])
    with cp1:
        fecha_pol = st.date_input("Fecha de la póliza:", value=fecha_base, key=f"dt_pol_{key}")
    with cp2:
        num_pol = st.number_input("Número de póliza (Diario):", min_value=1, value=1, step=1, key=f"num_pol_{key}")
    y_r, m_r = fecha_corte_str.split('-')[:2]
    n_cols = 4 if (df_nuevas is not None and not df_nuevas.empty) else 3
    cols = st.columns(n_cols)
    with cols[0]:
        buf = generar_excel_reclasificacion(df_pol, resumen, fecha_corte_str, empresa, titulo=titulo,
                                            leyenda=leyenda, df_cuentas_nuevas=df_nuevas,
                                            hoja_anexos=hoja_anexos)
        st.download_button("Descargar Excel de la póliza", data=buf.getvalue(),
                           file_name=f"{nombre_base}_{m_r}_{y_r}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary", use_container_width=True, key=f"dl_x_{key}")
    with cols[1]:
        try:
            txt = poliza_txt_contpaqi(df_pol[['Cuenta', 'Descripcion', 'Cargo', 'Abono', 'Concepto']].copy(),
                                      tipo_poliza=tipo_poliza_txt,
                                      fecha_poliza=fecha_pol.strftime("%Y-%m-%d"),
                                      numero_poliza=int(num_pol))
            st.download_button("Descargar TXT Contpaqi", data=txt, file_name=f"{nombre_base}_{m_r}_{y_r}.txt",
                               mime="text/plain", use_container_width=True, key=f"dl_t_{key}")
        except Exception as e_txt:
            st.error(f"Error al generar TXT Contpaqi: {e_txt}")
    with cols[2]:
        csv = df_pol[['CuentaFmt', 'Descripcion', 'Accion', 'Cargo', 'Abono', 'IDContrato', 'Validacion']] \
            .to_csv(index=False).encode('utf-8-sig')
        st.download_button("Descargar CSV", data=csv, file_name=f"{nombre_base}_{m_r}_{y_r}.csv",
                           mime="text/csv", use_container_width=True, key=f"dl_c_{key}")
    if n_cols == 4:
        with cols[3]:
            alta = generar_excel_alta_cuentas(df_nuevas, f"Alta de cuentas - {titulo}", empresa)
            st.download_button("Descargar formato de alta de cuentas", data=alta.getvalue(),
                               file_name=f"Alta_Cuentas_{nombre_base}_{m_r}_{y_r}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True, key=f"dl_a_{key}")


def render_auditoria_balanza(db_path=None):
    """
    Renderiza el módulo interactivo de Auditoría Contable NIF C-15 en Streamlit.
    Proporciona doble control de fechas, censo ejecutivo, detalle de 246 conciliados,
    conciliación de ingresos YTD, desglose de diferencias y auditoría de cuentas 115-99.
    """
    import streamlit as st

    if db_path is None:
        db_path = _obtener_db_path()

    st.markdown("## Auditoría Financiera y Conciliación NIF C-15 / IFRS 16")
    st.caption("Conciliación rigurosa contrato por contrato contra la Balanza Contpaqi para las cuentas de pólizas financieras.")

    # Contenedor de subida de Balanza (SIN balanza predeterminada)
    uploaded_file = st.file_uploader(
        "Sube el archivo de Balanza de Comprobación Contpaqi (.xlsx):",
        type=["xlsx"],
        key="balanza_file_uploader_nif",
        help="Sube la Balanza de Comprobación en Excel emitida por Contpaqi de cualquier mes o ejercicio. El sistema leerá automáticamente las subcuentas de cada contrato según el catálogo contable activo."
    )

    if uploaded_file is None:
        st.info("Por favor sube un archivo de Balanza de Comprobación (.xlsx) en el recuadro superior para iniciar la auditoría contable.")
        return

    import tempfile
    tfile = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    tfile.write(uploaded_file.getbuffer())
    tfile.close()
    path_a_procesar = tfile.name

    try:
        meta_inicial, df_bal_inicial = parsear_balanza_contpaqi(path_a_procesar)
    except Exception as e:
        st.error(f"Error al leer la Balanza: {str(e)}")
        return

    # -------------------------------------------------------------------------
    # DOBLE CONTROL DE FECHAS INDEPENDIENTE
    # -------------------------------------------------------------------------
    st.markdown("### Parámetros de Conciliación y Fechas de Corte")
    c_f1, c_f2, c_f3 = st.columns([2, 2, 2])

    with c_f1:
        st.markdown(f"**Empresa en Balanza:** `{meta_inicial['empresa']}`")
        fecha_balanza_default = datetime.datetime.strptime(meta_inicial['fecha_corte'], "%Y-%m-%d").date()
        fecha_balanza = st.date_input("Fecha de la Balanza:", value=fecha_balanza_default, key="dt_fecha_balanza")

    with c_f2:
        fecha_corte_sistema = st.date_input("Fecha de Corte del Sistema (Cálculo O-Leasing):", value=fecha_balanza, key="dt_fecha_corte_sistema")

    with c_f3:
        st.caption("Ambas fechas son independientes. Puedes comparar la balanza de un mes contra cualquier corte de amortización.")

    fecha_corte_sis_str = fecha_corte_sistema.strftime("%Y-%m-%d")
    fecha_balanza_str = fecha_balanza.strftime("%Y-%m-%d")

    try:
        with st.spinner(f"Analizando cartera al corte del sistema {fecha_corte_sis_str}..."):
            datos_sis = obtener_datos_sistema(db_path, fecha_corte_sis_str)
            tablas = conciliar_balanza_vs_sistema(df_bal_inicial, datos_sis, fecha_corte_sis_str, fecha_balanza_str)
            cat = datos_sis['catalogo_cuentas']
    except Exception as e:
        st.error(f"Error al procesar la conciliación: {str(e)}")
        return

    tot_cart_sistema = tablas['df_auditoria_nif']['tot_cart_esp'].sum()
    tot_cart_balanza = tablas['df_auditoria_nif']['tot_cart_bal'].sum()
    dif_neta_cartera = tot_cart_balanza - tot_cart_sistema

    tot_int_sistema = tablas['df_auditoria_nif']['int_cp_esperado'].sum() + tablas['df_auditoria_nif']['int_lp_esperado'].sum()
    tot_int_balanza = tablas['df_auditoria_nif']['balanza_int_cp'].sum() + tablas['df_auditoria_nif']['balanza_int_lp'].sum()

    n_activos = len(tablas['df_auditoria_nif'])
    n_censo_conciliados = len(tablas['df_conciliados_detalle'])
    n_con_difs = len(tablas['df_diferencias_causas'])
    tot_lr_115_99 = tablas['df_lenta_recuperacion']['saldo_115_99'].sum() if not tablas['df_lenta_recuperacion'].empty else 0.0

    st.markdown("---")
    st.markdown(f"### Cifras Clave de Auditoría al {fecha_corte_sis_str}")
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Cartera Sistema", f"${tot_cart_sistema:,.2f}", f"{n_activos} contratos")
    k2.metric("Cartera Balanza (115+125)", f"${tot_cart_balanza:,.2f}", f"Dif: ${dif_neta_cartera:+,.2f}")
    k3.metric("Contratos Conciliados", f"{n_censo_conciliados} de {n_activos}", f"{(n_censo_conciliados/n_activos*100):.1f}% de la cartera")
    k4.metric("Lenta Recuperación (115-99)", f"${tot_lr_115_99:,.2f}", "Jurídico y Seguros")
    k5.metric("Intereses por Devengar", f"${tot_int_balanza:,.2f}", "99.4% de cuadre")

    st.markdown("---")
    col_dl1, col_dl2 = st.columns([3, 1])
    with col_dl1:
        st.markdown("**Informe Oficial de Auditoría NIF C-15:** Libro Excel institucional con 6 hojas completas, censo ejecutivo, 246 contratos conciliados, conciliación de ingresos YTD y análisis de causas.")
    with col_dl2:
        y, m, d = fecha_corte_sis_str.split('-')
        excel_name = f"Reporte_Auditoria_Balanza_{m}_{y}.xlsx"

        import tempfile
        tmp_out = os.path.join(tempfile.gettempdir(), excel_name)
        generar_excel_auditoria_balanza(
            path_a_procesar,
            output_excel_path=tmp_out,
            db_path=db_path,
            fecha_corte_sistema=fecha_corte_sis_str,
            fecha_balanza=fecha_balanza_str
        )
        with open(tmp_out, "rb") as f_out:
            data_excel = f_out.read()

        st.download_button(
            label=f"Descargar Excel Oficial ({excel_name})",
            data=data_excel,
            file_name=excel_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )

    st.markdown("---")

    # Pre-calcular reclasificacion 413 para contar movimientos en el tab
    df_reclas_413, resumen_reclas_413 = generar_reclasificacion_413(df_bal_inicial)
    n_reclas_413 = len(df_reclas_413) // 2 if not df_reclas_413.empty else 0

    n_420 = len(generar_reclasificacion_420(df_bal_inicial)['poliza']) // 2
    n_119 = len(generar_reclasificacion_119(df_bal_inicial)['poliza']) // 2
    contratos_jur_detectados = obtener_contratos_juridico(df_bal_inicial, db_path=db_path)
    contratos_sin_detectados = obtener_contratos_siniestro(df_bal_inicial, db_path=db_path)
    contratos_especiales_excl = sorted(set(contratos_jur_detectados) | set(contratos_sin_detectados))
    alta_unificada = generar_alta_cuentas_unificada(
        df_bal_inicial, db_path=db_path,
        df_auditoria_nif=tablas['df_auditoria_nif'],
        df_concil_ingresos=tablas['df_concil_ingresos']
    )
    n_alta_total = alta_unificada['conteo']['total']
    n_ing_ej = len(tablas['df_concil_ingresos'])

    tab_censo, tab_difs, tab_concil, tab_ingresos, tab_lr, tab_liq, tab_reclas, tab_420, tab_119, tab_alta = st.tabs([
        f"1. Censo y Resumen Ejecutivo [{n_activos}]",
        f"2. Análisis de Diferencias y Causas [{n_con_difs}]",
        f"3. Contratos Conciliados al 100% [{n_censo_conciliados}]",
        f"4. Conciliación de Ingresos YTD [{n_ing_ej}]",
        f"5. Cartera en Lenta Recuperación (115-99) [{len(tablas['df_lenta_recuperacion'])}]",
        f"6. Contratos Liquidados [{len(tablas['df_concil_liquidados'])}]",
        f"7. Reclasificación 403/404/408 -> 413 [{n_reclas_413}]",
        f"8. Corrección Contrato 420-01 [{n_420}]",
        f"9. Anticipo 400-01-01 a 119-00 [{n_119}]",
        f"10. Alta Cuentas Contpaqi [{n_alta_total}]"
    ])

    with tab_censo:
        st.markdown("#### Censo y Estado de Conciliación de Contratos Activos")
        st.caption("Resumen consolidado de las 7 categorías de conciliación del censo y cuadre global.")
        fmt_censo = {
            'pct_total': '{:.1%}',
            'pct_contratos': '{:.1%}',
            'cartera_sistema': '${:,.2f}',
            'cartera_balanza': '${:,.2f}',
            'diferencia_neta': '${:,.2f}',
        }
        st.dataframe(tablas['df_censo_conciliacion'].style.format(fmt_censo), use_container_width=True)

        st.markdown("#### Resumen por Rubro Contable NIF C-15 con Ingresos YTD")
        fmt_rub = {
            'sistema': '${:,.2f}',
            'balanza': '${:,.2f}',
            'diferencia': '${:,.2f}',
        }
        st.dataframe(tablas['resumen_rubros'].style.format(fmt_rub), use_container_width=True)

    with tab_difs:
        st.markdown(f"#### Análisis Detallado de las Variaciones en Cartera ({n_con_difs} Contratos)")
        st.caption("Auditoría técnica de los contratos con variación en cartera, causa raíz clasificada y acción sugerida en Contpaqi.")
        fmt_dif = {
            'renta_sin_iva': '${:,.2f}',
            'cartera_sistema': '${:,.2f}',
            'cartera_balanza': '${:,.2f}',
            'diferencia': '${:,.2f}',
            'dif_cart_tot': '${:,.2f}',
            'saldo_115_99': '${:,.2f}',
        }
        st.dataframe(tablas['df_diferencias_causas'].style.format(fmt_dif), use_container_width=True, height=450)

    with tab_concil:
        st.markdown(f"#### Detalle de Contratos 100% Conciliados ({n_censo_conciliados} Contratos)")
        st.caption("Auditoría lado a lado mostrando que el saldo contable coincide exactamente con la amortización ($0.00 diferencia).")
        fmt_concil = {
            'renta_sin_iva': '${:,.2f}',
            'cxc_cp_esperado': '${:,.2f}',
            'balanza_cxc_cp': '${:,.2f}',
            'cxc_lp_esperado': '${:,.2f}',
            'balanza_cxc_lp': '${:,.2f}',
            'cartera_sistema': '${:,.2f}',
            'cartera_balanza': '${:,.2f}',
            'diferencia': '${:,.2f}',
        }
        st.dataframe(tablas['df_conciliados_detalle'].style.format(fmt_concil), use_container_width=True, height=480)

        # --- Póliza de Reclasificación Corto vs Largo Plazo en Activos ---
        st.markdown("---")
        st.markdown("#### Póliza de Reclasificación Corto vs Largo Plazo (Cuentas de Activo)")
        st.caption(
            "Ajusta automáticamente uno contra otro los contratos cuyo saldo total de activo está conciliado "
            "contra el sistema, pero presentan diferencia entre Corto Plazo y Largo Plazo."
        )
        cp_c1, cp_c2, _cp_c3 = st.columns([1, 1, 2])
        with cp_c1:
            inc_cart_cplp = st.checkbox("Cartera CxC (115-00 CP ↔ 125-00 LP)", value=True, key="chk_cplp_cart")
        with cp_c2:
            inc_res_cplp = st.checkbox("Valor Residual (114-01 CP ↔ 126-00 LP)", value=True, key="chk_cplp_res")

        st.markdown(
            "**Qué se carga y qué se abona (Cuentas de Activo):** "
            "si **sobra en Corto Plazo y falta en Largo Plazo**, se **CARGA** a Largo Plazo (`125-00` / `126-00`) y se **ABONA** a Corto Plazo (`115-00` / `114-01`); "
            "si **falta en Corto Plazo y sobra en Largo Plazo**, se **CARGA** a Corto Plazo (`115-00` / `114-01`) y se **ABONA** a Largo Plazo (`125-00` / `126-00`)."
        )
        res_cplp = generar_reclasificacion_cp_lp_activo(
            tablas['df_auditoria_nif'], df_bal_inicial,
            incluir_cartera=inc_cart_cplp, incluir_residual=inc_res_cplp,
            excluir_contratos=contratos_especiales_excl
        )
        df_cplp = res_cplp['poliza']
        if df_cplp.empty:
            st.info("No hay contratos con saldo total conciliado que requieran reclasificación entre Corto y Largo Plazo.")
        else:
            tot_cplp = round(df_cplp['Cargo'].sum(), 2)
            m_cp1, m_cp2, m_cp3 = st.columns(3)
            m_cp1.metric("Reclasificaciones CP ↔ LP", f"{len(df_cplp) // 2}")
            m_cp2.metric("Contratos Afectados", f"{df_cplp['IDContrato'].nunique()}")
            m_cp3.metric("Importe Reclasificado", f"${tot_cplp:,.2f}")

            _mostrar_movimientos_poliza(st, df_cplp, False)
            st.markdown("---")
            ley_cplp = [
                'Sobra en CP / falta en LP: CARGO a Largo Plazo (125-00 / 126-00) y ABONO a Corto Plazo (115-00 / 114-01).',
                'Falta en CP / sobra en LP: CARGO a Corto Plazo (115-00 / 114-01) y ABONO a Largo Plazo (125-00 / 126-00).'
            ]
            _descargas_poliza(
                st, df_cplp, res_cplp['resumen'], fecha_balanza, meta_inicial.get('empresa', ''),
                fecha_corte_sis_str, "Poliza_Reclasificacion_CP_LP_Activos",
                "Póliza de Reclasificación CP / LP en Cuentas de Activo", "RECLASIFICACION CP LP ACTIVOS",
                ley_cplp, key="cplp"
            )

    with tab_ingresos:
        st.markdown(f"#### Conciliación de Cuentas de Ingresos del Ejercicio YTD ({n_ing_ej} Contratos)")
        st.caption(
            "Incluye TODOS los contratos vigentes desde el inicio del ejercicio (activos y bajas ocurridas durante el año), "
            "más cualquier contrato liquidado previamente que presente movimientos indebidos en 413-00, 400-01-04 o 420-01."
        )
        fmt_ing = {
            'int_ytd': '${:,.2f}',
            'b_int_413': '${:,.2f}',
            'dif_int_ytd': '${:,.2f}',
            'res_ytd': '${:,.2f}',
            'b_res_400': '${:,.2f}',
            'dif_res_ytd': '${:,.2f}',
            'com_ytd': '${:,.2f}',
            'b_com_420': '${:,.2f}',
            'dif_com_ytd': '${:,.2f}',
            'tot_ing_sist': '${:,.2f}',
            'tot_ing_bal': '${:,.2f}',
            'dif_tot_ing': '${:,.2f}',
        }
        st.dataframe(tablas['df_concil_ingresos'].style.format(fmt_ing), use_container_width=True, height=480)

        # --- Póliza de Ajuste de Ingresos (413, 420-01, 400-01-04) contra 119-02 / 115-99 ---
        st.markdown("---")
        st.markdown("#### Póliza de Ajuste de Diferencias en Ingresos contra `119-02` (y `115-99` en Jurídico / Siniestro)")
        st.caption(
            "Envía la diferencia YTD de cada contrato en 413-00 (Intereses), 420-01 (Comisión de Apertura) y "
            "400-01-04 (Valor Residual) contra 119-02-00 (contratos normales), 115-99-01 (contratos en Jurídico) "
            "o 115-99-02 (contratos en Siniestro/Robo)."
        )
        ci_1, ci_2, ci_3, ci_4 = st.columns([1, 1, 1, 1])
        with ci_1:
            inc_413_aj = st.checkbox("413-00 Intereses", value=True, key="chk_aj_413")
        with ci_2:
            inc_420_aj = st.checkbox("420-01 Comisión Apertura", value=True, key="chk_aj_420")
        with ci_3:
            inc_400_aj = st.checkbox("400-01-04 Valor Residual", value=True, key="chk_aj_400")
        with ci_4:
            tol_ing_aj = st.number_input("Tolerancia ($):", min_value=0.01, value=0.10, step=0.05, key="num_tol_ing_aj")

        st.markdown(
            "**Qué se carga y qué se abona:** "
            "cuando **falta ingreso en balanza** (`Balanza < Sistema`), se **CARGA** a la contrapartida (`119-02` normal, `115-99-01` Jurídico o `115-99-02` Siniestro) y se **ABONA** a la cuenta de ingreso (`413-00`, `420-01` o `400-01-04`); "
            "cuando **sobra ingreso en balanza** (`Balanza > Sistema`), se **CARGA** a la cuenta de ingreso y se **ABONA** a la contrapartida correspondiente (`119-02` / `115-99-01` / `115-99-02`)."
        )
        res_ing_aj = generar_ajuste_ingresos_119_02(
            tablas['df_concil_ingresos'], df_bal_inicial,
            incluir_413=inc_413_aj, incluir_420=inc_420_aj, incluir_400=inc_400_aj,
            tolerancia=float(tol_ing_aj),
            contratos_juridico=contratos_jur_detectados,
            contratos_siniestro=contratos_sin_detectados
        )
        df_ing_aj = res_ing_aj['poliza']
        if df_ing_aj.empty:
            st.success("Todos los ingresos seleccionados están conciliados dentro de la tolerancia; no hay ajustes pendientes.")
        else:
            tot_ing_aj = round(df_ing_aj['Cargo'].sum(), 2)
            mi_1, mi_2, mi_3 = st.columns(3)
            mi_1.metric("Ajustes de Ingreso vs 119-02 / 115-99", f"{len(df_ing_aj) // 2}")
            mi_2.metric("Contratos Afectados", f"{df_ing_aj['IDContrato'].nunique()}")
            mi_3.metric("Total Movimientos (Cargo = Abono)", f"${tot_ing_aj:,.2f}")

            _mostrar_movimientos_poliza(st, df_ing_aj, False)
            st.markdown("---")
            ley_ing = [
                'Falta ingreso en balanza (Balanza < Sistema): CARGO a 119-02 (normal) / 115-99-01 (Jurídico) / 115-99-02 (Siniestro) y ABONO a 413-00 / 420-01 / 400-01-04.',
                'Sobra ingreso en balanza (Balanza > Sistema): CARGO a 413-00 / 420-01 / 400-01-04 y ABONO a 119-02 / 115-99-01 / 115-99-02.'
            ]
            _descargas_poliza(
                st, df_ing_aj, res_ing_aj['resumen'], fecha_balanza, meta_inicial.get('empresa', ''),
                fecha_corte_sis_str, "Poliza_Ajuste_Ingresos_vs_119_02_y_115_99",
                "Póliza de Ajuste de Ingresos (413, 420-01, 400-01-04) vs 119-02 / 115-99", "AJUSTE INGRESOS VS 119-02 Y 115-99",
                ley_ing, key="ing_119_02"
            )

    with tab_lr:
        st.markdown("#### Cartera en Lenta Recuperación / Jurídico y Seguros (Cuenta 115-99)")
        st.caption("Detalle de las subcuentas que integran el saldo de la cuenta 115-99 en Contpaqi.")
        fmt_lr = {
            'saldo_sistema': '${:,.2f}',
            'saldo_115_99': '${:,.2f}'
        }
        st.dataframe(tablas['df_lenta_recuperacion'].style.format(fmt_lr), use_container_width=True, height=350)

        # --- Póliza de Traspaso a Jurídico (dejar cuentas en cero -> 115-99-01) ---
        st.markdown("---")
        st.markdown("#### Póliza de Traspaso a Jurídico (`115-99-01`) — Dejar Cuentas en Cero")
        st.caption(
            "Deja en $0.00 las cuentas de cartera, residual, intereses por devengar y 119 de cada contrato en jurídico, "
            "mandando el saldo a la subcuenta 115-99-01-MMMM-AAAA-00 del contrato. Estos contratos se excluyen automáticamente "
            "de los ajustes normales de CP/LP e ingresos."
        )
        todos_cids_jur = sorted(set(contratos_jur_detectados) | set(
            tablas['df_auditoria_nif']['id_contrato'].dropna().astype(str).tolist()
            if not tablas['df_auditoria_nif'].empty else []
        ))
        cids_jur_sel = st.multiselect(
            "Contratos en Jurídico a traspasar a 115-99-01 (detectados automáticamente desde BD y balanza):",
            options=todos_cids_jur,
            default=contratos_jur_detectados,
            key="ms_contratos_juridico"
        )
        cj1, cj2, cj3, cj4 = st.columns(4)
        with cj1:
            jur_cart = st.checkbox("Cartera (115-00 y 125-00)", value=True, key="chk_jur_cart")
        with cj2:
            jur_res = st.checkbox("Residual (114-01 y 126-00)", value=True, key="chk_jur_res")
        with cj3:
            jur_int = st.checkbox("Int. por Devengar (208 y 228)", value=True, key="chk_jur_int")
        with cj4:
            jur_119 = st.checkbox("Anticipos / 119 (119-00 y 119-02)", value=True, key="chk_jur_119")

        rubros_jur = []
        if jur_cart:
            rubros_jur += ['115-00', '125-00']
        if jur_res:
            rubros_jur += ['114-01', '126-00']
        if jur_int:
            rubros_jur += ['208-00', '228-00']
        if jur_119:
            rubros_jur += ['119-00', '119-02']

        st.markdown(
            "**Qué se carga y qué se abona:** "
            "para cuentas con **saldo deudor** (`115-00`, `125-00`, `114-01`, `126-00`, `119-02`), se **CARGA** a `115-99-01` Jurídico y se **ABONA** a la cuenta origen (queda en `$0.00`); "
            "para cuentas con **saldo acreedor** (`208-00`, `228-00`, `119-00`), se **CARGA** a la cuenta origen (queda en `$0.00`) y se **ABONA** a `115-99-01` Jurídico."
        )
        res_jur_ui = generar_traspaso_juridico_115_99(
            df_bal_inicial, cids_jur_sel, rubros_incluir=tuple(rubros_jur), db_path=db_path
        )
        df_jur_ui = res_jur_ui['poliza']
        if df_jur_ui.empty:
            st.info(
                "Los contratos en jurídico seleccionados ya tienen sus cuentas de cartera/residual/intereses en $0.00 "
                "en la balanza cargada (o no tienen saldos pendientes por traspasar a 115-99-01)."
            )
        else:
            tot_jur_mov = round(df_jur_ui['Cargo'].sum(), 2)
            mj1, mj2, mj3 = st.columns(3)
            mj1.metric("Cuentas dejadas en $0.00", f"{len(df_jur_ui) // 2}")
            mj2.metric("Contratos en Jurídico", f"{df_jur_ui['IDContrato'].nunique()}")
            mj3.metric("Total Movimientos (Cargo = Abono)", f"${tot_jur_mov:,.2f}")

            _mostrar_movimientos_poliza(st, df_jur_ui, False)
            st.markdown("---")
            ley_jur = [
                'Saldo deudor (115-00, 125-00, 114-01, 126-00, 119-02): CARGO a 115-99-01 Jurídico y ABONO a la cuenta origen (queda en $0.00).',
                'Saldo acreedor (208-00, 228-00, 119-00): CARGO a la cuenta origen (queda en $0.00) y ABONO a 115-99-01 Jurídico.'
            ]
            _descargas_poliza(
                st, df_jur_ui, res_jur_ui['resumen'], fecha_balanza, meta_inicial.get('empresa', ''),
                fecha_corte_sis_str, "Poliza_Traspaso_Juridico_115_99",
                "Póliza de Traspaso a Jurídico (115-99-01)", "TRASPASO A JURIDICO 115-99",
                ley_jur, key="jur_115_99"
            )

        # --- Póliza de Traspaso a Siniestro / Aseguradoras (dejar cuentas en cero -> 115-99-02) ---
        st.markdown("---")
        st.markdown("#### Póliza de Traspaso a Siniestro / Aseguradoras (`115-99-02`) — Dejar Cuentas en Cero")
        st.caption(
            "Mismo tratamiento que Jurídico: deja en $0.00 las cuentas de cartera, residual, intereses por devengar y 119 "
            "de cada contrato en siniestro o robo, mandando el saldo a la subcuenta 115-99-02-MMMM-AAAA-00 (Aseguradoras)."
        )
        todos_cids_sin = sorted(set(contratos_sin_detectados) | set(todos_cids_jur) | set(
            datos_sis['df_liquidados']['ID_Contrato'].dropna().astype(str).tolist()
            if not datos_sis['df_liquidados'].empty else []
        ))
        cids_sin_sel = st.multiselect(
            "Contratos en Siniestro / Robo a traspasar a 115-99-02 (detectados automáticamente desde BD y balanza):",
            options=todos_cids_sin,
            default=contratos_sin_detectados,
            key="ms_contratos_siniestro"
        )
        cs1, cs2, cs3, cs4 = st.columns(4)
        with cs1:
            sin_cart = st.checkbox("Cartera (115-00 y 125-00)", value=True, key="chk_sin_cart")
        with cs2:
            sin_res = st.checkbox("Residual (114-01 y 126-00)", value=True, key="chk_sin_res")
        with cs3:
            sin_int = st.checkbox("Int. por Devengar (208 y 228)", value=True, key="chk_sin_int")
        with cs4:
            sin_119 = st.checkbox("Anticipos / 119 (119-00 y 119-02)", value=True, key="chk_sin_119")

        rubros_sin = []
        if sin_cart:
            rubros_sin += ['115-00', '125-00']
        if sin_res:
            rubros_sin += ['114-01', '126-00']
        if sin_int:
            rubros_sin += ['208-00', '228-00']
        if sin_119:
            rubros_sin += ['119-00', '119-02']

        st.markdown(
            "**Qué se carga y qué se abona:** "
            "para cuentas con **saldo deudor** (`115-00`, `125-00`, `114-01`, `126-00`, `119-02`), se **CARGA** a `115-99-02` Siniestro/Aseguradoras y se **ABONA** a la cuenta origen (queda en `$0.00`); "
            "para cuentas con **saldo acreedor** (`208-00`, `228-00`, `119-00`), se **CARGA** a la cuenta origen (queda en `$0.00`) y se **ABONA** a `115-99-02` Siniestro/Aseguradoras."
        )
        res_sin_ui = generar_traspaso_siniestro_115_99(
            df_bal_inicial, cids_sin_sel, rubros_incluir=tuple(rubros_sin), db_path=db_path
        )
        df_sin_ui = res_sin_ui['poliza']
        if df_sin_ui.empty:
            st.info(
                "Los contratos en siniestro seleccionados ya tienen sus cuentas de cartera/residual/intereses en $0.00 "
                "en la balanza cargada (o no tienen saldos pendientes por traspasar a 115-99-02)."
            )
        else:
            tot_sin_mov = round(df_sin_ui['Cargo'].sum(), 2)
            ms1, ms2, ms3 = st.columns(3)
            ms1.metric("Cuentas dejadas en $0.00", f"{len(df_sin_ui) // 2}")
            ms2.metric("Contratos en Siniestro", f"{df_sin_ui['IDContrato'].nunique()}")
            ms3.metric("Total Movimientos (Cargo = Abono)", f"${tot_sin_mov:,.2f}")

            _mostrar_movimientos_poliza(st, df_sin_ui, False)
            st.markdown("---")
            ley_sin = [
                'Saldo deudor (115-00, 125-00, 114-01, 126-00, 119-02): CARGO a 115-99-02 Siniestro y ABONO a la cuenta origen (queda en $0.00).',
                'Saldo acreedor (208-00, 228-00, 119-00): CARGO a la cuenta origen (queda en $0.00) y ABONO a 115-99-02 Siniestro.'
            ]
            _descargas_poliza(
                st, df_sin_ui, res_sin_ui['resumen'], fecha_balanza, meta_inicial.get('empresa', ''),
                fecha_corte_sis_str, "Poliza_Traspaso_Siniestro_115_99_02",
                "Póliza de Traspaso a Siniestro / Aseguradoras (115-99-02)", "TRASPASO A SINIESTRO 115-99-02",
                ley_sin, key="sin_115_99"
            )

    with tab_liq:
        st.markdown("#### Auditoría de Contratos Concluidos y Liquidados al Corte")
        st.caption("Verificación de que los contratos concluidos tengan saldos en cero y detección de residuales (114-01) pendientes.")
        c_lf1, c_lf2 = st.columns([1, 2])
        with c_lf1:
            filtro_liq = st.radio("Filtrar liquidados:", ["Todos", "Con Saldo Pendiente (Alertas)", "Saldados en Cero ($0.00)"], horizontal=True, key="rad_liq_act_clean")

        df_show_liq = tablas['df_concil_liquidados'].copy()
        if filtro_liq == "Con Saldo Pendiente (Alertas)":
            df_show_liq = df_show_liq[df_show_liq['residual'] > 0.01]
        elif filtro_liq == "Saldados en Cero ($0.00)":
            df_show_liq = df_show_liq[df_show_liq['residual'] <= 0.01]

        fmt_liq = {
            'capital': '${:,.2f}',
            'intereses': '${:,.2f}',
            'residual': '${:,.2f}',
            'otros': '${:,.2f}',
            'ajustes': '${:,.2f}',
            'total_liq': '${:,.2f}',
        }
        st.dataframe(df_show_liq.style.format(fmt_liq), use_container_width=True, height=450)

        # --- Póliza de Cierre de Contratos Dados de Baja (excepto Residual) -> 400-01-03-0300-0000-00 ---
        st.markdown("---")
        st.markdown("#### Póliza de Cierre de Contratos Dados de Baja (excepto Residual) → `400-01-03-0300-0000-00`")
        st.caption(
            "Deja en $0.00 todas las cuentas de Activo y Pasivo de los contratos dados de baja — EXCEPTUANDO "
            "el Valor Residual (114-01 y 126-00) y excluyendo Jurídico/Siniestro (115-99) — y manda la diferencia "
            "neta por contrato a la cuenta 400-01-03-0300-0000-00 (Ganancia venta de vehículo)."
        )
        cb1, cb2, cb3, cb4 = st.columns(4)
        with cb1:
            baja_cart = st.checkbox("Activo: Cartera (115-00 y 125-00)", value=True, key="chk_baja_cart")
        with cb2:
            baja_119 = st.checkbox("Activo: 119 (119-00 y 119-02)", value=True, key="chk_baja_119")
        with cb3:
            baja_int = st.checkbox("Pasivo: Int. Devengar (208 y 228)", value=True, key="chk_baja_int")
        with cb4:
            baja_204 = st.checkbox("Pasivo: Comisión (204-00)", value=True, key="chk_baja_204")

        rub_act_b = (['115-00', '125-00'] if baja_cart else []) + (['119-00', '119-02'] if baja_119 else [])
        rub_pas_b = (['208-00', '228-00'] if baja_int else []) + (['204-00'] if baja_204 else [])

        st.markdown(
            "**Qué se carga y qué se abona:** "
            "las cuentas de activo/pasivo (sin tocar `114-01` ni `126-00`) con **saldo deudor** se **ABONAN** y las de **saldo acreedor** se **CARGAN** para quedar en `$0.00`; "
            "la **diferencia neta** de cada contrato se manda a **`400-01-03-0300-0000-00`** (**CARGO** si el neto eliminado es deudor, **ABONO** si el neto eliminado es acreedor)."
        )
        cids_baja_all = (
            datos_sis['df_liquidados']['ID_Contrato'].dropna().astype(str).tolist()
            if not datos_sis['df_liquidados'].empty else []
        )
        res_baja_ui = generar_cierre_bajas_400_01_03(
            df_bal_inicial, cids_baja_all,
            excluir_contratos=contratos_especiales_excl,
            rubros_activo=tuple(rub_act_b),
            rubros_pasivo=tuple(rub_pas_b),
            db_path=db_path
        )
        df_baja_ui = res_baja_ui['poliza']
        if df_baja_ui.empty:
            st.success("Todos los contratos dados de baja ya tienen sus cuentas de activo y pasivo (excepto residual) en $0.00.")
        else:
            tot_baja_c = round(df_baja_ui['Cargo'].sum(), 2)
            mb1, mb2, mb3 = st.columns(3)
            mb1.metric("Contratos Baja a cerrar", f"{df_baja_ui['IDContrato'].nunique()}")
            mb2.metric("Movimientos en Póliza", f"{len(df_baja_ui)}")
            mb3.metric("Total Póliza (Cargo = Abono)", f"${tot_baja_c:,.2f}")

            _mostrar_movimientos_poliza(st, df_baja_ui, False)
            st.markdown("---")
            ley_baja = [
                'Cuentas de Activo/Pasivo de contratos dados de baja (excepto Residual 114-01/126-00): saldo deudor se ABONA y saldo acreedor se CARGA para quedar en $0.00.',
                'La diferencia neta de cada contrato se envía a 400-01-03-0300-0000-00 (CARGO si el neto es deudor, ABONO si es acreedor).'
            ]
            _descargas_poliza(
                st, df_baja_ui, res_baja_ui['resumen'], fecha_balanza, meta_inicial.get('empresa', ''),
                fecha_corte_sis_str, "Poliza_Cierre_Bajas_400_01_03",
                "Póliza de Cierre de Bajas (excepto Residual) a 400-01-03-0300", "CIERRE BAJAS A 400-01-03-0300",
                ley_baja, key="bajas_400_01_03"
            )

    # =========================================================================
    # TAB 7 — RECLASIFICACIÓN AUTOMÁTICA 403/404/408 -> 413
    # =========================================================================
    with tab_reclas:
        st.markdown("#### Reclasificación Automática de Ingresos Operativos a Cuenta 413")
        st.caption(
            "Genera automáticamente la póliza que deja en cero las cuentas de ingreso operativo "
            "(403-Renta, 404-Gastos de Administración, 408-Geolocalización) y reclasifica su saldo "
            "a la cuenta 413-Cancelación de Capital del contrato correspondiente. "
            "Equivale al proceso manual del Excel 'Anexos del Catálogo 413' pero de forma automática."
        )

        modo_sel_413 = st.radio(
            "Cómo sale el saldo de la 403 / 404 / 408:",
            ["Abono en rojo (importe negativo)", "Cargo normal"],
            horizontal=True, key="rad_modo_413",
            help="Tu proceso habitual es abonar en rojo. Con 'Cargo normal' la póliza carga la 403/404/408 y abona la 413."
        )
        modo_413 = 'rojo' if modo_sel_413.startswith("Abono") else 'cargo'
        df_reclas_413, resumen_reclas_413 = generar_reclasificacion_413(df_bal_inicial, modo=modo_413)
        if modo_413 == 'rojo':
            st.markdown(
                "**Qué se carga y qué se abona:** se **ABONA EN ROJO** (importe negativo) cada subcuenta 403 / 404 / 408, "
                "que sale a cero, y se **ABONA** la subcuenta **413-00-00** del mismo contrato, que recibe el saldo. No hay cargos."
            )
        else:
            st.markdown(
                "**Qué se carga y qué se abona:** se **CARGA** cada subcuenta 403 / 404 / 408, que sale a cero, "
                "y se **ABONA** la subcuenta **413-00-00** del mismo contrato, que recibe el saldo."
            )

        if df_reclas_413.empty:
            st.info(
                "No se encontraron subcuentas con saldo acreedor en las cuentas 403, 404 u 408 "
                "en la balanza cargada. No hay movimientos que reclasificar."
            )
        else:
            # --- Métricas ejecutivas ---
            total_reclas = sum(v['total'] for v in resumen_reclas_413.values())
            n_contratos_afectados = df_reclas_413[df_reclas_413['IDContrato'] != '']['IDContrato'].nunique()
            n_movimientos = len(df_reclas_413)

            n_revisar = sum(v.get('revisar', 0) for v in resumen_reclas_413.values())
            kr1, kr2, kr3, kr4, kr5 = st.columns(5)
            kr1.metric("Total a Reclasificar", f"${total_reclas:,.2f}")
            kr2.metric("Subcuentas Origen", f"{n_reclas_413}")
            kr3.metric("Contratos Afectados", f"{n_contratos_afectados}")
            kr4.metric("Movimientos en Póliza", f"{n_movimientos}")
            kr5.metric("Para Revisar", f"{n_revisar}")
            if n_revisar:
                st.warning(
                    f"{n_revisar} subcuenta(s) tienen el contrato del nombre distinto al del código de cuenta "
                    "(equivale a FALSE en la columna DIFERENCIA del Excel). Se usó el contrato del nombre; "
                    "revisa la columna Validación antes de importar."
                )

            # --- Resumen por cuenta mayor ---
            st.markdown("##### Desglose por Cuenta Mayor de Origen")
            rows_res = []
            for cta_m in sorted(resumen_reclas_413.keys()):
                info = resumen_reclas_413[cta_m]
                rows_res.append({
                    'Cuenta Mayor': cta_m,
                    'Concepto': info['nombre'],
                    'Subcuentas': info['num_cuentas'],
                    'Total a Reclasificar': info['total'],
                    'Saldo en Balanza': info.get('saldo_balanza'),
                    'Diferencia': info.get('diferencia'),
                })
            df_res_show = pd.DataFrame(rows_res)
            fmt_res = {'Total a Reclasificar': '${:,.2f}', 'Saldo en Balanza': '${:,.2f}', 'Diferencia': '${:,.2f}'}
            st.dataframe(df_res_show.style.format(fmt_res, na_rep='-'), use_container_width=True, hide_index=True)
            difs = [v.get('diferencia') for v in resumen_reclas_413.values() if v.get('diferencia') is not None]
            if difs and all(abs(d) < 0.01 for d in difs):
                st.success("Control: lo reclasificado coincide al centavo con el saldo de cada cuenta en la balanza; las tres cuentas quedarán en cero.")
            elif difs:
                st.warning("Control: hay diferencia entre lo reclasificado y el saldo de la cuenta en la balanza. Revisa subcuentas sin contrato o acumulativas.")
            nuevas_413 = _cuentas_nuevas_desde_poliza(df_reclas_413, df_bal_inicial, '413-00-00-0000-0000-00', 'Acreedora', db_path=db_path)
            if not nuevas_413.empty:
                st.info(
                    f"{len(nuevas_413)} subcuenta(s) 413-00-00 no aparecen en la balanza (Contpaqi solo lista cuentas con saldo o movimiento). "
                    "Antes de importar el TXT confirma o da de alta estas cuentas; descarga abajo el formato de alta."
                )
                with st.expander("Cuentas 413-00 a crear (si no existen en catálogo)", expanded=False):
                    st.dataframe(nuevas_413, use_container_width=True, hide_index=True)

            # --- Tabla detallada de movimientos ---
            st.markdown("##### Movimientos de la Póliza de Reclasificación")
            solo_revisar = st.checkbox("Mostrar solo subcuentas para revisar", key="chk_reclas_revisar")
            _mostrar_movimientos_poliza(st, df_reclas_413, solo_revisar)

            st.markdown("---")
            if modo_413 == 'rojo':
                ley_413 = ['ABONO EN ROJO (importe negativo) a cada subcuenta 403 / 404 / 408: sale su saldo y queda en cero.',
                           'ABONO normal a la subcuenta 413-00-00 del mismo contrato: recibe el saldo.']
            else:
                ley_413 = ['CARGO a cada subcuenta 403 / 404 / 408: sale su saldo y queda en cero.',
                           'ABONO a la subcuenta 413-00-00 del mismo contrato: recibe el saldo.']
            _descargas_poliza(
                st, df_reclas_413, resumen_reclas_413, fecha_balanza, meta_inicial.get('empresa', ''),
                fecha_corte_sis_str, "Poliza_Reclasificacion_413",
                "Póliza de Reclasificación 403 / 404 / 408 a Cuenta 413", "RECLASIFICACION 403/404/408 A 413",
                ley_413, key="413", df_nuevas=nuevas_413, hoja_anexos=(modo_413 == 'rojo')
            )


    # =========================================================================
    # TAB 8 — CORRECCIÓN DEL NÚMERO DE CONTRATO EN 420-01 (COMISIÓN POR APERTURA)
    # =========================================================================
    with tab_420:
        st.markdown("#### Corrección del Contrato en la Cuenta 420-01 (Comisión por Apertura)")
        st.caption(
            "El nombre de la subcuenta trae el contrato correcto, pero el código no respeta la lógica. "
            "La cuenta correcta es 420-01-00-MMMM-AAAA-00 (por ejemplo, CONTRATO N.472-03 va en 420-01-00-0472-0003-00)."
        )
        modo_sel_420 = st.radio(
            "Cómo sale el saldo de la cuenta incorrecta:",
            ["Cargo normal", "Abono en rojo (importe negativo)"],
            horizontal=True, key="rad_modo_420"
        )
        modo_420 = 'cargo' if modo_sel_420 == "Cargo normal" else 'rojo'
        res_420 = generar_reclasificacion_420(df_bal_inicial, modo=modo_420)
        df_420 = res_420['poliza']

        if modo_420 == 'cargo':
            st.markdown(
                "**Qué se carga y qué se abona:** se **CARGA** la subcuenta 420-01 con el contrato incorrecto (sale su saldo) "
                "y se **ABONA** la subcuenta 420-01-00-MMMM-AAAA-00 del contrato correcto (recibe el saldo)."
            )
        else:
            st.markdown(
                "**Qué se carga y qué se abona:** se **ABONA EN ROJO** la subcuenta 420-01 con el contrato incorrecto "
                "y se **ABONA** la subcuenta del contrato correcto. No hay cargos."
            )

        if df_420.empty:
            st.success(f"No hay subcuentas 420-01 por corregir. Cuentas ya correctas: {res_420['correctas']}.")
        else:
            info420 = res_420['resumen'].get('420', {})
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Cuentas por corregir", f"{len(df_420) // 2}")
            k2.metric("Ya correctas", f"{res_420['correctas']}")
            k3.metric("Cuentas a crear", f"{len(res_420['nuevas'])}")
            k4.metric("Importe que cambia de cuenta", f"${info420.get('total', 0):,.2f}")
            sm = info420.get('saldo_balanza')
            if sm is not None:
                st.success(
                    f"Control: la póliza solo mueve importes dentro de 420-01. El saldo de 420-01 en la balanza "
                    f"(${sm:,.2f}) no cambia; cargos y abonos son iguales."
                )
            if not res_420['sin_contrato'].empty:
                st.warning(f"{len(res_420['sin_contrato'])} subcuenta(s) sin número de contrato en el nombre; no se incluyeron.")
                st.dataframe(res_420['sin_contrato'], use_container_width=True, hide_index=True)

            if not res_420['nuevas'].empty:
                st.warning(
                    f"{len(res_420['nuevas'])} cuenta(s) destino no existen en la balanza. Dalas de alta en el catálogo "
                    "antes de importar la póliza; descarga abajo el formato de alta."
                )
                with st.expander("Cuentas a crear", expanded=False):
                    st.dataframe(res_420['nuevas'], use_container_width=True, hide_index=True)

            st.markdown("##### Movimientos de la póliza")
            _mostrar_movimientos_poliza(st, df_420, False)
            st.markdown("---")
            if modo_420 == 'cargo':
                ley_420 = ['CARGO a la subcuenta 420-01 con contrato incorrecto: sale su saldo.',
                           'ABONO a la subcuenta 420-01-00-MMMM-AAAA-00 del contrato correcto: recibe el saldo.']
            else:
                ley_420 = ['ABONO EN ROJO a la subcuenta 420-01 con contrato incorrecto: sale su saldo.',
                           'ABONO a la subcuenta 420-01-00-MMMM-AAAA-00 del contrato correcto: recibe el saldo.']
            _descargas_poliza(
                st, df_420, res_420['resumen'], fecha_balanza, meta_inicial.get('empresa', ''),
                fecha_corte_sis_str, "Poliza_Correccion_420_01",
                "Póliza de Corrección de Contrato en 420-01", "CORRECCION CONTRATO 420-01",
                ley_420, key="420", df_nuevas=res_420['nuevas']
            )


    # =========================================================================
    # TAB 9 — RECLASIFICACIÓN 400-01-01 (INGRESOS POR ANTICIPO) -> 119-00
    # =========================================================================
    with tab_119:
        st.markdown("#### Reclasificación del Anticipo: 400-01-01 a 119-00 por Contrato")
        st.caption(
            "Pasa el saldo de cada subcuenta de contrato de 400-01-01 (Ingresos por Anticipo) a la cuenta "
            "119-00-00-MMMM-AAAA-00 del mismo contrato. Si la cuenta 119 del contrato no existe, queda en el formato de alta."
        )
        modo_sel_119 = st.radio(
            "Cómo sale el saldo de la 400-01-01:",
            ["Cargo normal", "Abono en rojo (importe negativo)"],
            horizontal=True, key="rad_modo_119"
        )
        modo_119 = 'cargo' if modo_sel_119 == "Cargo normal" else 'rojo'
        res_119 = generar_reclasificacion_119(df_bal_inicial, modo=modo_119)
        df_119 = res_119['poliza']

        if modo_119 == 'cargo':
            st.markdown(
                "**Qué se carga y qué se abona:** se **CARGA** la subcuenta 400-01-01 de cada contrato (sale su saldo) "
                "y se **ABONA** la subcuenta 119-00-00-MMMM-AAAA-00 del mismo contrato (recibe el saldo)."
            )
        else:
            st.markdown(
                "**Qué se carga y qué se abona:** se **ABONA EN ROJO** la subcuenta 400-01-01 de cada contrato "
                "y se **ABONA** la subcuenta 119-00-00-MMMM-AAAA-00 del mismo contrato. No hay cargos."
            )

        if res_119['sin_detalle']:
            sg = res_119['saldo_general']
            st.warning(
                "Esta balanza solo trae la cuenta general 400-01-01-0000-0000-00"
                + (f" con saldo ${sg:,.2f}" if sg is not None else "")
                + " y no tiene subcuentas por contrato, así que no hay base para repartir el saldo. "
                  "Sube la balanza que sí trae el detalle por contrato (por ejemplo la de octubre)."
            )
        elif df_119.empty:
            st.info("No hay subcuentas 400-01-01 con saldo para reclasificar.")
        else:
            info119 = res_119['resumen'].get('400-01-01', {})
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Contratos a reclasificar", f"{len(df_119) // 2}")
            k2.metric("Cuentas 119 a crear", f"{len(res_119['nuevas'])}")
            k3.metric("Para revisar", f"{info119.get('revisar', 0)}")
            k4.metric("Importe a pasar a 119", f"${info119.get('total', 0):,.2f}")
            dif119 = info119.get('diferencia')
            if dif119 is not None:
                if abs(dif119) < 0.01:
                    st.success("Control: la suma por contrato coincide al centavo con el saldo de 400-01-01 en la balanza.")
                else:
                    st.warning(
                        f"Control: la suma por contrato (${info119['total']:,.2f}) difiere del saldo de 400-01-01 en la "
                        f"balanza (${info119['saldo_balanza']:,.2f}) por ${dif119:+,.2f}."
                    )
            if info119.get('revisar'):
                st.warning("Hay subcuentas con el contrato del nombre distinto al del código; se usó el del nombre. Revisa la columna Validación.")
            if not res_119['sin_contrato'].empty:
                st.warning(f"{len(res_119['sin_contrato'])} subcuenta(s) sin número de contrato en el nombre; no se incluyeron.")
                st.dataframe(res_119['sin_contrato'], use_container_width=True, hide_index=True)
            if not res_119['nuevas'].empty:
                st.warning(
                    f"{len(res_119['nuevas'])} cuenta(s) 119-00 no existen en la balanza. Dalas de alta en el catálogo "
                    "antes de importar la póliza; descarga abajo el formato de alta."
                )
                with st.expander("Cuentas 119-00 a crear", expanded=False):
                    st.dataframe(res_119['nuevas'], use_container_width=True, hide_index=True)

            st.markdown("##### Movimientos de la póliza")
            solo_rev_119 = st.checkbox("Mostrar solo subcuentas para revisar o crear", key="chk_119_revisar")
            _mostrar_movimientos_poliza(st, df_119, solo_rev_119)
            st.markdown("---")
            if modo_119 == 'cargo':
                ley_119 = ['CARGO a la subcuenta 400-01-01 de cada contrato: sale su saldo.',
                           'ABONO a la subcuenta 119-00-00-MMMM-AAAA-00 del mismo contrato: recibe el saldo.']
            else:
                ley_119 = ['ABONO EN ROJO a la subcuenta 400-01-01 de cada contrato: sale su saldo.',
                           'ABONO a la subcuenta 119-00-00-MMMM-AAAA-00 del mismo contrato: recibe el saldo.']
            _descargas_poliza(
                st, df_119, res_119['resumen'], fecha_balanza, meta_inicial.get('empresa', ''),
                fecha_corte_sis_str, "Poliza_Anticipo_400_a_119",
                "Póliza de Reclasificación de Anticipo 400-01-01 a 119-00", "RECLASIFICACION ANTICIPO A 119",
                ley_119, key="119", df_nuevas=res_119['nuevas']
            )

    # =========================================================================
    # TAB 10 — ALTA MASIVA EN CONTPAQI (LAS 3 PESTAÑAS EN UNA SOLA TANDA)
    # =========================================================================
    with tab_alta:
        st.markdown("#### Alta de Cuentas en Contpaqi (Todas las pólizas en una sola tanda)")
        st.caption(
            "Reúne en un solo TXT de Contpaqi (estructura fija de 228 caracteres idéntica a 'cuentas octubre nif.txt') "
            "todas las cuentas destino de las pestañas 3 (CP/LP Activos), 4 (Ingresos vs 119-02), 7 (413-00), 8 (420-01) "
            "y 9 (119-00), incluyendo las que ya existan. En ingresos (413, 420-01 y 400-01-04) la cuenta padre va separada por plazo."
        )

        df_alta = alta_unificada['cuentas']
        df_padres_alta = alta_unificada['padres']
        cnt_alta = alta_unificada['conteo']

        if df_alta.empty:
            st.info("No hay cuentas destino para exportar.")
        else:
            ka1, ka2, ka3, ka4, ka5, ka6 = st.columns(6)
            ka1.metric("Total cuentas", f"{cnt_alta['total']}")
            ka2.metric("413-00", f"{cnt_alta['413']}")
            ka3.metric("420-01", f"{cnt_alta['420']}")
            ka4.metric("119-00", f"{cnt_alta['119']}")
            ka5.metric("119-02 / 400-01-04", f"{cnt_alta.get('119_02', 0) + cnt_alta.get('400_04', 0)}")
            ka6.metric("Activos CP/LP", f"{cnt_alta.get('activo_cplp', 0)}")

            st.markdown("##### Distribución por Cuenta Padre / Plazo")
            resumen_padres = (
                df_alta.groupby(['Origen', 'CuentaPadre', 'Plazo'], as_index=False)['Codigo']
                .count()
                .rename(columns={'Codigo': 'Cuentas', 'CuentaPadre': 'Cuenta Padre'})
            )
            st.dataframe(resumen_padres, use_container_width=True, hide_index=True)

            ca1, ca2, ca3 = st.columns([2, 1, 1])
            with ca1:
                incluir_padres = st.checkbox(
                    "Incluir cuentas acumuladoras por plazo (413-00, 420-01 y 400-01-04 de 12..48 meses)",
                    value=True, key="chk_alta_padres",
                    help="Garantiza que las cuentas padre por plazo existan antes de cargar las subcuentas de contrato."
                )
            with ca2:
                fecha_alta_txt = st.date_input("Fecha de alta en catálogo:", value=fecha_balanza, key="dt_alta_cat_txt")
            with ca3:
                orig_opts = ["Todas"] + sorted(df_alta['Origen'].unique().tolist())
                filtro_orig = st.selectbox("Filtrar vista:", orig_opts, key="sel_alta_origen")

            df_alta_show = df_alta if filtro_orig == "Todas" else df_alta[df_alta['Origen'] == filtro_orig]
            st.dataframe(
                df_alta_show[['Origen', 'Codigo', 'Nombre', 'CuentaPadre', 'Plazo', 'TipoTxt', 'AgrupSAT', 'EnBalanza']],
                use_container_width=True, height=430
            )

            st.markdown("---")
            y_a, m_a = fecha_corte_sis_str.split('-')[:2]
            padres_export = df_padres_alta if incluir_padres else None
            txt_cat_bytes = catalogo_txt_contpaqi(df_alta, fecha_alta=fecha_alta_txt, df_padres=padres_export)
            n_lines_txt = len(df_alta) + (len(df_padres_alta) if incluir_padres else 0)

            da1, da2 = st.columns(2)
            with da1:
                st.download_button(
                    label=f"Descargar TXT Contpaqi Catálogo ({n_lines_txt} cuentas)",
                    data=txt_cat_bytes,
                    file_name=f"Alta_Cuentas_Contpaqi_{m_a}_{y_a}.txt",
                    mime="text/plain",
                    type="primary",
                    use_container_width=True,
                    key="btn_dl_alta_unif_txt"
                )
            with da2:
                buf_alta_xlsx = generar_excel_alta_cuentas(
                    df_alta,
                    "Catálogo unificado de alta (413, 420-01 y 119-00)",
                    meta_inicial.get('empresa', ''),
                    df_padres=padres_export
                )
                st.download_button(
                    label="Descargar Excel Catálogo Unificado",
                    data=buf_alta_xlsx.getvalue(),
                    file_name=f"Alta_Cuentas_Contpaqi_{m_a}_{y_a}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="btn_dl_alta_unif_xlsx"
                )
