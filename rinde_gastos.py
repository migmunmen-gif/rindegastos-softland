"""
rinde_gastos.py  —  Flujo automatizado Rinde Gastos → Comprobante Softland
===========================================================================
Inputs  : 33.xlsx (catálogo), 2026_may_14_Gastos.xlsx (rendiciones), EJEMPLO.xlsx (plantilla)
Output  : RindeGastos_YYYYMMDD.xlsx  (multipestaña, compatible Softland/ERP)
Histórico: historico_rinde.xlsx  (log acumulativo entre ejecuciones)

Uso:
    python rinde_gastos.py
    python rinde_gastos.py --gastos "ruta/otro_archivo.xlsx"
    python rinde_gastos.py --haber 1-1-01-01   # cambiar cuenta HABER
"""

import argparse
import os
from copy import copy
from datetime import datetime

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ── Rutas por defecto ──────────────────────────────────────────────────────────
BASE_DIR    = r"C:\Users\SERVICIOS\Desktop\todos los proyectos\CENTRALIZACION"
CATALOGO    = r"C:\Users\SERVICIOS\Desktop\33.xlsx"
GASTOS_DEF  = r"C:\Users\SERVICIOS\Desktop\2026_may_14_Gastos.xlsx"
EJEMPLO     = r"C:\Users\SERVICIOS\Desktop\EJEMPLO.xlsx"
HISTORICO   = os.path.join(BASE_DIR, "historico_rinde.xlsx")

# Cuenta HABER por defecto (Caja Chica)
HABER_DEFAULT = "1-1-01-59"

# ── Columnas del formato Softland (1-indexadas, openpyxl) ─────────────────────
COL = {
    "correlativo":    1,
    "cuenta":         2,
    "debe":           3,
    "haber":          4,
    "descripcion":    5,
    "mes":            6,
    "vendedor":      10,
    "cod_detalle":   15,   # O — Código Detalle de Gasto
    "cant_concepto": 16,   # P — Cantidad Concepto de Gasto
    "centro_costo":  17,   # Q — Código Centro de Costo
    "auxiliar":      20,
    "tipo_doc":      21,
    "nro_doc":       22,
    "fecha_emision": 23,
    "fecha_venc":    24,
    "tipo_ref":      25,
    "nro_ref":       26,
}

CENTRO_COSTO_DEFAULT = "A-01-01"   # para cuentas de gasto 4-x-xx-xx

# Mapeo Política → (cuenta HABER, tipo_doc, desc_prefix)
POLITICA_HABER = {
    "administración": ("1-1-01-59", "CC", "CAJA CHICA"),
}
HABER_OPERACIONES = ("1-1-05-05", "FR", "FXR")


def get_haber_config(politica: str):
    """Devuelve (cuenta_haber, tipo_doc, desc_prefix) según la política del empleado."""
    key = (politica or "").strip().lower()
    return POLITICA_HABER.get(key, HABER_OPERACIONES)


def parse_cuenta(raw: str):
    """
    Descompone 'CUENTA / DETALLE' en (cuenta, cod_detalle).
    Ej: '2-3-04-03 / 11-141' -> ('2-3-04-03', '11-141')
        '4-2-04-08'           -> ('4-2-04-08', None)
    """
    if " / " in raw:
        parts = raw.split(" / ", 1)
        return parts[0].strip(), parts[1].strip()
    return raw.strip(), None


def classify_cols(cuenta: str, cod_detalle_raw):
    """
    Devuelve (cod_detalle, cant_concepto, centro_costo) según el tipo de cuenta.
    - Gastos 4-x  : Q = A-01-01, O/P vacíos
    - 2-3-04-03   : O = código detalle, P = 1, Q vacío
    - Resto (1-x) : todo vacío
    """
    if cuenta.startswith("4-"):
        return None, None, CENTRO_COSTO_DEFAULT
    if cod_detalle_raw:
        return cod_detalle_raw, 1, None
    return None, None, None


def build_desc_debe(folio, comercio, nota):
    """R. {FOLIO} PAGO BOLETA {COMERCIO} {NOTA} — max 60 chars."""
    prefix = f"R. {folio} PAGO BOLETA "
    resto  = f"{comercio} {nota}".strip()
    return (prefix + resto)[:60]


def build_desc_haber(folio, empleado, desc_prefix):
    """CAJA CHICA {FOLIO} {EMPLEADO} o FXR {FOLIO} {EMPLEADO}."""
    return f"{desc_prefix} {folio} {empleado.upper()}"[:60]

# ── Estilos ────────────────────────────────────────────────────────────────────
FILL_YELLOW  = PatternFill("solid", fgColor="FFFF00")   # cuenta pendiente
FILL_HEADER  = PatternFill("solid", fgColor="1F4E79")   # encabezados resumen
FILL_PEND_H  = PatternFill("solid", fgColor="C00000")   # encabezados pendientes
FONT_WHITE_B = Font(bold=True, color="FFFFFF", name="Arial", size=10)
FONT_BOLD    = Font(bold=True, name="Arial", size=10)
FONT_NORMAL  = Font(name="Arial", size=10)
FONT_BLUE    = Font(name="Arial", size=10, color="0000FF")  # HABER (harcoded)

HEADER_ROWS = 7   # filas de cabecera en EJEMPLO antes de los datos


# ══════════════════════════════════════════════════════════════════════════════
# 1. CARGA DE DATOS
# ══════════════════════════════════════════════════════════════════════════════

def load_catalog(path: str) -> set:
    df = pd.read_excel(path, header=0)
    return set(df.iloc[:, 0].astype(str).str.strip())


def load_gastos(path: str) -> pd.DataFrame:
    df = pd.read_excel(path, header=0)
    df.columns = df.columns.str.strip()
    df["Fecha"] = pd.to_datetime(df["Fecha"], dayfirst=True, errors="coerce")
    df["Cuenta Contable"]     = df["Cuenta Contable"].astype(str).str.strip()
    df["Numero de empleado"]  = df["Numero de empleado"].astype(str).str.strip()
    df["Folio Informe"]       = df["Folio Informe"].astype(str).str.strip()
    df["Total"]               = pd.to_numeric(df["Total"], errors="coerce").fillna(0)
    return df


def get_next_correlativo(hist_path: str) -> int:
    if os.path.exists(hist_path):
        try:
            hist = pd.read_excel(hist_path, sheet_name="Histórico")
            if len(hist) and "Correlativo" in hist.columns:
                return int(hist["Correlativo"].max()) + 1
        except Exception:
            pass
    return 1


# ══════════════════════════════════════════════════════════════════════════════
# 2. TRANSFORMACIÓN
# ══════════════════════════════════════════════════════════════════════════════

def build_rows(gastos_df: pd.DataFrame, catalogo: set,
               haber_cuenta_override: str, start_corr: int):
    """
    Retorna (rows_comp, rows_pend, rows_hist).
    rows_comp  : lista de dicts para el comprobante (DEBE + HABER por folio).
    rows_pend  : cuentas no encontradas en catálogo.
    rows_hist  : log del histórico.

    Patrón basado en archivo de referencia CENTRALIZA RENDICIONES 2025:
    - DEBE boleta (4-x)  : desc=R.{folio} PAGO BOLETA {comercio} {nota}, col17=A-01-01
    - DEBE 2-3-04-03     : desc=R.{folio} PAGO BOLETA ..., col15=detalle, col16=1
    - HABER CC           : 1-1-01-59, col21=CC, col22=folio, col20=RUT empleado
    - HABER FXR          : 1-1-05-05, col21=FR, col22=folio, col20=RUT empleado
    - Col1 (correlativo) : vacío — Softland asigna automáticamente al importar
    """
    pol_col   = [c for c in gastos_df.columns if "ol" in c.lower() and "tica" in c.lower()]
    pol_col   = pol_col[0] if pol_col else None
    com_col   = [c for c in gastos_df.columns if "omercio" in c.lower()]
    com_col   = com_col[0] if com_col else None

    rows_comp, rows_pend, rows_hist = [], [], []

    for folio, group in gastos_df.groupby("Folio Informe", sort=False):
        empleado    = group["Empleado"].iloc[0]
        rut         = group["Numero de empleado"].iloc[0]
        politica    = group[pol_col].iloc[0] if pol_col else ""
        fecha       = group["Fecha"].iloc[0]
        fecha_str   = fecha.strftime("%d/%m/%Y") if pd.notna(fecha) else ""
        total_folio = int(group["Total"].sum())

        # Determinar cuenta HABER y tipo según política del empleado
        if haber_cuenta_override and haber_cuenta_override != HABER_DEFAULT:
            haber_cuenta = haber_cuenta_override
            haber_tipo   = "CC" if haber_cuenta == "1-1-01-59" else "FR"
            haber_prefix = "CAJA CHICA" if haber_cuenta == "1-1-01-59" else "FXR"
        else:
            haber_cuenta, haber_tipo, haber_prefix = get_haber_config(politica)

        # ── DEBE: una línea por gasto ──────────────────────────────────────
        n_pendientes = 0
        for _, exp in group.iterrows():
            cuenta_raw          = exp["Cuenta Contable"]
            cuenta, cod_det_raw = parse_cuenta(cuenta_raw)
            cod_det, cant_conc, centro = classify_cols(cuenta, cod_det_raw)
            es_pendiente        = cuenta not in catalogo
            if es_pendiente:
                n_pendientes += 1

            comercio = str(exp[com_col] if com_col else "").strip()
            nota     = str(exp.get("Nota Gasto", "")).strip()
            desc     = build_desc_debe(folio, comercio, nota)

            rows_comp.append({
                "correlativo":   None,           # col 1 — Softland asigna
                "cuenta":        cuenta,          # col 2
                "debe":          int(exp["Total"]),  # col 3
                "haber":         None,            # col 4
                "descripcion":   desc,            # col 5
                "mes":           None,            # col 6 — vacío (como referencia)
                "vendedor":      None,            # col 10 — vacío para boletas
                "cod_detalle":   cod_det,         # col 15
                "cant_concepto": cant_conc,       # col 16
                "centro_costo":  centro,          # col 17
                "auxiliar":      None,            # col 20 — vacío para DEBE
                "tipo_doc":      None,            # col 21 — vacío para boletas
                "nro_doc":       None,            # col 22 — vacío para boletas
                "fecha_emision": None,            # col 23
                "fecha_venc":    None,            # col 24
                "tipo_ref":      None,            # col 25
                "nro_ref":       None,            # col 26
                "tipo":          "debe",
                "pendiente":     es_pendiente,
                "folio":         folio,
                "empleado":      empleado,
            })

            if es_pendiente:
                rows_pend.append({
                    "Folio":           folio,
                    "Empleado":        empleado,
                    "RUT":             rut,
                    "Fecha":           fecha_str,
                    "Cuenta Contable": cuenta,
                    "Descripcion":     str(exp.get("Categoria", exp.get("Categoría", ""))),
                    "Total CLP":       int(exp["Total"]),
                    "Nota":            nota,
                })

        # ── HABER: una línea con el total del folio ────────────────────────
        haber_pend = haber_cuenta not in catalogo
        desc_h     = build_desc_haber(folio, empleado, haber_prefix)

        rows_comp.append({
            "correlativo":   None,
            "cuenta":        haber_cuenta,
            "debe":          None,
            "haber":         total_folio,
            "descripcion":   desc_h,
            "mes":           None,
            "vendedor":      None,
            "cod_detalle":   None,
            "cant_concepto": None,
            "centro_costo":  None,
            "auxiliar":      rut,            # col 20 — RUT empleado en HABER
            "tipo_doc":      haber_tipo,     # col 21 — CC o FR
            "nro_doc":       folio,          # col 22
            "fecha_emision": fecha_str,      # col 23
            "fecha_venc":    fecha_str,      # col 24
            "tipo_ref":      haber_tipo,     # col 25
            "nro_ref":       folio,          # col 26
            "tipo":          "haber",
            "pendiente":     haber_pend,
            "folio":         folio,
            "empleado":      empleado,
        })

        rows_hist.append({
            "Fecha_Generacion": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "Folio":            folio,
            "Empleado":         empleado,
            "RUT":              rut,
            "Politica":         politica,
            "Fecha_Gasto":      fecha_str,
            "Total_CLP":        total_folio,
            "N_Gastos":         len(group),
            "Ctas_Pendientes":  n_pendientes,
            "Haber_Cuenta":     haber_cuenta,
            "Haber_Tipo":       haber_tipo,
            "Fuente":           os.path.basename(gastos_df.attrs.get("source", "")),
        })

    return rows_comp, rows_pend, rows_hist


# ══════════════════════════════════════════════════════════════════════════════
# 3. ESCRITURA EXCEL
# ══════════════════════════════════════════════════════════════════════════════

def copy_template_headers(ws_src, ws_dst, n_rows: int = HEADER_ROWS):
    """Copia las filas de cabecera de la plantilla preservando estilos."""
    for r in range(1, n_rows + 1):
        for c in range(1, 61):
            src = ws_src.cell(r, c)
            dst = ws_dst.cell(r, c)
            dst.value = src.value
            if src.has_style:
                try:
                    dst.font        = copy(src.font)
                    dst.fill        = copy(src.fill)
                    dst.alignment   = copy(src.alignment)
                    dst.border      = copy(src.border)
                    dst.number_format = src.number_format
                except Exception:
                    pass
    # ancho de columnas
    for c in range(1, 61):
        letter = get_column_letter(c)
        if letter in ws_src.column_dimensions:
            ws_dst.column_dimensions[letter].width = ws_src.column_dimensions[letter].width


def write_comprobante(ws, rows: list, start_row: int = HEADER_ROWS + 1):
    for i, row in enumerate(rows):
        r = start_row + i

        def w(key, val):
            ws.cell(r, COL[key]).value = val

        w("correlativo",    row["correlativo"])
        w("cuenta",         row["cuenta"])
        w("debe",           row["debe"])
        w("haber",          row["haber"])
        w("descripcion",    row["descripcion"])
        w("mes",            row["mes"])
        w("vendedor",       row["vendedor"])
        w("cod_detalle",    row.get("cod_detalle"))
        w("cant_concepto",  row.get("cant_concepto"))
        w("centro_costo",   row.get("centro_costo"))
        w("auxiliar",       row["auxiliar"])
        w("tipo_doc",       row["tipo_doc"])
        w("nro_doc",        row["nro_doc"])
        w("fecha_emision",  row["fecha_emision"])
        w("fecha_venc",     row["fecha_venc"])
        w("tipo_ref",       row["tipo_ref"])
        w("nro_ref",        row["nro_ref"])

        # Fuente base para toda la fila
        for c in range(1, 61):
            ws.cell(r, c).font = FONT_NORMAL

        # Cuenta pendiente → fondo amarillo
        if row.get("pendiente"):
            ws.cell(r, COL["cuenta"]).fill = FILL_YELLOW
            ws.cell(r, COL["cuenta"]).font = Font(name="Arial", size=10, bold=True)

        # Línea HABER → texto azul (hardcoded input)
        if row.get("tipo") == "haber":
            ws.cell(r, COL["cuenta"]).font = FONT_BLUE
            ws.cell(r, COL["haber"]).font  = FONT_BLUE


def write_pendientes(ws, rows: list):
    headers = ["Folio", "Empleado", "RUT", "Fecha", "Cuenta Contable",
                "Descripción", "Total CLP", "Nota"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(1, ci, h)
        c.font = FONT_WHITE_B
        c.fill = FILL_PEND_H
        c.alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 18

    if rows:
        for ri, row in enumerate(rows, 2):
            for ci, h in enumerate(headers, 1):
                cell = ws.cell(ri, ci)
                cell.value = row.get(h)
                cell.font  = FONT_NORMAL
    else:
        ws.cell(2, 1).value = "Sin cuentas pendientes ✓"
        ws.cell(2, 1).font  = Font(name="Arial", size=10, color="00AA00", bold=True)

    _autofit(ws, headers)


def write_historico(ws, rows: list):
    if not rows:
        return
    headers = list(rows[0].keys())
    for ci, h in enumerate(headers, 1):
        c = ws.cell(1, ci, h)
        c.font = FONT_WHITE_B
        c.fill = FILL_HEADER
        c.alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 18

    for ri, row in enumerate(rows, 2):
        for ci, h in enumerate(headers, 1):
            cell = ws.cell(ri, ci)
            cell.value = row.get(h)
            cell.font  = FONT_NORMAL

    _autofit(ws, headers)


def write_resumen(ws, rows_comp: list, rows_pend: list, rows_hist: list,
                  gastos_path: str, haber_cuenta: str):
    today = datetime.now()

    data = [
        ("RESUMEN — RINDE GASTOS", ""),
        ("", ""),
        ("Fecha generación",    today.strftime("%d/%m/%Y %H:%M")),
        ("Fuente de datos",     os.path.basename(gastos_path)),
        ("Cuenta HABER",        haber_cuenta),
        ("", ""),
        ("Total líneas comprobante", len(rows_comp)),
        ("Total folios procesados",  len(rows_hist)),
        ("Cuentas pendientes",        len(rows_pend)),
        ("Total DEBE (CLP)",
            sum(r["debe"] for r in rows_comp if r["debe"] is not None)),
        ("Total HABER (CLP)",
            sum(r["haber"] for r in rows_comp if r["haber"] is not None)),
    ]

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 40

    for ri, (label, value) in enumerate(data, 1):
        a = ws.cell(ri, 1, label)
        b = ws.cell(ri, 2, value)
        if ri == 1:
            a.font = Font(name="Arial", size=14, bold=True, color="1F4E79")
            ws.merge_cells(f"A1:B1")
        elif label == "":
            pass
        else:
            a.font = Font(name="Arial", size=10, bold=True)
            b.font = Font(name="Arial", size=10)
            if isinstance(value, int):
                b.number_format = "#,##0"


def _autofit(ws, headers):
    for ci, h in enumerate(headers, 1):
        max_w = max(len(str(h)), 10)
        for ri in range(2, ws.max_row + 1):
            v = ws.cell(ri, ci).value
            if v:
                max_w = max(max_w, min(len(str(v)), 40))
        ws.column_dimensions[get_column_letter(ci)].width = max_w + 2


# ══════════════════════════════════════════════════════════════════════════════
# 4. HISTÓRICO PERSISTENTE
# ══════════════════════════════════════════════════════════════════════════════

def update_historico(hist_path: str, new_rows: list):
    """Agrega las nuevas filas al archivo histórico acumulativo."""
    if not new_rows:
        return

    headers = list(new_rows[0].keys())

    if os.path.exists(hist_path):
        wb = load_workbook(hist_path)
        ws = wb["Histórico"] if "Histórico" in wb.sheetnames else wb.create_sheet("Histórico")
        start = ws.max_row + 1
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Histórico"
        # Escribir encabezados
        for ci, h in enumerate(headers, 1):
            c = ws.cell(1, ci, h)
            c.font = FONT_WHITE_B
            c.fill = FILL_HEADER
        start = 2

    for ri, row in enumerate(new_rows, start):
        for ci, h in enumerate(headers, 1):
            ws.cell(ri, ci).value = row.get(h)

    wb.save(hist_path)


# ══════════════════════════════════════════════════════════════════════════════
# 5. MAIN
# ══════════════════════════════════════════════════════════════════════════════

def run(gastos_path: str = GASTOS_DEF, haber_cuenta: str = HABER_DEFAULT,
        output_dir: str = BASE_DIR):

    print("== Rinde Gastos == Iniciando procesamiento ==========================")
    print(f"  Gastos   : {gastos_path}")
    print(f"  Catalogo : {CATALOGO}")
    print(f"  Plantilla: {EJEMPLO}")
    print(f"  Cta HABER: {haber_cuenta}")

    # Cargar datos
    catalogo  = load_catalog(CATALOGO)
    gastos_df = load_gastos(gastos_path)
    gastos_df.attrs["source"] = gastos_path

    print(f"  Registros gastos: {len(gastos_df)} | Folios: {gastos_df['Folio Informe'].nunique()}")

    # Correlativo
    next_corr = get_next_correlativo(HISTORICO)
    print(f"  Correlativo inicial: {next_corr}")

    # Transformar
    rows_comp, rows_pend, rows_hist = build_rows(
        gastos_df, catalogo, haber_cuenta, next_corr
    )

    print(f"  Lineas comprobante: {len(rows_comp)} | Pendientes: {len(rows_pend)}")

    # Construir workbook de salida
    wb_ej  = load_workbook(EJEMPLO)
    # Usar Hoja2 (tiene datos de ejemplo más completos)
    ws_tmpl = wb_ej["Hoja2"] if "Hoja2" in wb_ej.sheetnames else wb_ej.active

    wb_out = Workbook()
    wb_out.remove(wb_out.active)

    date_str = datetime.now().strftime("%Y%m%d")

    # Pestaña 1: Comprobante
    ws_comp = wb_out.create_sheet(f"Comprobante_{date_str}")
    copy_template_headers(ws_tmpl, ws_comp)
    write_comprobante(ws_comp, rows_comp, start_row=HEADER_ROWS + 1)

    # Pestaña 2: Pendientes
    ws_pend = wb_out.create_sheet("Pendientes")
    write_pendientes(ws_pend, rows_pend)

    # Pestaña 3: Histórico de esta ejecución
    ws_hist = wb_out.create_sheet("Histórico")
    write_historico(ws_hist, rows_hist)

    # Pestaña 4: Resumen
    ws_res = wb_out.create_sheet("Resumen")
    write_resumen(ws_res, rows_comp, rows_pend, rows_hist, gastos_path, haber_cuenta)

    # Guardar
    output_path = os.path.join(output_dir, f"RindeGastos_{date_str}.xlsx")
    wb_out.save(output_path)
    print(f"  Guardado: {output_path}")

    # Actualizar histórico persistente
    update_historico(HISTORICO, rows_hist)
    print(f"  Historico actualizado: {HISTORICO}")

    # Resumen final
    total_debe  = sum(r["debe"]  for r in rows_comp if r["debe"]  is not None)
    total_haber = sum(r["haber"] for r in rows_comp if r["haber"] is not None)
    print(f"\n  [OK] Total DEBE  : ${total_debe:,.0f}")
    print(f"  [OK] Total HABER : ${total_haber:,.0f}")
    cuadre = "OK - CUADRADO" if total_debe == total_haber else "ADVERTENCIA - DESCUADRE"
    print(f"  [{cuadre}] Cuadre DEBE/HABER")
    if rows_pend:
        print(f"\n  [AVISO] {len(rows_pend)} lineas con cuenta NO encontrada en catalogo:")
        ctas = set(r["Cuenta Contable"] for r in rows_pend)
        for c in sorted(ctas):
            print(f"     - {c}")
    print("\n== Proceso completado ================================================")
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Rinde Gastos → Comprobante Softland")
    parser.add_argument("--gastos",  default=GASTOS_DEF,    help="Ruta archivo gastos .xlsx")
    parser.add_argument("--haber",   default=HABER_DEFAULT,  help="Cuenta HABER (Caja Chica o Banco)")
    parser.add_argument("--outdir",  default=BASE_DIR,        help="Directorio de salida")
    args = parser.parse_args()
    run(args.gastos, args.haber, args.outdir)
