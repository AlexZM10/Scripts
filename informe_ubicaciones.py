# -*- coding: utf-8 -*-
"""
Informe de ubicaciones — versión separada por lote:
- Prefijo "M" se ANTEPONE a la referencia (PT116 -> MPT116).
- Tabla principal: excluye lotes vacíos y ordena Z→A por 'Lote'.
- Hoja "Lotes vacíos": contiene SOLO entradas sin lote.
- Totales por hoja: "Total ubicaciones" (conteo de Ubicación ÚNICA) separado.
- Historias y gráficas separadas (con lote / sin lote), mensuales.
- Fechas mostradas con slash 'yyyy/mm/dd' y sin hora.
"""

import os
import math
import locale
import sqlite3
import pandas as pd
import matplotlib.pyplot as plt
from datetime import date, datetime

from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Border, Side, Font, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image

from sap_gui_library import SapGui, Transaction, DataProcess
from Generales import send_email, close_excel, report_status, create_folder, automatic_width

try:
    import config  # Optional local config (not committed)
except Exception:
    config = None


def _get_env_bool(var_name: str, default: bool = False) -> bool:
    val = os.environ.get(var_name)
    if val is None:
        return default
    return val.strip().lower() in {"1", "true", "yes", "y", "on"}


def _get_env_list(var_name: str, fallback=None):
    val = os.environ.get(var_name)
    if val:
        return [item.strip() for item in val.replace(";", ",").split(",") if item.strip()]
    if config and hasattr(config, var_name):
        cfg_val = getattr(config, var_name)
        if isinstance(cfg_val, str):
            return [item.strip() for item in cfg_val.replace(";", ",").split(",") if item.strip()]
        if isinstance(cfg_val, (list, tuple)):
            return [str(item).strip() for item in cfg_val if str(item).strip()]
    return fallback or []


def _get_env_value(var_name: str, default=None):
    if os.environ.get(var_name):
        return os.environ[var_name]
    if config and hasattr(config, var_name):
        return getattr(config, var_name)
    return default


# =========================
# CONFIG
# =========================
SEND_EMAILS = _get_env_bool("UBICACIONES_SEND_EMAILS", default=False)
AFK = _get_env_bool("UBICACIONES_AFK", default=True)
INSERT = _get_env_bool("UBICACIONES_INSERT_DB", default=True)

FOLDER_PATH = os.path.abspath(
    os.path.expanduser(
        os.environ.get(
            "UBICACIONES_OUTPUT_DIR",
            os.path.join(os.getcwd(), "informe_ubicaciones_output"),
        )
    )
)
EXCEL_FILE = os.path.join(
    FOLDER_PATH,
    os.environ.get("UBICACIONES_EXCEL_NAME", "Informe de ubicaciones.xlsx"),
)
DATABASE_PATH = os.path.abspath(
    os.path.expanduser(
        os.environ.get(
            "UBICACIONES_DB_PATH",
            os.path.join(FOLDER_PATH, "Informe_ubicaciones.db"),
        )
    )
)

SAP_CONNECTION = os.environ.get("SAP_CONNECTION_NAME", "PRD [PRODUCTIVO]")
USER = _get_env_value("SAP_USERNAME")
PASSWORD = _get_env_value("SAP_PASSWORD")

EMAILS_TO = _get_env_list("UBICACIONES_EMAIL_TO")
EMAILS_CC = _get_env_list("UBICACIONES_EMAIL_CC")
EMAIL_SUBJECT = os.environ.get("UBICACIONES_EMAIL_SUBJECT", "INFORME DE UBICACIONES")

# ===== NOMBRES DE HOJAS / TITULOS =====
SHEET_PREBEL   = "Informe materiales Prebel"
SHEET_MILAGROS = "Informe materiales Milagros"
HIST_PREBEL    = "Historia mat. Prebel"
HIST_MILAGROS  = "Historia mat. Milagros"

CHART_TITLE_PREBEL   = "Ubicaciones materiales Prebel"
CHART_TITLE_MILAGROS = "Ubicaciones materiales Milagros"


# =========================
# DB
# =========================
def create_database():
    os.makedirs(os.path.dirname(DATABASE_PATH) or ".", exist_ok=True)
    con = sqlite3.connect(DATABASE_PATH)
    cur = con.cursor()
    # Historia principal: ubicaciones con lote (únicas)
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS ocupacion (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT NOT NULL,
            ubicaciones_ocupadas INTEGER NOT NULL
        )
        """
    )
    # Historia secundaria: ubicaciones sin lote (únicas)
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS lotes_vacios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT NOT NULL,
            cantidad INTEGER NOT NULL
        )
        """
    )
    con.commit()
    con.close()


def fetch_month(table_name: str):
    con = sqlite3.connect(DATABASE_PATH)
    cur = con.cursor()
    current_month = datetime.now().strftime("%Y-%m")
    cur.execute(
        f"""
        SELECT *
        FROM {table_name}
        WHERE strftime('%Y-%m', fecha) = ?
        ORDER BY fecha;
        """,
        (current_month,),
    )
    rows = cur.fetchall()
    con.close()
    return rows


def upsert(table: str, fecha: str, valor: int, colname: str):
    con = sqlite3.connect(DATABASE_PATH)
    cur = con.cursor()
    cur.execute(f"SELECT 1 FROM {table} WHERE fecha = ?", (fecha,))
    if cur.fetchone():
        cur.execute(f"UPDATE {table} SET {colname} = ? WHERE fecha = ?", (valor, fecha))
    else:
        cur.execute(f"INSERT INTO {table} (fecha, {colname}) VALUES (?, ?)", (fecha, valor))
    con.commit()
    con.close()


# =========================
# SAP — LX02 y ZPP56
# =========================
def LX02(sap_instance: SapGui) -> pd.DataFrame:
    """Ejecuta LX02, exporta CSV y devuelve DataFrame limpio."""
    transaction = Transaction(session=sap_instance.get_session(), code="LX02")
    transaction.start_transaction()
    session = transaction.session

    session.findbyid("wnd[0]").maximize()
    session.findbyid("wnd[0]/usr/ctxtS1_LGNUM").text = "exp"
    session.findbyid("wnd[0]/usr/ctxtS1_LGNUM").caretPosition = 3
    session.findbyid("wnd[0]").sendVKey(0)

    session.findbyid("wnd[0]/usr/ctxtS1_LGTYP-LOW").text = "rpt"
    session.findbyid("wnd[0]/usr/ctxtS1_LGTYP-LOW").setFocus()
    session.findbyid("wnd[0]/usr/ctxtS1_LGTYP-LOW").caretPosition = 3
    session.findbyid("wnd[0]").sendVKey(0)

    session.findbyid("wnd[0]/usr/ctxtWERKS-LOW").text = "1000"
    session.findbyid("wnd[0]/usr/ctxtWERKS-LOW").setFocus()
    session.findbyid("wnd[0]/usr/ctxtWERKS-LOW").caretPosition = 4
    session.findbyid("wnd[0]").sendVKey(0)

    session.findbyid("wnd[0]/usr/ctxtS1_LGPLA-LOW").setFocus()
    session.findbyid("wnd[0]/usr/ctxtS1_LGPLA-LOW").caretPosition = 0
    session.findbyid("wnd[0]/usr/btn%_S1_LGPLA_%_APP_%-VALU_PUSH").press()
    session.findbyid("wnd[1]/usr/tabsTAB_STRIP/tabpNOSV").select()
    session.findbyid("wnd[1]/tbar[0]/btn[24]").press()
    session.findbyid("wnd[1]/tbar[0]/btn[8]").press()

    transaction.run_transaction("Execute")

    session.findbyid("wnd[0]").maximize()
    session.findbyid("wnd[0]/mbar/menu[3]/menu[6]/menu[0]").select()

    transaction.export_in_toolbar(9)
    transaction.select_export_and_download(
        address=FOLDER_PATH,
        name="informe de ubicaciones",
        type_export="1",
        selection="Replace",
    )

    data = DataProcess(
        address_file=os.path.join(FOLDER_PATH, "informe de ubicaciones.csv"),
        skiprows=5,
    )
    data.edit_file(
        skip_first_row=True,
        strip_columns=True,
        dropna_columns=["Material"],  # descarta subtotales/encabezados sin material
        columns_from_str_to_float=["St. disp."],
    )
    return data.get_df()


def ZPP56(sap_instance: SapGui, main_df: pd.DataFrame) -> pd.DataFrame:
    """
    Ejecuta ZPP56 usando materiales SIN la 'M' inicial para la selección,
    sin modificar main_df (para no “reemplazar” letras).
    """
    materials_df = main_df.copy()
    materials_df["Material"] = materials_df["Material"].astype(str).str.lstrip("M")

    transaction = Transaction(session=sap_instance.get_session(), code="ZPP56")
    transaction.start_transaction()

    t = transaction.session
    t.findById("wnd[0]/tbar[0]/okcd").text = "/NZPP56"
    t.findById("wnd[0]").sendVKey(0)
    t.findById("wnd[0]/usr/ctxtSP$00008-LOW").text = "1000"
    t.findById("wnd[0]").sendVKey(0)
    t.findById("wnd[0]/usr/ctxtSP$00020-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00002-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00025-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00003-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00006-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00005-LOW").setFocus()
    t.findById("wnd[0]/usr/ctxtSP$00005-LOW").caretPosition = 8
    t.findById("wnd[0]/usr/btn%_SP$00005_%_APP_%-VALU_PUSH").press()

    transaction.set_values_in_multiple_selection_file(
        address=FOLDER_PATH,
        df=materials_df,
        column="Material",
        name="df_ZPP56",
        clean_before=True,
    )

    t.findById("wnd[0]/usr/txtSP$00051-LOW").text = ""
    t.findById("wnd[0]/usr/txtSP$00055-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00034-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00009-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00013-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00010-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00011-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00012-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00029-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00007-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00054-LOW").text = ""
    t.findById("wnd[0]/usr/ctxtSP$00015-LOW").text = ""
    t.findById("wnd[0]/usr/ctxt%LAYOUT").text = "/INF_INV_ANT"
    t.findById("wnd[0]/usr/ctxt%LAYOUT").setFocus()
    t.findById("wnd[0]/usr/ctxt%LAYOUT").caretPosition = 12

    transaction.run_transaction("Execute")

    t.findById("wnd[0]/usr/cntlCONTAINER/shellcont/shell").pressToolbarContextButton("&MB_VIEW")
    t.findById("wnd[0]/usr/cntlCONTAINER/shellcont/shell").selectContextMenuItem("&PRINT_BACK_PREVIEW")

    transaction.export_in_toolbar(45)
    transaction.select_export_and_download(address=FOLDER_PATH, name="ZPP56")

    data = DataProcess(
        address_file=os.path.join(FOLDER_PATH, "ZPP56.csv"),
        skiprows=4,
    )
    data.edit_file(skip_first_row=True)
    return data.get_df()


# =========================
# Post-proceso y Excel
# =========================
def processData(main_df: pd.DataFrame, df_zpp56: pd.DataFrame) -> pd.DataFrame:
    """
    LEFT join sin tocar 'Material' original;
    clave de empareje: Material sin 'M' a la izquierda con Material de ZPP56.
    """
    m = main_df.copy()
    m["__key"] = m["Material"].astype(str).str.lstrip("M")
    dz = df_zpp56.copy()
    dz["Material"] = dz["Material"].astype(str)

    merged = pd.merge(m, dz, how="left", left_on="__key", right_on="Material")
    merged.drop(columns=["__key", "Material_y"], inplace=True, errors="ignore")
    merged.rename(columns={"Material_x": "Material"}, inplace=True, errors="ignore")
    return merged


def mainDataToExcel(df: pd.DataFrame, date_: date):
    """
      - Hoja principal:  'Informe materiales Prebel'
      - Segunda hoja:    'Informe materiales Milagros'
    """
    df_full = df.copy()

    # 1) Fecha
    df_full["Fecha"] = date_.strftime("%Y/%m/%d")

    # 2) Referencia = 'M' antepuesta (sin reemplazar)
    def _to_ref(x):
        if pd.isna(x): return pd.NA
        s = str(x).strip()
        if not s: return pd.NA
        return s if s.startswith("M") else "M" + s
    df_full["Referencia"] = df_full["Material"].apply(_to_ref)

    # 3) Reordenar/renombrar columnas
    df_full = df_full.reindex(columns=[
        "Fecha","Material","NºMaterial antiguo","Lote","Texto breve de material",
        "Tp.","Ubicación","St. disp.","UMB","Cad./FPC","Fecha EM","Referencia",
    ])
    df_full.rename(inplace=True, columns={"St. disp.": "cantidad", "NºMaterial antiguo": "Codigo"})

    # 4) Exigir 'Referencia'
    df_full = df_full[df_full["Referencia"].notna() & (df_full["Referencia"].astype(str).str.strip() != "")]

    # 5) Fechas SIN HORA
    df_full["Cad./FPC"] = pd.to_datetime(df_full["Cad./FPC"], dayfirst=True, errors="coerce").dt.date
    df_full["Fecha EM"] = pd.to_datetime(df_full["Fecha EM"],  dayfirst=True, errors="coerce").dt.date

    # 6) Split: principal (con lote) y "sin lote"
    is_empty_lote = df_full["Lote"].isna() | (df_full["Lote"].astype(str).str.strip() == "")
    df_milagros   = df_full[is_empty_lote].copy()   # (antes "Lotes vacíos")
    df_prebel     = df_full[~is_empty_lote].copy()  # principal

    # 7) Orden principal por Lote Z→A
    if "Lote" in df_prebel.columns:
        df_prebel = df_prebel.sort_values(by="Lote", ascending=False, na_position="last", kind="mergesort").reset_index(drop=True)
    # ——— Rellenar 'Codigo' en MILAGROS a partir de 'Referencia' sin la 'M' inicial ———
    def _ref_to_codigo(ref):
        """Convierte 'MXXXXX' -> 'XXXXX'. Si está vacío/NaN, deja NA."""
        if pd.isna(ref):
            return pd.NA
        s = str(ref).strip()
        if not s:
            return pd.NA
        # Quita solo la primera 'M' si está al inicio (no toca otras letras)
        return s[1:] if s.startswith("M") else s

    # Solo para la hoja Milagros (sin lote):
    df_milagros["Codigo"] = df_milagros["Referencia"].apply(_ref_to_codigo)

    # 8) Escribir Excel — ahora con nombres definitivos
    cols_out = ["Fecha","Referencia","Codigo","Lote","Texto breve de material","Tp.","Ubicación","cantidad","UMB","Cad./FPC","Fecha EM"]
    # Hoja principal (Prebel) — crea libro desde cero con ese nombre
    df_prebel.to_excel(EXCEL_FILE, index=False, columns=cols_out, sheet_name=SHEET_PREBEL)

    # Hoja Milagros (antes "Lotes vacíos")
    wb = load_workbook(EXCEL_FILE)
    if SHEET_MILAGROS in wb.sheetnames:
        del wb[SHEET_MILAGROS]
    ws = wb.create_sheet(SHEET_MILAGROS)
    # Encabezados
    for j, h in enumerate(cols_out, start=1):
        ws.cell(row=1, column=j).value = h
    # Filas
    for i, (_, row) in enumerate(df_milagros[cols_out].iterrows(), start=2):
        for j, h in enumerate(cols_out, start=1):
            ws.cell(row=i, column=j).value = row[h]
    wb.save(EXCEL_FILE)

    return df_prebel, df_milagros


# =========================
# Estilo, resumen y “Historias”
# =========================
def set_short_date_format(file_path):
    wb = load_workbook(file_path)

    def _apply(ws, col_names):
        headers = {(str(c.value).strip() if c.value is not None else ""): idx for idx, c in enumerate(ws[1], start=1)}
        for name in col_names:
            j = headers.get(name)
            if j:
                for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                    c = row[0]
                    if c.value:
                        c.number_format = "yyyy/mm/dd"

    if SHEET_PREBEL in wb.sheetnames:
        _apply(wb[SHEET_PREBEL], ["Cad./FPC", "Fecha EM"])
    if SHEET_MILAGROS in wb.sheetnames:
        _apply(wb[SHEET_MILAGROS], ["Fecha", "Cad./FPC", "Fecha EM"])

    wb.save(file_path)


def SummaryToExcel(df_main: pd.DataFrame, df_lotes_vacios: pd.DataFrame, date_: date):
    wb = load_workbook(EXCEL_FILE)

    total_con_lote = len(df_main.drop_duplicates(["Ubicación"]))
    total_sin_lote = len(df_lotes_vacios.drop_duplicates(["Ubicación"]))

    align = Alignment(horizontal="center", vertical="center")
    thin  = Side(border_style="thin", color="000000")
    border= Border(left=thin, right=thin, top=thin, bottom=thin)
    bold  = Font(bold=True)

    # Prebel
    ws_prebel = wb[SHEET_PREBEL]
    ws_prebel["O1"].value, ws_prebel["P1"].value = "Total ubicaciones", total_con_lote
    for c in ("O1","P1"):
        ws_prebel[c].alignment = align; ws_prebel[c].border = border; ws_prebel[c].font = bold

    # Milagros
    if SHEET_MILAGROS in wb.sheetnames:
        ws_mil = wb[SHEET_MILAGROS]
        ws_mil["O1"].value, ws_mil["P1"].value = "Total ubicaciones", total_sin_lote
        for c in ("O1","P1"):
            ws_mil[c].alignment = align; ws_mil[c].border = border; ws_mil[c].font = bold

    wb.save(EXCEL_FILE)

    # Historias (DB)
    if INSERT:
        upsert("ocupacion",    date_.isoformat(), total_con_lote, "ubicaciones_ocupadas")
        upsert("lotes_vacios", date_.isoformat(), total_sin_lote, "cantidad")


def addStyles():
    wb = load_workbook(EXCEL_FILE)

    green = PatternFill(start_color="D8E4BC", end_color="D8E4BC", fill_type="solid")
    red   = PatternFill(start_color="E6B8B7", end_color="E6B8B7", fill_type="solid")
    boldf = Font(bold=True)
    center= Alignment(horizontal="center", vertical="center")
    thin  = Side(border_style="thin", color="000000")
    border= Border(left=thin, right=thin, top=thin, bottom=thin)

    try:
        date_style = NamedStyle(name="date_style", number_format="yyyy/mm/dd")
    except Exception:
        date_style = NamedStyle(name="date_style_alt", number_format="yyyy/mm/dd")

    def style_sheet(ws):
        ws.freeze_panes = "A2"
        for row in ws.iter_rows(min_col=10, max_col=11, min_row=2):
            for cell in row:
                cell.style = date_style
        for col in range(1, 12):  # A..K
            c = ws[f"{get_column_letter(col)}1"]
            c.fill = green; c.font = boldf; c.alignment = center; c.border = border
        automatic_width(worksheet=ws)
        ws.column_dimensions["J"].width = 11
        ws.column_dimensions["K"].width = 11
        ws.column_dimensions["O"].width = 20
        ws.column_dimensions["P"].width = 20
        # Total (O1 rojo, P1 en negrita)
        if ws["O1"].value is None: ws["O1"].value = "Total ubicaciones"
        ws["O1"].fill = red; ws["O1"].font = boldf; ws["O1"].alignment = center; ws["O1"].border = border
        ws["P1"].font = boldf; ws["P1"].alignment = center; ws["P1"].border = border

    # Si por alguna razón quedó 'Sheet1', renómbralo a Prebel
    if "Sheet1" in wb.sheetnames:
        wb["Sheet1"].title = SHEET_PREBEL
    # Aplica estilos
    style_sheet(wb[SHEET_PREBEL])
    if SHEET_MILAGROS in wb.sheetnames:
        style_sheet(wb[SHEET_MILAGROS])

    # Reordenar a: Prebel, Milagros, Hist Prebel, Hist Milagros (si existen)
    desired = [SHEET_PREBEL, SHEET_MILAGROS, HIST_PREBEL, HIST_MILAGROS]
    current = [s for s in desired if s in wb.sheetnames]
    # Reordena (uso interno de _sheets — válido en openpyxl)
    wb._sheets = [wb[s] for s in current] + [ws for ws in wb.worksheets if ws.title not in current]

    wb.save(EXCEL_FILE)


def _style_history_summary(ws, avg_value: int, card_title: str = "Resumen"):
    """Aplica un estilo profesional a:
    - Encabezados de la tabla de datos (A1, B1) con color y negrilla.
    - Tarjeta de resumen a la izquierda del gráfico (D1:E2).
      No cambia la lógica: solo presentación.
    """
    # Colores y estilos
    green = PatternFill(start_color="D8E4BC", end_color="D8E4BC", fill_type="solid")
    blue  = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")
    light = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    boldf = Font(bold=True)
    align = Alignment(horizontal="center", vertical="center")
    thin  = Side(border_style="thin", color="000000")
    border= Border(left=thin, right=thin, top=thin, bottom=thin)

    # 1) Encabezados de datos
    for cell in ("A1","B1"):
        ws[cell].fill = green
        ws[cell].font = boldf
        ws[cell].alignment = align
        ws[cell].border = border

    # 2) Tarjeta de resumen (D1:E2)
    ws.merge_cells("D1:E1")
    ws["D1"].value = card_title
    ws["D1"].fill = blue
    ws["D1"].font = boldf
    ws["D1"].alignment = align
    ws["D1"].border = border
    ws["E1"].border = border  # borde de la celda fusionada

    ws["D2"].value = "PROMEDIO"
    ws["D2"].fill = light
    ws["D2"].font = boldf
    ws["D2"].alignment = align
    ws["D2"].border = border

    ws["E2"].value = avg_value
    ws["E2"].alignment = align
    ws["E2"].border = border

    # 3) Anchos para que no se corte nada y se acople al gráfico (que empieza en F2)
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 12


def history():
    """Hoja 'Historia mat. Prebel' (con lote, únicas) — mensual."""
    data = fetch_month("ocupacion")
    align = Alignment(horizontal="center", vertical="center")
    thin  = Side(border_style="thin", color="000000")
    border= Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = load_workbook(EXCEL_FILE)
    if HIST_PREBEL in wb.sheetnames:
        del wb[HIST_PREBEL]
    ws = wb.create_sheet(HIST_PREBEL)

    avg, idx = 0, 2
    for row in data:
        ws[f"A{idx}"].value = row[1]  # fecha
        ws[f"B{idx}"].value = row[2]  # ubicaciones con lote (únicas)
        ws[f"A{idx}"].alignment = align; ws[f"B{idx}"].alignment = align
        ws[f"A{idx}"].border = border;  ws[f"B{idx}"].border = border
        avg += int(row[2]); idx += 1

    avg = math.ceil(avg / (idx - 2)) if (idx - 2) else 0
    ws["A1"].value = "Fecha"
    ws["B1"].value = "Ubicaciones"
    _style_history_summary(ws, avg_value=avg, card_title="Resumen")
    wb.save(EXCEL_FILE)


def history_empty_lotes():
    """Hoja 'Historia mat. Milagros' (sin lote, únicas) — mensual."""
    data = fetch_month("lotes_vacios")
    align = Alignment(horizontal="center", vertical="center")
    thin  = Side(border_style="thin", color="000000")
    border= Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = load_workbook(EXCEL_FILE)
    if HIST_MILAGROS in wb.sheetnames:
        del wb[HIST_MILAGROS]
    ws = wb.create_sheet(HIST_MILAGROS)

    avg, idx = 0, 2
    for row in data:
        ws[f"A{idx}"].value = row[1]  # fecha
        ws[f"B{idx}"].value = row[2]  # ubicaciones sin lote (únicas)
        ws[f"A{idx}"].alignment = align; ws[f"B{idx}"].alignment = align
        ws[f"A{idx}"].border = border;  ws[f"B{idx}"].border = border
        avg += int(row[2]); idx += 1

    avg = math.ceil(avg / (idx - 2)) if (idx - 2) else 0
    ws["A1"].value = "Fecha"
    ws["B1"].value = "Ubicaciones"
    _style_history_summary(ws, avg_value=avg, card_title="Resumen")
    wb.save(EXCEL_FILE)


def _chart_common_setup(title_base: str):
    try:
        locale.setlocale(locale.LC_TIME, "es_ES")
    except Exception:
        pass
    month = datetime.now().strftime("%B")
    plt.figure(figsize=(8, 4))
    plt.title(f"{title_base} ({month})", fontsize=16, fontweight="bold")
    plt.xlabel("Fecha", fontsize=12)
    plt.grid(axis="y", linestyle="--", alpha=0.7)
    plt.xticks(rotation=90)
    return month


def createChart():
    """Gráfico de 'Historia mat. Prebel' — ubicaciones con lote (únicas)."""
    _ = _chart_common_setup(CHART_TITLE_PREBEL)
    df = pd.read_excel(EXCEL_FILE, sheet_name=HIST_PREBEL)[["Fecha", "Ubicaciones"]].dropna()
    plt.bar(df["Fecha"], df["Ubicaciones"])
    for i, v in enumerate(df["Ubicaciones"]):
        try: vv = int(v)
        except Exception: vv = v
        if isinstance(vv, (int, float)):
            plt.text(i, vv + 1, str(vv), ha="center", fontsize=6, fontweight="bold")
    plt.tight_layout()
    path = os.path.join(FOLDER_PATH, "grafica_con_lote.png")
    plt.savefig(path, dpi=300, bbox_inches="tight")
    wb = load_workbook(EXCEL_FILE)
    ws = wb[HIST_PREBEL]
    img = Image(path); img.width = 750; img.height = 450
    ws.add_image(img, "H2")  # ya movida a la derecha
    wb.save(EXCEL_FILE)


def createChartEmptyLots():
    """Gráfico de 'Historia mat. Milagros' — ubicaciones sin lote (únicas)."""
    _ = _chart_common_setup(CHART_TITLE_MILAGROS)
    df = pd.read_excel(EXCEL_FILE, sheet_name=HIST_MILAGROS)[["Fecha", "Ubicaciones"]].dropna()
    plt.bar(df["Fecha"], df["Ubicaciones"])
    for i, v in enumerate(df["Ubicaciones"]):
        try: vv = int(v)
        except Exception: vv = v
        if isinstance(vv, (int, float)):
            plt.text(i, vv + 1, str(vv), ha="center", fontsize=6, fontweight="bold")
    plt.tight_layout()
    path = os.path.join(FOLDER_PATH, "grafica_sin_lote.png")
    plt.savefig(path, dpi=300, bbox_inches="tight")
    wb = load_workbook(EXCEL_FILE)
    ws = wb[HIST_MILAGROS]
    img = Image(path); img.width = 750; img.height = 450
    ws.add_image(img, "H2")  # ya movida a la derecha
    wb.save(EXCEL_FILE)



# =========================
# Envio email
# =========================
def email():
    subject = EMAIL_SUBJECT

    emails = EMAILS_TO
    copy_to = EMAILS_CC

    if not emails:
        print("No se configuraron destinatarios en 'UBICACIONES_EMAIL_TO'; se omite el envío.")
        return

    body = os.environ.get(
        "UBICACIONES_EMAIL_BODY_HTML",
        """
        <!DOCTYPE html>
        <html lang="es">
        <head><meta charset="UTF-8"><title>Informe de ubicaciones</title></head>
        <body>
            <h2>Cordial saludo</h2>
            <p>Adjunto el informe de ubicaciones</p>
            <br><p>Un excelente día para todos.</p>
        </body>
        </html>
        """,
    )
    attachments = [EXCEL_FILE]

    send_email(
        subject=subject,
        emails="; ".join(emails),
        emails_cc="; ".join(copy_to),
        files_Attachment=attachments,
        html_contend=body,
    )


# =========================
# Main
# =========================
def main():
    try:
        today = date.today()

        os.makedirs(FOLDER_PATH, exist_ok=True)
        create_folder(FOLDER_PATH)
        close_excel(EXCEL_FILE)
        create_database()

        if AFK and (not USER or not PASSWORD):
            raise ValueError("Configura SAP_USERNAME/SAP_PASSWORD en variables de entorno o config.py.")

        if AFK:
            sap = SapGui(conection=SAP_CONNECTION, user=USER, password=PASSWORD)
        else:
            sap = SapGui(conection=SAP_CONNECTION, active=True)

        main_df = LX02(sap_instance=sap)
        df_zpp56 = ZPP56(sap_instance=sap, main_df=main_df)

        if AFK:
            sap.close_sap()

        data = processData(main_df=main_df, df_zpp56=df_zpp56)

        # Escribir Excel y obtener datasets separados
        df_main_out, df_lotes_vacios_out = mainDataToExcel(df=data, date_=today)

        # Totales por hoja + DBs separadas
        SummaryToExcel(df_main=df_main_out,
                       df_lotes_vacios=df_lotes_vacios_out,
                       date_=today)

        # Historias y gráficos (mensuales)
        history()
        history_empty_lotes()
        addStyles()
        set_short_date_format(EXCEL_FILE)
        createChart()
        createChartEmptyLots()

        if SEND_EMAILS:
            email()

        if AFK:
            report_status(script="informe_ubicacion", status=True)

    except Exception as e:
        if AFK:
            report_status(
                script="informe_ubicaciones",
                status=False,
                message=f"ERROR {e}",
            )
        print(e)


if __name__ == "__main__":
    main()
