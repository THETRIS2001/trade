#!/usr/bin/env python3
"""
Estrazione estratto conto Trade Republic → Excel formattato (.xlsx)
"""

import sys
import warnings
import logging
import re
from datetime import datetime
from pathlib import Path
from contextlib import redirect_stdout, redirect_stderr

warnings.filterwarnings("ignore")
logging.getLogger("matplotlib").setLevel(logging.ERROR)


class DevNull:
    def write(self, *_):
        pass

    def flush(self):
        pass


_orig_out, _orig_err = sys.stdout, sys.stderr
sys.stdout = DevNull()
sys.stderr = DevNull()
import camelot
import pandas as pd

sys.stdout, sys.stderr = _orig_out, _orig_err

PDF_PATH = "Estratto conto.pdf"
OUTPUT_XLSX = "estratto_conto_output_v2.xlsx"

MONTH_MAP = {
    "gen": "01",
    "jan": "01",
    "feb": "02",
    "mar": "03",
    "apr": "04",
    "apr.": "04",
    "mag": "05",
    "may": "05",
    "giu": "06",
    "jun": "06",
    "lug": "07",
    "jul": "07",
    "ago": "08",
    "aug": "08",
    "set": "09",
    "sep": "09",
    "sept": "09",
    "ott": "10",
    "oct": "10",
    "nov": "11",
    "dic": "12",
    "dec": "12",
}

USCITA_KW = ["buy trade", "savings plan execution"]
ENTRATA_KW = [
    "sell trade",
    "your interest payment",
    "warrant exercise for",
    "your saveback payment",
]


def direction_by_keywords(tipo: str, descr: str) -> str | None:
    text = f"{tipo} {descr}".lower()
    if any(kw in text for kw in USCITA_KW):
        return "USCITA"
    if any(kw in text for kw in ENTRATA_KW):
        return "ENTRATA"
    return None


def format_date(day_month: str, year: str) -> str:
    try:
        day, mon = day_month.split()
    except ValueError:
        return f"{day_month} {year}"
    mon_num = MONTH_MAP.get(mon.lower().rstrip("."))
    if mon_num:
        return f"{day.zfill(2)}/{mon_num}/{year}"
    try:
        dt = datetime.strptime(f"{day_month} {year}", "%d %b %Y")
        return dt.strftime("%d/%m/%Y")
    except:
        return f"{day_month} {year}"


def parse_transactions(tables) -> "pd.DataFrame":
    out_rows, seen = [], set()
    for tbl in tables:
        df = tbl.df
        if df.shape[1] < 6:
            df = df.reindex(columns=range(6), fill_value="")
        rows = df.values.tolist()
        i = 0
        while i < len(rows):
            first = rows[i][0].strip()
            if re.match(r"^\d{1,2}\s\w{3}$", first, flags=re.I):
                day_month = first
                tipo_parts, descr_parts = [], []
                entrata = uscita = saldo = year = ""
                j = i
                while j < len(rows):
                    r, c0 = rows[j], rows[j][0].strip()
                    if j != i and re.match(r"^\d{4}$", c0):
                        year = c0
                    if r[1].strip():
                        tipo_parts.append(r[1].strip())
                    if r[2].strip():
                        descr_parts.append(r[2].strip())
                    if r[3].strip() and not entrata:
                        entrata = r[3].strip()
                    if r[4].strip() and not uscita:
                        uscita = r[4].strip()
                    if r[5].strip() and not saldo:
                        saldo = r[5].strip()
                    if j + 1 < len(rows) and re.match(
                        r"^\d{1,2}\s\w{3}$", rows[j + 1][0].strip(), flags=re.I
                    ):
                        break
                    j += 1
                data = format_date(day_month, year)
                tipo = " ".join(tipo_parts).strip()
                descr = " ".join(descr_parts).strip()
                key = (
                    data,
                    re.sub(r"\s+", " ", tipo.lower()),
                    re.sub(r"\s+", " ", descr.lower()),
                    entrata.strip(),
                    uscita.strip(),
                    saldo.strip(),
                )
                if key not in seen:
                    out_rows.append([data, tipo, descr, entrata, uscita, saldo])
                    seen.add(key)
                i = j + 1
            else:
                i += 1
    return pd.DataFrame(
        out_rows,
        columns=["DATA", "TIPO", "DESCRIZIONE", "IN ENTRATA", "IN USCITA", "SALDO"],
    )


def fix_combined_amounts(df: "pd.DataFrame") -> "pd.DataFrame":
    euro_re = re.compile(r"\d[\d\.]*,\d{2}\s?€")
    for idx, row in df.iterrows():
        for col in ["IN ENTRATA", "IN USCITA", "SALDO"]:
            val = str(row[col])
            if val.count("€") > 1:
                amts = euro_re.findall(val)
                if len(amts) < 2:
                    amts = [p.strip() + " €" for p in val.split("€") if p.strip()]
                if len(amts) >= 2:
                    first, last = amts[0].strip(), amts[-1].strip()
                    df.at[idx, "SALDO"] = last
                    dirn = direction_by_keywords(row["TIPO"], row["DESCRIZIONE"])
                    if dirn == "USCITA":
                        df.at[idx, "IN USCITA"] = first
                    else:
                        df.at[idx, "IN ENTRATA"] = first
                    if col != "SALDO":
                        df.at[idx, col] = euro_re.sub("", val).strip()
    return df


def pull_amounts_from_description(df: "pd.DataFrame") -> "pd.DataFrame":
    money_re = re.compile(r"\d[\d\.]*,\d{2}\s?€")
    for idx, row in df.iterrows():
        descr = str(row["DESCRIZIONE"])
        amts = money_re.findall(descr)
        if not amts:
            continue
        clean = money_re.sub("", descr).replace("  ", " ").strip()
        df.at[idx, "DESCRIZIONE"] = clean
        dirn = direction_by_keywords(row["TIPO"], descr)
        if len(amts) >= 2:
            first, last = amts[0].strip(), amts[-1].strip()
            if not row["SALDO"]:
                df.at[idx, "SALDO"] = last
            if dirn == "USCITA":
                df.at[idx, "IN USCITA"] = first
            else:
                df.at[idx, "IN ENTRATA"] = first
        elif len(amts) == 1:
            amt = amts[0].strip()
            if dirn == "USCITA" and not row["IN USCITA"]:
                df.at[idx, "IN USCITA"] = amt
            elif dirn == "ENTRATA" and not row["IN ENTRATA"]:
                df.at[idx, "IN ENTRATA"] = amt
            else:
                if not row["IN ENTRATA"]:
                    df.at[idx, "IN ENTRATA"] = amt
                else:
                    df.at[idx, "IN USCITA"] = amt
    return df


def merge_duplicate_rows(df: "pd.DataFrame") -> tuple["pd.DataFrame", int, list[str]]:
    total = len(df)
    dedup = df.drop_duplicates(keep="first")
    return dedup, total - len(dedup), []


def validate_df(df: "pd.DataFrame") -> list[str]:
    errors = []
    date_re = re.compile(r"^\d{2}/\d{2}/\d{4}$")
    euro_re = re.compile(r"€")
    for idx, row in df.iterrows():
        excel_row = idx + 2
        dv = row["DATA"]
        data_str = dv.strftime("%d/%m/%Y") if hasattr(dv, "strftime") else str(dv)
        if not date_re.fullmatch(data_str):
            errors.append(f"Riga {excel_row}: formato DATA non valido → '{data_str}'")
        saldo_e = euro_re.findall(str(row["SALDO"]))
        if len(saldo_e) != 1:
            errors.append(f"Riga {excel_row}: colonna SALDO invalida/mancante")
        for col in ["IN ENTRATA", "IN USCITA"]:
            if euro_re.findall(str(row[col])).count("€") > 1:
                errors.append(f"Riga {excel_row}: più valori in '{col}'")
        dirn = direction_by_keywords(row["TIPO"], row["DESCRIZIONE"])
        if dirn == "USCITA" and not row["IN USCITA"]:
            errors.append(f"Riga {excel_row}: keyword→USCITA ma colonna vuota")
        if dirn == "ENTRATA" and not row["IN ENTRATA"]:
            errors.append(f"Riga {excel_row}: keyword→ENTRATA ma colonna vuota")
    return errors


def export_excel(df: "pd.DataFrame", xlsx_path: Path):
    with pd.ExcelWriter(xlsx_path, engine="xlsxwriter", datetime_format="dd/mm/yyyy") as wr:
        df.to_excel(wr, index=False, sheet_name="Transazioni")
        wb = wr.book
        ws = wr.sheets["Transazioni"]
        header_fmt = wb.add_format(
            {"bold": True, "font_color": "white", "fg_color": "#2F75B5", "border": 1}
        )
        date_fmt = wb.add_format({"num_format": "dd/mm/yyyy", "border": 1})
        currency_fmt = wb.add_format({"num_format": "€#,##0.00", "border": 1})
        for i, name in enumerate(df.columns):
            ws.write(0, i, name, header_fmt)
            if name == "DATA":
                ws.set_column(i, i, 20, date_fmt)
            elif name in ["IN ENTRATA", "IN USCITA", "SALDO"]:
                ws.set_column(i, i, 18, currency_fmt)
            else:
                ws.set_column(i, i, 25)


def main(pdf_path: str = PDF_PATH, xlsx_path: str = OUTPUT_XLSX):
    devnull = DevNull()
    with redirect_stdout(devnull), redirect_stderr(devnull):
        tables = camelot.read_pdf(
            pdf_path, pages="1-end", flavor="stream", backend="pdfium"
        )
    df = parse_transactions(tables)
    df["DATA"] = pd.to_datetime(df["DATA"], dayfirst=True, format="%d/%m/%Y")
    df = fix_combined_amounts(df)
    df = pull_amounts_from_description(df)
    df, n_dupes, _ = merge_duplicate_rows(df)
    problems = validate_df(df)
    for col in ["IN ENTRATA", "IN USCITA", "SALDO"]:
        cleaned = (
            df[col]
            .astype(str)
            .str.replace(r"[^\d,\.-]", "", regex=True)
            .str.replace(r"\.(?=\d{3}(?:[.,]|$))", "", regex=True)
            .str.replace(",", ".", regex=False)
        )
        df[col] = pd.to_numeric(cleaned, errors="coerce")
    export_excel(df, Path(xlsx_path))
    print(f"Esportazione completata: {xlsx_path}")
    if problems:
        print("⚠️  Sono stati rilevati problemi:")
        for p in problems:
            print(" -", p)
    else:
        print("✅ Nessun problema rilevato.")
    print(f"➖ Duplicati rimossi: {n_dupes}")

