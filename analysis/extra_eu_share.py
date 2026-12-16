"""Extra-EU27 imports and their share of total EU27 imports, per CN code in scope of C/2026/6060.

Total imports = intra-EU27 + extra-EU27 (Comext partner aggregates INT_EU27_2020 + EXT_EU27_2020).
The latest year is the published part of the current year, cut at the last month for which
both intra- and extra-EU data exist for every code.

    python3 analysis/extra_eu_share.py [workbook.xlsx]

Adds (or replaces) the sheet "AB Dışı İthalat Payı" in the workbook.
"""
import os
import sys
import time

import pandas as pd

sys.path.insert(0, os.path.dirname(__file__))
from composite_safeguard import SCOPE_DF, comext, to_df  # noqa: E402

YEARS = ["2023", "2024", "2025"]
CUR = "2026"
MONTHS = [f"{CUR}-{m:02d}" for m in range(1, 13)]
IND = ["VALUE_IN_EUROS", "QUANTITY_IN_100KG"]
PARTNERS = ["EXT_EU27_2020", "INT_EU27_2020"]
SHEET = "AB Dışı İthalat Payı"
MONTH_TR = ["Oca", "Şub", "Mar", "Nis", "May", "Haz", "Tem", "Ağu", "Eyl", "Eki", "Kas", "Ara"]


def query(**kw):
    for attempt in range(6):
        try:
            return comext(**kw)
        except Exception as e:  # Comext often answers 504 under load
            print(f"  retry {attempt + 1}: {e}", flush=True)
            time.sleep(20 * (attempt + 1))
    raise RuntimeError("Comext did not answer")


CACHE = os.environ.get("COMEXT_CACHE", os.path.join(os.path.dirname(__file__), "..", ".cache", "extra_eu_share"))


def cached(name, **kw):
    """Run a Comext query once; keep the result on disk so a rerun resumes where it stopped."""
    os.makedirs(CACHE, exist_ok=True)
    f = os.path.join(CACHE, name + ".csv")
    if os.path.exists(f):
        return pd.read_csv(f, dtype={"product": str, "time": str, "flow": str})
    rows, _ = query(**kw)
    df = to_df(rows)
    df.to_csv(f, index=False)
    return df


def pull():
    ann, mon = [], []
    for code in SCOPE_DF.cn8:
        print(code, flush=True)
        ann.append(cached(f"A_{code}", freq="A", reporter="EU27_2020", partner=PARTNERS, product=code,
                          flow="1", indicators=IND, time=YEARS))
        mon.append(cached(f"M{CUR}_{code}", freq="M", reporter="EU27_2020", partner=PARTNERS, product=code,
                          flow="1", indicators=IND, time=MONTHS))
    return pd.concat(ann, ignore_index=True), pd.concat(mon, ignore_index=True)


def build(ann, mon):
    # last month published for both partner aggregates (over all codes)
    last = min(mon[mon.partner == p].time.max() for p in PARTNERS)
    m = mon[mon.time <= last].copy()
    m["time"] = CUR
    ytd = m.groupby(["partner", "product", "time"], as_index=False)[["eur", "ton"]].sum()
    df = pd.concat([ann[["partner", "product", "time", "eur", "ton"]], ytd], ignore_index=True)

    w = df.pivot_table(index=["product", "time"], columns="partner", values=["eur", "ton"], aggfunc="sum")
    w.columns = [f"{a}_{b}" for a, b in w.columns]
    w = w.reset_index()
    out = pd.DataFrame({
        "cn8": w["product"],
        "Yıl": w["time"],
        "AB-27 dışı ithalat değeri (€)": w["eur_EXT_EU27_2020"],
        "AB-27 dışı / toplam ithalat (değer payı)": w["eur_EXT_EU27_2020"] / (w["eur_EXT_EU27_2020"] + w["eur_INT_EU27_2020"]),
        "AB-27 dışı ithalat miktarı (ton)": w["ton_EXT_EU27_2020"],
        "AB-27 dışı / toplam ithalat (miktar payı)": w["ton_EXT_EU27_2020"] / (w["ton_EXT_EU27_2020"] + w["ton_INT_EU27_2020"]),
        "Toplam AB-27 ithalatı (€)": w["eur_EXT_EU27_2020"] + w["eur_INT_EU27_2020"],
        "Toplam AB-27 ithalatı (ton)": w["ton_EXT_EU27_2020"] + w["ton_INT_EU27_2020"],
    })
    label = f"{CUR} (Oca-{MONTH_TR[int(last[-2:]) - 1]})"
    out["Yıl"] = out["Yıl"].replace({CUR: label})
    out = SCOPE_DF[["cn8", "urun", "katman"]].merge(out, on="cn8")
    order = {c: i for i, c in enumerate(SCOPE_DF.cn8)}
    out = out.sort_values(["cn8", "Yıl"], key=lambda c: c.map(order) if c.name == "cn8" else c)
    return out.reset_index(drop=True), last


def write(path, out, last):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = load_workbook(path)
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    pos = wb.sheetnames.index("AB27 Dış Ticaret") + 1 if "AB27 Dış Ticaret" in wb.sheetnames else len(wb.sheetnames)
    ws = wb.create_sheet(SHEET, pos)
    note = (f"Kaynak: Eurostat Comext DS-045409, AB-27 ithalatı (flow=1). Toplam ithalat = AB-27 içi + AB-27 dışı. "
            f"{CUR} verisi, AB içi ve AB dışı verinin birlikte açıklandığı son ay olan {last} itibarıyla Ocak'tan "
            f"başlayan toplamdır. 'ex' kodlarda CN8 satırının tamamı gösterilmiştir.")
    ws.cell(row=1, column=1, value=note).alignment = Alignment(wrap_text=True)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(out.columns))
    ws.row_dimensions[1].height = 45
    fill = PatternFill("solid", fgColor="1F4E78")
    for j, col in enumerate(out.columns, 1):
        c = ws.cell(row=2, column=j, value=col)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for i, row in enumerate(out.itertuples(index=False), 3):
        for j, (col, v) in enumerate(zip(out.columns, row), 1):
            c = ws.cell(row=i, column=j, value=None if pd.isna(v) else v)
            if "payı" in col:
                c.number_format = "0.0%"
            elif "€" in col or "ton" in col:
                c.number_format = "#,##0"
    widths = {"cn8": 11, "urun": 45, "katman": 8, "Yıl": 16}
    from openpyxl.utils import get_column_letter
    for j, col in enumerate(out.columns, 1):
        ws.column_dimensions[get_column_letter(j)].width = widths.get(col, 18)
    ws.freeze_panes = "D3"
    wb.save(path)


def main():
    path = sys.argv[1] if len(sys.argv) > 1 else "reports/kompozit_korunma_TR_analizi.xlsx"
    ann, mon = pull()
    out, last = build(ann, mon)
    write(path, out, last)
    pd.set_option("display.width", 250)
    pd.set_option("display.max_columns", 20)
    print(out.drop(columns=["urun"]).to_string())
    print("last month:", last, "| wrote", path)


if __name__ == "__main__":
    main()
