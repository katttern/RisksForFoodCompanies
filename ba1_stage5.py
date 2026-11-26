#!/usr/bin/env python3
"""
Етап 5 (БА-1): дані для питання 5 — довжина Item 1A і аудитори.

Запуск у корені репозиторію (після `ba1_pipeline.py extract`):
    .venv/bin/python ba1_stage5.py

Вхід:  out/state.json — фінальний реєстр (аудитор за підписом у 10-K, Words, Flags).
       Words рахуються тими самими функціями, що й у classify.py, тому збігаються
       з out/stage3/observations.csv.
Вихід (папка stage5_ba1/):
    Stage5_BA1_auditors_length.xlsx   аркуші Auditors · Item 1A length · YoY change · By auditor · Notes
    Exhibit_item1a_length.png         довжина Item 1A по компаніях + середнє по 8 компаніях

Ці дані не залежать від словника ризиків, тому перераховувати їх після
заморожування словника не потрібно.
"""
import json
from collections import defaultdict
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

STATE = Path("out/state.json")
OUT = Path("stage5_ba1")
YEARS = list(range(2021, 2026))
SHORT = {
    "The Coca-Cola Company": "The Coca-Cola Company",
    "The Campbell's Company (Campbell Soup Co)": "The Campbell's Company",
}
BOLD = Font(bold=True)
HEAD = PatternFill("solid", fgColor="DDE4EE")
FLAG = PatternFill("solid", fgColor="FFF2CC")


def load():
    rows = json.loads(STATE.read_text(encoding="utf-8"))["rows"]
    if len(rows) != 40:
        raise SystemExit(f"У реєстрі {len(rows)} рядків замість 40 — спочатку запустіть ba1_pipeline.py")
    by_tk = defaultdict(dict)
    for r in rows:
        by_tk[r["Ticker"]][r["Fiscal Year"]] = r
    return dict(sorted(by_tk.items()))


def pct(a, b):
    return (b - a) / a if a else None


def sheet(wb, title, header, rows, widths, note=None, pct_cols=(), flag_rows=()):
    ws = wb.create_sheet(title)
    r0 = 1
    if note:
        ws.cell(1, 1, note).font = Font(italic=True)
        r0 = 3
    for j, h in enumerate(header, 1):
        c = ws.cell(r0, j, h)
        c.font, c.fill = BOLD, HEAD
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for i, row in enumerate(rows, r0 + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in pct_cols and isinstance(v, float):
                c.number_format = "+0.0%;-0.0%;0.0%"
            elif isinstance(v, int):
                c.number_format = "#,##0"
            if (i - r0 - 1) in flag_rows:
                c.fill = FLAG
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + j)].width = w
    ws.freeze_panes = ws.cell(r0 + 1, 1)
    return ws


def main():
    data = load()
    tickers = list(data)
    words = {tk: [data[tk][y]["Words"] for y in YEARS] for tk in tickers}
    mean_by_year = [round(sum(words[tk][i] for tk in tickers) / len(tickers)) for i in range(len(YEARS))]

    # ---------- Auditors
    aud_rows = []
    for tk in tickers:
        auds = {data[tk][y]["Auditor"] for y in YEARS}
        big4 = {data[tk][y]["Big Four"] for y in YEARS}
        w = words[tk]
        aud_rows.append([
            tk, SHORT.get(data[tk][YEARS[-1]]["Company"], data[tk][YEARS[-1]]["Company"]),
            "; ".join(sorted(auds)), "; ".join(sorted(big4)),
            "так" if len(auds) == 1 else "НІ — змінювався",
            round(sum(w) / len(w)), w[0], w[-1], pct(w[0], w[-1]),
        ])

    # ---------- By auditor (опис, не причинність)
    by_aud = defaultdict(list)
    for tk in tickers:
        by_aud[data[tk][YEARS[-1]]["Auditor"]].append(tk)
    by_aud_rows = []
    for aud, tks in sorted(by_aud.items()):
        allw = [x for tk in tks for x in words[tk]]
        by_aud_rows.append([aud, len(tks), ", ".join(tks), round(sum(allw) / len(allw)),
                            min(allw), max(allw)])

    # ---------- YoY + flags
    yoy_rows, flagged, flag_notes = [], set(), []
    for k, tk in enumerate(tickers):
        row = [tk]
        for i, y in enumerate(YEARS):
            row.append(None if i == 0 else pct(words[tk][i - 1], words[tk][i]))
            f = data[tk][y].get("Flags", "")
            if f:
                flagged.add(k)
                flag_notes.append((tk, y, f))
        row.append(pct(words[tk][0], words[tk][-1]))
        yoy_rows.append(row)

    OUT.mkdir(exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    src = "Джерело: out/state.json (реєстр БА-1). Words = classify.normalize + count_words, як у out/stage3/observations.csv."
    sheet(wb, "Auditors",
          ["Ticker", "Company", "Auditor (підпис у 10-K)", "Big Four", "Той самий аудитор FY2021–FY2025",
           "Середня довжина Item 1A, слів", "FY2021, слів", "FY2025, слів", "Зміна FY2021→FY2025"],
          aud_rows, [8, 26, 30, 10, 16, 14, 11, 11, 13], note=src, pct_cols=(9,))
    sheet(wb, "Item 1A length", ["Year"] + tickers + ["Середнє (8 компаній)"],
          [[y] + [words[tk][i] for tk in tickers] + [mean_by_year[i]] for i, y in enumerate(YEARS)]
          + [["Зміна FY2021→FY2025"] + [pct(words[tk][0], words[tk][-1]) for tk in tickers]
             + [pct(mean_by_year[0], mean_by_year[-1])]],
          [22] + [9] * len(tickers) + [12], note=src, pct_cols=tuple(range(2, len(tickers) + 3)))
    sheet(wb, "YoY change", ["Ticker"] + [f"FY{y}" for y in YEARS] + ["FY2021→FY2025"], yoy_rows,
          [8] + [10] * (len(YEARS) + 1),
          note="Зміна довжини проти попереднього FY. Жовтим — компанії з позначкою «зміна довжини >15%» у реєстрі.",
          pct_cols=tuple(range(2, len(YEARS) + 3)), flag_rows=flagged)
    sheet(wb, "By auditor", ["Auditor", "Компаній", "Тікери", "Середня довжина, слів", "Мін.", "Макс."],
          by_aud_rows, [30, 10, 22, 14, 9, 9],
          note="Описова статистика. 8 компаній — замало, щоб говорити про вплив аудитора: різниця відображає компанії.")
    notes = [
        ["Усі 8 компаній мають аудитора з Big Four; аудитор не змінювався за FY2021–FY2025."],
        ["KHC: аудитор PwC за підписом «/s/ PricewaterhouseCoopers LLP» у 10-K (у ручній Таблиці 1 EPE-3 був KPMG)."],
        [f"Середня довжина Item 1A по 8 компаніях: {mean_by_year[0]:,} слів (FY2021) → {mean_by_year[-1]:,} (FY2025), "
         f"{pct(mean_by_year[0], mean_by_year[-1]):+.1%}."],
    ] + [[f"Позначка реєстру: {tk} FY{y} — {f}. Чи це скорочення розділу компанією, чи обрізання при "
          f"витягуванні, має підтвердити EPE звіркою з EDGAR (out/review_sample.csv)."] for tk, y, f in flag_notes]
    ws = sheet(wb, "Notes", ["Примітки для питання 5"], notes, [120])
    for row in ws.iter_rows(min_row=2):
        row[0].alignment = Alignment(wrap_text=True)
    wb.save(OUT / "Stage5_BA1_auditors_length.xlsx")

    # ---------- Chart
    fig, ax = plt.subplots(figsize=(10, 5.6))
    colors = {}
    for tk in tickers:
        colors[tk] = ax.plot(YEARS, words[tk], marker="o", lw=1.8, label=tk)[0].get_color()
    ax.plot(YEARS, mean_by_year, ls="--", lw=2.2, color="black", label="Середнє (8)")
    for tk, y, _ in flag_notes:
        i = YEARS.index(y)
        ch = pct(words[tk][i - 1], words[tk][i])
        ax.annotate(f"{tk} {ch:+.0%}", (y, words[tk][i]), textcoords="offset points", xytext=(6, 7),
                    fontsize=9, fontweight="bold", color=colors[tk])
    ax.set_xticks(YEARS)
    ax.set_xticklabels([f"FY{y}" for y in YEARS])
    ax.set_ylabel("слів в Item 1A")
    ax.set_title("Довжина Item 1A по компаніях, FY2021–FY2025")
    ax.grid(alpha=0.3)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:,.0f}".replace(",", " ")))
    ax.legend(loc="center left", bbox_to_anchor=(1.01, 0.5), frameon=False)
    fig.tight_layout()
    fig.savefig(OUT / "Exhibit_item1a_length.png", dpi=200)

    print(f"Середня довжина: {mean_by_year[0]} → {mean_by_year[-1]} ({pct(mean_by_year[0], mean_by_year[-1]):+.1%})")
    for r in aud_rows:
        print(f"  {r[0]:5} {r[2]:28} {r[3]:4} avg {r[5]:>6}  {r[8]:+.0%}")
    print(f"→ {OUT}/Stage5_BA1_auditors_length.xlsx, {OUT}/Exhibit_item1a_length.png")


if __name__ == "__main__":
    main()
