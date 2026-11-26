"""Етап 5: таблиці та графіки БА-2. Запуск: python ba2_stage5.py"""

import argparse
import csv
import textwrap
from collections import defaultdict
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

YEARS = [2021, 2022, 2023, 2024, 2025]
OUT = Path("stage5_ba2")

# Підкатегорії, пов'язані з зовнішніми подіями 2021–2025 (питання 4).
EVENTS = [
    ("Macroeconomic and Market Conditions", "Inflation", "Інфляція"),
    ("Operations and Supply Chain", "Disruptions and shortages", "Збої постачання"),
    ("Pandemics and Public Health", "Pandemics and outbreaks", "Пандемії (COVID-19)"),
    ("Geopolitics", "War and armed conflict", "Війни та конфлікти"),
    ("Trade", "Tariffs and duties", "Тарифи"),
    ("Consumer Preferences and Health Trends", "GLP-1 and weight-loss drugs", "GLP-1 / ліки для схуднення"),
]

# Пороги для таблиці «спільні vs специфічні» (питання 1).
COMMON_SHARE = 0.9        # підкатегорія є в ≥ 90 % спостережень (36 з 40)
SPECIFIC_TOP_SHARE = 0.6  # ≥ 60 % усіх згадок припадає на одну компанію
SPECIFIC_MAX_COMPANIES = 2

# Палітра (світла тема): синій послідовний ramp, текстові кольори.
BLUE_RAMP = ["#f4f8fd", "#cce3fd", "#9dc8f7", "#6aabf1", "#338ced",
             "#2370cd", "#1757ac", "#0e3d7e"]
LINE = "#257de0"
TEXT = "#191919"
TEXT_2 = "#666666"
GRID = "#e6e6e6"

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 9, "axes.edgecolor": GRID,
    "axes.labelcolor": TEXT_2, "xtick.color": TEXT_2, "ytick.color": TEXT_2,
    "axes.titlecolor": TEXT, "figure.facecolor": "white",
})


def read(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def mean(xs):
    xs = list(xs)
    return sum(xs) / len(xs) if xs else 0.0


def load(in_dir):
    cat = read(in_dir / "observation_category.csv")
    sub = read(in_dir / "observation_subcategory.csv")
    obs = read(in_dir / "observations.csv")
    version = obs[0].get("Dictionary Version", "?") if obs else "?"
    companies = sorted({r["Company"] for r in cat})
    categories = list(dict.fromkeys(r["Risk Category"] for r in cat))
    subcats = list(dict.fromkeys((r["Risk Category"], r["Subcategory"]) for r in sub))
    c = {(r["Company"], int(r["Year"]), r["Risk Category"]):
         (float(r["Mentions per 1000 words"]), int(r["Present"]), int(r["Mentions"]))
         for r in cat}
    s = {(r["Company"], int(r["Year"]), r["Risk Category"], r["Subcategory"]):
         (float(r["Mentions per 1000 words"]), int(r["Present"]), int(r["Mentions"]))
         for r in sub}
    return companies, categories, subcats, c, s, version


# ---------------------------------------------------------------- графіки

def heatmap(companies, categories, c, version, path):
    data = {(cat, co): mean(c[(co, y, cat)][0] for y in YEARS)
            for cat in categories for co in companies}
    order = sorted(categories, key=lambda k: -mean(data[(k, co)] for co in companies))
    vmax = max(data.values())
    cmap = LinearSegmentedColormap.from_list("blue", BLUE_RAMP)

    fig, ax = plt.subplots(figsize=(9.5, 10.5))
    grid = [[data[(cat, co)] for co in companies] for cat in order]
    ax.imshow(grid, cmap=cmap, vmin=0, vmax=vmax, aspect="auto")
    for i, cat in enumerate(order):
        for j, co in enumerate(companies):
            v = data[(cat, co)]
            ax.text(j, i, f"{v:.1f}", ha="center", va="center", fontsize=8,
                    color="white" if v > vmax * 0.55 else TEXT)
    ax.set_xticks(range(len(companies)), companies)
    ax.set_yticks(range(len(order)), order)
    ax.xaxis.tick_top()
    ax.tick_params(length=0)
    for sp in ax.spines.values():
        sp.set_visible(False)
    ax.set_xticks([x - 0.5 for x in range(1, len(companies))], minor=True)
    ax.set_yticks([y - 0.5 for y in range(1, len(order))], minor=True)
    ax.grid(which="minor", color="white", linewidth=2)
    ax.tick_params(which="minor", length=0)
    fig.suptitle("Ризики харчових компаній: компанія × категорія",
                 x=0.02, ha="left", fontsize=13, fontweight="bold", color=TEXT)
    fig.text(0.02, 0.945, "Згадки на 1000 слів Item 1A, середнє за FY2021–FY2025. "
             "Категорії впорядковано за середнім по галузі.",
             fontsize=9, color=TEXT_2)
    fig.text(0.02, 0.01, f"Джерело: Form 10-K, Item 1A; класифікатор, словник {version}.",
             fontsize=8, color=TEXT_2)
    fig.subplots_adjust(left=0.36, right=0.98, top=0.885, bottom=0.03)
    fig.savefig(path, dpi=200)
    plt.close(fig)
    return order, data


def small_multiples(series, title, subtitle, version, path, ncols=4, sort=True):
    """series: [(name, [v2021..v2025])]; кожна панель — свій масштаб осі Y."""
    if sort:
        series = sorted(series, key=lambda s: -(s[1][-1] - s[1][0]) / (s[1][0] or 1e-9))
    n = len(series)
    nrows = -(-n // ncols)
    fig, axes = plt.subplots(nrows, ncols, figsize=(ncols * 2.9, nrows * 2.05 + 0.9),
                             squeeze=False)
    for ax, (name, vals) in zip(axes.flat, series):
        ax.plot(YEARS, vals, color=LINE, linewidth=2, marker="o", markersize=4,
                solid_capstyle="round")
        top = max(vals) * 1.35 or 1
        ax.set_ylim(0, top)
        ax.set_xticks(YEARS, [f"'{str(y)[2:]}" for y in YEARS])
        ax.tick_params(length=0, labelsize=7.5)
        ax.yaxis.set_major_locator(plt.MaxNLocator(3))
        ax.grid(axis="y", color=GRID, linewidth=0.8)
        for sp in ("top", "right", "left"):
            ax.spines[sp].set_visible(False)
        ax.annotate(f"{vals[0]:.2f}", (YEARS[0], vals[0]), textcoords="offset points",
                    xytext=(0, 7), ha="center", fontsize=7.5, color=TEXT)
        ax.annotate(f"{vals[-1]:.2f}", (YEARS[-1], vals[-1]), textcoords="offset points",
                    xytext=(0, 7), ha="center", fontsize=7.5, color=TEXT)
        delta = (vals[-1] - vals[0]) / vals[0] * 100 if vals[0] else None
        if delta is None:
            change = "з'явився після 2021"
        elif abs(delta) < 0.5:
            change = "без змін за 2021→2025"
        else:
            change = f"{delta:+.0f}% за 2021→2025"
        label = "\n".join(textwrap.wrap(name, 30)[:2])
        ax.set_title(f"{label}\n{change}", fontsize=8.5, loc="left", color=TEXT)
    for ax in list(axes.flat)[n:]:
        ax.axis("off")
    h = fig.get_figheight()
    fig.suptitle(title, x=0.01, y=1 - 0.15 / h, ha="left", va="top", fontsize=13,
                 fontweight="bold", color=TEXT)
    fig.text(0.01, 1 - 0.5 / h, subtitle, va="top", fontsize=9, color=TEXT_2)
    fig.text(0.01, 0.005, f"Джерело: Form 10-K, Item 1A; класифікатор, словник {version}.",
             fontsize=8, color=TEXT_2)
    fig.tight_layout(rect=(0, 0.02, 1, 1 - 0.8 / h), h_pad=1.6)
    fig.savefig(path, dpi=200)
    plt.close(fig)


# ---------------------------------------------------------------- таблиці

def sheet(wb, title, header, rows, widths, note=None):
    ws = wb.create_sheet(title)
    r0 = 1
    if note:
        ws.cell(row=1, column=1, value=note).font = Font(italic=True, color="666666")
        r0 = 3
    for j, h in enumerate(header, 1):
        c = ws.cell(row=r0, column=j, value=h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDE7F0")
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for i, row in enumerate(rows, r0 + 1):
        for j, v in enumerate(row, 1):
            ws.cell(row=i, column=j, value=round(v, 3) if isinstance(v, float) else v)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=r0, column=j).column_letter].width = w
    ws.freeze_panes = ws.cell(row=r0 + 1, column=2)
    return ws


def main():
    ap = argparse.ArgumentParser(description="Етап 5: таблиці та графіки БА-2")
    ap.add_argument("--input", default="out/stage3",
                    help="папка з результатами classify.py (фінальний CSV)")
    args = ap.parse_args()
    in_dir = Path(args.input)
    OUT.mkdir(exist_ok=True)
    companies, categories, subcats, c, s, version = load(in_dir)
    n_obs = len(companies) * len(YEARS)

    # Питання 1: теплова карта
    order, hm = heatmap(companies, categories, c, version,
                        OUT / "Exhibit_heatmap_company_category.png")

    # Питання 2: динаміка категорій
    cat_year = {cat: [mean(c[(co, y, cat)][0] for co in companies) for y in YEARS]
                for cat in categories}
    small_multiples(list(cat_year.items()),
                    "Як змінювалась увага до ризиків, 2021–2025",
                    "Згадки на 1000 слів Item 1A, середнє по 8 компаніях. "
                    "Панелі впорядковано від найбільшого зростання; масштаб осі Y у кожної свій.",
                    version, OUT / "Exhibit_category_trends.png")

    # Питання 4: зовнішні події
    ev_series = [(lbl,
                  [mean(s[(co, y, cat, sub)][0] for co in companies) for y in YEARS])
                 for cat, sub, lbl in EVENTS]
    small_multiples(ev_series, "Ризики, пов'язані з подіями 2021–2025",
                    "Згадки на 1000 слів Item 1A, середнє по 8 компаніях. "
                    "Масштаб осі Y у кожної панелі свій.",
                    version, OUT / "Exhibit_external_events.png", ncols=3, sort=False)

    # ---- таблиці
    wb = Workbook()
    wb.remove(wb.active)

    sheet(wb, "T1 Company x Category", ["Risk Category", *companies, "Галузь (середнє)"],
          [[cat, *[hm[(cat, co)] for co in companies],
            mean(hm[(cat, co)] for co in companies)] for cat in order],
          [42] + [8] * len(companies) + [12],
          f"Згадки на 1000 слів, середнє за FY2021–FY2025. Джерело: {in_dir.as_posix()}, словник {version}.")

    # T2: спільні vs специфічні (підкатегорії)
    t2 = []
    for cat, sub in subcats:
        present = sum(s[(co, y, cat, sub)][1] for co in companies for y in YEARS)
        by_co = {co: sum(s[(co, y, cat, sub)][2] for y in YEARS) for co in companies}
        total = sum(by_co.values())
        n_co = sum(1 for v in by_co.values() if v)
        top_co = max(by_co, key=by_co.get)
        top_share = by_co[top_co] / total if total else 0
        if total == 0:
            kind = "не трапляється"
        elif present / n_obs >= COMMON_SHARE:
            kind = "спільний для галузі"
        elif n_co <= SPECIFIC_MAX_COMPANIES or top_share >= SPECIFIC_TOP_SHARE:
            kind = "специфічний"
        else:
            kind = "частковий"
        rate = mean(s[(co, y, cat, sub)][0] for co in companies for y in YEARS)
        t2.append([cat, sub, kind, present, n_co, rate, top_co if total else "",
                   top_share, total])
    rank = {"спільний для галузі": 0, "частковий": 1, "специфічний": 2, "не трапляється": 3}
    t2.sort(key=lambda r: (rank[r[2]], -r[5]))
    sheet(wb, "T2 Common vs Specific",
          ["Risk Category", "Subcategory", "Тип", f"Спостережень з ризиком (з {n_obs})",
           "Компаній із ризиком (з 8)", "Згадок на 1000 слів (середнє)",
           "Компанія з найбільшою часткою", "Частка цієї компанії у згадках",
           "Усього згадок"], t2, [34, 34, 18, 14, 12, 14, 14, 14, 10],
          f"Спільний: є в ≥{COMMON_SHARE:.0%} спостережень. Специфічний: трапляється "
          f"в ≤{SPECIFIC_MAX_COMPANIES} компаніях або ≥{SPECIFIC_TOP_SHARE:.0%} згадок "
          f"в одній компанії. Решта — частковий.")

    sheet(wb, "T3 Category x Year", ["Risk Category", *map(str, YEARS),
                                     "Δ 2025−2021", "Δ %"],
          sorted([[cat, *v, v[-1] - v[0], (v[-1] - v[0]) / v[0] * 100 if v[0] else None]
                  for cat, v in cat_year.items()], key=lambda r: -(r[-1] or 0)),
          [42, 8, 8, 8, 8, 8, 11, 9], "Згадки на 1000 слів, середнє по 8 компаніях.")

    t4 = []
    for cat, sub in subcats:
        v = [mean(s[(co, y, cat, sub)][0] for co in companies) for y in YEARS]
        t4.append([cat, sub, *v, v[-1] - v[0]])
    t4.sort(key=lambda r: -r[-1])
    sheet(wb, "T4 Subcategory x Year", ["Risk Category", "Subcategory", *map(str, YEARS),
                                        "Δ 2025−2021"],
          t4, [34, 34, 8, 8, 8, 8, 8, 11],
          "Згадки на 1000 слів, середнє по 8 компаніях; впорядковано за зміною.")

    # T5: нові й зниклі ризики (компаній, у яких підкатегорія є в 2021 vs 2025)
    t5 = []
    for cat, sub in subcats:
        in21 = {co for co in companies if s[(co, 2021, cat, sub)][1]}
        in25 = {co for co in companies if s[(co, 2025, cat, sub)][1]}
        if in21 == in25:
            continue
        first = {co: next((y for y in YEARS if s[(co, y, cat, sub)][1]), None)
                 for co in companies}
        t5.append([cat, sub, len(in21), len(in25), len(in25) - len(in21),
                   ", ".join(f"{co} ({first[co]})" for co in sorted(in25 - in21)),
                   ", ".join(sorted(in21 - in25)),
                   "з'явився вперше" if not in21 else ("зник" if not in25 else "")])
    t5.sort(key=lambda r: (-r[4], r[0]))
    sheet(wb, "T5 Emerging & Disappearing",
          ["Risk Category", "Subcategory", "Компаній у 2021", "Компаній у 2025", "Δ",
           "Додали (рік першої появи)", "Прибрали до 2025", "Позначка"],
          t5, [34, 34, 10, 10, 6, 40, 30, 16],
          "Лише підкатегорії, у яких набір компаній 2021 і 2025 відрізняється.")

    sheet(wb, "T6 External events", ["Подія", "Risk Category", "Subcategory",
                                     *map(str, YEARS), "Δ 2025−2021"],
          [[lbl, cat, sub, *v, v[-1] - v[0]]
           for (cat, sub, lbl), (_, v) in zip(EVENTS, ev_series)],
          [26, 34, 30, 8, 8, 8, 8, 8, 11],
          "Згадки на 1000 слів, середнє по 8 компаніях.")

    wb.save(OUT / "Stage5_BA2_tables.xlsx")
    print(f"Словник {version}; результати: {OUT.resolve()}")
    for p in sorted(OUT.iterdir()):
        print("  ", p.name)


if __name__ == "__main__":
    main()
