"""
Етап 3. Автоматична класифікація ризиків у текстах Item 1A.

Запуск у корені репозиторію (усі тексти однією командою):
    python classify.py

Тест на одному файлі:
    python classify.py --only KO_FY2023_item1a.txt

Вхід:  out/item1a/ (тексти від БА-1) — файли виду TICKER_FY2023_item1a.txt.
Вихід (папка out/stage3/):
    table2_matches.csv          Таблиця 2: один рядок = одна згадка
                                (речення × підкатегорія) з текстовим доказом
    observation_category.csv    показники компанія × рік × категорія:
                                present (0/1), mentions, mentions_per_1000_words
    observation_subcategory.csv те саме на рівні підкатегорій
    observations.csv            список оброблених текстів і кількість слів
    keyword_counts.csv          скільки разів спрацював кожен термін
    suspicious_matches.csv      збіги з «підозрілих» термінів для етапу 4
    technical_issues.csv        технічні проблеми (назви файлів, короткі тексти…)

Методологічні рішення (описати в розділі Risk Classification):
  * одиниця аналізу — РЕЧЕННЯ. Одна згадка підкатегорії = одне речення,
    у якому знайдено хоча б один її термін. Кілька термінів однієї
    підкатегорії в одному реченні — це одна згадка (усі терміни
    перелічено в колонці Keyword).
  * на рівні категорії речення теж рахується один раз, навіть якщо в ньому
    спрацювали дві підкатегорії цієї категорії.
  * одне речення може належати кільком різним категоріям
    (напр. "avian influenza" → Agricultural, "influenza" → Pandemics).
  * згадки на 1000 слів = mentions / word_count × 1000.
"""

import argparse
import bisect
import csv
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

from risk_dictionary import RISK_DICTIONARY

DICTIONARY_VERSION = "v0.1-draft"  # змінювати при кожній правці словника

FILENAME_RE = re.compile(r"^([A-Za-z.\-]+)_FY(\d{4})_item1a\.txt$", re.IGNORECASE)

SHORT_TEXT_WORDS = 2000      # Item 1A коротший за це — підозріло
LENGTH_JUMP_RATIO = 0.30     # зміна довжини > 30 % відносно попереднього року
EVIDENCE_MAX_CHARS = 700     # довжина фрагменту в Text Evidence

WATCHLIST = {
    "amazon": "може бути Amazon rainforest, а не ритейлер",
    "ai": "коротка абревіатура",
    "dei": "коротка абревіатура",
    "erp": "коротка абревіатура",
    "epr": "коротка абревіатура",
    "irs": "коротка абревіатура",
    "dsd": "коротка абревіатура",
    "gras": "коротка абревіатура",
    "esg": "коротка абревіатура",
    "gmo": "коротка абревіатура",
    "bpa": "коротка абревіатура",
    "fire": "може бути в переносному значенні",
    "war": "перевірити контекст",
    "viral": "може бути «viral outbreak» або соцмережі",
    "harvest*": "може бути в переносному значенні",
    "imitation*": "може описувати продукт, а не підробку",
    "succession": "перевірити контекст",
    "talent": "перевірити контекст",
    "competitive": "дуже загальне слово",
    "competition": "дуже загальне слово",
    "regulation*": "дуже загальне слово",
    "debt": "дуже загальне слово",
    "privacy": "дуже загальне слово",
    "coup": "перевірити контекст",
    "tamper*": "перевірити контекст",
    "covenant*": "перевірити контекст",
    "recruit*": "перевірити контекст",
    "the separation": "може бути не про spin-off",
    "our culture": "перевірити контекст",
    "emissions": "перевірити контекст",
}
SUSPICIOUS_SAMPLE_PER_TERM = 15  # скільки прикладів на термін виводити


# текст

def normalize(text: str) -> str:
    """Уніфікує символи, які в HTML-звітах SEC бувають різними."""
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("­", "")                      # м'який перенос
    text = re.sub(r"[‐‑‒–—―−]", "-", text)
    text = re.sub(r"[‘’‛′]", "'", text)
    text = re.sub(r"[“”‟″]", '"', text)
    text = re.sub(r"[ \t  -​  　]+", " ", text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    # склеюємо перенос слова через дефіс: "manufac-\nturing" → "manufacturing"
    text = re.sub(r"(?<=[a-z])-[ ]*\n[ ]*(?=[a-z])", "", text)
    # склеюємо рядки, розірвані посеред речення (перенос перед малою літерою)
    text = re.sub(r"(?<![.!?:;\n])[ ]*\n[ ]*(?=[a-z(,])", " ", text)
    return text


WORD_RE = re.compile(r"[A-Za-z0-9]+(?:['\-.][A-Za-z0-9]+)*")


def count_words(text: str) -> int:
    return len(WORD_RE.findall(text))


# Скорочення, після яких крапка НЕ закінчує речення.
ABBREVIATIONS = [
    "u.s.", "u.k.", "e.u.", "u.n.", "inc.", "corp.", "co.", "ltd.", "llc.",
    "no.", "nos.", "vs.", "v.", "e.g.", "i.e.", "etc.", "approx.", "mr.",
    "mrs.", "ms.", "dr.", "jr.", "sr.", "st.", "fig.", "sec.", "art.",
    "jan.", "feb.", "mar.", "apr.", "jun.", "jul.", "aug.", "sep.", "sept.",
    "oct.", "nov.", "dec.", "e.", "s.a.", "n.v.", "plc.",
]
_ABBR_RE = re.compile(
    r"(?<![A-Za-z])(" + "|".join(re.escape(a) for a in
                                 sorted(ABBREVIATIONS, key=len, reverse=True))
    + r")", re.IGNORECASE)
_PLACEHOLDER = "\u0000"


def split_sentences(text: str):
    """Повертає список (start, end) для речень. Межі: . ! ? ; або порожній
    рядок/кінець рядка-заголовка."""
    # захищаємо крапки в скороченнях і десяткових числах
    protected = _ABBR_RE.sub(lambda m: m.group(0).replace(".", _PLACEHOLDER), text)
    protected = re.sub(r"(?<=\d)\.(?=\d)", _PLACEHOLDER, protected)

    spans = []
    boundary = re.compile(r"[.!?]+[\"')\]]*(?=\s+[\"'(\[]?[A-Z0-9])|[.!?]+[\"')\]]*\s*$|\n\s*\n|\n")
    start = 0
    for m in boundary.finditer(protected):
        end = m.end()
        if protected[start:end].strip():
            spans.append((start, end))
        start = end
    if protected[start:].strip():
        spans.append((start, len(protected)))

    # прибираємо пробіли по краях
    clean = []
    for s, e in spans:
        while s < e and text[s].isspace():
            s += 1
        while e > s and text[e - 1].isspace():
            e -= 1
        if e > s:
            clean.append((s, e))
    return clean


# словник

def term_to_regex(term: str) -> re.Pattern:
    """Перетворює термін словника на регулярний вираз за правилами:
    регістр не важливий; '*' в кінці = основа слова; без '*' — ціле
    слово/фраза; пробіл і дефіс взаємозамінні."""
    term = term.strip().lower()
    stem = term.endswith("*")
    if stem:
        term = term[:-1]
    parts = re.split(r"[\s\-]+", term)
    body = r"[\s\-]+".join(re.escape(p) for p in parts if p)
    left = r"(?<![a-z0-9])"
    # основа + будь-які літери (tariff → tariffs, tariffed); без '*' — ціле слово
    right = r"[a-z0-9]*" if stem else r"(?![a-z0-9])"
    # якщо термін закінчується не літерою (напр. "u.s."), права межа не потрібна
    if not stem and not term[-1].isalnum():
        right = ""
    if not term[0].isalnum():
        left = ""
    return re.compile(left + body + right, re.IGNORECASE)


def compile_dictionary(dictionary):
    compiled = []  # (category, subcategory, term, regex)
    seen = defaultdict(list)
    for cat, subs in dictionary.items():
        for sub, terms in subs.items():
            for term in terms:
                compiled.append((cat, sub, term, term_to_regex(term)))
                seen[term.lower()].append(f"{cat} / {sub}")
    duplicates = {t: locs for t, locs in seen.items() if len(locs) > 1}
    return compiled, duplicates


# обробка

def find_mentions(text, sentences, compiled):
    """Повертає dict: (category, subcategory, sentence_idx) ->
    {"keywords": set, "forms": set}."""
    starts = [s for s, _ in sentences]
    hits = {}
    for cat, sub, term, rx in compiled:
        for m in rx.finditer(text):
            idx = bisect.bisect_right(starts, m.start()) - 1
            if idx < 0:
                continue
            key = (cat, sub, idx)
            h = hits.setdefault(key, {"keywords": set(), "forms": set(),
                                      "pos": m.start()})
            h["keywords"].add(term)
            h["forms"].add(m.group(0).lower())
    return hits


def make_evidence(text, span, match_pos):
    s, e = span
    sentence = re.sub(r"\s+", " ", text[s:e]).strip()
    if len(sentence) <= EVIDENCE_MAX_CHARS:
        return sentence
    # обрізаємо навколо першого збігу
    rel = match_pos - s
    half = EVIDENCE_MAX_CHARS // 2
    a = max(0, rel - half)
    b = min(len(text[s:e]), a + EVIDENCE_MAX_CHARS)
    frag = re.sub(r"\s+", " ", text[s:e][a:b]).strip()
    return ("… " if a > 0 else "") + frag + (" …" if b < e - s else "")


def write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def main():
    ap = argparse.ArgumentParser(description="Класифікація ризиків у Item 1A")
    ap.add_argument("--input", default="out/item1a",
                    help="папка з *_item1a.txt (за замовчуванням — тексти БА-1)")
    ap.add_argument("--output", default="out/stage3", help="папка для результатів")
    ap.add_argument("--only", nargs="*", help="обробити лише ці файли")
    args = ap.parse_args()

    in_dir, out_dir = Path(args.input), Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)

    compiled, duplicates = compile_dictionary(RISK_DICTIONARY)
    categories = list(RISK_DICTIONARY.keys())
    subcats = [(c, s) for c, subs in RISK_DICTIONARY.items() for s in subs]

    issues = []  # (file, company, year, type, details)
    for term, locs in duplicates.items():
        issues.append(("risk_dictionary.py", "", "", "duplicate_term",
                       f"'{term}' є в кількох підкатегоріях: {' | '.join(locs)}"))

    files = sorted(in_dir.glob("*.txt"))
    if args.only:
        wanted = {Path(x).name for x in args.only}
        files = [f for f in files if f.name in wanted]
    if not files:
        sys.exit(f"Немає .txt файлів у папці '{in_dir}'.")

    observations = []    # (company, year, file, words, sentences)
    match_rows = []
    obs_cat = {}         # (company, year, cat) -> set(sentence idx)
    obs_sub = {}         # (company, year, cat, sub) -> count
    keyword_counter = Counter()
    suspicious = defaultdict(list)

    for path in files:
        m = FILENAME_RE.match(path.name)
        if not m:
            issues.append((path.name, "", "", "bad_filename",
                           "очікується формат TICKER_FY2023_item1a.txt — файл пропущено"))
            continue
        company, year = m.group(1).upper(), int(m.group(2))

        raw = path.read_text(encoding="utf-8", errors="replace")
        if "�" in raw:
            issues.append((path.name, company, year, "encoding",
                           "у файлі є нерозпізнані символи (перевірити кодування)"))
        text = normalize(raw)
        words = count_words(text)
        sentences = split_sentences(text)
        observations.append((company, year, path.name, words, len(sentences)))

        if words == 0:
            issues.append((path.name, company, year, "empty_text", "файл порожній"))
            continue
        if words < SHORT_TEXT_WORDS:
            issues.append((path.name, company, year, "short_text",
                           f"лише {words} слів — можливо, текст обрізано"))
        head = text[:300].lower()
        if "risk factors" not in head and "item 1a" not in head:
            issues.append((path.name, company, year, "no_heading",
                           "на початку немає 'Item 1A' / 'Risk Factors'"))
        long_sent = sum(1 for s, e in sentences if e - s > 3000)
        if long_sent:
            issues.append((path.name, company, year, "long_sentences",
                           f"{long_sent} 'речень' довших за 3000 символів — "
                           f"можливо, втрачено розділові знаки/переноси"))

        hits = find_mentions(text, sentences, compiled)
        for (cat, sub, idx), h in sorted(hits.items(), key=lambda x: (x[0][2], x[0][0], x[0][1])):
            evidence = make_evidence(text, sentences[idx], h["pos"])
            kws = sorted(h["keywords"])
            match_rows.append((company, year, cat, sub, "; ".join(kws),
                               "; ".join(sorted(h["forms"])), idx + 1, evidence))
            obs_cat.setdefault((company, year, cat), set()).add(idx)
            obs_sub[(company, year, cat, sub)] = obs_sub.get((company, year, cat, sub), 0) + 1
            for kw in kws:
                keyword_counter[(cat, sub, kw)] += 1
                if kw in WATCHLIST and len(suspicious[kw]) < SUSPICIOUS_SAMPLE_PER_TERM:
                    suspicious[kw].append((company, year, cat, sub, evidence))

    # перевірка різкої зміни довжини між роками
    by_company = defaultdict(list)
    for company, year, fname, words, _ in observations:
        by_company[company].append((year, words, fname))
    for company, items in by_company.items():
        items.sort()
        for (y0, w0, _), (y1, w1, f1) in zip(items, items[1:]):
            if w0 and abs(w1 - w0) / w0 > LENGTH_JUMP_RATIO:
                issues.append((f1, company, y1, "length_jump",
                               f"довжина змінилась з {w0} до {w1} слів "
                               f"({(w1 - w0) / w0:+.0%}) порівняно з FY{y0}"))
        years = [y for y, _, _ in items]
        missing = [y for y in range(min(years), max(years) + 1) if y not in years]
        if missing:
            issues.append(("", company, "", "missing_years",
                           f"немає текстів за FY {', '.join(map(str, missing))}"))

    # запис результатів
    write_csv(out_dir / "table2_matches.csv",
              ["Company", "Year", "Risk Category", "Subcategory", "Keyword",
               "Matched Form", "Sentence No", "Text Evidence"],
              match_rows)

    words_of = {(c, y): w for c, y, _, w, _ in observations}
    cat_rows, sub_rows = [], []
    for company, year, *_ in sorted(observations):
        w = words_of[(company, year)]
        for cat in categories:
            n = len(obs_cat.get((company, year, cat), ()))
            cat_rows.append((company, year, cat, int(n > 0), n, w,
                             round(n / w * 1000, 3) if w else 0))
        for cat, sub in subcats:
            n = obs_sub.get((company, year, cat, sub), 0)
            sub_rows.append((company, year, cat, sub, int(n > 0), n, w,
                             round(n / w * 1000, 3) if w else 0))
    write_csv(out_dir / "observation_category.csv",
              ["Company", "Year", "Risk Category", "Present", "Mentions",
               "Word Count", "Mentions per 1000 words"], cat_rows)
    write_csv(out_dir / "observation_subcategory.csv",
              ["Company", "Year", "Risk Category", "Subcategory", "Present",
               "Mentions", "Word Count", "Mentions per 1000 words"], sub_rows)
    write_csv(out_dir / "observations.csv",
              ["Company", "Year", "File", "Word Count", "Sentence Count",
               "Dictionary Version"],
              [(*o, DICTIONARY_VERSION) for o in sorted(observations)])
    write_csv(out_dir / "keyword_counts.csv",
              ["Risk Category", "Subcategory", "Keyword", "Mentions"],
              [(c, s, k, n) for (c, s, k), n in keyword_counter.most_common()])
    write_csv(out_dir / "suspicious_matches.csv",
              ["Keyword", "Why suspicious", "Company", "Year", "Risk Category",
               "Subcategory", "Text Evidence", "Manual verdict (TP/FP)"],
              [(kw, WATCHLIST[kw], *row, "") for kw in sorted(suspicious)
               for row in suspicious[kw]])
    write_csv(out_dir / "technical_issues.csv",
              ["File", "Company", "Year", "Issue Type", "Details"], issues)

    # короткий звіт у консоль
    print(f"Словник {DICTIONARY_VERSION}: {len(categories)} категорій, "
          f"{len(subcats)} підкатегорій, {len(compiled)} термінів")
    print(f"Оброблено текстів: {len(observations)}")
    print(f"Згадок (рядків у Таблиці 2): {len(match_rows)}")
    print(f"Технічних проблем: {len(issues)} (див. technical_issues.csv)")
    print(f"Результати: {out_dir.resolve()}")


if __name__ == "__main__":
    main()
