"""Збирає raw/*.jsonl у xlsx: Зведення, Дослідження, Джерела, Методика."""
import glob, json, re, statistics, sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).parent
KEYS = ["crop", "zone", "country", "site", "soil_type", "humus_pct", "soil_n_background", "precursor",
        "water_regime", "experiment_years", "n_rates_tested", "n_interval", "control_yield_t_ha",
        "yield_gain_t_ha", "ae_kg_per_kg_n", "ae_by_interval", "response_curve", "agronomic_max_n", "eonr",
        "quality_effect", "application_timing", "frozen_loss_pct", "frozen_effect", "source_title", "authors",
        "pub_year", "url", "doi", "source_type", "verification", "description", "notes"]
UA = {"crop": "Культура", "zone": "Зона", "country": "Країна", "site": "Місце досліду", "soil_type": "Тип ґрунту",
      "humus_pct": "Гумус, %", "soil_n_background": "Фон N у ґрунті", "precursor": "Попередник",
      "water_regime": "Водний режим", "experiment_years": "Роки досліду", "n_rates_tested": "Дози N у досліді",
      "n_interval": "Інтервал дози для AE", "control_yield_t_ha": "Врожай без N, т/га",
      "yield_gain_t_ha": "Прибавка, т/га", "ae_kg_per_kg_n": "Еластичність (AE), кг/кг N",
      "ae_by_interval": "AE за інтервалами", "response_curve": "Крива відгуку",
      "agronomic_max_n": "Агрономічна стеля N, кг/га", "eonr": "Економічний оптимум N, кг/га",
      "quality_effect": "Вплив на якість", "application_timing": "Строк/спосіб внесення",
      "frozen_loss_pct": "Мерзлоталий: втрати (−)", "frozen_effect": "Мерзлоталий: ефект (+)",
      "source_title": "Джерело (назва)", "authors": "Автори", "pub_year": "Рік публікації", "url": "Посилання",
      "doi": "DOI", "source_type": "Тип джерела", "verification": "Верифікація", "description": "Короткий опис",
      "notes": "Примітки", "file": "Агент", "old": "Актуальність"}

LEAD = re.compile(r"^\s*[≈~]?\s*([-−–])?\s*(\d+(?:[.,]\d+)?)(?:\s*[-–]\s*(\d+(?:[.,]\d+)?))?(?=\s*(?:[(;,/]|$|\s))")
NOPLATEAU = re.compile(r"≥|>=|>|не встанов|не визнач|не досяг|н/д|одна доза|одна сума|найвищ|макс\.|вище не|не нижче|не оцін|не наведен", re.I)
EXCLUDE_AE = re.compile(r"змішан|derived|NPK|з PK|з P і K", re.I)


def mid(s, plateau=False):
    """Провідне число поля (або середина діапазону a–b на початку). Решту тексту ігнорує."""
    s = str(s).strip().replace("\u2212", "-")
    if not s or (plateau and NOPLATEAU.search(s)):
        return None
    m = LEAD.match(s)
    if not m:
        return None
    a = float(m.group(2).replace(",", "."))
    if m.group(3):
        return (a + float(m.group(3).replace(",", "."))) / 2
    return -a if m.group(1) in ("-", "−") else a


def water(w):
    w = w.lower()
    if w.startswith("зрош"):
        return "зрошення"
    if w.startswith("богар"):
        return "богара"
    return "н/д"


def crop_key(c):
    return re.sub(r"\s*\(.*?\)", "", c).strip().lower()


def load():
    rows, bad = [], []
    for f in sorted(glob.glob(str(ROOT / "raw" / "*.jsonl"))):
        for i, line in enumerate(open(f, encoding="utf-8"), 1):
            line = line.strip()
            if not line:
                continue
            try:
                d = json.loads(line)
            except Exception as e:
                bad.append(f"{Path(f).name}:{i} {e}")
                continue
            r = {k: str(d.get(k, "") if d.get(k) is not None else "").strip() for k in KEYS}
            r["file"] = Path(f).stem
            r["old"] = "застаріле" if is_old(r) else ""
            rows.append(r)
    return rows, bad


def dedup(rows):
    seen, out = set(), []
    for r in rows:
        src = (r["doi"] or r["url"] or r["source_title"]).lower().rstrip("/")
        k = (src, r["crop"].lower(), r["zone"].lower(), r["water_regime"].lower(), r["n_interval"], r["application_timing"].lower())
        if k in seen:
            continue
        seen.add(k)
        out.append(r)
    return out


def base_zone(z):
    z = z.replace("аналог:", "").strip()
    for name in ("Степ", "Лісостеп", "Полісся"):
        if name.lower() in z.lower() and not (name == "Степ" and "лісостеп" in z.lower()):
            return name
    return z or "н/д"


def fmt(vals):
    vals = [v for v in vals if v is not None]
    if not vals:
        return ""
    if len(vals) == 1:
        return f"{vals[0]:.1f}"
    return f"{statistics.median(vals):.1f} ({min(vals):.1f}–{max(vals):.1f})"


def is_old(r):
    ys = [int(y) for y in re.findall(r"(?:19|20)\d\d", r["experiment_years"] or r["pub_year"])]
    return bool(ys) and max(ys) < 2005


def summary(rows):
    groups = {}
    for r in rows:
        k = (crop_key(r["crop"]), base_zone(r["zone"]), water(r["water_regime"]))
        groups.setdefault(k, []).append(r)
    out = []
    for (crop, zone, wr), g_all in sorted(groups.items()):
        modern = [r for r in g_all if not is_old(r)]
        g = modern or g_all
        ua = [r for r in g if "україн" in r["country"].lower() or r["country"].lower() in ("ukraine", "ua")]
        pure = [r for r in g if not EXCLUDE_AE.search(r["ae_kg_per_kg_n"] + " " + r["notes"] + " " + r["verification"])]
        mixed = [r for r in g if r not in pure and "derived" not in r["verification"]]
        ae = [mid(r["ae_kg_per_kg_n"]) for r in pure]
        ae_npk = [mid(r["ae_kg_per_kg_n"]) for r in mixed]
        mx = [mid(r["agronomic_max_n"], plateau=True) for r in g]
        eo = [mid(r["eonr"]) for r in g]
        fl = [mid(r["frozen_loss_pct"]) for r in g if r["frozen_loss_pct"] and r["frozen_loss_pct"] != "н/з"]
        fe = "; ".join(sorted({r["frozen_effect"] for r in g if r["frozen_effect"] and r["frozen_effect"] != "н/з"}))[:600]
        q = "; ".join(sorted({r["quality_effect"] for r in g if r["quality_effect"]}))[:600]
        srcs = sorted({f'{r["authors"].split(",")[0]} {r["pub_year"]}'.strip() for r in g})
        out.append({"Культура": crop, "Зона": zone, "Водний режим": wr,
                    "Еластичність AE за чистим N, кг/кг — медіана (мін–макс)": fmt(ae),
                    "AE пакета NPK (довідково)": fmt(ae_npk),
                    "Агрономічна стеля N, кг/га — медіана (мін–макс), лише де плато доведене": fmt(mx),
                    "EONR, кг/га": fmt(eo),
                    "Мерзлоталий: втрати N, % (−)": fmt(fl) if fl else ("н/з" if all(r["frozen_loss_pct"] in ("", "н/з") for r in g) else ""),
                    "Мерзлоталий: ефект (+)": fe,
                    "Вплив на якість": q,
                    "К-ть рядків": len(g_all), "з них застарілі (до 2005)": len(g_all) - len(modern), "з них Україна": len(ua),
                    "з них full_text": sum(r["verification"] == "full_text" for r in g),
                    "Джерела": "; ".join(srcs)[:800]})
    return out


def sources(rows):
    s = {}
    for r in rows:
        k = (r["doi"] or r["url"] or r["source_title"]).lower().rstrip("/")
        e = s.setdefault(k, {"Назва": r["source_title"], "Автори": r["authors"], "Рік": r["pub_year"],
                              "Країна": r["country"], "Тип джерела": r["source_type"], "DOI": r["doi"],
                              "Посилання": r["url"], "Культури": set(), "Верифікація": set()})
        e["Культури"].add(r["crop"])
        e["Верифікація"].add(r["verification"])
    out = []
    for e in s.values():
        e["Культури"] = ", ".join(sorted(e["Культури"]))
        e["Верифікація"] = ", ".join(sorted(e["Верифікація"]))
        out.append(e)
    return sorted(out, key=lambda e: (e["Країна"] != "Україна", e["Рік"]))


def write_sheet(ws, header, data, widths=None):
    ws.append(header)
    for d in data:
        ws.append([d.get(h, "") for h in header])
    fill = PatternFill("solid", fgColor="DDE7D0")
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if isinstance(c.value, str) and c.value.startswith("http"):
                c.hyperlink = c.value
                c.font = Font(color="1F4E9E", underline="single")
    for i, h in enumerate(header, 1):
        w = (widths or {}).get(h, min(max(12, len(h) + 2), 40))
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions


def main(out="nitrogen_review.xlsx"):
    rows, bad = load()
    rows = dedup(rows)
    wb = Workbook()
    ws = wb.active
    ws.title = "Зведення"
    summ = summary(rows)
    write_sheet(ws, list(summ[0].keys()) if summ else ["—"], summ,
                {"Мерзлоталий: ефект (+)": 50, "Вплив на якість": 50, "Джерела": 50})
    ws2 = wb.create_sheet("Дослідження")
    hdr = [UA[k] for k in KEYS + ["old", "file"]]
    write_sheet(ws2, hdr, [{UA[k]: r[k] for k in KEYS + ["old", "file"]} for r in rows],
                {UA["description"]: 60, UA["notes"]: 50, UA["source_title"]: 50, UA["url"]: 40})
    ws3 = wb.create_sheet("Джерела")
    src = sources(rows)
    write_sheet(ws3, list(src[0].keys()) if src else ["—"], src, {"Назва": 60, "Посилання": 45})
    ws4 = wb.create_sheet("Методика")
    meth = (ROOT / "METHOD.md").read_text(encoding="utf-8") if (ROOT / "METHOD.md").exists() else ""
    for line in meth.splitlines():
        ws4.append([line])
    ws4.column_dimensions["A"].width = 140
    wb.save(ROOT / out)
    print(f"rows={len(rows)} sources={len(src)} groups={len(summ)} bad_lines={len(bad)}")
    for b in bad:
        print("BAD", b)


if __name__ == "__main__":
    main(*sys.argv[1:])
