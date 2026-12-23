"""Збирає raw/*.jsonl у xlsx: Зведення, Дослідження, Джерела, Методика."""
import glob, json, re, statistics, sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
REPO = ROOT.parent  # корінь репозиторію (02_curves лежить поруч)
KEYS = ["crop", "zone", "country", "site", "soil_type", "humus_pct", "soil_n_background", "precursor",
        "water_regime", "experiment_years", "n_rates_tested", "n_interval", "control_yield_t_ha",
        "yield_gain_t_ha", "ae_kg_per_kg_n", "ae_by_interval", "response_curve", "agronomic_max_n", "eonr",
        "quality_effect", "application_timing", "frozen_loss_pct", "frozen_effect", "source_title", "authors",
        "pub_year", "url", "doi", "source_type", "verification", "description", "notes",
        "y0_t_ha", "yN_t_ha", "n_low", "n_high", "ae_value", "ae_basis", "nmax_value", "anomaly_note"]
NUM = ("y0_t_ha", "yN_t_ha", "n_low", "n_high", "ae_value", "nmax_value")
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
      "notes": "Примітки",
      "y0_t_ha": "Y0 (нижня доза), т/га", "yN_t_ha": "YN (верхня доза), т/га", "n_low": "N нижня, кг/га",
      "n_high": "N верхня, кг/га", "ae_value": "AE розрахована, кг/кг", "ae_basis": "Основа AE (N / NPK)",
      "nmax_value": "Стеля (число), кг/га", "anomaly_note": "Чому значення дивне", "file": "Агент", "old": "Актуальність"}

LEAD = re.compile(r"^\s*[≈~]?\s*([-−–])?\s*(\d+(?:[.,]\d+)?)(?:\s*[-–]\s*(\d+(?:[.,]\d+)?))?(?=\s*(?:[(;,/]|$|\s))")
NOPLATEAU = re.compile(r"на т |на тонну|/т\b|^0\b|^0 |≥|>=|>|не встанов|не визнач|не досяг|н/д|одна доза|одна сума|найвищ|макс\.|вище не|не нижче|не оцін|не наведен", re.I)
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


PCT = re.compile(r"([-−]?\d+(?:[.,]\d+)?)\s*(?:(?:[–-]|\.\.\.|…)\s*[-−]?(\d+(?:[.,]\d+)?))?\s*%")
THA = re.compile(r"([+−-]\s*\d+(?:[.,]\d+)?)\s*(?:(?:[–-]|\.\.\.|…)\s*[+]?(\d+(?:[.,]\d+)?))?\s*т/га")


def first_pct(s):
    """Перший відсоток у тексті (середина діапазону), модуль. None, якщо немає."""
    m = PCT.search(str(s))
    if not m:
        return None
    a = abs(float(m.group(1).replace(",", ".").replace("−", "-")))
    return (a + float(m.group(2).replace(",", "."))) / 2 if m.group(2) else a


def first_tha(s):
    """Перша прибавка зі знаком у т/га (середина діапазону)."""
    m = THA.search(str(s))
    if not m:
        return None
    a = float(m.group(1).replace(" ", "").replace(",", ".").replace("−", "-"))
    return (a + float(m.group(2).replace(",", ".")) * (1 if a >= 0 else -1)) / 2 if m.group(2) else a


def is_frozen(r):
    t = (r["frozen_loss_pct"] + " " + r["frozen_effect"]).lower()
    if "аналог: передпосівне" in t:
        return False
    return any(v and not v.lower().startswith(("н/з", "н/д")) for v in (r["frozen_loss_pct"], r["frozen_effect"]))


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
            r["n"] = {k: d.get(k) if isinstance(d.get(k), (int, float)) and not isinstance(d.get(k), bool) else None for k in NUM}
            r["file"] = Path(f).stem
            r["rid"] = f"{Path(f).stem[:2]}#{i}"
            r["old"] = "застаріле" if is_old(r) else ""
            rows.append(r)
    return rows, bad


def dedup(rows):
    seen, out = set(), []
    for r in rows:
        src = (r["doi"] or r["url"] or r["source_title"]).lower().rstrip("/")
        k = (src, r["crop"].lower(), r["zone"].lower(), r["water_regime"].lower(), r["n_interval"], r["application_timing"].lower(), r["precursor"].lower(), r["experiment_years"])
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
        return f"{vals[0]:.2f}" if abs(vals[0]) < 2 else f"{vals[0]:.1f}"
    p = 2 if max(abs(v) for v in vals) < 2 else 1
    return f"{statistics.median(vals):.{p}f} ({min(vals):.{p}f}–{max(vals):.{p}f})"


def is_old(r):
    ys = [int(y) for y in re.findall(r"(?:19|20)\d\d", r["experiment_years"] or r["pub_year"])]
    return bool(ys) and max(ys) < 2005


NOT_WINTER = ("кукурудза на зерно", "соняшник", "соя", "пшениця яра", "ячмінь ярий", "овес", "ріпак ярий")


FZ = json.load(open(ROOT / "frozen_coded.json", encoding="utf-8")) if (ROOT / "frozen_coded.json").exists() else {}


def fz(r):
    return FZ.get(r.get("rid", ""), {})


def frozen_sheet(rows):
    out = []
    for r in rows:
        if not is_frozen(r):
            continue
        c = fz(r)
        out.append({"ID": r["rid"], "Культура": r["crop"], "Зона": r["zone"], "Країна": r["country"], "Ґрунт": r["soil_type"],
                    "Строк/форма внесення": r["application_timing"],
                    "Втрати N, % від внесеного (−)": c.get("loss_pct", ""),
                    "Що виміряно (втрати)": c.get("loss_type", ""),
                    "Прибавка до контролю, т/га (+)": c.get("vs_control", ""),
                    "Різниця з іншим строком, т/га": c.get("vs_other", ""),
                    "З чим порівнювали": c.get("vs_what", ""),
                    "У зведенні": "так" if c.get("in_summary") else ("ні: " + c.get("note", c.get("loss_type", "лише якісні дані")) if c else "ні: лише якісні дані"),
                    "Втрати N (текст джерела)": r["frozen_loss_pct"],
                    "Ефект (текст джерела)": r["frozen_effect"],
                    "Джерело": f'{r["authors"]} {r["pub_year"]}. {r["source_title"]}', "Посилання": r["url"],
                    "Верифікація": r["verification"]})
    return sorted(out, key=lambda d: (d["Культура"].lower(), d["Зона"]))


TARGET = ("пшениця озима", "пшениця яра", "кукурудза на зерно", "ячмінь ярий", "ячмінь озимий", "овес",
          "жито озиме", "соняшник", "ріпак озимий", "ріпак ярий", "соя")


def curves():
    """Зведені криві з 02_curves/nitrogen_curves.xlsx: ключ (культура, зона, вода)."""
    f = REPO / "02_curves" / "nitrogen_curves.xlsx"
    if not f.exists():
        return {}
    from openpyxl import load_workbook
    ws = load_workbook(f, read_only=True)["Зведені криві"]
    it = ws.iter_rows(values_only=True)
    h = next(it)
    out = {}
    for row in it:
        d = dict(zip(h, row))
        b1, b2, nm, top = d["b1"], d["b2"], d["Nmax, кг/га"], d["Максимальна випробувана доза"]
        n_star = nm or top
        out[(d["Культура"], d["Зона"], d["Вода"])] = {
            "ae": round(1000 * (b1 - b2 * n_star), 1), "n_star": n_star, "nmax": nm,
            "n": f'{d["Дослідів"]} / {d["Джерел"]}'}
    return out


def summary(rows):
    groups = {}
    for r in rows:
        k = (crop_key(r["crop"]), base_zone(r["zone"]), water(r["water_regime"]))
        # групи без зони чи водного режиму або без конкретної культури лишаються лише на аркушах
        # «Дослідження» і «Мерзлоталий ґрунт»: у зведенні вони виглядали як пропуски
        if k[0] not in TARGET or k[1] == "н/д" or k[2] == "н/д":
            continue
        groups.setdefault(k, []).append(r)
    cv = curves()
    out = []
    for (crop, zone, wr), g_all in sorted(groups.items()):
        modern = [r for r in g_all if not is_old(r)]
        g = modern or g_all
        ua = [r for r in g if "україн" in r["country"].lower() or r["country"].lower() in ("ukraine", "ua")]
        # після аудиту беремо лише числові поля; текст лишається для читача
        g_ae = [r for r in g if "не використовувати" not in r["anomaly_note"].lower()]
        pure = [r for r in g_ae if r["ae_basis"] == "N" and r["n"]["ae_value"] is not None]
        mixed = [r for r in g_ae if r["ae_basis"] not in ("", "N") and r["n"]["ae_value"] is not None]
        ae = [r["n"]["ae_value"] for r in pure]
        ae_npk = [r["n"]["ae_value"] for r in mixed]
        mx = [r["n"]["nmax_value"] for r in g]
        odd = [f'{r["authors"].split(",")[0].split(";")[0]} {r["pub_year"]}: AE {r["n"]["ae_value"]:g}. {r["anomaly_note"]}'
               for r in pure + mixed if r["anomaly_note"]]
        eo = [mid(r["eonr"]) for r in g]
        fzr = [r for r in g_all if is_frozen(r)]
        fzs = [fz(r) for r in g_all if fz(r).get("in_summary")]
        fl = [c["loss_pct"] for c in fzs if "loss_pct" in c]
        fc = [c["vs_control"] for c in fzs if "vs_control" in c]
        fo = [c["vs_other"] for c in fzs if "vs_other" in c]
        fe = "; ".join(x for x in [
            (f"до контролю {fmt(fc)} т/га (n={len(fc)})" if fc else ""),
            (f"проти інших строків {fmt(fo)} т/га (n={len(fo)})" if fo else "")] if x) or ("чисел немає: прийом згадано, але окремо не виміряно" if fz else "")
        q = "; ".join(sorted({r["quality_effect"] for r in g if r["quality_effect"]}))[:600]
        srcs = sorted({f'{r["authors"].split(",")[0]} {r["pub_year"]}'.strip() for r in g})
        out.append({"Культура": crop, "Зона": zone, "Водний режим": wr,
                    "Еластичність AE за чистим N, кг/кг — медіана (мін–макс)": fmt(ae),
                    "AE пакета NPK (довідково)": fmt(ae_npk),
                    "Агрономічна стеля N, кг/га — медіана (мін–макс), лише де плато доведене": fmt(mx),
                    "EONR, кг/га": fmt(eo),
                    "Мерзлоталий: втрати N, % (−)": fmt(fl) or ("не вимірювали" if fzr else ("н/з" if crop in NOT_WINTER else "немає даних")),
                    "Мерзлоталий: ефект (+), прибавка т/га": fe or ("н/з" if crop in NOT_WINTER else "немає даних"),
                    "Крива доза→врожай: AE від 0 до Nmax (або до найбільшої дози), кг/кг": (
                        f'{cv[(crop, zone, wr)]["ae"]} (0→{cv[(crop, zone, wr)]["n_star"]:g})' if (crop, zone, wr) in cv else ""),
                    "Крива доза→врожай: Nmax, кг/га": (cv[(crop, zone, wr)]["nmax"] or "не досягнуто в межах доз") if (crop, zone, wr) in cv else "",
                    "Крива: дослідів / джерел": cv[(crop, zone, wr)]["n"] if (crop, zone, wr) in cv else "",
                    "Дивні значення: пояснення": " | ".join(odd)[:900],
                    "Вплив на якість": q,
                    "К-ть рядків": len(g_all),
                    "Джерела": "; ".join(srcs)[:800]})
    return out


def sources(rows):
    s = {}
    for r in rows:
        k = (r["doi"] or r["url"] or r["source_title"]).lower().rstrip("/")
        e = s.setdefault(k, {"Назва": r["source_title"], "Автори": r["authors"], "Рік": r["pub_year"],
                              "Країна": r["country"], "Тип джерела": r["source_type"], "DOI": r["doi"],
                              "Посилання": r["url"], "Культури": set(), "Верифікація": set(),
                              "Актуальність": "застаріле (до 2005)" if r.get("old") else "сучасне"})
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
                {"Мерзлоталий: ефект (+)": 50, "Вплив на якість": 50, "Джерела": 50, "Дивні значення: пояснення": 60})
    ws2 = wb.create_sheet("Дослідження")
    hdr = [UA[k] for k in KEYS + ["old", "file"]]
    write_sheet(ws2, hdr, [{UA[k]: (r["n"][k] if k in NUM else r[k]) for k in KEYS + ["old", "file"]} for r in rows],
                {UA["description"]: 60, UA["notes"]: 50, UA["source_title"]: 50, UA["url"]: 40})
    wsf = wb.create_sheet("Мерзлоталий ґрунт")
    fr = frozen_sheet(rows)
    write_sheet(wsf, list(fr[0].keys()), fr, {"Втрати N (текст джерела)": 50, "Ефект (текст джерела)": 60, "Джерело": 50, "Строк/форма внесення": 35})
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
