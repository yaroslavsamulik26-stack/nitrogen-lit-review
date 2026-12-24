#!/usr/bin/env python3
"""Збирає огляд кривих відгуку на азот для Румунії, Франції і Болгарії.

Вхід (не змінюється скриптом): 04_ro_fr_bg/raw/{ro,fr,bg}.jsonl, 04_ro_fr_bg/points/{ro,fr,bg}.jsonl,
04_ro_fr_bg/log_*.md, 04_ro_fr_bg/access_table.tsv, 02_curves/fit_curves.py, 02_curves/points_a*.jsonl.
Вихід: 04_ro_fr_bg/ro_fr_bg_review.xlsx, 04_ro_fr_bg/png/*.png, 04_ro_fr_bg/review.md.

Запуск: python3 04_ro_fr_bg/build_ro_fr_bg.py
"""
import json
import re
import statistics
import sys
from collections import Counter, defaultdict
from pathlib import Path

sys.dont_write_bytecode = True
import numpy as np
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT / "02_curves"))
import fit_curves as fc  # noqa: E402  (функції підгонки спільні з Україною)

PNG = HERE / "png"
COUNTRIES = [("ro", "Румунія"), ("fr", "Франція"), ("bg", "Болгарія")]
CNAMES = [n for _, n in COUNTRIES]
CROPS = ["пшениця озима", "пшениця яра", "кукурудза на зерно", "ячмінь ярий", "ячмінь озимий", "овес", "жито",
         "соняшник", "ріпак озимий", "ріпак ярий", "соя"]
PRIORITY = ["пшениця озима", "кукурудза на зерно", "соняшник", "ріпак озимий", "ячмінь озимий", "ячмінь ярий"]
BOOT_REPS = 300
SEED = 20261223

# --- кодбук факторів -------------------------------------------------------------------------
FACTORS = [
    ("soil_type", "Тип ґрунту"), ("texture", "Гранулометрія"), ("som_humus", "Гумус / SOC"),
    ("soil_mineral_n_spring", "Мінеральний N у ґрунті навесні (Nmin, RSH)"), ("ph", "pH"), ("p_k", "P і K"),
    ("climate_zone", "Кліматична зона"), ("precipitation", "Опади"), ("temperature", "Температура"),
    ("irrigation_water", "Зрошення / доступна волога"), ("precursor", "Попередник"),
    ("year_weather", "Рік (погодні умови)"), ("sowing_date", "Строк сівби"), ("cultivar_hybrid", "Сорт / гібрид"),
    ("plant_density", "Густота"), ("tillage", "Обробіток ґрунту"), ("timing_split", "Строки і дробність внесення"),
    ("n_form", "Форма добрива"), ("inhibitors", "Інгібітори"), ("diseases_lodging", "Хвороби, полягання"),
    ("other", "Інше"),
]
FKEYS = [k for k, _ in FACTORS]
FNAME = dict(FACTORS)
FNAME["n_dose"] = "Доза / стан N (поза кодбуком)"

# порядок важливий: перше збігання виграє; None = взяти код із самого тексту
EFFECT_RULES = [
    (r"^(soil_type|texture|som_humus|soil_mineral_n_spring|ph|p_k|climate_zone|precipitation|temperature|"
     r"irrigation_water|precursor|year_weather|sowing_date|cultivar_hybrid|plant_density|tillage|timing_split|"
     r"n_form|inhibitors|diseases_lodging|other)\b", None),
    (r"tillage|soil structure", "tillage"),
    (r"cover crop", "other"),
    (r"soil water|water deficit|irrigation|зрошен", "irrigation_water"),
    (r"precip|опад", "precipitation"),
    (r"soil_type|soil type|ґрунт", "soil_type"),
    (r"year|site-year|environment|рік|погод", "year_weather"),
    (r"cultivar|variety|genotype|сорт|гібрид", "cultivar_hybrid"),
    (r"disease|lodging|phomopsis|take-all|хвороб|K deficiency", "diseases_lodging"),
    (r"\bRi\b|Nmin|мінеральний N", "soil_mineral_n_spring"),
    (r"\bMh\b|humus|гумус", "som_humus"),
    (r"timing|split|строк", "timing_split"),
    (r"N dose|N status|NNI|N uptake|доза N", "n_dose"),
]

MODEL_SET = ["quadratic", "quadratic-plateau", "linear-plateau", "Mitscherlich/exponential", "linear regression",
             "multiple regression", "crop model (STICS/EPIC/AZODYN…)", "balance method (COMIFER/Azobil)",
             "critical N dilution/NNI", "none"]
MODEL_PRIORITY = ["crop model (STICS/EPIC/AZODYN…)", "balance method (COMIFER/Azobil)", "critical N dilution/NNI",
                  "quadratic-plateau", "linear-plateau", "quadratic", "Mitscherlich/exponential",
                  "multiple regression", "linear regression"]

# --- дрібні допоміжні -------------------------------------------------------------------------


def num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.strip().replace(",", "."))
        except ValueError:
            return None
    return None


def med(v):
    return statistics.median(v) if v else None


def rnd(v, d=1):
    return None if v is None else round(v, d)


def fmt(v, d=0, dash="н/д"):
    return dash if v is None else f"{v:.{d}f}"


def surname(authors):
    """Прізвище першого автора: формати «Leonte A.», «Le Bail M.», «Alina ŞIMON», «Adrian Ovidiu Ceclan»."""
    a = re.split(r"[;,]", authors.strip())[0].strip() if authors.strip() else ""
    a = re.sub(r"\s+(et al\.?|та ін\.?)$", "", a)
    toks = a.split()
    if not toks:
        return "н/д"
    if len(toks) == 1:
        return toks[0]
    if toks[-1].endswith("."):
        core = [t for t in toks if not t.endswith(".")]
        return " ".join(core) if core else toks[0]
    up = [t for t in toks if t.isalpha() and t.isupper() and len(t) > 1]
    return up[-1].title() if up else toks[-1]


def norm_crop(r):
    """Приводить назву культури до 11 проєктних; деталі окремо."""
    c = r["crop"].strip().lower()
    detail, note = [], ""
    if r.get("crop_detail"):
        detail.append(str(r["crop_detail"]))
    text = " ".join(str(r.get(k, "")) for k in ("crop", "description", "source_title", "notes")).lower()
    if "durum" in c or "тверд" in c:
        base = "пшениця озима"
        if "durum" not in " ".join(detail).lower():
            detail.append("durum (тверда пшениця)")
        note = "durum: сезонність у джерелі не визначена, віднесено до озимої пшениці"
    elif c in CROPS:
        base = c
    elif c.startswith("н/д"):
        base = "н/д (метод для всіх культур)"
    else:
        base = c
    if base == "кукурудза на зерно" and re.search(r"насінн|seed maize|seed corn", text):
        detail.append("насінна кукурудза")
    if base.startswith("ячмінь") and re.search(r"пивовар|malting|brassicole", text):
        detail.append("пивоварний")
    return base, "; ".join(dict.fromkeys(detail)), note


def norm_model(s):
    """Повертає (основний тип, усі типи) з фіксованого набору."""
    t = (s or "").lower().strip()
    if not t or t.startswith(("none", "н/д", "немає")):
        return "none", []
    tags = []
    if re.search(r"stics|epic|azodyn|dssat|crop model", t):
        tags.append("crop model (STICS/EPIC/AZODYN…)")
    if re.search(r"balance|comifer|azobil", t):
        tags.append("balance method (COMIFER/Azobil)")
    if re.search(r"dilution|\bnni\b|\bcnd\b", t):
        tags.append("critical N dilution/NNI")
    rest = t
    if re.search(r"quadratic.plateau|квадратичн\w* з плато", rest):
        tags.append("quadratic-plateau")
        rest = re.sub(r"quadratic.plateau", "", rest)
    if re.search(r"linear.plateau|лінійн\w* з плато|лінійно.плато", rest):
        tags.append("linear-plateau")
        rest = re.sub(r"linear.plateau|лінійно.плато", "", rest)
    if re.search(r"quadratic|квадратичн", rest):
        tags.append("quadratic")
    if re.search(r"mitscherlich|exponential|експоненц|мітчерліх", t):
        tags.append("Mitscherlich/exponential")
    if re.search(r"multiple regression|stepwise|\bgam\b|regression tree|множинн", t):
        tags.append("multiple regression")
    if re.search(r"linear|лінійн", rest) and "multiple regression" not in tags and not re.search(r"плато", rest):
        tags.append("linear regression")
    tags = [x for x in MODEL_SET if x in tags]
    if not tags:
        return "none", []
    for p in MODEL_PRIORITY:
        if p in tags:
            return p, tags
    return tags[0], tags


def map_effect_factor(raw):
    for pat, code in EFFECT_RULES:
        m = re.search(pat, raw, re.I)
        if m:
            return (m.group(1) if code is None else code), True
    return "other", False


def study_key(r):
    d = (r.get("doi") or "").strip().lower()
    if d:
        return d
    return f'{surname(r["authors"])} {r["pub_year"]} {str(r["source_title"]).lower()[:50]}'


def ae_class(r):
    """pure: AE за чистим N; mixed: пакет NPK/PK; sim: симуляція."""
    b = str(r.get("ae_basis") or "").lower()
    if re.search(r"симул|\bsim\b", b):
        return "sim"
    if re.search(r"npk|змішан|з pk|з p і k|\bpk\b", b):
        return "mixed"
    return "pure"


def is_sim(tid, pts):
    return "SIM" in tid or any("СИМ" in str(p.get("note", "")).upper() for p in pts)


def is_aggregate(tid, year):
    return "mean" in tid.lower() or bool(re.search(r"\d{4}\s*[-–]\s*\d{4}", str(year)))


# --- завантаження -----------------------------------------------------------------------------


def load_rows():
    rows = []
    for code, cname in COUNTRIES:
        for i, line in enumerate(open(HERE / "raw" / f"{code}.jsonl", encoding="utf-8")):
            if not line.strip():
                continue
            r = json.loads(line)
            r["cc"], r["country_name"], r["idx"] = code, cname, i
            r["rid"] = f"{code}#{i}"
            r["study"] = study_key(r)
            rows.append(r)
    labels, seen = {}, defaultdict(list)
    for r in rows:
        if r["study"] not in labels:
            base = f'{surname(r["authors"])} {r["pub_year"]}'
            labels[r["study"]] = base
            seen[base].append(r["study"])
    for base, keys in seen.items():
        if len(keys) > 1:
            for j, k in enumerate(keys):
                labels[k] = f"{base}{'abcdefgh'[j]}"
    for r in rows:
        r["label"] = labels[r["study"]]
    return rows


def load_points(rows):
    by_ro = {r["rid"]: r for r in rows if r["cc"] == "ro"}
    by_tag = {r.get("row_tag"): r for r in rows if r.get("row_tag")}
    by_doi = defaultdict(list)
    for r in rows:
        if r.get("doi"):
            by_doi[r["doi"].lower()].append(r)
    pts, unlinked = [], 0
    for code, cname in COUNTRIES:
        for i, line in enumerate(open(HERE / "points" / f"{code}.jsonl", encoding="utf-8")):
            if not line.strip():
                continue
            p = json.loads(line)
            p["cc"], p["country_name"] = code, cname
            row = by_ro.get(p.get("row_id")) or by_tag.get(p.get("row_id"))
            if row is None:
                c = by_doi.get(str(p.get("source_key", "")).lower())
                row = c[0] if c else None
            if row is None and p.get("source_key"):
                row = next((r for r in rows if p["source_key"] in str(r.get("url", ""))), None)
            if row is None:
                unlinked += 1
                p["study"], p["label"], p["row_zone"], p["rid"] = str(p.get("source_key", "")), str(p.get("source_key", "")), "", ""
            else:
                p["study"], p["label"], p["row_zone"], p["rid"] = row["study"], row["label"], row.get("zone", ""), row["rid"]
            p["crop"] = norm_crop({"crop": p["crop"]})[0]
            w = str(p.get("water", "")).lower()
            p["water_n"] = "зрошення" if "зрош" in w else ("богара" if "богар" in w else "н/д")
            pts.append(p)
    return pts, unlinked


def prepare_rows(rows):
    for r in rows:
        r["crop_n"], r["crop_detail_n"], r["crop_note"] = norm_crop(r)
        r["model_primary"], r["model_all"] = norm_model(r.get("model_type", ""))
        r["verif"] = r.get("verification", "")
        r["zone_b"] = fc.zone_base(r.get("zone"))
        r["y0"], r["yN"] = num(r.get("y0_t_ha")), num(r.get("yN_t_ha"))
        r["nl"], r["nh"] = num(r.get("n_low")), num(r.get("n_high"))
        r["ae"], r["nmax"] = num(r.get("ae_value")), num(r.get("nmax_value"))
        m = re.search(r">=?\s*(\d+)", str(r.get("nmax_value") or ""))
        r["nmax_lb"] = float(m.group(1)) if m and r["nmax"] is None else None
        r["ae_kind"] = ae_class(r)
        eq = str(r.get("model_equation") or "").strip()
        r["has_eq"] = bool(eq) and not eq.lower().startswith("н/д")
        check_ae(r)
    return rows


NOCHECK = "не перевірено (немає y0, yN або інтервалу N)"


def check_ae(r):
    """Перерахунок AE і перевірка інваріантів. Нічого не виправляє, лише позначає."""
    flags = []
    y0, yN, nl, nh, ae = r["y0"], r["yN"], r["nl"], r["nh"], r["ae"]
    r["ae_calc"], r["ae_diff"] = None, None
    if r["ae_kind"] == "sim":
        flags.append("симуляція: AE не з польового досліду")
    if ae is not None and not (-20 <= ae <= 80):
        flags.append(f"AE {ae:g} кг/кг поза очікуваним діапазоном (-20…80)")
    for nm, v in (("y0", y0), ("yN", yN)):
        if v is not None and not (0.2 <= v <= 25):
            flags.append(f"{nm}={v:g}: перевірити одиниці (очікується т/га)")
    if nh is not None and nh > 400:
        flags.append(f"n_high={nh:g} > 400 кг/га: перевірити одиниці")
    r["check_flags"] = "; ".join(flags)
    if None in (y0, yN, nl, nh):
        r["check"] = "увага" if flags else NOCHECK
        return
    dn = nh - nl
    if dn <= 0:
        flags.append("n_high ≤ n_low")
        r["check"], r["check_flags"] = "розбіжність", "; ".join(flags)
        return
    calc = (yN - y0) * 1000.0 / dn
    r["ae_calc"] = calc
    if yN < y0:
        flags.append("yN < y0: прибавка від'ємна")
    if ae is None:
        flags.append("AE у рядку порожній; перераховане значення довідкове")
        r["check"] = "увага"
    else:
        r["ae_diff"] = ae - calc
        tol = max(0.5, 0.03 * abs(ae), 20.0 / dn)
        if abs(ae - calc) > tol:
            flags.append(f"AE рядка {ae:g} ≠ (yN−y0)·1000/ΔN = {calc:.1f}")
            r["check"] = "розбіжність"
        else:
            r["check"] = "увага" if flags else "ок"
    r["check_flags"] = "; ".join(flags)


# --- криві ------------------------------------------------------------------------------------


# межі правдоподібності врожаю: ті самі, що в fit_curves.py (пшениця до 11 т/га), щоб криві були порівнянні з Україною.
# Точки вище межі не входять у криві, а перелічені в розд. 8 як виняток.
YMAX = fc.YMAX


def clean_points(pts):
    ok, bad = [], []
    for p in pts:
        n, y = num(p.get("n_kg_ha")), num(p.get("yield_t_ha"))
        fm = fc.fam(p["crop"])
        if n is None or y is None:
            bad.append((p, "немає числа"))
            continue
        if n < 0 or n > 400 or y <= 0 or (fm and y > YMAX[fm]):
            bad.append((p, f"поза межами (N ≤ 400, врожай ≤ YMAX): N={n:g}, Y={y:g}"))
            continue
        p["n"], p["y"] = n, y
        p["zone_b"] = fc.zone_base(p.get("zone") or p.get("row_zone"))
        p["water_fc"] = "зрошення" if p["water_n"] == "зрошення" else "богара"
        p["group"] = fc.group_of(p)
        ok.append(p)
    seen, out = set(), []
    for p in ok:  # дублікати точок, як у fit_curves
        k = (p["trial_id"], p["n"], round(p["y"], 3))
        if k not in seen:
            seen.add(k)
            out.append(p)
    return out, bad


def trial_ae_string(n, y):
    return "; ".join(f"{a:g}-{b:g}: {(yb - ya) * 1000.0 / (b - a):.1f}" for a, b, ya, yb in zip(n[:-1], n[1:], y[:-1], y[1:]))


def nmax_status(why):
    if not why:
        return "в межах доз"
    if why.startswith("!"):
        return "на межі доз"
    if "екстраполяція" in why:
        return "за межами доз"
    if "немає спаду" in why:
        return "немає максимуму"
    if "N ≤ 0" in why or "не підвищив" in why:
        return "N не підвищив врожай"
    return why


STATIONS = [  # (regex по site + trial_id, ключ станції); перше збігання виграє
    (r"Turda|Тurda", "Turda"), (r"Secuieni", "Secuieni"), (r"Lovrin", "Lovrin"), (r"Caracal", "Caracal"),
    (r"[SȘŞ]imnic|Simnic", "Șimnic (Craiova)"), (r"Fundulea", "Fundulea"), (r"Albota", "Albota"),
    (r"Perieni", "Perieni"), (r"Moara Domne", "Moara Domnească"), (r"Timi[sșş]oara", "Timișoara"),
    (r"D[ăa]buleni", "Dăbuleni"), (r"Bivolari", "Bivolari"), (r"Nojorid", "Nojorid"),
    (r"Valea Ulmului", "Valea Ulmului"), (r"Oltenița|Olteni", "Oltenița"),
    (r"Божурище|Bozhurishte", "Божурище"), (r"Стара Загора|Trakia", "Стара Загора"), (r"Садово", "Садово"),
    (r"Карнобат|Karnobat", "Карнобат"), (r"Чирпан", "Чирпан"), (r"Пазарджик", "Пазарджик"),
    (r"Варна", "Варна"), (r"Генерал-Тошево|Добруджан", "Генерал-Тошево"),
    (r"Аграрний університет Пловдив", "Пловдив (АУ)"), (r"Трастеник", "Трастеник"), (r"Ніколаєво", "Ніколаєво"),
    (r"Секирово", "Секирово"), (r"Горни Дабник|G\.Dubnik", "Горни Дабник"), (r"Bejanovo", "Bejanovo"),
    (r"G\.Lozen", "G.Lozen"), (r"Kovachitsa", "Kovachitsa"), (r"Sl\.Pole", "Sl.Pole"),
    (r"Sredets", "Sredets"), (r"Sudievo", "Sudievo"), (r"Tsalapitsa", "Tsalapitsa"),
    (r"Woestyne", "La Woestyne"), (r"Auzeville|Cetiom", "Auzeville (Тулуза)"), (r"Lieury", "Lieury"),
    (r"Pas-de-Calais|Houvin|Savy", "Pas-de-Calais"),
]
# довготривалі досліди, які описано в кількох статтях: DOI (нижній регістр) -> (ключ станції, серія)
SERIES_DOI = {
    "10.3390/nitrogen7010021": "Turda N×P озима пшениця", "10.17930/agl202414": "Turda N×P озима пшениця",
    "10.58509/cct8p472": "Turda N×P озима пшениця", "10.58509/zvhrkj91": "Turda N×P озима пшениця",
    "10.3390/nitrogen7010012": "Turda N×P озима пшениця",
    "10.17930/agl2022228": "Turda N×P кукурудза", "10.59665/rar4311": "Turda N×P кукурудза",
    "10.3390/land11101731": "Turda N×P кукурудза", "10.3390/land12112046": "Turda N×P кукурудза",
    "10.58509/ytnpjd75": "Turda N×P соя",
    "10.3390/app162211183": "Lovrin N×P", "10.59665/rar4032": "Lovrin N×P", "10.58509/8a0wfj47": "Lovrin N×P",
    "10.3390/nitrogen7030097": "Secuieni N×P", "10.58509/61t1c012": "Secuieni N×P",
}


def station_of(site, tid=""):
    t = f"{site} {tid}"
    for pat, name in STATIONS:
        if re.search(pat, t):
            return name
    return re.sub(r"\s+", " ", str(site))[:30] or "н/д"


def harvest_span(year, tid):
    """(перший, останній рік врожаю, багаторічне?). «2022-23» і «2017/18» = сезон, врожай 2023 і 2018.
    Беремо поле year; якщо воно порожнє, роки з trial_id (без року публікації на початку)."""
    t = str(year) if str(year).strip() else re.sub(r"^[^_]*\d{4}_", "", tid)
    ys, rng = [], False
    for m in re.finditer(r"(?<!\d)(\d{4})\s*[/–-]\s*(\d{4}|\d{2})(?!\d)", t):
        a, b = int(m.group(1)), m.group(2)
        if len(b) == 2:
            ys.append(a + 1)
        else:
            ys += [a, int(b)]
            rng = rng or int(b) > a
    if not ys:
        ys = [int(x) for x in re.findall(r"(?<!\d)((?:19|20)\d{2})(?!\d)", t)]
        rng = len(set(ys)) > 1
    if not ys:
        return None, None, "mean" in tid.lower()
    return min(ys), max(ys), rng


def series_key(doi, station, crop):
    s = SERIES_DOI.get((doi or "").lower())
    return s or None


def assign_independence(trow, meta):
    """Додає до кожного досліду: станцію, серію, роки врожаю, ключ дослідо-року (cluster) і ознаку повтору
    між статтями (dup_of). Правила в Методиці (п. 10)."""
    for tid, r in trow.items():
        m = meta[tid]
        st = station_of(m.get("site", ""), tid)
        doi = str(m.get("source_key", ""))
        a, b, multi = harvest_span(m.get("year", ""), tid)
        ser = series_key(doi, st, m["crop"]) or (f"{st} (ISSAPP, Gerasimova)" if st == "Божурище" else f"{st}|{doi}")
        many = bool(multi) or (r["aggregate"] and (a is None or a != b))  # «Pmean_2021» = середнє по P за один рік, не багаторічне
        r.update(station=st, series=ser, y1=a, y2=b, multi=many, doi=doi, dup_of="", cluster="")
    # 1. міжстатейні повтори в межах серії: на кожний рік лишаємо статтю з найбільшою кількістю точок
    grp = defaultdict(lambda: defaultdict(list))
    for tid, r in trow.items():
        if not r["multi"] and r["y1"] is not None:
            grp[(r["series"], r["crop"], r["y1"])][r["study"]].append(tid)
    for key, bys in grp.items():
        if len(bys) < 2:
            continue
        npts = {s: sum(trow[t]["n_doses"] for t in ids) for s, ids in bys.items()}
        keep = sorted(bys, key=lambda s: (-npts[s], s))[0]
        for s, ids in bys.items():
            if s != keep:
                for t in ids:
                    trow[t]["dup_of"] = f"повтор року {key[2]} у серії «{key[0]}»: взято {trow[keep and bys[keep][0]]['label']}"
    # 2. багаторічні середні, якщо в тій самій серії є окремі роки з цього діапазону
    per_year = defaultdict(set)
    for tid, r in trow.items():
        if not r["multi"] and r["y1"] is not None and not r["dup_of"]:
            per_year[(r["series"], r["crop"])].add(r["y1"])
    for tid, r in trow.items():
        if r["multi"] and r["y1"] is not None and r["y2"] is not None:
            yrs = per_year.get((r["series"], r["crop"]), set())
            if any(r["y1"] <= y <= r["y2"] for y in yrs):
                r["dup_of"] = r["dup_of"] or f"середнє за {r['y1']}-{r['y2']}, окремі роки серії «{r['series']}» уже є"
    for tid, r in trow.items():
        yr = f"{r['y1']}" if (r["y1"] and not r["multi"]) else (f"{r['y1']}-{r['y2']}" if r["y1"] else "н/д")
        r["cluster"] = f"{r['series']}|{r['crop']}|{yr}"


def build_trials(pts):
    trials = fc.by_trial(pts)
    meta = {tid: t["pts"][0] for tid, t in trials.items()}
    agg = {tid: is_aggregate(tid, meta[tid].get("year", "")) for tid in trials}
    nonagg = {(meta[t].get("source_key"), meta[t]["crop"], meta[t].get("site")) for t in trials if not agg[t]}
    out = {}
    for tid, t in trials.items():
        m = meta[tid]
        n, y = t["n"], t["y"]
        row = {"trial_id": tid, "cc": m["cc"], "country": m["country_name"], "study": m["study"], "label": m["label"],
               "crop": m["crop"], "zone": m["zone_b"], "water": m["water_fc"], "soil": m.get("soil_type", ""),
               "precursor": m.get("precursor", ""), "year": m.get("year", ""), "pk": m.get("pk_background", ""),
               "n_doses": len(n), "doses": ", ".join(f"{v:g}" for v in n), "yields": ", ".join(f"{v:.2f}" for v in y),
               "y0": float(y[list(n).index(0)]) if 0 in n else None, "max_dose": float(n.max()),
               "sim": is_sim(tid, t["pts"]), "fig": any(p.get("from_figure") for p in t["pts"]),
               "dm": m.get("basis") == "DM", "aggregate": agg[tid], "anchor": m.get("anchor", ""),
               "ae_intervals": trial_ae_string(n, y), "b0": None, "b1": None, "b2": None, "r2": None,
               "nmax": None, "ymax": None, "nmax_status": "", "fit_note": ""}
        row["agg_dup"] = bool(agg[tid] and (m.get("source_key"), m["crop"], m.get("site")) in nonagg)
        if len(n) >= 3:
            (b0, b1, c), r2 = fc.fit_trial(n, y)
            nm, why = fc.classify(b0, b1, c, n.max())
            row.update(b0=b0, b1=b1, b2=-c, r2=r2, nmax_status=nmax_status(why), fit_note=why.lstrip("!"))
            if nm is not None and (not why or why.startswith("!")):
                row["nmax"] = nm
                row["ymax"] = b0 + b1 * nm + c * nm ** 2
            if len(n) == 3:
                row["fit_note"] = ("3 дози: парабола точна, R² не інформативний. " + row["fit_note"]).strip()
        else:
            row["fit_note"] = "менше 3 доз: крива не будується"
        out[tid] = row
    assign_independence(out, meta)
    for tid, row in out.items():
        # N змінюється разом з P/K у межах досліду (немає чистого ефекту N): з кривих N виключаємо
        notes = " ".join(str(p.get("note") or "") + " " + str(p.get("n_form_timing") or "") for p in trials[tid]["pts"])
        row["np_cov"] = bool(re.search(r"N і P змінюються разом|N не відокремлено|N разом з P", notes))
        row["excluded"] = ("симуляція" if row["sim"] else "з графіка" if row["fig"] else "суха речовина" if row["dm"]
                           else "N змінюється разом з P/K" if row["np_cov"]
                           else "агрегат за роками, окремі роки є" if row["agg_dup"] else
                           "повтор між статтями" if row["dup_of"] else "")
    return trials, meta, out


def wfit(sub, w):
    """Within-оцінка спільних (b1, c) з вагами досліду (вага 1/кількість дослідів у дослідо-році)."""
    X, Y = [], []
    for i, t in sub.items():
        sw = np.sqrt(w[i])
        X.append(np.column_stack([t["n"] - t["n"].mean(), t["n"] ** 2 - (t["n"] ** 2).mean()]) * sw)
        Y.append((t["y"] - t["y"].mean()) * sw)
    return np.linalg.lstsq(np.vstack(X), np.concatenate(Y), rcond=None)[0], X, Y


def plateau_range(b0, b1, c, share=0.98):
    """Інтервал N, де врожай параболи ≥ share від максимуму (None, якщо максимуму немає)."""
    if c >= 0 or b1 <= 0:
        return None
    nm = -b1 / (2 * c)
    ymax = b0 + b1 * nm + c * nm ** 2
    disc = b1 ** 2 - 4 * c * (b0 - share * ymax)
    if disc < 0:
        return None
    r1, r2 = (-b1 + np.sqrt(disc)) / (2 * c), (-b1 - np.sqrt(disc)) / (2 * c)
    lo, hi = sorted((r1, r2))
    return max(0.0, lo), hi


FLAT_WIDTH = 60.0  # кг N/га: ширина інтервалу ≥98% максимуму, з якої плато вважаємо пласким


def pooled_fit(ids, trials, meta, trow, boot=True, weighted=True):
    sub, cl = {}, {}
    for tid in ids:
        n, y = trials[tid]["n"], trials[tid]["y"]
        pk_cut = meta[tid].get("pk_background") == "змінюється"
        if pk_cut:
            k = n > 0
            n, y = n[k], y[k]
        if len(n) >= 2:
            sub[tid] = {"n": n, "y": y, "pk_cut": pk_cut}
            cl[tid] = trow[tid]["cluster"]
    doses = {float(v) for t in sub.values() for v in t["n"]}
    if not sub or len(doses) < 3:
        return None
    csize = Counter(cl.values())
    w = {i: (1.0 / csize[cl[i]] if weighted else 1.0) for i in sub}
    (b1, c), X, Y = wfit(sub, w)
    off = {i: float(t["y"].mean() - b1 * t["n"].mean() - c * (t["n"] ** 2).mean()) for i, t in sub.items()}
    ss_w = sum(float(((t["y"] - t["y"].mean()) ** 2).sum()) for t in sub.values())
    ss_r = sum(float(((t["y"] - (off[i] + b1 * t["n"] + c * t["n"] ** 2)) ** 2).sum()) for i, t in sub.items())
    r2w = 1 - ss_r / ss_w if ss_w > 0 else float("nan")
    top = max(float(t["n"].max()) for t in sub.values())
    nm, why = fc.classify(0, b1, c, top)
    ok = nm is not None and (not why or why.startswith("!"))
    tops = [float(t["n"].max()) for t in sub.values()]
    res = {"sub": sub, "b1": float(b1), "c": float(c), "b2": -float(c), "r2w": r2w, "off": off, "top": top,
           "nmax": nm if ok else None, "why": why.lstrip("!"), "status": nmax_status(why),
           "n_trials": len(sub), "n3": sum(len(t["n"]) >= 3 for t in sub.values()),
           "n_pts": sum(len(t["n"]) for t in sub.values()), "n_doses": len(doses),
           "n_src": len({meta[i].get("source_key") for i in sub}), "n_clusters": len(csize), "n_stations": len({trow[i]["station"] for i in sub}),
           "ci": None, "valid_frac": None, "nopk": sum(t["pk_cut"] for t in sub.values()), "median_top": med(tops)}
    res["nstar"] = res["nmax"] or top
    res["ae_curve"] = 1000.0 * (b1 - res["b2"] * res["nstar"])
    ctrl = [float(t["y"][list(t["n"]).index(0)]) for t in sub.values() if 0 in t["n"]]
    res["y0_med"], res["n_ctrl"] = med(ctrl), len(ctrl)
    # --- Nmax окремих дослідів і покриття доз ---
    t3 = [i for i in sub if len(trials[i]["n"]) >= 3 and trow[i]["b1"] is not None]
    pernm = [trow[i]["nmax"] for i in t3 if trow[i]["nmax"] is not None]
    res["pt_n3"] = len(t3)
    res["pt_nmax"] = pernm
    res["pt_med"] = med(pernm)
    res["pt_q"] = (float(np.percentile(pernm, 25)), float(np.percentile(pernm, 75))) if len(pernm) >= 4 else None
    res["pt_noext"] = sum(1 for i in t3 if trow[i]["nmax"] is None)  # екстраполяція, немає максимуму, N ≤ 0
    if res["nmax"]:
        res["share_below"] = sum(1 for v in tops if v < res["nmax"] - 1e-9) / len(tops)
        b0m = med(list(off.values()))
        res["plateau98"] = plateau_range(b0m, b1, c)
        ymx = b0m + b1 * res["nmax"] + c * res["nmax"] ** 2
        res["ymax_curve"] = ymx
        pr = res["plateau98"]
        res["flat"] = bool(pr and (pr[1] - pr[0]) >= FLAT_WIDTH)
        res["below_major"] = res["share_below"] >= 0.5
    else:
        res["share_below"], res["plateau98"], res["flat"], res["below_major"], res["ymax_curve"] = None, None, False, False, None
    if boot and len(sub) >= 3 and len(csize) >= 3:
        cls = list(csize)
        byc = defaultdict(list)
        for k, i in enumerate(sub):
            byc[cl[i]].append(k)
        Xc = {c_: np.vstack([X[k] for k in ks]) for c_, ks in byc.items()}
        Yc = {c_: np.concatenate([Y[k] for k in ks]) for c_, ks in byc.items()}
        cf = np.linalg.lstsq(np.vstack([Xc[c_] for c_ in cls]), np.concatenate([Yc[c_] for c_ in cls]), rcond=None)[0]
        assert abs(cf[0] - b1) < 1e-6 * max(1.0, abs(b1)) + 1e-9, "кластерна оцінка не збігається з wfit"
        rng = np.random.default_rng(SEED)
        vals = []
        for _ in range(BOOT_REPS):
            idx = rng.integers(0, len(cls), len(cls))
            bb = np.linalg.lstsq(np.vstack([Xc[cls[i]] for i in idx]), np.concatenate([Yc[cls[i]] for i in idx]), rcond=None)[0]
            nmv = -bb[0] / (2 * bb[1]) if bb[1] < 0 else float("nan")
            vals.append(nmv if nmv > 0 else float("nan"))
        v = np.array(vals)
        vv = v[~np.isnan(v)]
        res["valid_frac"] = len(vv) / len(v)
        if len(vv) >= 20 and res["valid_frac"] >= 0.8:
            res["ci"] = (float(np.percentile(vv, 5)), float(np.percentile(vv, 95)))
    return res


def qualifiers(v):
    """Короткі застереження до зведеного Nmax: покриття доз і пласке плато."""
    if not v or not v["nmax"]:
        return []
    q = []
    if v["below_major"]:
        q.append(f"{100 * v['share_below']:.0f}% дослідів закінчується нижче Nmax (медіана верхньої дози {v['median_top']:.0f})")
    if v["flat"]:
        q.append(f"плато пласке: ≥98% максимуму врожаю при N {v['plateau98'][0]:.0f}–{v['plateau98'][1]:.0f}")
    return q


def reliability(v):
    if not v or not v["nmax"]:
        return "максимуму немає"
    if v["status"] != "в межах доз":
        return "орієнтир"
    if v["below_major"] or v["flat"]:
        return "орієнтир"
    return "підтверджено покриттям доз"


def run_fits(pts):
    trials, meta, trow = build_trials(pts)
    cellsA, cellsB, cellsAll = defaultdict(list), defaultdict(list), defaultdict(list)
    for t, r in trow.items():
        m = meta[t]
        if not r["excluded"]:
            cellsA[(m["country_name"], m["crop"], m["water_fc"])].append(t)
            cellsB[(m["country_name"], m["crop"], m["zone_b"], m["water_fc"])].append(t)
        if not (r["sim"] or r["fig"] or r["dm"] or r["agg_dup"]):  # правила першої версії: без об'єднання повторів між статтями
            cellsAll[(m["country_name"], m["crop"], m["water_fc"])].append(t)
    pooled_a, pooled_b = {}, {}
    for k, ids in sorted(cellsA.items()):
        r = pooled_fit(ids, trials, meta, trow)
        if r:
            pooled_a[k] = r
            alt = pooled_fit(cellsAll[k], trials, meta, trow, boot=False, weighted=False)
            r["nmax_legacy"], r["n_legacy"] = (alt["nmax"], alt["n_trials"]) if alt else (None, None)
    for k, ids in sorted(cellsB.items()):
        r = pooled_fit(ids, trials, meta, trow, boot=False)
        if r:
            pooled_b[k] = r
    return trials, meta, trow, pooled_a, pooled_b


def ukraine():
    """Україна рахується заново лише з точок country == «Україна» (02_curves/points_a*.jsonl) тим самим методом.
    Аркуш «Зведені криві» в 02_curves/nitrogen_curves.xlsx містить і зарубіжні аналоги (зокрема румунські)."""
    pts, _ = fc.load()
    pts = [p for p in pts if p.get("country") == "Україна" and p.get("basis") != "DM"]
    trials = fc.by_trial(pts)
    meta = {tid: t["pts"][0] for tid, t in trials.items()}
    cells = defaultdict(list)
    for tid in trials:
        cells[(meta[tid]["crop"], meta[tid]["zone_b"], meta[tid]["water"])].append(tid)
    out = {}
    for k, ids in cells.items():
        sub = {}
        for i in ids:
            n, y = trials[i]["n"], trials[i]["y"]
            if meta[i].get("pk_background") == "змінюється":
                n, y = n[n > 0], y[n > 0]
            if len(n) >= 2:
                sub[i] = {"n": n, "y": y}
        doses = {float(v) for t in sub.values() for v in t["n"]}
        if not sub or len(doses) < 3:
            continue
        (b1, c), _, _ = wfit(sub, {i: 1.0 for i in sub})
        top = max(float(t["n"].max()) for t in sub.values())
        nm, why = fc.classify(0, b1, c, top)
        ok = nm is not None and (not why or why.startswith("!"))
        b0 = med([float(t["y"].mean() - b1 * t["n"].mean() - c * (t["n"] ** 2).mean()) for t in sub.values()])  # лише для графіка
        out[k] = {"b0": b0, "b1": float(b1), "b2": -float(c), "nmax": nm if ok else None, "top": top, "n_trials": len(sub),
                  "n3": sum(len(t["n"]) >= 3 for t in sub.values()), "n_src": len({meta[i].get("source_key") for i in sub}),
                  "n_pts": sum(len(t["n"]) for t in sub.values()), "note": why.lstrip("!"),
                  "ae_curve": 1000.0 * (b1 - (-float(c)) * ((nm if ok else None) or top))}
    return out



# --- статистика по факторах і джерелах ---------------------------------------------------------


def study_agg(rows):
    studies = {}
    for r in rows:
        s = studies.setdefault(r["study"], {"study": r["study"], "label": r["label"], "cc": r["cc"],
                                            "country": r["country_name"], "rows": [], "doi": r.get("doi", ""),
                                            "url": r.get("url", "")})
        s["rows"].append(r)
    for s in studies.values():
        s["factors"] = {k: max(int(r["factors"].get(k, 0) or 0) for r in s["rows"]) for k in FKEYS}
        s["crops"] = sorted({r["crop_n"] for r in s["rows"]})
        s["full"] = any(r["verif"] == "full_text" for r in s["rows"])
        s["authors"], s["year"], s["title"] = s["rows"][0]["authors"], s["rows"][0]["pub_year"], s["rows"][0]["source_title"]
    return studies


def effects_table(rows):
    """Довга таблиця ефектів. Однакові записи (фактор, спосіб, напрям, величина, сторінка) одного дослідження
    рахуються один раз: у статті з кількома рядками (культурами) автори копіювали одні й ті самі ефекти."""
    out, seen, dropped = [], set(), 0
    for r in rows:
        for e in r["factor_effects"]:
            raw = str(e.get("factor", ""))
            code, matched = map_effect_factor(raw)
            how = e.get("how", "")
            key = (r["study"], raw, how, str(e.get("direction", "")), str(e.get("magnitude", "")), str(e.get("page", "")))
            if key in seen:
                dropped += 1
                continue
            seen.add(key)
            mat = int(r["factors"].get(code, 0) or 0) if code in r["factors"] else None
            cons = ""
            if mat is not None:
                if how in ("experiment", "model") and mat < 2:
                    cons = f"ефект «{how}», у матриці код {mat}"
                elif how == "mentioned" and mat == 0:
                    cons = "ефект «mentioned», у матриці код 0"
            out.append({"rid": r["rid"], "cc": r["cc"], "country": r["country_name"], "study": r["study"],
                        "label": r["label"], "doi": r.get("doi", ""), "url": r.get("url", ""), "crop": r["crop_n"],
                        "code": code, "name": FNAME.get(code, code), "orig": raw, "how": how,
                        "direction": str(e.get("direction", "")), "magnitude": str(e.get("magnitude", "")),
                        "page": str(e.get("page", "")), "matrix": mat, "cons": cons, "mapped": matched})
    effects_table.dropped = dropped
    return out


# --- єдине кодування факторів ------------------------------------------------------------------
EMPTY = ("", "н/д", "none", "null")
TXT = {
    "texture": r"глин|суглин|пісч|супіщ|піщан|пилув|loam|clay|sand|silt|textur|гранулометр",
    "ph": r"\bpH\b|рН",
    "climate_zone": r"клімат|climate|континентальн|морськ|Köppen",
    "precipitation": r"опад|precip|rainfall|\d\s*мм|\d\s*mm",
    "temperature": r"°\s*[CС]|температур|temperature|сума T",
    "irrigation_water": r"(?<!не)зрошен|irrigat|(?<!не)поливн|посух|drought|water deficit|water stress|вологозабезпеч|доступн\w* волог|вологість ґрунту|soil water|soil moisture",
    "som_humus": r"гумус|humus|\bSOC\b|organic matter|органічн",
}


def recode_factors(rows, pts):
    """Одне правило для всіх країн: 1 = фактор описано або названо як такий, що впливає (поле рядка, текст,
    запис ефекту «mentioned»); 2 = фактор варіювався в схемі досліду або входить у модель (запис ефекту
    «experiment»/«model», кілька років, ґрунтів чи попередників у точках, обидва водні режими).
    Коди тільки піднімаються до рівня доказу, окрім irrigation_water = 1 без жодних ознак (тоді 0).
    Повертає список змін."""
    byrow = defaultdict(list)
    for p in pts:
        byrow[p.get("rid")].append(p)
    changes = []
    for r in rows:
        f = r["factors"]
        old = {k: int(f.get(k, 0) or 0) for k in FKEYS}
        new = dict(old)
        why = {}

        def up(k, v, reason):
            if v > new[k]:
                new[k] = v
                why[k] = reason
        for e in r["factor_effects"]:
            code, _ = map_effect_factor(str(e.get("factor", "")))
            if code in new:
                if e.get("how") in ("experiment", "model"):
                    up(code, 2, f"запис ефекту «{e['how']}»")
                elif e.get("how") == "mentioned":
                    up(code, 1, "запис ефекту «mentioned»")
        text = " ".join(str(r.get(k, "")) for k in ("soil_type", "soil_n_background", "zone_analog_ua", "site", "description",
                                                    "notes", "anomaly_note", "humus_pct"))
        soil_txt = " ".join(str(r.get(k, "")) for k in ("soil_type", "soil_n_background", "zone_analog_ua", "humus_pct", "notes"))
        if str(r.get("soil_type", "")).strip().lower() not in EMPTY:
            up("soil_type", 1, "ґрунт описано в полі soil_type")
        if str(r.get("humus_pct", "")).strip().lower() not in EMPTY:
            up("som_humus", 1, "вказано гумус")
        for k, pat in TXT.items():
            src = soil_txt if k in ("texture", "ph", "som_humus") else text
            if re.search(pat, src, re.I) and (k != "irrigation_water" or True):
                up(k, 1, "фактор описано в тексті рядка")
        wr = re.sub(r"не вказано зрошення|зрошення не (?:вказано|згадано)|не згадано зрошення|де потрібно[^)]*", "", str(r.get("water_regime", "")).lower())
        if re.search(r"зрош|irrig", wr):
            up("irrigation_water", 1, "водний режим: зрошення")
        if str(r.get("precursor", "")).strip().lower() not in EMPTY:
            up("precursor", 1, "попередник указано")
        ps = byrow.get(r["rid"], [])
        if len({str(p.get("year")) for p in ps}) >= 2:
            up("year_weather", 2, "у точках кілька років")
        if len({p.get("site") for p in ps}) >= 2 and len({str(p.get("soil_type")) for p in ps}) >= 2:
            up("soil_type", 2, "у точках кілька ґрунтів")
        if len({str(p.get("precursor")) for p in ps}) >= 2:
            up("precursor", 2, "у точках кілька попередників")
        if len({p.get("water_n") for p in ps} - {"н/д"}) >= 2:
            up("irrigation_water", 2, "у точках обидва водні режими")
        if any(p.get("pk_background") == "змінюється" for p in ps):
            up("p_k", 2, "P/K змінюється в точках")
        if old["irrigation_water"] == 1 and not re.search(TXT["irrigation_water"], text, re.I) \
                and not any(map_effect_factor(str(e.get("factor", "")))[0] == "irrigation_water" for e in r["factor_effects"]):
            new["irrigation_water"] = 0
            why["irrigation_water"] = "код 1 без ознак у тексті і ефектах"
        r["factors_orig"] = old
        r["factors"] = dict(f, **new)
        for k in FKEYS:
            if new[k] != old[k]:
                changes.append({"rid": r["rid"], "country": r["country_name"], "label": r["label"], "crop": r["crop_n"],
                                "factor": k, "old": old[k], "new": new[k], "reason": why.get(k, "")})
    return changes


def load_access():
    """Таблиця доступу до джерел (access_table.tsv): причина відмови за категоріями, дата перевірки, статус."""
    out = []
    with open(HERE / "access_table.tsv", encoding="utf-8") as f:
        head = f.readline().rstrip("\n").split("\t")
        for line in f:
            if line.strip():
                out.append(dict(zip(head, line.rstrip("\n").split("\t"))))
    return out


# --- таблиця «Огляд» ---------------------------------------------------------------------------


def range_cols(vals):
    return (rnd(med(vals), 1), rnd(min(vals), 1) if vals else None, rnd(max(vals), 1) if vals else None, len(vals))


def ae_pool(g):
    return [r["ae"] for r in g if r["ae"] is not None and r["ae_kind"] == "pure" and r["nl"] == 0
            and r["check"] != "розбіжність" and 0 < r["ae"] <= 80]


def nmax_pool(g):
    return [r["nmax"] for r in g if r["nmax"] is not None and r["nmax"] > 0 and r["ae_kind"] != "sim"]


def best_pooled(pooled_a, cn, crop):
    pa = [(k, v) for k, v in pooled_a.items() if k[0] == cn and k[1] == crop]
    pa.sort(key=lambda kv: (kv[0][2] != "богара", -kv[1]["n_trials"]))
    return pa[0] if pa else (None, None)


def qstr(vals, d=0):
    """Медіана (Q1–Q3), n; при n < 3 медіану не виводимо, а перелічуємо значення."""
    if not vals:
        return "н/д"
    if len(vals) < 3:
        return f"n={len(vals)}: " + "; ".join(f"{v:.{d}f}" for v in sorted(vals)) + " (медіану не рахуємо)"
    q = np.percentile(vals, [25, 75])
    return f"{med(vals):.{d}f} ({q[0]:.{d}f}–{q[1]:.{d}f}), n={len(vals)}"


def ae_str(vals):
    if not vals:
        return "н/д"
    if len(vals) < 3:
        return f"n={len(vals)}: " + "; ".join(f"{v:.1f}" for v in sorted(vals)) + " (медіану не рахуємо)"
    return f"{med(vals):.1f} ({min(vals):.1f}–{max(vals):.1f}), n={len(vals)}"


def crop_trials(trow, cn, crop):
    return [t for t in trow.values() if t["country"] == cn and t["crop"] == crop]


def overview(rows, pts, trow, pooled_a):
    out = []
    by = defaultdict(list)
    for r in rows:
        by[(r["country_name"], r["crop_n"])].append(r)
    npts = Counter((p["country_name"], p["crop"]) for p in pts)
    for cn in CNAMES:
        crops = CROPS + sorted({c for (c0, c) in by if c0 == cn and c not in CROPS})
        for crop in crops:
            g = by.get((cn, crop), [])
            row = {"Країна": cn, "Культура": crop, "Пріоритетна": "так" if crop in PRIORITY else ""}
            if not g:
                row["Примітка"] = "не знайдено"
                out.append(row)
                continue
            tr = crop_trials(trow, cn, crop)
            tn = [t["nmax"] for t in tr if t["nmax"] is not None and not t["excluded"]]
            tn4 = [t["nmax"] for t in tr if t["nmax"] is not None and not t["excluded"] and t["n_doses"] >= 4]
            full = sum(r["verif"] == "full_text" for r in g)
            row.update({"Досліджень (джерел)": len({r["study"] for r in g}), "Рядків": len(g),
                        "Рядків з повним текстом": full, "Частка повного тексту, %": round(100.0 * full / len(g)),
                        "Точок": npts[(cn, crop)], "Дослідів (trial_id) усього": len(tr),
                        "з них ≥3 доз": sum(t["n_doses"] >= 3 for t in tr)})
            for lab, vals in (("AE від 0, кг/кг", ae_pool(g)), ("Nmax авторів, кг/га", nmax_pool(g)),
                              ("Nmax дослідів (наша квадр.), кг/га", tn)):
                a = range_cols(vals)
                if len(vals) < 3 and lab.startswith("AE"):
                    a = (None, a[1], a[2], a[3])  # при n < 3 медіану не виводимо
                row.update({f"{lab}: медіана": a[0], f"{lab}: мін": a[1], f"{lab}: макс": a[2], f"{lab}: n": a[3]})
            row["Nmax дослідів з ≥4 доз: медіана"] = rnd(med(tn4), 1)
            row["Nmax дослідів з ≥4 доз: n"] = len(tn4)
            k, v = best_pooled(pooled_a, cn, crop)
            if v:
                row.update({"Наш зведений Nmax, кг/га": rnd(v["nmax"], 0),
                            "Інтервал 5–95% (bootstrap)": f'{v["ci"][0]:.0f}–{v["ci"][1]:.0f}' if (v["ci"] and v["nmax"]) else "н/д",
                            "Статус зведеного Nmax": v["status"], "Надійність зведеного Nmax": reliability(v),
                            "Макс. випробувана доза": rnd(v["top"], 0),
                            "Медіана верхньої дози дослідів": rnd(v["median_top"], 0),
                            "Частка дослідів із верхньою дозою нижче Nmax, %": rnd(100 * v["share_below"], 0) if v["share_below"] is not None else None,
                            "≥98% макс. врожаю при N, кг/га": (f'{v["plateau98"][0]:.0f}–{v["plateau98"][1]:.0f}' if v["plateau98"] else None),
                            "AE кривої 0→N*, кг/кг": rnd(v["ae_curve"], 1), "Вода (зведена)": k[2],
                            "Дослідів у зведеній (після виключень)": v["n_trials"],
                            "Незалежних дослідо-років у зведеній": v["n_clusters"], "Станцій у зведеній": v["n_stations"]})
            out.append(row)
    return out


# --- зони-аналоги: критерії і Україна -------------------------------------------------------------
# Робочі критерії зон України для цього огляду (довідкові діапазони; джерела в репозиторії немає, мають бути звірені).
ZONE_CRIT = {
    "Полісся": (550, 700, "дерново-підзолисті, супіщані й піщані; глина 17% (SoilGrids, медіана зони)", "2200–2500"),
    "Лісостеп": (450, 650, "чорноземи типові й опідзолені, сірі лісові; глина 29%", "2400–2800"),
    "Степ": (300, 500, "чорноземи звичайні й південні, каштанові; глина 36%", "2800–3400"),
}
P_ANN = re.compile(r"(\d{3}(?:[.,]\d)?)(?:\s*[–-]\s*(\d{3}(?:[.,]\d)?))?\s*мм")
NOT_ANN = re.compile(r"вегет|берез|квіт|трав|черв|лип|серп|жовт|сезон|міс|цикл|III|VI|Mar|2\d{3}", re.I)


def site_criteria(rows):
    """По одному рядку на станцію: ґрунт, опади в джерелі (лише річні, якщо вказано), призначена зона,
    перевірка за критерієм зони і впевненість."""
    seen, out = {}, []
    for r in rows:
        st = station_of(r["site"])
        key = (r["country_name"], st)
        if key in seen:
            continue
        txt = " ".join(str(r.get(k, "")) for k in ("zone_analog_ua", "soil_n_background", "description", "notes"))
        ann = None
        for m in P_ANN.finditer(txt):
            ctx = txt[max(0, m.start() - 45):m.start()]
            if re.search(r"опад|норма|річн|precip", ctx, re.I) and not NOT_ANN.search(ctx[-30:]):
                lo = float(m.group(1).replace(",", "."))
                hi = float(m.group(2).replace(",", ".")) if m.group(2) else lo
                ann = (lo, hi, txt[max(0, m.start() - 30):m.end()].strip())
                break
        z = r["zone_b"]
        soil = str(r.get("soil_type", "")).strip()
        if z not in ZONE_CRIT:
            chk, conf = "зона не призначена", "—"
        elif ann:
            lo, hi, _ = ann
            zl, zh = ZONE_CRIT[z][0], ZONE_CRIT[z][1]
            mid = (lo + hi) / 2
            chk = "річні опади в межах критерію зони" if zl <= mid <= zh else f"річні опади {mid:.0f} мм поза критерієм зони ({zl}–{zh})"
            conf = "середня: опади і ґрунт" if soil.lower() not in EMPTY else "низька"
        elif soil.lower() not in EMPTY:
            chk, conf = "річних опадів у джерелі немає; аналог за ґрунтом і описом автора", "низька"
        else:
            chk, conf = "ні ґрунту, ні опадів у джерелі", "дуже низька"
        seen[key] = 1
        out.append({"Країна": r["country_name"], "Станція": st, "Зона-аналог (призначена)": z, "Ґрунт": soil[:90],
                    "Опади в джерелі (фрагмент)": ann[2] if ann else "", "Перевірка за критерієм": chk, "Підстава": conf,
                    "Обґрунтування агента": str(r.get("zone_analog_ua", ""))[:200]})
    return sorted(out, key=lambda d: (CNAMES.index(d["Країна"]), d["Станція"]))


def compare_ukraine(pb, ua, min_trials=5):
    """Пари (країна, культура, аналог зони) з ≥ min_trials дослідів в обох наборах. AE рахується від 0 до спільної
    верхньої дози Ncom = min(наша найбільша, українська найбільша), округленої вниз до 10; AE на [0, N] = 1000·(b1 − b2·N)."""
    rowsx, dropped = [], []
    for (cn, crop, zone, water), v in sorted(pb.items(), key=lambda kv: (CNAMES.index(kv[0][0]), CROPS.index(kv[0][1]) if kv[0][1] in CROPS else 99, kv[0][2])):
        if water != "богара" or zone not in ZONE_CRIT:
            continue
        u = ua.get((crop, zone, "богара"))
        if not u:
            continue
        if v["n_trials"] < min_trials or u["n_trials"] < min_trials:
            dropped.append((cn, crop, zone, v["n_trials"], u["n_trials"]))
            continue
        ncom = float(int(min(v["top"], u["top"]) // 10 * 10))
        a_us = 1000.0 * (v["b1"] - v["b2"] * ncom)
        a_ua = 1000.0 * (u["b1"] - u["b2"] * ncom)
        rowsx.append({"Країна": cn, "Культура": crop, "Аналог зони": zone,
                      "Дослідів (наші)": v["n_trials"], "Дослідо-років (наші)": v["n_clusters"],
                      "Дослідів (Україна)": u["n_trials"], "Наша верхня доза": round(v["top"]), "Українська верхня доза": round(u["top"]),
                      "Спільний діапазон N, кг/га": f"0–{ncom:.0f}", "AE наша, кг/кг": round(a_us, 1), "AE Україна, кг/кг": round(a_ua, 1),
                      "Різниця AE": round(a_us - a_ua, 1),
                      "Nmax наш": round(v["nmax"]) if v["nmax"] else None, "Nmax Україна": round(u["nmax"]) if u["nmax"] else None,
                      "Nmax наш: надійність": reliability(v),
                      "Примітка": "" if (v["nmax"] and u["nmax"]) else "Nmax не в межах доз принаймні в одному наборі: порівнювати лише AE на спільному діапазоні"})
    return rowsx, dropped


# --- графіки ----------------------------------------------------------------------------------
CCOL = {"Румунія": "#257de0", "Франція": "#f47230", "Болгарія": "#00b894"}
EN = {"Румунія": "RO", "Франція": "FR", "Болгарія": "BG"}


def plot_pooled(country, crop, water, res, path):
    subtitle = " · ".join(["зрошення" if water == "зрошення" else "без зрошення",
                           fc.plural(res["n_trials"], "дослід", "досліди", "дослідів"),
                           fc.plural(res["n_src"], "джерело", "джерела", "джерел"),
                           fc.plural(res["n_pts"], "точка", "точки", "точок")])
    caveats = []
    if res["nmax"]:
        if res["status"] == "на межі доз":
            caveats.append("Максимум на межі доз: орієнтир.")
        elif res["below_major"] and res["flat"]:
            caveats.append("Орієнтир: плато пласке, більшість дослідів закінчується нижче максимуму.")
        elif res["below_major"]:
            caveats.append("Орієнтир: більшість дослідів закінчується нижче максимуму.")
        elif res["flat"]:
            caveats.append("Орієнтир: плато пласке.")
    head = f"{country}, {fc.CROP_UA.get(crop, crop)}" + (" (зрошення)" if water == "зрошення" else "")
    fc.typical_chart(path, head, subtitle, res["sub"], med(list(res["off"].values())), res["b1"], res["c"], res["nmax"],
                     CCOL[country], ci=res["ci"], caveats=caveats)


def plot_nmax(pooled_a, ua, path, xlim=350):
    """Діапазон і крапка: доза максимального врожаю по (культура, країна) та українські аналоги."""
    items = []  # ("head", назва) або ("row", ...)
    for crop in CROPS:
        rows = []
        for cn in CNAMES:
            v = pooled_a.get((cn, crop, "богара"))
            if v and v["n_trials"] >= 3:
                rows.append(dict(name=cn, col=CCOL[cn], nm=v["nmax"], top=v["top"], pr=v["plateau98"], ci=v["ci"] if v["nmax"] else None, n=v["n_trials"]))
        if not rows:
            continue
        for zone in ("Лісостеп", "Степ", "Полісся"):
            u = ua.get((crop, zone, "богара"))
            if u and u["n_trials"] >= 3:
                pr = plateau_range(u["b0"], u["b1"], -u["b2"]) if u["nmax"] else None
                rows.append(dict(name=f"Україна, {zone}", col=fc.UA_GRAY, nm=u["nmax"], top=u["top"], pr=pr, ci=None, n=u["n_trials"]))
        items.append(("head", fc.CROP_UA.get(crop, crop).replace(" на зерно", "").capitalize(), 0.75))
        items += [("row", r, 1.0) for r in rows]
    total = sum(i[2] for i in items)
    top_in, bot_in = 1.35, 1.25
    height = total * 0.46 + top_in + bot_in
    fig = plt.figure(figsize=(8, height), dpi=200, facecolor="white")
    ax = fig.add_axes([0.21, bot_in / height, 0.63, total * 0.46 / height])
    fc.base_style(ax, grid="x")
    ax.spines["left"].set_visible(False)
    ax.set_xlim(0, xlim)
    ax.set_ylim(total, 0)
    ax.set_yticks([])
    ax.set_xticks(range(0, xlim + 1, 50))
    tr = ax.get_yaxis_transform()
    y = 0.0
    for kind, r, h in items:
        yc = y + h / 2
        y += h
        if kind == "head":
            ax.text(-0.325, yc + 0.08, r, transform=tr, fontsize=10, fontweight="bold", color=fc.TXT, va="center", clip_on=False)
            continue
        yc += 0.1
        col = r["col"]
        ax.text(-0.025, yc, r["name"], transform=tr, ha="right", va="center", fontsize=9, color=fc.TXT)
        ax.text(1.025, yc, fc.plural(r["n"], "дослід", "досліди", "дослідів"), transform=tr, ha="left", va="center", fontsize=8, color=fc.TXT2)
        if r["pr"]:
            a, b = r["pr"]
            ax.plot([a, min(b, xlim)], [yc, yc], color=col, lw=10, alpha=0.22, solid_capstyle="butt", zorder=2)
        if r["ci"]:
            a, b = r["ci"]
            ax.plot([a, min(b, xlim)], [yc, yc], color=col, lw=1.3, zorder=3)
            ax.plot([a, a], [yc - 0.16, yc + 0.16], color=col, lw=1.3, zorder=3)
            if b > xlim:
                ax.plot(xlim - 3, yc, marker=">", ms=7, color=col, zorder=4, clip_on=False)
                ax.text(xlim - 7, yc - 0.17, f"до {b:.0f}", ha="right", va="bottom", fontsize=8, color=fc.TXT2)
            else:
                ax.plot([b, b], [yc - 0.16, yc + 0.16], color=col, lw=1.3, zorder=3)
        if r["nm"]:
            ax.plot(r["nm"], yc, "o", ms=8, color=col, mec="white", mew=1.2, zorder=5)
            ax.text(r["nm"], yc - 0.17, f"≈{r['nm']:.0f}", ha="center", va="bottom", fontsize=9, fontweight="bold", color=fc.TXT, zorder=6)
        else:
            t = r["top"]
            ax.annotate("", xy=(t + 26, yc), xytext=(t, yc), arrowprops=dict(arrowstyle="-|>", color=col, lw=1.6, shrinkA=3, shrinkB=0), zorder=4)
            ax.plot(t, yc, "o", ms=8, color="white", mec=col, mew=1.8, zorder=5)
            ax.text(t, yc - 0.17, f">{t:.0f}, максимуму не досягнуто", ha="center", va="bottom", fontsize=8, color=fc.TXT, zorder=6)
    ax.set_xlabel("Доза азоту, кг д.р./га", fontsize=9.5, color=fc.TXT2)
    fig.text(0.02, 1 - 0.14 / height, "Скільки азоту потрібно для максимального врожаю", fontsize=14, fontweight="bold", color=fc.TXT, va="top")
    fig.text(0.02, 1 - 0.48 / height, "Без зрошення. Квадратичні криві за опублікованими польовими дослідами.", fontsize=9, color=fc.TXT2, va="top")
    gray = "#777777"
    h = [Line2D([], [], ls="", marker="o", ms=7, color=gray, label="доза максимального врожаю"),
         Line2D([], [], lw=9, color=gray, alpha=0.3, label="врожай ≥98 % максимуму"),
         Line2D([], [], lw=1.3, color=gray, marker="|", ms=8, label="інтервал 5–95 % для дози максимуму"),
         Line2D([], [], ls="", marker="o", ms=7, mfc="white", mec=gray, mew=1.6, label="максимуму не досягнуто (найбільша доза)")]
    fig.legend(handles=h, fontsize=8.3, frameon=False, loc="upper left", bbox_to_anchor=(0.01, 1 - 0.72 / height), ncol=2, labelcolor=fc.TXT)
    fig.text(0.02, 0.12 / height, "Це орієнтири за дослідами, а не норми внесення. Україна: лише українські досліди; для них інтервал 5–95 %\n"
             "не розраховувався. Широка смуга означає, що в цьому діапазоні доз врожай майже однаковий.",
             fontsize=8, color=fc.TXT2, va="bottom", linespacing=1.4)
    fig.savefig(path, facecolor="white")
    plt.close(fig)


def plot_ae(cmp_rows, path):
    """Парні смуги: AE країни та українського аналога на спільному діапазоні доз."""
    total = len(cmp_rows) * 1.0
    unit, top_in, bot_in = 0.72, 1.0, 1.15
    height = total * unit + top_in + bot_in
    fig = plt.figure(figsize=(8, height), dpi=200, facecolor="white")
    ax = fig.add_axes([0.03, bot_in / height, 0.94, total * unit / height])
    fc.base_style(ax, grid="x")
    ax.spines["left"].set_visible(False)
    vals = [v for r in cmp_rows for v in (r["AE наша, кг/кг"], r["AE Україна, кг/кг"])]
    ax.set_xlim(min(0, min(vals) * 1.15), max(vals) * 1.14)
    ax.set_ylim(total, 0)
    ax.set_yticks([])
    ax.axvline(0, color="#999999", lw=0.8)
    for i, r in enumerate(cmp_rows):
        label = (f"{r['Країна']}, {fc.CROP_UA.get(r['Культура'], r['Культура']).replace(' на зерно', '')} "
                 f"(аналог: {r['Аналог зони']}), {r['Спільний діапазон N, кг/га']} кг N")
        ax.text(0, i + 0.17, " " + label, fontsize=9, color=fc.TXT, va="center")
        for yy, v, col, who in ((i + 0.43, r["AE наша, кг/кг"], CCOL[r["Країна"]], r["Країна"]),
                                (i + 0.70, r["AE Україна, кг/кг"], fc.UA_GRAY, "Україна")):
            ax.barh(yy, v, height=0.25, color=col, zorder=3)
            ax.annotate(f"{fc.dec(v)}  {who}", (v, yy), xytext=(4 if v >= 0 else -4, 0), textcoords="offset points",
                        ha="left" if v >= 0 else "right", va="center", fontsize=8.5, color=fc.TXT)
    ax.set_xlabel("кг додаткового зерна на 1 кг азоту", fontsize=9.5, color=fc.TXT2)
    fig.text(0.02, 1 - 0.14 / height, "Скільки зерна дає 1 кг азоту (кг/кг)", fontsize=14, fontweight="bold", color=fc.TXT, va="top")
    fig.text(0.02, 1 - 0.46 / height, "Порівняння з Україною на однаковому діапазоні доз. Без зрошення.", fontsize=9.5, color=fc.TXT2, va="top")
    fig.text(0.02, 0.12 / height, "AE (агрономічна ефективність): скільки додаткових кілограмів зерна в середньому дає кожен кілограм\n"
             "внесеного азоту порівняно з варіантом без азоту.", fontsize=8, color=fc.TXT2, va="bottom", linespacing=1.4)
    fig.savefig(path, facecolor="white")
    plt.close(fig)


# --- xlsx --------------------------------------------------------------------------------------
HDR_FILL = PatternFill("solid", fgColor="DDE7D0")


def style_header(ws, r):
    for c in ws[r]:
        c.font = Font(bold=True)
        c.fill = HDR_FILL
        c.alignment = Alignment(wrap_text=True, vertical="top")


def write_sheet(wb, title, header, data, widths=None, first=False, freeze="B"):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.append(header)
    for d in data:
        ws.append([d.get(h) for h in header])
    style_header(ws, 1)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if isinstance(c.value, str) and c.value.startswith("http"):
                c.hyperlink = c.value
                c.font = Font(color="1F4E9E", underline="single")
    for i, h in enumerate(header, 1):
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, min(max(10, len(str(h)) + 2), 36))
    ws.freeze_panes = f"{freeze}2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(header))}{ws.max_row}"
    return ws


def doi_url(d, url=""):
    return f"https://doi.org/{d}" if d else (url or "")


def keys_of(rows):
    return list(dict.fromkeys(k for r in rows for k in r))


def write_xlsx(S):
    rows, pts, trow = S["rows"], S["pts"], S["trow"]
    wb = Workbook()
    write_sheet(wb, "Огляд", keys_of(S["ov"]), S["ov"], {"Культура": 22, "Статус зведеного Nmax": 22, "Примітка": 14},
                first=True, freeze="C")
    rec = []
    for r in rows:
        rec.append({
            "ID": r["rid"], "Країна": r["country_name"], "Дослідження": r["label"], "Культура": r["crop_n"],
            "Деталь культури": r["crop_detail_n"], "Культура (оригінал)": r["crop"], "Зона-аналог": r["zone"],
            "Місце": r["site"], "Ґрунт": r["soil_type"], "Гумус, %": r["humus_pct"], "Попередник": r["precursor"],
            "Водний режим": r["water_regime"], "Роки": r["experiment_years"], "Дози N": r["n_rates_tested"],
            "y0, т/га": r["y0"], "yN, т/га": r["yN"], "N низька": r["nl"], "N висока": r["nh"],
            "AE рядка, кг/кг": r["ae"], "AE перерахована": rnd(r["ae_calc"], 1), "Різниця": rnd(r["ae_diff"], 1),
            "Основа AE": r["ae_basis"], "Тип AE": {"pure": "N", "mixed": "пакет NPK", "sim": "симуляція"}[r["ae_kind"]],
            "Перевірка": r["check"], "Що позначено": r["check_flags"], "Nmax рядка, кг/га": r["nmax"],
            "Nmax: текст": r["agronomic_max_n"], "Nmax: нижня межа": r["nmax_lb"],
            "Тип моделі (норм.)": MODEL_UA[r["model_primary"]], "Усі типи моделі": "; ".join(MODEL_UA[x] for x in r["model_all"]),
            "Модель (оригінал)": r["model_type"], "Є рівняння": "так" if r["has_eq"] else "ні",
            "Верифікація": r["verif"], "Тип джерела": r["source_type"], "Автори": r["authors"], "Рік": r["pub_year"],
            "Назва": r["source_title"], "DOI/URL": doi_url(r.get("doi"), r.get("url")), "Опис": r["description"],
            "Аномалія": r["anomaly_note"], "Примітки": r["notes"], "Зона-аналог: обґрунтування": r["zone_analog_ua"],
            "Нормалізація культури": r["crop_note"], "Походження y0/yN": r.get("y0yN_derivation", "")})
    write_sheet(wb, "Дослідження", list(rec[0]), rec, {
        "Опис": 60, "Примітки": 60, "Назва": 50, "Дози N": 40, "Що позначено": 50, "Аномалія": 50, "Ґрунт": 36,
        "Місце": 36, "Модель (оригінал)": 40, "Зона-аналог: обґрунтування": 50, "DOI/URL": 36, "Автори": 30}, freeze="D")

    # матриця
    ws = wb.create_sheet("Фактори (матриця)")
    for t in ("Кодування (одне правило для трьох країн): 0 = фактор у статті не згаданий; 1 = описаний або названий як такий, що впливає;",
              "2 = змінювався в схемі досліду або входить у модель. Код дослідження = максимум за його рядками. Зміни проти кодів агентів: аркуш «Зміни кодів факторів».",
              "Кодбук із 21 фактора фіксований (PLAN_2026-12.md, правка 8). Зелений = 2, світлий = 1."):
        ws.append([t])
    ws.append([])
    mh = ["Країна", "Дослідження", "Культури", "DOI/URL", "Повний текст"] + [f"{k}\n{FNAME[k]}" for k in FKEYS] + ["Кодів 2", "Кодів ≥1"]
    ws.append(mh)
    hr = ws.max_row
    for s in sorted(S["studies"].values(), key=lambda s: (CNAMES.index(s["country"]), s["label"])):
        f = s["factors"]
        ws.append([s["country"], s["label"], ", ".join(s["crops"]), doi_url(s["doi"], s["url"]),
                   "так" if s["full"] else "ні"] + [f[k] for k in FKEYS] + [sum(v == 2 for v in f.values()), sum(v >= 1 for v in f.values())])
    style_header(ws, hr)
    fills = {2: PatternFill("solid", fgColor="9CCB8A"), 1: PatternFill("solid", fgColor="EAF2C8")}
    for row in ws.iter_rows(min_row=hr + 1, min_col=6, max_col=5 + len(FKEYS)):
        for c in row:
            c.alignment = Alignment(horizontal="center")
            if c.value in fills:
                c.fill = fills[c.value]
    for i in range(1, len(mh) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 14 if i > 5 else (11, 22, 34, 36, 11)[i - 1]
    ws.row_dimensions[hr].height = 64
    ws.freeze_panes = ws.cell(row=hr + 1, column=3)
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(mh))}{ws.max_row}"

    # частота
    allst = list(S["studies"].values())
    tot = {cc: sum(1 for s in allst if s["cc"] == cc) for cc, _ in COUNTRIES}
    effc = Counter((e["code"], e["cc"]) for e in S["eff"])
    effn = Counter((e["code"], e["cc"]) for e in S["eff"] if re.search(r"\d", e["magnitude"]))
    freq = []
    for k in FKEYS + ["n_dose"]:
        row = {"Код": k, "Фактор": FNAME[k]}
        if k in FKEYS:
            row.update({f"Усі: згадано або змінна (≥1, з {len(allst)})": sum(s["factors"][k] >= 1 for s in allst),
                        "Усі: змінна (2)": sum(s["factors"][k] == 2 for s in allst),
                        "Усі: % досліджень (≥1)": round(100.0 * sum(s["factors"][k] >= 1 for s in allst) / len(allst))})
            for cc, cn in COUNTRIES:
                sl = [s for s in allst if s["cc"] == cc]
                row[f"{cn}: ≥1 (з {tot[cc]})"] = sum(s["factors"][k] >= 1 for s in sl)
                row[f"{cn}: змінна (2)"] = sum(s["factors"][k] == 2 for s in sl)
                row[f"{cn}: % (≥1)"] = round(100.0 * sum(s["factors"][k] >= 1 for s in sl) / len(sl))
        row["Записів ефекту"] = sum(effc[(k, cc)] for cc, _ in COUNTRIES)
        row["з них із числом у величині"] = sum(effn[(k, cc)] for cc, _ in COUNTRIES)
        for cc, cn in COUNTRIES:
            row[f"{cn}: записів ефекту"] = effc[(k, cc)]
        freq.append(row)
    S["freq"] = freq
    write_sheet(wb, "Фактори (частота)", keys_of(freq), freq, {"Фактор": 42})

    er = [{"ID рядка": e["rid"], "Країна": e["country"], "Дослідження": e["label"], "Культура": e["crop"],
           "Фактор (код)": e["code"], "Фактор": e["name"], "Фактор (як у джерелі)": e["orig"],
           "Як отримано": {"experiment": "дослід (змінна)", "model": "модель", "mentioned": "згадано"}.get(e["how"], e["how"]),
           "Напрям": e["direction"], "Величина": e["magnitude"], "Сторінка/таблиця": e["page"],
           "Код у матриці": e["matrix"], "Узгодженість з матрицею": e["cons"] or "ок",
           "DOI/URL": doi_url(e["doi"], e["url"])} for e in S["eff"]]
    write_sheet(wb, "Ефекти факторів", list(er[0]), er, {"Напрям": 50, "Величина": 60, "Фактор (як у джерелі)": 30,
                                                          "Узгодженість з матрицею": 32, "DOI/URL": 34}, freeze="D")
    eq = [{"ID": r["rid"], "Країна": r["country_name"], "Дослідження": r["label"], "Культура": r["crop_n"],
           "Тип моделі (норм.)": MODEL_UA[r["model_primary"]], "Усі типи": "; ".join(MODEL_UA[x] for x in r["model_all"]),
           "Модель (оригінал)": r["model_type"], "Рівняння (дослівно)": r["model_equation"],
           "Верифікація": r["verif"], "DOI/URL": doi_url(r.get("doi"), r.get("url"))} for r in rows if r["has_eq"]]
    S["n_eq"] = len(eq)
    write_sheet(wb, "Рівняння авторів", list(eq[0]), eq, {"Рівняння (дослівно)": 90, "Модель (оригінал)": 40,
                                                          "DOI/URL": 34}, freeze="D")

    pr = []
    for (cn, crop, water), v in sorted(S["pooled_a"].items()):
        pr.append({"Рівень": "країна × культура × вода", "Країна": cn, "Культура": crop, "Вода": water,
                   "Дослідів": v["n_trials"], "з них ≥3 доз": v["n3"], "Джерел": v["n_src"], "Точок": v["n_pts"],
                   "Різних доз": v["n_doses"], "b1": round(v["b1"], 5), "b2": round(v["b2"], 7),
                   "R² форми": round(v["r2w"], 3), "Nmax, кг/га": rnd(v["nmax"], 0), "Статус Nmax": v["status"],
                   "Макс. доза": rnd(v["top"], 0), "5% bootstrap": rnd(v["ci"][0], 0) if (v["ci"] and v["nmax"]) else None,
                   "95% bootstrap": rnd(v["ci"][1], 0) if (v["ci"] and v["nmax"]) else None,
                   "Частка валідних bootstrap (інтервал лише при ≥ 0,8)": rnd(v["valid_frac"], 2), "AE кривої 0→N*, кг/кг": rnd(v["ae_curve"], 1),
                   "N*": rnd(v["nstar"], 0), "Медіана y0, т/га": rnd(v["y0_med"], 2), "Дослідів з контролем": v["n_ctrl"],
                   "Дослідів без контролю (P/K лише з N)": v["nopk"],
                   "Незалежних дослідо-років": v["n_clusters"], "Станцій": v["n_stations"],
                   "Надійність Nmax": reliability(v), "Медіана верхньої дози дослідів": rnd(v["median_top"], 0),
                   "Частка дослідів з верхньою дозою нижче Nmax, %": rnd(100 * v["share_below"], 0) if v["share_below"] is not None else None,
                   "≥98% макс. врожаю при N, від": rnd(v["plateau98"][0], 0) if v["plateau98"] else None,
                   "≥98% макс. врожаю при N, до": rnd(v["plateau98"][1], 0) if v["plateau98"] else None,
                   "Дослідів з ≥3 доз (для Nmax окремих)": v["pt_n3"], "з них Nmax у межах доз": len(v["pt_nmax"]),
                   "Nmax окремих дослідів: медіана": rnd(v["pt_med"], 0),
                   "Nmax окремих: Q1": rnd(v["pt_q"][0], 0) if v["pt_q"] else None,
                   "Nmax окремих: Q3": rnd(v["pt_q"][1], 0) if v["pt_q"] else None,
                   "Nmax за процедурою першої версії (без дедуплікації і ваг)": rnd(v.get("nmax_legacy"), 0),
                   "Дослідів за процедурою першої версії": v.get("n_legacy"), "Примітка": v["why"]})
    for (cn, crop, zone, water), v in sorted(S["pooled_b"].items()):
        pr.append({"Рівень": "країна × культура × зона-аналог × вода", "Країна": cn, "Культура": crop, "Вода": water,
                   "Зона-аналог": zone, "Дослідів": v["n_trials"], "з них ≥3 доз": v["n3"], "Джерел": v["n_src"],
                   "Точок": v["n_pts"], "Різних доз": v["n_doses"], "b1": round(v["b1"], 5), "b2": round(v["b2"], 7),
                   "R² форми": round(v["r2w"], 3), "Nmax, кг/га": rnd(v["nmax"], 0), "Статус Nmax": v["status"],
                   "Макс. доза": rnd(v["top"], 0), "AE кривої 0→N*, кг/кг": rnd(v["ae_curve"], 1),
                   "N*": rnd(v["nstar"], 0), "Примітка": v["why"]})
    write_sheet(wb, "Криві (наші підгонки)", keys_of(pr), pr, {"Примітка": 40, "Рівень": 36, "Статус Nmax": 22}, freeze="D")
    tr = [{"trial_id": r["trial_id"], "Країна": r["country"], "Дослідження": r["label"], "Культура": r["crop"],
           "Зона": r["zone"], "Вода": r["water"], "Рік": r["year"], "Ґрунт": r["soil"], "Попередник": r["precursor"],
           "Доз": r["n_doses"], "Дози": r["doses"], "Врожай": r["yields"], "Y0": rnd(r["y0"], 2),
           "AE за інтервалами з точок": r["ae_intervals"], "b0": rnd(r["b0"], 3), "b1": rnd(r["b1"], 5),
           "b2": rnd(r["b2"], 7), "R²": rnd(r["r2"], 3), "Nmax, кг/га": rnd(r["nmax"], 0), "Статус Nmax": r["nmax_status"],
           "Ymax, т/га": rnd(r["ymax"], 2), "Примітка до кривої": r["fit_note"], "Виключено зі зведеної": r["excluded"],
           "Симуляція": "так" if r["sim"] else "", "З графіка": "так" if r["fig"] else "",
           "Суха речовина": "так" if r["dm"] else "", "Агрегат за роками": "так" if r["aggregate"] else "",
           "Станція": r["station"], "Серія (ключ незалежності)": r["series"], "Дослідо-рік (cluster)": r["cluster"],
           "Повтор між статтями": r["dup_of"], "P/K фон": r["pk"], "Де в тексті": r["anchor"]}
          for r in sorted(trow.values(), key=lambda r: (CNAMES.index(r["country"]), r["crop"], r["trial_id"]))]
    write_sheet(wb, "Криві по дослідах", list(tr[0]), tr, {"trial_id": 44, "Дози": 30, "Врожай": 34, "Примітка до кривої": 44,
                                                           "AE за інтервалами з точок": 36, "Ґрунт": 30, "Попередник": 22}, freeze="B")
    tp = []
    for p in pts:
        t = trow[p["trial_id"]]
        tp.append({"Країна": p["country_name"], "Дослідження": p["label"], "trial_id": p["trial_id"], "Культура": p["crop"],
                   "Зона": p["zone_b"], "Місце": p.get("site", ""), "Ґрунт": p.get("soil_type", ""),
                   "Попередник": p.get("precursor", ""), "Вода": p["water_n"], "Рік": p.get("year", ""),
                   "N, кг/га": p["n"], "Врожай, т/га": p["y"], "Основа": p.get("basis", ""),
                   "P/K фон": p.get("pk_background", ""), "Форма і строки": p.get("n_form_timing", ""),
                   "Де в тексті": p.get("anchor", ""), "З графіка": "так" if p.get("from_figure") else "",
                   "Симуляція": "так" if t["sim"] else "", "У зведеній кривій": ("ні: " + t["excluded"]) if t["excluded"] else "так",
                   "Примітка": p.get("note", ""), "DOI": p.get("source_key", "")})
    write_sheet(wb, "Точки", list(tp[0]), tp, {"trial_id": 44, "Примітка": 40, "Форма і строки": 36, "Місце": 30,
                                               "Ґрунт": 28, "Де в тексті": 24}, freeze="D")

    src = []
    for s in sorted(allst, key=lambda s: (CNAMES.index(s["country"]), s["label"])):
        acc = "повний текст" if s["full"] else "лише реферат (повний текст недоступний, див. «Доступ до джерел»)"
        src.append({"Група": "у огляді", "Країна": s["country"], "Дослідження": s["label"], "Автори": s["authors"],
                    "Рік": s["year"], "Назва": s["title"], "DOI/URL": doi_url(s["doi"], s["url"]), "Доступ": acc,
                    "Статус": "використано", "Причина/контекст": "; ".join(sorted({r["source_type"] for r in s["rows"]})),
                    "Культури": ", ".join(s["crops"]), "Рядків": len(s["rows"]),
                    "Точок": sum(1 for p in pts if p["study"] == s["study"])})
    S["n_src_abs"] = sum(1 for s in src if s["Доступ"] != "повний текст")
    write_sheet(wb, "Джерела (використані)", keys_of(src), src, {"Назва": 50, "Причина/контекст": 70, "DOI/URL": 40, "Автори": 28}, freeze="D")
    write_sheet(wb, "Доступ до джерел", list(S["access"][0]), S["access"],
                {"Джерело": 50, "DOI або URL": 36, "Деталь і результат повторної перевірки": 70, "Причина (категорія)": 28, "Статус у огляді": 30})
    ch = [{"ID рядка": c["rid"], "Країна": c["country"], "Дослідження": c["label"], "Культура": c["crop"], "Фактор": FNAME[c["factor"]],
           "Код агента": c["old"], "Код після єдиного правила": c["new"], "Підстава": c["reason"]} for c in S["recode"]]
    write_sheet(wb, "Зміни кодів факторів", list(ch[0]), ch, {"Підстава": 50, "Фактор": 34})
    write_sheet(wb, "Критерії аналога", list(S["sites"][0]), S["sites"], {"Опади в джерелі (фрагмент)": 50, "Ґрунт": 40, "Підстава": 44, "Станція": 22})
    bad_rows = [{"ID": r["rid"], "Країна": r["country_name"], "Дослідження": r["label"], "Культура": r["crop_n"],
                 "y0": r["y0"], "yN": r["yN"], "N низька": r["nl"], "N висока": r["nh"], "AE рядка": r["ae"],
                 "AE перерахована": rnd(r["ae_calc"], 1), "Статус": r["check"], "Що позначено": r["check_flags"]}
                for r in rows if r["check"] in ("розбіжність", "увага")]
    S["bad_rows"] = bad_rows
    write_sheet(wb, "Перевірка AE", list(bad_rows[0]), bad_rows, {"Що позначено": 70, "Дослідження": 22})
    write_sheet(wb, "Україна (порівняння)", list(S["cmp"][0]), S["cmp"], {"Примітка": 50}) if S["cmp"] else None
    wm = wb.create_sheet("Методика")
    for line in methodology(S):
        wm.append([line])
    wm.column_dimensions["A"].width = 150
    for row in wm.iter_rows():
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(HERE / "ro_fr_bg_review.xlsx")


def methodology(S):
    cnt = Counter(r["check"] for r in S["rows"])
    vec = defaultdict(list)
    for tid, t in S["trials"].items():
        vec[tuple(zip(t["n"].tolist(), np.round(t["y"], 3).tolist()))].append(tid)
    dupvec = sum(1 for v in vec.values() if len(v) > 1)
    trow = S["trow"]
    ndup = sum(1 for t in trow.values() if t["dup_of"])
    return [
        "Методика ro_fr_bg_review.xlsx (генерується build_ro_fr_bg.py). Файли raw/*.jsonl і points/*.jsonl скрипт не змінює; ручні виправлення після аудиту описано в fixes_after_audit.md.",
        "",
        "Терміни. Дослідження = одна стаття (унікальний DOI, або автор + рік + назва, коли DOI немає). Рядок = запис «стаття × культура × дослід» у raw. Дослід = один набір доз N з врожаями (trial_id). Незалежний дослідо-рік = станція × культура × рік врожаю після об'єднання повторів між статтями. Nmax = доза N у вершині параболи (наша підгонка) або доза, яку назвав автор; оптимум = доза за критерієм прибутку чи екології; плато = ділянка кривої, де врожай майже не росте.",
        "Ключ рядка. Рядок raw = стаття × культура × ділянка × дослід. Однакові DOI, культура й ділянка в кількох рядках не є дублями: рядки відрізняються роком або періодом, попередником, режимом води, варіантом дози (n_interval) чи підвибіркою років. Перевірено вручну 2026-12-23 для 10 груп (RO 4, FR 2, BG 4); справжніх дублів немає, рядки не зливались.",
        "1. Дані. Рядки: 04_ro_fr_bg/raw/{ro,fr,bg}.jsonl. Точки доза N → врожай: 04_ro_fr_bg/points/*.jsonl (формат 02_curves/POINTS_SPEC.md).",
        "2. Нормалізація. Культури приведено до 11 проєктних; тверду пшеницю (durum), насінну кукурудзу і пивоварний ячмінь винесено в «Деталь культури». Тип моделі приведено до фіксованого набору, оригінал лишено в «Модель (оригінал)». Для рядка з кількома методами «Тип моделі (норм.)» береться за пріоритетом: модель культури, метод балансу, критична крива розведення N, квадратична з плато, лінійна з плато, квадратична, Мітчерліх, множинна, лінійна регресія; усі знайдені типи в колонці «Усі типи моделі».",
        "3. Перевірка AE. Для рядків з y0, yN, N низька і N висока: AE = (yN − y0)·1000 / (N висока − N низька). Допуск: найбільше з 0,5 кг/кг, 3% значення і 20/ΔN (округлення врожаю до 0,01 т/га). Розбіжності, одиниці поза межами (y0 і yN 0,2–25 т/га, N ≤ 400, AE −20…80), від'ємна прибавка і симуляції позначаються на аркуші «Перевірка AE»; значення не виправляються.",
        f"   Статуси перевірки рядків: ок {cnt['ок']}, увага {cnt['увага']}, розбіжність {cnt['розбіжність']}, не перевірено {cnt[NOCHECK]} (разом {len(S['rows'])}).",
        "4. Медіана AE: лише чистий N (не пакет NPK, не симуляція), інтервал від контролю (N низька = 0), 0 < AE ≤ 80, без рядків зі статусом «розбіжність». При n < 3 медіану не виводимо, значення перелічено. AE інтервалу не від нуля не змішується з AE від нуля.",
        "5. Nmax авторів: числове поле nmax_value > 0. Значення «≥X» і «н/д» у медіану не входять.",
        "6. Наші підгонки використовують 02_curves/fit_curves.py (fit_trial, classify, by_trial, group_of, zone_base). Крива на дослід: Y = b0 + b1·N − b2·N², якщо ≥ 3 різні дози; при 3 дозах парабола точна, R² не інформативний. Nmax = b1 / (2·b2); якщо Nmax > 1,1 від найбільшої випробуваної дози, це екстраполяція, і Nmax не вживається; від 0,95 до 1,1 статус «на межі доз». Межа правдоподібності врожаю така сама, як в українському огляді (пшениця до 11 т/га, кукурудза 18, ріпак 7, соняшник і соя 5,5, ячмінь 10); точки вище межі в криві не входять, їх перелічено в розд. 8 review.md.",
        "7. Незалежність. Кожному досліду приписано станцію, серію (довготривалий дослід, описаний у кількох статтях: Турда N×P пшениця, Турда N×P кукурудза, Ловрін N×P, Секуєні N×P), роки врожаю і ключ дослідо-року (серія|культура|рік). Повтори між статтями: якщо одну серію і рік дають кілька статей, лишаємо статтю з найбільшою кількістю точок, решту виключаємо («повтор між статтями»). Багаторічне середнє виключаємо, якщо в тій самій серії є окремі роки з його діапазону. " + f"Усього виключено повторів між статтями: {ndup} дослідів. Груп trial_id з однаковим вектором доз і врожаїв: {dupvec}.",
        "8. Зведена крива: країна × культура × водний режим; спільна форма (b1, b2) і окремий зсув на кожен дослід (фіксовані ефекти). Вага досліду = 1 / кількість дослідів у тому самому дослідо-році, тож кожен дослідо-рік має вагу 1 (19 сортів на одній ділянці-році не дають 19 «незалежних» дослідів). Контроль N0 відкидається, де P/K вносили лише з N. Водний режим «н/д» трактується як богара (так само в fit_curves.py). У зведену криву не входять симуляції, точки з графіка, врожай у сухій речовині, агрегати за роками при наявності окремих років і повтори між статтями. Для чутливості аркуш «Криві (наші підгонки)» має колонку «Nmax за процедурою першої версії (без дедуплікації і ваг)».",
        f"9. Інтервал 5–95% для Nmax: кластерний bootstrap по дослідо-роках ({BOOT_REPS} повторень, seed {SEED}); рахуються повтори з Nmax > 0; інтервал виводиться, лише якщо валідних повторів ≥ 80%.",
        "10. Покриття доз і плато. До кожного зведеного Nmax: частка дослідів, у яких найбільша доза нижча за Nmax, медіана найбільших доз, і діапазон N, де врожай параболи ≥ 98% від максимуму (базовий рівень = медіана зсувів). Плато вважаємо пласким, якщо цей діапазон шириною від 60 кг N/га. Надійність: «підтверджено покриттям доз» (Nmax у межах доз, менше половини дослідів закінчується нижче нього, плато не пласке), «орієнтир» (хоча б одна з двох умов порушена), «орієнтир: на межі доз», «максимуму немає». Nmax окремих дослідів (наші підгонки, ≥ 3 дози, максимум у межах доз) даємо поряд із зведеним: медіана і квартилі.",
        "11. Україна. Зведення для порівняння рахуються з 02_curves/points_a*.jsonl лише по точках country = «Україна» тим самим методом (без ваг, дослідо-рік недоступний). Аркуш «Зведені криві» в 02_curves/nitrogen_curves.xlsx містить також аналоги з інших країн, зокрема 230 румунських точок, тому прямо його не беремо. AE порівнюється на спільному діапазоні від 0 до меншої з двох верхніх доз; пари з менш ніж 5 дослідами в одному з наборів не порівнюються.",
        "12. Фактори. Кодбук із 21 фактора. Одне правило для всіх країн: 0 = не згадано; 1 = описано або названо як такий, що впливає (поле рядка, текст, запис ефекту «mentioned»); 2 = змінювався в схемі досліду або входить у модель (запис ефекту «experiment» чи «model», кілька років, ґрунтів чи попередників у точках, обидва водні режими). Коди лише піднімаються до рівня доказу; єдине зниження: irrigation_water = 1 без жодної ознаки. Усі зміни проти кодів агентів: аркуш «Зміни кодів факторів». Рахуємо дослідження (максимум за його рядками). Довга таблиця «Ефекти факторів» дедуплікована: однакові записи однієї статті рахуються один раз.",
        "13. Недоступні тексти: аркуші «Джерела (використані)» і «Доступ до джерел» (причина за категоріями, дата перевірки 2026-12-23). Списки хостів, які відхиляв проксі до відкриття мережі, прибрано; їх зберігають журнали log_*.md.",
        "14. Обмеження. Пули змішують різні ґрунти, сорти, роки і фони P/K, тому зведений Nmax є орієнтиром для країни і культури, а не оптимумом для поля. Для Франції точок мало (дві-три дози в більшості дослідів).",
    ]


# --- review.md (додається нижче) ---------------------------------------------------------------


def mdt(header, rows):
    def c(x):
        return "" if x is None else str(x).replace("|", "/").replace("\n", " ")
    out = ["| " + " | ".join(header) + " |", "|" + "|".join("---" for _ in header) + "|"]
    out += ["| " + " | ".join(c(x) for x in r) + " |" for r in rows]
    return "\n".join(out)


def frange(vals, d=1):
    if not vals:
        return "н/д"
    return f"{med(vals):.{d}f} ({min(vals):.{d}f}–{max(vals):.{d}f}), n={len(vals)}"


def short(t, n=230):
    t = re.sub(r"\s+", " ", str(t)).strip()
    return t if len(t) <= n else t[:n].rsplit(" ", 1)[0] + "…"


def pooled_txt(v):
    if not v:
        return "н/д"
    if v["nmax"]:
        ci = f' ({v["ci"][0]:.0f}–{v["ci"][1]:.0f})' if v["ci"] else ""
        q = qualifiers(v)
        return f'{v["nmax"]:.0f}{ci}, {v["status"]}; {reliability(v)}' + (": " + "; ".join(q) if q else "")
    return f'максимуму немає ({v["status"]}), найбільша доза {v["top"]:.0f}'


def nm_txt(v):
    if not v:
        return "н/д"
    if v["nmax"]:
        ci = f'; інтервал 5–95%: {v["ci"][0]:.0f}–{v["ci"][1]:.0f}' if v["ci"] else ""
        q = qualifiers(v)
        return f'{v["nmax"]:.0f} кг/га ({v["status"]}{ci}; {reliability(v)}' + (": " + "; ".join(q) if q else "") + ")"
    return f'максимуму немає ({v["status"]}), найбільша доза {v["top"]:.0f} кг/га'


def log_checks(S):
    """Порівнює підсумки в журналах агентів з тим, що порахував скрипт."""
    def grab(code, pat):
        txt = (HERE / f"log_{code}.md").read_text(encoding="utf-8")
        m = re.search(pat, txt)
        return [int(x) for x in m.groups()] if m else None
    pa = S["pts_all"]
    tid = defaultdict(set)
    for p in pa:
        tid[(p["cc"], p["trial_id"])].add(num(p.get("n_kg_ha")))
    out = []
    for code, cname in COUNTRIES:
        st = len({r["study"] for r in S["rows"] if r["cc"] == code})
        rw = sum(1 for r in S["rows"] if r["cc"] == code)
        pt = sum(1 for p in pa if p["cc"] == code)
        tr = sum(1 for k in tid if k[0] == code)
        t3 = sum(1 for k, v in tid.items() if k[0] == code and len(v) >= 3)
        out.append((cname, "рядків", rw, {"ro": 59, "fr": 50, "bg": 26}[code], "кількість рядків у постановці"))
        if code == "ro":
            g = grab("ro", r"(\d+) різних статей")
            out.append((cname, "досліджень", st, g[0] if g else None, "log_ro.md"))
            g = grab("ro", r"(\d+) точок, (\d+) trial_id \((\d+) з >=3")
            if g:
                out += [(cname, "точок", pt, g[0], "log_ro.md"), (cname, "trial_id", tr, g[1], "log_ro.md"),
                        (cname, "trial_id з ≥3 дозами", t3, g[2], "log_ro.md")]
        if code == "fr":
            g = grab("fr", r"fr\.jsonl: (\d+) рядків, points: (\d+)")
            if g:
                out += [(cname, "точок", pt, g[1], "log_fr.md")]
        if code == "bg":
            g = grab("bg", r"після 2-го проходу: (\d+) досліджень, (\d+) рядків, (\d+) точок, (\d+) trial_id")
            if g:
                out += [(cname, "досліджень", st, g[0], "log_bg.md"), (cname, "точок", pt, g[2], "log_bg.md"),
                        (cname, "trial_id", tr, g[3], "log_bg.md")]
    return out


def pick_effects(eff, code, k=2):
    kw = re.compile(r"оптимум|Nmax|плато|\bAE\b|NUE|NRE|відгук|прибавк|N0|\bN\d|максимум", re.I)
    c = [e for e in eff if e["code"] == code and e["how"] != "mentioned" and re.search(r"\d", e["magnitude"])
         and len(e["magnitude"]) <= 200 and len(e["direction"]) <= 130]
    seen, uniq = set(), []
    for e in c:
        key = (e["label"], e["magnitude"])
        if key not in seen:
            seen.add(key)
            uniq.append(e)
    uniq.sort(key=lambda e: (-bool(kw.search(e["direction"] + " " + e["magnitude"])), len(e["magnitude"])))
    out, used = [], set()
    for rnd_ in range(2):
        for cn in CNAMES:
            for e in uniq:
                if e["country"] == cn and e["label"] not in used:
                    out.append(e)
                    used.add(e["label"])
                    break
    return out[:k] if k < 3 else out[:k]


UNITS = [(r"\bkg/da\b", "кг/да"), (r"\bkg/plot\b", "кг/ділянку"), (r"\bkg/ha\b", "кг/га"), (r"\bt/ha\b", "т/га"),
         (r"\bt\.ha-1\b", "т/га"), (r"Mg/га|Mg/ha|Mg\.ha-1", "т/га"), (r"mg/1000 g", "мг/1000 г"), (r"\bmm\b", "мм"),
         (r"\bFig\.?\s*", "Рис. "), (r"\bTable\b", "Табл."), (r"\bkg N/ha\b", "кг N/га"), (r"кг N/Mg", "кг N/т"), (r"\bMg\b", "т"),
         (r"\bmaize\b", "кукурудза"), (r"\bdurum\b", "тверда пшениця")]


def ukr(t):
    """Українські одиниці в цитатах із рядків (значення не перераховуються: 1 кг/да = 10 кг/га = 0,01 т/га)."""
    t = str(t)
    for pat, rep_ in UNITS:
        t = re.sub(pat, rep_, t)
    return t


MODEL_UA = {"quadratic": "квадратична", "quadratic-plateau": "квадратична з плато", "linear-plateau": "лінійна з плато",
            "Mitscherlich/exponential": "Мітчерліх / експонента", "linear regression": "лінійна регресія",
            "multiple regression": "множинна регресія", "crop model (STICS/EPIC/AZODYN…)": "модель культури (STICS, EPIC, Azodyn)",
            "balance method (COMIFER/Azobil)": "метод балансу (COMIFER, Azobil)", "critical N dilution/NNI": "критична крива розведення N (NNI)",
            "none": "моделі немає (дисперсійний аналіз)"}


def write_review(S):
    rows, pts, trow, pa, pb, ua, eff = S["rows"], S["pts"], S["trow"], S["pooled_a"], S["pooled_b"], S["ua"], S["eff"]
    st = S["studies"]
    allst = list(st.values())
    L = []
    P = L.append
    nst = {cn: sum(1 for s in allst if s["country"] == cn) for cn in CNAMES}
    nrw = {cn: sum(1 for r in rows if r["country_name"] == cn) for cn in CNAMES}
    nfull = {cn: sum(1 for r in rows if r["country_name"] == cn and r["verif"] == "full_text") for cn in CNAMES}
    npt = {cn: sum(1 for p in pts if p["country_name"] == cn) for cn in CNAMES}
    npt_file = {cn: sum(1 for p in S["pts_all"] if p["country_name"] == cn) for cn in CNAMES}
    ntr = {cn: sum(1 for t in trow.values() if t["country"] == cn) for cn in CNAMES}
    ntr3 = {cn: sum(1 for t in trow.values() if t["country"] == cn and t["n_doses"] >= 3) for cn in CNAMES}
    npool = {cn: sum(1 for k in pa if k[0] == cn) for cn in CNAMES}
    inpool = {cn: {i for k, v in pa.items() if k[0] == cn for i in v["sub"]} for cn in CNAMES}
    inclu = {cn: {trow[i]["cluster"] for i in inpool[cn]} for cn in CNAMES}
    excl = Counter(t["excluded"] for t in trow.values() if t["excluded"])
    freqd = {f["Код"]: f for f in S["freq"]}
    tot_st = len(allst)
    Nst = lambda cn: nst[cn]
    GE = lambda k: freqd[k]["Усі: згадано або змінна (≥1, з %d)" % tot_st]
    G2 = lambda k: freqd[k]["Усі: змінна (2)"]
    absr = [r for r in rows if r["verif"] != "full_text"]

    P("# Румунія, Франція, Болгарія: криві відгуку на азот і супутні фактори")
    P("")
    P("Огляд збирає скрипт `build_ro_fr_bg.py` з `raw/*.jsonl` і `points/*.jsonl`. Повні таблиці лежать у `ro_fr_bg_review.xlsx`, графіки в `png/`, зміни після аудиту в `fixes_after_audit.md`.")
    P("")
    P("**Терміни.** Тверда пшениця (durum) віднесена до озимої пшениці, окремо позначена в «Деталь культури». Дослідження: одна стаття (унікальний DOI, а без DOI автор + рік + назва). Рядок: запис «стаття × культура × дослід» у `raw`. Дослід: один набір доз N з врожаями (`trial_id`). Дослідо-рік: станція × культура × рік врожаю після об'єднання повторів між статтями; це одиниця незалежності. Nmax: доза N у вершині параболи (наша підгонка) або доза, яку назвав автор. Оптимум: доза за критерієм прибутку чи екології. Плато: ділянка кривої, де врожай майже не росте. «Кг/да» у болгарських джерелах: 1 кг/да = 10 кг/га = 0,01 т/га.")
    P("")
    P("## 1. Методика і охоплення")
    P("")
    P(f"В огляд увійшло {tot_st} досліджень ({nst['Румунія']} для Румунії, {nst['Франція']} для Франції, {nst['Болгарія']} для Болгарії), "
      f"розкладених на {len(rows)} рядків. У файлах `points` лежить {len(S['pts_all'])} точок; {len(pts)} з них пройшли фільтр і дають {len(trow)} дослідів. "
      f"Різниця {len(S['pts_all']) - len(pts)}: {len(S['bad'])} точок поза межами правдоподібності (розд. 8) і {len(S['pts_all']) - len(S['bad']) - len(pts)} повторів однієї точки. "
      f"Культури приведено до 11 проєктних; тверду пшеницю, насінну кукурудзу і пивоварний ячмінь винесено в окреме поле. Тип моделі приведено до фіксованого набору з десяти значень.")
    P("")
    P(mdt(["Країна", "Досліджень", "Рядків", "З повним текстом", "Точок у файлі", "Точок після фільтра", "Дослідів (trial_id)", "з них ≥3 дози",
           "Дослідів у зведених кривих", "Дослідо-років у зведених", "Зведених кривих"],
          [[cn, nst[cn], nrw[cn], f"{nfull[cn]} ({100 * nfull[cn] / nrw[cn]:.0f}%)", npt_file[cn], npt[cn], ntr[cn], ntr3[cn],
            len(inpool[cn]), len(inclu[cn]), npool[cn]] for cn in CNAMES]
          + [["Разом", tot_st, len(rows), f"{sum(nfull.values())}", sum(npt_file.values()), sum(npt.values()), sum(ntr.values()),
              sum(ntr3.values()), sum(len(v) for v in inpool.values()), sum(len(v) for v in inclu.values()), sum(npool.values())]]))
    P("")
    P(f"Із {len(trow)} дослідів у зведені криві не входять: симуляції {excl.get('симуляція', 0)}, врожай у сухій речовині {excl.get('суха речовина', 0)}, "
      f"точки з графіка {excl.get('з графіка', 0)}, середні за роки при наявності окремих років {excl.get('агрегат за роками, окремі роки є', 0)}, "
      f"повтори між статтями і багаторічні середні при наявності окремих років серії {excl.get('повтор між статтями', 0)}. Кожен дослід належить одній комірці (країна × культура × водний режим), тому «дослідів у зведених кривих» є сумою по комірках.")
    P("")
    P("Охоплення за культурами (кількість досліджень; 0 означає «не знайдено»). Пріоритетні культури: пшениця озима, кукурудза, соняшник, ріпак, ячмінь.")
    P("")
    cov = []
    allcrops = CROPS + sorted({r["crop_n"] for r in rows if r["crop_n"] not in CROPS})
    for crop in allcrops:
        cov.append([crop + (" *" if crop in PRIORITY else "")] + [len({r["study"] for r in rows if r["country_name"] == cn and r["crop_n"] == crop}) for cn in CNAMES])
    P(mdt(["Культура (* пріоритетна)"] + CNAMES, cov))
    P("")
    P("Криві підігнано так само, як для України (`02_curves/fit_curves.py`): парабола Y = b0 + b1·N − b2·N² на кожен дослід з не менше ніж трьома дозами, і зведена крива на країну × культуру × водний режим зі спільною формою та окремим зсувом на кожен дослід. "
      "Nmax = b1 / (2·b2). Якщо він лежить далі ніж на 10% за найбільшою випробуваною дозою, це екстраполяція і число не вживається. Межа врожаю пшениці 11 т/га така сама, як в українському огляді. "
      "У зведеній кривій кожен дослідо-рік має вагу 1: 19 сортів на одній ділянці-році не рахуються як 19 незалежних дослідів. Інтервал 5–95% дає bootstrap по дослідо-роках.")
    P("")
    P("**Незалежність даних.** Довготривалі досліди Турда (N×P, пшениця і кукурудза), Ловрін, Секуєні описано в кількох статтях. Для кожного дослідо-року лишаємо одну статтю (з найбільшою кількістю точок), решту виключаємо; багаторічні середні виключаємо, якщо є окремі роки. "
      f"Виключено {excl.get('повтор між статтями', 0)} дослідів-повторів і {excl.get('агрегат за роками, окремі роки є', 0)} середніх. Для порівняння колонка «Nmax за процедурою першої версії» на аркуші «Криві (наші підгонки)» дає результат без дедуплікації і ваг (на виправлених даних); для озимої пшениці Румунії це {rnd((pa.get(('Румунія', 'пшениця озима', 'богара')) or {}).get('nmax_legacy'), 0)} кг/га за {(pa.get(('Румунія', 'пшениця озима', 'богара')) or {}).get('n_legacy')} дослідами проти {rnd((pa.get(('Румунія', 'пшениця озима', 'богара')) or {}).get('nmax'), 0)} кг/га за {(pa.get(('Румунія', 'пшениця озима', 'богара')) or {}).get('n_trials')} дослідами тепер.")
    P("")
    P(f"AE (agronomic efficiency) перераховано для кожного рядка з y0, yN і межами дози як (yN − y0)·1000/ΔN. "
      f"З {len(rows)} рядків перевірено {sum(1 for r in rows if r['ae_calc'] is not None)}; без зауважень {sum(1 for r in rows if r['check'] == 'ок')}, "
      f"з позначками «увага» {sum(1 for r in rows if r['check'] == 'увага')} і «розбіжність» {sum(1 for r in rows if r['check'] == 'розбіжність')}. "
      "Значення не виправлялися, позначки видно на аркуші «Перевірка AE». Медіани AE беруть лише чистий N, інтервал від нульового контролю й рядки без розбіжності; при n < 3 медіану не виводимо.")
    P("")
    comp = [r for r in rows if r.get("y0yN_derivation", "").startswith("обчислено нами")]
    P(f"y0 і yN у рядках, де автор не дає середнього, обчислено нами як середнє по точках (формули в полі «Походження y0/yN» аркуша «Дослідження» і в `fixes_after_audit.md`): {len(comp)} рядків — "
      + ", ".join(f"{r['label']} ({r['crop_n']})" for r in comp) + ".")
    P("")

    # --- країни
    def crop_cells(cn, crop):
        return [(k, v) for k, v in pa.items() if k[0] == cn and k[1] == crop]

    for cn in CNAMES:
        P(f"## {2 + CNAMES.index(cn)}. {cn}")
        P("")
        crows = [r for r in rows if r["country_name"] == cn]
        zc = Counter(r["zone_b"] for r in crows)
        irr = sum(1 for p in pts if p["country_name"] == cn and p["water_n"] == "зрошення")
        nodata_water = sum(1 for p in pts if p["country_name"] == cn and p["water_n"] == "н/д")
        models = Counter(MODEL_UA[r["model_primary"]] for r in crows)
        topsrc = Counter(p["label"] for p in pts if p["country_name"] == cn).most_common(5)
        doi_of = {s["label"]: s["doi"] for s in allst}
        P(f"У {nst[cn]} дослідженнях знайдено {nrw[cn]} рядків, повний текст у {nfull[cn]} з них. "
          f"Точок {npt[cn]} після фільтра (у файлі {npt_file[cn]}), дослідів {ntr[cn]} ({ntr3[cn]} з трьома і більше дозами), у зведених кривих {len(inpool[cn])} дослідів і {len(inclu[cn])} незалежних дослідо-років. Найбільше точок дають "
          + "; ".join(f"{lab} ({n}" + (f", {doi_of[lab]}" if doi_of.get(lab) else "") + ")" for lab, n in topsrc) + ".")
        P("")
        zs = ", ".join(f"{z}: {n}" for z, n in zc.most_common())
        P(f"Зона-аналог за рядками: {zs}. Критерії аналога наведено в розд. 7. Водний режим точок: зрошення {irr}, богара {npt[cn] - irr - nodata_water}, не вказано {nodata_water}. "
          f"Основний тип моделі в рядках: " + ", ".join(f"{m}: {n}" for m, n in models.most_common()) + ".")
        P("")
        tb = []
        for crop in allcrops:
            g = [r for r in crows if r["crop_n"] == crop]
            if not g:
                continue
            tr = crop_trials(trow, cn, crop)
            cells = crop_cells(cn, crop)
            ids = {i for k, v in cells for i in v["sub"]}
            cl = {trow[i]["cluster"] for i in ids}
            k, v = best_pooled(pa, cn, crop)
            ptn = qstr(v["pt_nmax"], 0) if v else "н/д"
            if v:
                ptn += f"; дослідів з ≥3 дозами {v['pt_n3']}"
            tb.append([crop, len({r["study"] for r in g}), len(g), f"{len(tr)} / {len(ids)} / {len(cl)}", ae_str(ae_pool(g)),
                       qstr(nmax_pool(g), 0), ptn, pooled_txt(v) + (f" [{k[2]}]" if k and k[2] != "богара" else "") if v else "кривої немає"])
        P(mdt(["Культура", "Досліджень", "Рядків", "Дослідів: усього / у зведеній / дослідо-років", "AE від 0, кг/кг",
               "Nmax авторів, кг/га", "Nmax окремих дослідів (наші підгонки), кг/га", "Зведений Nmax, кг/га (5–95%), статус і застереження"], tb))
        P("")
        missing = [c for c in CROPS if not any(r["crop_n"] == c for r in crows)]
        nopts = [c for c in CROPS if any(r["crop_n"] == c for r in crows) and not any(p["crop"] == c and p["country_name"] == cn for p in pts)]
        P(f"Культури без знайдених досліджень з дозами N: {', '.join(missing) if missing else 'таких немає'}. "
          + (f"Рядки є, але точок доза → врожай немає для: {', '.join(nopts)}." if nopts else ""))
        P("")
        an = [r for r in crows if len(r["anomaly_note"].strip()) >= 70 and re.search(r"\d", r["anomaly_note"])]
        an.sort(key=lambda r: abs(len(r["anomaly_note"]) - 160))
        an = list({r["label"]: r for r in reversed(an)}.values())[::-1]
        if an:
            P("Застереження авторів рядків (дослівно): " + " ".join(f"{r['label']} ({r['crop_n']}): «{ukr(short(r['anomaly_note'], 230))}»." for r in an[:2]))
            P("")
        if cn == "Румунія":
            v1 = pa.get(("Румунія", "пшениця озима", "богара"))
            if v1 and v1["nmax"]:
                P(f"**Озима пшениця.** Зведений Nmax {v1['nmax']:.0f} кг/га не є рекомендацією. Медіана Nmax окремих дослідів {v1['pt_med']:.0f} (квартилі {v1['pt_q'][0]:.0f}–{v1['pt_q'][1]:.0f}, n={len(v1['pt_nmax'])} із {v1['pt_n3']} дослідів з ≥3 дозами). "
                  f"Медіана найбільшої дози в дослідах {v1['median_top']:.0f}, нижче зведеного Nmax закінчується {100 * v1['share_below']:.0f}% дослідів. "
                  + (f"Крива пласка: ≥98% максимуму врожаю тримається при N {v1['plateau98'][0]:.0f}–{v1['plateau98'][1]:.0f} кг/га, тож точка {v1['nmax']:.0f} нічим не краща за решту цього інтервалу. " if v1["plateau98"] else "")
                  + "Орієнтиром для практики є інтервал, а не одне число.")
                P("")
            P("Точки довготривалих дослідів Турда (N×P) і Ловрін частково перетинаються між статтями; повтори об'єднано (розд. 1).")
        if cn == "Франція":
            P(f"Французькі джерела описують переважно моделі (STICS, EPIC-phase, Azodyn), метод балансу COMIFER/Azobil і критичну криву розведення N (NNI); польових серій доз мало. "
              f"Тому точок мало ({npt[cn]}), а дослідів з трьома і більше дозами {ntr3[cn]} із {ntr[cn]}. Debaeke 1998 (Табл. 7, с. 181) є симуляцією EPIC-phase і не входить у зведені криві. "
              f"Рядків, прочитаних лише за рефератом: {sum(1 for r in crows if r['verif'] != 'full_text')}.")
        if cn == "Болгарія":
            nd = sum(1 for r in crows if "durum" in r["crop_detail_n"])
            rp = [t for t in trow.values() if t["country"] == cn and t["crop"] == "ріпак озимий"]
            P(f"Частину точок дають довготривалі й архівні дослідження (за log_bg.md: Пловдив 1959-2013, архів ІПАЗР 1963-75). Рядків твердої пшениці (durum), віднесених до озимої пшениці: {nd}. "
              f"Озимий ріпак представлений {len({r['study'] for r in crows if r['crop_n'] == 'ріпак озимий'})} дослідженням, дослідів з трьома і більше дозами {sum(1 for t in rp if t['n_doses'] >= 3)} із {len(rp)}. "
              "Для Yordanova 2024 після аудиту виправлено одиниці в 22 точках (було кг/га ÷ 10⁶, стало т/га; див. fixes_after_audit.md).")
        P("")
        P("Графіки зведених кривих (де є не менше трьох дослідів з трьома і більше дозами): " + (", ".join(
            f"`png/{fn}`" for c, cr, w, fn in S["plots"] if c == cn) or "немає") + ".")
        P("")

    # --- фактори
    P("## 5. Фактори, які називають автори")
    P("")
    P(f"Для кожного дослідження кодбук із 21 фактора заповнено за одним правилом для всіх країн: 0 фактор не згадано; 1 фактор описано або названо таким, що впливає; "
      f"2 фактор змінювався в схемі досліду або входить у модель. Нижче кількість досліджень з кодом ≥1 (у дужках код 2). Усього {tot_st} досліджень; у Румунії {nst['Румунія']}, у Франції {nst['Франція']}, у Болгарії {nst['Болгарія']}.")
    P("")
    nch = len(S["recode"])
    chf = Counter(FNAME[c["factor"]] for c in S["recode"])
    P(f"Єдине правило застосовано вдруге до кодів, які виставили три агенти: змінено {nch} кодів у {len({c['rid'] for c in S['recode']})} рядках (аркуш «Зміни кодів факторів»). "
      f"Найчастіше підвищено: " + ", ".join(f"{k} ({v})" for k, v in chf.most_common(5)) + ". "
      f"Знижено один тип випадків: зрошення чи волога з кодом 1 без жодної ознаки в тексті ({sum(1 for c in S['recode'] if c['new'] < c['old'])}). "
      "Різниця між країнами за частотою тепер менше залежить від детальності агента, але лишається різниця в самих джерелах: французькі статті описують методи, румунські і болгарські польові досліди.")
    P("")
    ft = []
    for k in sorted(FKEYS, key=lambda k: -GE(k)):
        f = freqd[k]
        ft.append([FNAME[k], f"{GE(k)} ({G2(k)})"] + [f"{f[f'{cn}: ≥1 (з {nst[cn]})']} ({f[f'{cn}: змінна (2)']})" for cn in CNAMES] + [f["Записів ефекту"]])
    P(mdt(["Фактор", "Усі", "Румунія", "Франція", "Болгарія", "Записів ефекту"], ft))
    P("")
    top5 = sorted([k for k in FKEYS if k != "other"], key=lambda k: -G2(k))[:5]
    P("Найчастіше як змінну (код 2) автори беруть: " + ", ".join(f"{FNAME[k]} ({G2(k)})" for k in top5) + ". "
      f"Тип ґрунту описано в {GE('soil_type')} дослідженнях, але як змінна він є лише в {G2('soil_type')}; "
      f"гранулометрію описано в {GE('texture')}, як змінна вона є в {G2('texture')}. "
      f"Мінеральний N ґрунту навесні (Nmin, RSH) названо у Франції в {freqd['soil_mineral_n_spring']['Франція: ≥1 (з %d)' % nst['Франція']]} з {nst['Франція']} досліджень, у Румунії в {freqd['soil_mineral_n_spring']['Румунія: ≥1 (з %d)' % nst['Румунія']]} з {nst['Румунія']}, у Болгарії в {freqd['soil_mineral_n_spring']['Болгарія: ≥1 (з %d)' % nst['Болгарія']]} з {nst['Болгарія']}. "
      f"Інгібітори нітрифікації згадано в {GE('inhibitors')} дослідженні. Воду, опади, температуру і клімат розібрано окремо в підрозділі 5.1.")
    P("")
    nmis = sum(1 for e in eff if e["cons"])
    P(f"Довга таблиця ефектів («Ефекти факторів» в xlsx) має {len(eff)} унікальних записів (ще {effects_table.dropped} однакових повторів у рядках однієї статті відкинуто; "
      f"до цього рядки Gerasimova 2024 копіювали ефекти тричі). З них {sum(1 for e in eff if e['how'] == 'experiment')} отримано в досліді, "
      f"{sum(1 for e in eff if e['how'] == 'model')} у моделі, {sum(1 for e in eff if e['how'] == 'mentioned')} лише згадано; "
      f"записів, де величина містить число: {sum(1 for e in eff if re.search(r'[0-9]', e['magnitude']))}. Фактор із джерела приводиться до кодбука правилами; {sum(1 for e in eff if not e['mapped'])} записів не збіглися з жодним правилом і потрапили в «Інше». "
      f"Записів, де код у матриці нижчий за спосіб отримання ефекту, після єдиного правила: {nmis}.")
    P("")
    P("Частота факторів рахується по дослідженнях (одна стаття один раз), а не по рядках чи записах ефекту.")
    P("")
    P("Приклади ефектів з числами (дослівно з рядків, одиниці українською; повний перелік в xlsx):")
    P("")
    pe = []
    for code in ["year_weather", "soil_type", "soil_mineral_n_spring", "precursor", "p_k", "cultivar_hybrid", "timing_split", "tillage"]:
        for e in pick_effects(eff, code, 2):
            ref = f"{e['label']}, {e['page']}" + (f", {e['doi']}" if e["doi"] else "")
            pe.append([FNAME[code], f"{e['country']}, {e['crop']}", f"{ukr(short(e['direction'], 110))}; {ukr(short(e['magnitude'], 170))}", ukr(ref)])
    P(mdt(["Фактор", "Країна, культура", "Ефект (напрям; величина)", "Джерело, сторінка"], pe))
    P("")
    P(f"З {sum(1 for e in eff if re.search(r'[0-9]', e['magnitude']))} записів ефекту з числом зсув оптимуму дози або плато прямо названо лише в {sum(1 for e in eff if e['how'] != 'mentioned' and re.search(r'оптим|Nmax|плато', e['direction'] + ' ' + e['magnitude']) and re.search(r'[0-9]', e['magnitude']))}; решта описує вплив фактора на рівень врожаю. Записи про оптимум чи плато (дослівно):")
    P("")
    opt = [e for e in eff if e["how"] != "mentioned" and re.search(r"оптим|Nmax|плато", e["direction"] + " " + e["magnitude"]) and re.search(r"\d", e["magnitude"])]
    seen, orow = set(), []
    for e in opt:
        key = (e["label"], e["magnitude"])
        if key in seen:
            continue
        seen.add(key)
        orow.append([e["name"], f"{e['country']}, {e['crop']}", f"{ukr(short(e['direction'], 100))}; {ukr(short(e['magnitude'], 160))}",
                     ukr(f"{e['label']}, {e['page']}" + (f", {e['doi']}" if e["doi"] else ""))])
    P(mdt(["Фактор", "Країна, культура", "Ефект", "Джерело, сторінка"], orow[:12]))
    P(f"(показано {min(12, len(orow))} із {len(orow)} таких записів)")
    P("")

    # --- 5.1 вода, зрошення, клімат
    P("### 5.1. Волога, зрошення і клімат")
    P("")
    wk = ["precipitation", "temperature", "irrigation_water", "climate_zone", "year_weather"]
    P("Скільки досліджень називають фактор (код ≥1) і скільки варіюють його (код 2):")
    P("")
    P(mdt(["Фактор", "Усі", "Румунія", "Франція", "Болгарія", "Записів ефекту з числом"],
          [[FNAME[k], f"{GE(k)} ({G2(k)})"] + [f"{freqd[k][f'{cn}: ≥1 (з {nst[cn]})']} ({freqd[k][f'{cn}: змінна (2)']})" for cn in CNAMES]
           + [sum(1 for e in eff if e["code"] == k and re.search(r"\d", e["magnitude"]))] for k in wk]))
    P("")
    # зрошення проти богари за нашими підгонками
    wrows = []
    for (cn, crop, w), v in sorted(pa.items()):
        if w != "зрошення":
            continue
        b = pa.get((cn, crop, "богара"))
        for lab, vv in (("богара", b), ("зрошення", v)):
            if vv:
                wrows.append([cn, crop, lab, f"{vv['n_trials']} / {vv['n_clusters']}", rnd(vv["y0_med"], 2) if vv["y0_med"] else "н/д",
                              pooled_txt(vv).replace("максимум не знайдено", "максимуму немає"), f"{vv['ae_curve']:.1f}"])
    P(f"Точки під зрошенням: Румунія {sum(1 for p in pts if p['cc'] == 'ro' and p['water_n'] == 'зрошення')}, Франція {sum(1 for p in pts if p['cc'] == 'fr' and p['water_n'] == 'зрошення')}, Болгарія {sum(1 for p in pts if p['cc'] == 'bg' and p['water_n'] == 'зрошення')}. "
      "Порівняння богари і зрошення за нашими зведеними кривими (де є обидві комірки):")
    P("")
    P(mdt(["Країна", "Культура", "Режим", "Дослідів / дослідо-років", "Медіана y0, т/га", "Зведений Nmax", "AE кривої 0→N*, кг/кг"], wrows) if wrows else "Обох режимів для однієї країни і культури в зведених кривих немає.")
    P("")
    # аналог зони як клімату
    zrows = []
    for (cn, crop, zone, w), v in sorted(pb.items(), key=lambda kv: (CNAMES.index(kv[0][0]), kv[0][1], kv[0][2])):
        if w == "богара" and v["n_trials"] >= 5 and sum(1 for (c2, cr2, z2, w2), v2 in pb.items() if c2 == cn and cr2 == crop and w2 == "богара" and v2["n_trials"] >= 5) >= 2:
            zrows.append([cn, crop, zone, f"{v['n_trials']} / {v['n_clusters']}", pooled_txt(v).replace("максимум не знайдено", "максимуму немає"), f"{v['ae_curve']:.1f}"])
    P("Клімат як зона-аналог: де в одній країні і культурі є дві зони з ≥5 дослідами:")
    P("")
    P(mdt(["Країна", "Культура", "Зона-аналог", "Дослідів / дослідо-років", "Зведений Nmax", "AE кривої 0→N*"], zrows) if zrows else "Таких пар немає.")
    P("")
    # рік: розкид контролю й Nmax між роками на тій самій станції
    yg = defaultdict(list)
    for t in trow.values():
        if not t["multi"] and t["y1"] and not t["excluded"] and t["y0"] is not None:
            yg[(t["country"], t["station"], t["crop"])].append(t)
    yrows = []
    for (cn, stn, crop), ts in yg.items():
        yrs = sorted({t["y1"] for t in ts})
        if len(yrs) >= 3:
            y0s = [t["y0"] for t in ts]
            nms = [t["nmax"] for t in ts if t["nmax"] is not None]
            yrows.append((len(yrs), [cn, stn, crop, f"{yrs[0]}–{yrs[-1]} ({len(yrs)} р.)", f"{min(y0s):.1f}–{max(y0s):.1f}",
                                     f"{min(nms):.0f}–{max(nms):.0f} (n={len(nms)})" if nms else "н/д"]))
    yrows.sort(key=lambda x: -x[0])
    P("Рік як вологість: розкид врожаю без N і Nmax окремих дослідів між роками на тій самій станції (станції з ≥3 роками):")
    P("")
    P(mdt(["Країна", "Станція", "Культура", "Роки", "Врожай без N, т/га (мін–макс)", "Nmax окремих дослідів, кг/га (мін–макс)"], [r for _, r in yrows[:12]]) if yrows else "Станцій з трьома роками немає.")
    P("")
    # числа від авторів
    wkey = {"precipitation", "irrigation_water", "climate_zone", "temperature"}
    cand = [e for e in eff if e["code"] in wkey and e["how"] != "mentioned" and re.search(r"\d", e["magnitude"]) and len(e["magnitude"]) <= 190]
    seenw, wsel = set(), []
    for cn in CNAMES:
        k = 0
        for e in sorted(cand, key=lambda e: (e["code"], len(e["magnitude"]))):
            if e["country"] == cn and (e["label"], e["code"]) not in seenw and k < 7:
                seenw.add((e["label"], e["code"]))
                wsel.append([e["name"], f"{e['country']}, {e['crop']}", f"{ukr(short(e['direction'], 90))}; {ukr(short(e['magnitude'], 170))}", ukr(f"{e['label']}, {e['page']}")])
                k += 1
    P("Числа з джерел про воду, опади, температуру і клімат (дослівно; по 7 записів на країну, повний перелік на аркуші «Ефекти факторів»):")
    P("")
    P(mdt(["Фактор", "Країна, культура", "Ефект", "Джерело"], wsel))
    P("")

    # --- моделі
    P("## 6. Моделі, які використовують автори")
    P("")
    mt = []
    for m in MODEL_SET:
        mt.append([MODEL_UA[m]] + [sum(1 for r in rows if r["country_name"] == cn and r["model_primary"] == m) for cn in CNAMES]
                  + [sum(1 for r in rows if (m in r["model_all"] if m != "none" else r["model_primary"] == "none"))])
    diff = [f"{MODEL_UA[m]}: основний у {sum(1 for r in rows if r['model_primary'] == m)}, серед усіх у {sum(1 for r in rows if m in r['model_all'])}" for m in MODEL_SET if m != "none"
            and sum(1 for r in rows if r["model_primary"] == m) != sum(1 for r in rows if m in r["model_all"])]
    P("Тип моделі в рядку береться один (за пріоритетом: модель культури, метод балансу, критична крива, квадратична з плато, лінійна з плато, квадратична, Мітчерліх, множинна, лінійна). Остання колонка рахує рядки, де цей тип є серед усіх знайдених. "
      "Вона більша за суму по країнах там, де в рядку названо кілька методів і основним став тип із вищим пріоритетом: " + "; ".join(diff) + ".")
    P("")
    P(mdt(["Тип моделі"] + CNAMES + ["Рядків, де є серед усіх"], mt))
    P("")
    neq = {cn: sum(1 for r in rows if r["country_name"] == cn and r["has_eq"]) for cn in CNAMES}
    P(f"Рівняння з коефіцієнтами наведено в {sum(neq.values())} рядках (Румунія {neq['Румунія']}, Франція {neq['Франція']}, Болгарія {neq['Болгарія']}); вони дослівно лежать на аркуші «Рівняння авторів» і не змішуються з нашими підгонками. "
      f"Румунські і болгарські автори здебільшого обмежуються дисперсійним аналізом ({sum(1 for r in rows if r['cc'] in ('ro', 'bg') and r['model_primary'] == 'none')} з {sum(1 for r in rows if r['cc'] in ('ro', 'bg'))} рядків без моделі), а де є регресія, вона квадратична або множинна.")
    P("")
    curve_types = ("quadratic", "quadratic-plateau", "linear-plateau", "Mitscherlich/exponential", "linear regression", "multiple regression")
    crv, seen_eq = [], set()
    for r in rows:
        k_ = (r["label"], r["model_equation"])
        if r["has_eq"] and r["model_primary"] in curve_types and "=" in str(r["model_equation"]) and k_ not in seen_eq:
            seen_eq.add(k_)
            crv.append(r)
    P(f"Авторська крива доза → урожай (є рівняння зі знаком «=» і регресійний тип; однакові рівняння кількох рядків однієї статті подано раз): {len(crv)} записів. Це окрема група від методів балансу, NNI і моделей культури, які не дають кривої відгуку на дозу. "
      f"Ще {sum(1 for r in rows if r['has_eq'] and r['model_primary'] in curve_types) - len(crv)} рядків з регресійним типом мають лише опис коефіцієнтів без рівняння або повторюють наведені.")
    P("")
    P(mdt(["Дослідження", "Культура", "Тип", "Рівняння (дослівно, скорочено)"],
          [[r["label"], r["crop_n"], MODEL_UA[r["model_primary"]], f"`{short(ukr(r['model_equation']), 150)}`"] for r in crv]))
    P("")
    P("Французькі автори працюють іншою логікою: N призначають за балансом (COMIFER, Azobil), стан культури оцінюють через NNI, а відгук на дозу моделюють у STICS, EPIC-phase і Azodyn. Баланс COMIFER у джерелах записано так (дослівно з рядків):")
    P("")
    seen = set()
    for r in rows:
        if r["cc"] == "fr" and "balance method (COMIFER/Azobil)" in r["model_all"] and r["has_eq"]:
            key = (r["label"], r["model_equation"])
            if key in seen:
                continue
            seen.add(key)
            P(f"- {r['label']} ({doi_url(r.get('doi'), r.get('url')) or 'без DOI'}, {r['source_type']}): `{ukr(short(r['model_equation'], 520))}`")
    P("")
    comi = [l for l in (HERE / "log_fr.md").read_text(encoding="utf-8").splitlines() if "Фактори COMIFER" in l]
    if comi:
        P("Перелік членів балансу з журналу log_fr.md: " + short(comi[0].lstrip("- ").rstrip(". "), 260).rstrip(".") + ".")
        P("")
    bal = [e for e in eff if e["cc"] == "fr" and re.search(r"balance|\bP[fi]\b|\bR[fi]\b|\bMh|Nirr|CAU|Ix", e["orig"])]
    seen, brow = set(), []
    for e in bal:
        key = (e["label"], e["orig"])
        if key in seen:
            continue
        seen.add(key)
        brow.append([e["label"], short(e["orig"], 80), ukr(short(e["direction"], 100)), ukr(short(e["magnitude"], 120)), e["page"]])
    P("Ефекти членів балансу, як їх записано в рядках:")
    P("")
    P(mdt(["Джерело", "Член балансу", "Напрям", "Величина", "Сторінка"], brow))
    P("")

    # --- Україна
    P("## 7. Порівняння з Україною (аналог зони)")
    P("")
    P("**Як порівнюємо.** Українські зведення перераховано заново з `02_curves/points_a*.jsonl` лише по точках країни «Україна» тим самим методом (богара). Готовий аркуш `02_curves/nitrogen_curves.xlsx` не взято, бо в зонах він змішує українські точки з аналогами з інших країн, зокрема з 230 румунськими точками (ті самі Kadar 2018, Leonte 2026, Agapie 2026, які тут рахуємо як румунські). "
      "AE береться від 0 до спільної верхньої дози обох наборів: AE на [0, N] = 1000·(b1 − b2·N). Раніше AE брали до найбільшої дози кожного набору, тому вона залежала від плану досліду. Пари з менш ніж 5 дослідами в одному з наборів не порівнюються.")
    P("")
    P("**Критерії зони-аналога.** Робочі межі (довідкові кліматичні діапазони зон України, прийняті для цього огляду; джерела в репозиторії немає, їх слід звірити; глина за SoilGrids, `03_soilgrids/README.md`):")
    P("")
    P(mdt(["Зона", "Річні опади, мм", "Сума T > 10 °C", "Ґрунти і глина"], [[z, f"{a}–{b}", t, soil] for z, (a, b, soil, t) in ZONE_CRIT.items()]))
    P("")
    sc = S["sites"]
    cc_ = Counter(x["Підстава"] for x in sc)
    P(f"Для {len(sc)} станцій (аркуш «Критерії аналога») аналог присвоєно за ґрунтом і річними опадами, якщо автор їх подав. Річні опади в джерелі є для {sum(1 for x in sc if x['Опади в джерелі (фрагмент)'])} станцій; "
      f"для решти аналог спирається на ґрунт і опис автора (впевненість низька). Станцій з опадами поза критерієм зони: {sum(1 for x in sc if 'поза критерієм' in x['Перевірка за критерієм'])}"
      + (" (" + "; ".join(f"{x['Країна']}, {x['Станція']}: {x['Перевірка за критерієм']}" for x in sc if 'поза критерієм' in x['Перевірка за критерієм']) + ")" if any('поза критерієм' in x['Перевірка за критерієм'] for x in sc) else "") + ". "
      "Румунська Степ (Бераган, Олтенія), болгарська Фракійська низовина і французький південь не еквівалентні українському Степу за посушливістю, тому висновки нижче читати як орієнтир, а не еквівалентність.")
    P("")
    cmp_rows, dropped = S["cmp"], S["cmp_dropped"]
    if cmp_rows:
        P(mdt(["Країна", "Культура", "Аналог зони", "Дослідів: наші / дослідо-років / Україна", "Верхня доза: наша / UA", "Спільний діапазон N",
               "AE наша", "AE Україна", "Різниця", "Nmax наш / Україна", "Надійність нашого Nmax"],
              [[r["Країна"], r["Культура"], r["Аналог зони"], f"{r['Дослідів (наші)']} / {r['Дослідо-років (наші)']} / {r['Дослідів (Україна)']}",
                f"{r['Наша верхня доза']} / {r['Українська верхня доза']}", r["Спільний діапазон N, кг/га"], r["AE наша, кг/кг"], r["AE Україна, кг/кг"],
                r["Різниця AE"], f"{r['Nmax наш'] or 'немає'} / {r['Nmax Україна'] or 'немає'}", r["Nmax наш: надійність"]] for r in cmp_rows]))
        P("")
        P("AE в кг/кг на діапазоні від 0 до спільної верхньої дози; «Nmax немає»: максимум за межами доз, на межі або парабола без максимуму. Різниця AE при близьких кривих лежить в межах розкиду між дослідами, тому нижче читаємо її як орієнтир.")
    else:
        P("Жодної пари з ≥ 5 дослідами в обох наборах немає.")
    P("")
    ncov = sum(1 for r in S["trow"].values() if r.get("np_cov")) if "trow" in S else None
    P("Досліди, де доза N змінюється разом з P або K (архівні досліди ІПАЗР Gerasimova 2024a: N60P50 проти N120P100 без нульового N; "
      "Koteva 2013–2014, Карнобат: N70P50K50 … N210P150K150 для пшениці і ячменю, N50P20K20 … N150P80K80 для соняшнику; Lovasz 2023: NPK 16-16-16), до кривих N не входять, бо ефект азоту в них не відокремлено" + (f" (виключено дослідів: {ncov})" if ncov is not None else "") + ". "
      "Раніше вони давали пару «Болгарія, пшениця озима, Лісостеп» з AE 1,0 кг/кг: пласкі пари доз 60/120 змушували спільну параболу загинатися на 78 кг/га. "
      "Після виключення в цій комірці лишаються тільки досліди Божурище (Gerasimova 2022, 2024b), де контроль без N не має P і K, тому за правилом проєкту його відкинуто; "
      "залишаються дві дози (120 і 140), крива не будується і пара не порівнюється. Прямо з таблиць Божурище прибавка від N0 до N120 дає 28–53 кг/кг, але вона включає ефект P і K.")
    P(f"Не порівнювалися пари з менш ніж 5 дослідами в одному з наборів: {len(dropped)} (" + "; ".join(f"{c}, {cr}, {z}: {a} проти {b}" for c, cr, z, a, b in dropped) + ").")
    P("")
    both = [r for r in cmp_rows if r["Nmax наш"] and r["Nmax Україна"]]
    if both:
        P("Максимум у межах доз знайдено в обох наборах у парах: " + "; ".join(f"{r['Країна']}, {r['Культура']}, {r['Аналог зони']}: {r['Nmax наш']} проти {r['Nmax Україна']} кг/га" for r in both) + ".")
    else:
        P("Жодна пара не має максимуму в межах доз в обох наборах, тому порівнюється лише AE на спільному діапазоні.")
    P("")
    P("Загальна картина: доза максимального врожаю в `png/nmax_comparison.png`, AE проти України в `png/ae_comparison.png`.")
    P("")

    # --- прогалини
    P("## 8. Прогалини і доступ до джерел")
    P("")
    P(f"Лише за рефератом або тезами {len({r['study'] for r in absr})} досліджень ({len(absr)} рядків): "
      + ", ".join(sorted({f"{r['label']} ({r['country_name']})" for r in absr})) + ". Усі вони позначені «реферат» у додатку, на аркуші «Джерела (використані)» і в журналах.")
    P("")
    acc = S["access"]
    catc = Counter(a["Причина (категорія)"] for a in acc)
    P("Після відкриття мережі кожного кандидата без витягу перевірено повторно (2026-12-23). Підсумок за причинами:")
    P("")
    P(mdt(["Причина", "Записів"], [[k, v] for k, v in catc.most_common()]))
    P("")
    P("Повна таблиця (джерело, DOI або URL, причина, результат повторної перевірки, статус у огляді):")
    P("")
    P(mdt(["Країна", "Джерело", "DOI або URL", "Причина", "Результат перевірки", "Статус у огляді"],
          [[a["Країна"], a["Джерело"], a["DOI або URL"], a["Причина (категорія)"], a["Деталь і результат повторної перевірки"], a["Статус у огляді"]] for a in acc]))
    P("")
    P("Списки хостів, які відхиляв проксі до відкриття мережі, прибрано: вони більше не відображають стан доступу. Історію зафіксовано в журналах `log_*.md`.")
    P("")
    nc = Counter()
    for t in trow.values():
        if t["n_doses"] < 3:
            nc[t["country"]] += 1
    P("Дослідів з однією або двома дозами, з яких крива не будується: " + ", ".join(f"{cn} {nc[cn]} з {ntr[cn]}" for cn in CNAMES)
      + ". Для Франції це майже всі досліди, тому зведена крива спирається на малу кількість точок.")
    P("")
    bad = S["bad"]
    P(f"Точки поза фільтром (N ≤ 400 кг/га і врожай до межі `fit_curves.py`, пшениця до 11 т/га): {len(bad)}. "
      + "; ".join(f"{p['trial_id']} N{p['n_kg_ha']}: {p['yield_t_ha']} т/га" for p, w in bad)
      + ". Межу 11 т/га лишено такою, як в українському огляді (раніше для цього огляду її піднімали до 14 т/га): це зачепило лише чотири французькі точки пшениці 11.06–12.68 т/га (Habbib 2017, Табл. 1; Bouchard 2022, розд. IV), які звірено з джерелами. На румунські й болгарські криві межа не впливає. "
      "Ці чотири точки реальні, але в криві не входять, тому французька крива лишається на менших врожаях. Точок, не пов'язаних з жодним рядком огляду: " + str(S["unlinked"]) + ".")
    P("")
    P("Звірка підсумків журналів агентів зі скриптом:")
    P("")
    lc = log_checks(S)
    P(mdt(["Країна", "Показник", "Скрипт", "За журналом", "Статус", "Звідки"],
          [[a, b, c, d, "збігається" if c == d else "розбіжність", e] for a, b, c, d, e in lc]))
    P("")
    P(f"Перевірку AE не пройшли або мають позначки {len(S['bad_rows'])} рядків: " + "; ".join(
        f"{b['ID']} {b['Дослідження']} ({ukr(b['Що позначено'])})" for b in S["bad_rows"]) + ".")
    P("")
    P("**Від'ємні прибавки (перевірено 2026-12-23).** ro#6 Agapie 2026, кукурудза, Ловрін, 2025: N0 3,336 т/га, N100 2,577, N150 2,747, N200 2,682 т/га; "
      "врожай з азотом нижчий на 18–23%. Посуха (червень 4,4 мм), автори пояснюють це «haying-off»: азот нарощує листя і витрату води, а води на налив зерна не лишається. "
      "Значення узгоджені з точками і п'ятирічним середнім (N0 4,592, N150 5,406 т/га); повний текст MDPI зараз відмовляє в доступі, тож повторно звірено лише з витягнутими таблицями. "
      "Рядок справжній, лишається як приклад впливу посухи. "
      "bg#16 Koteva 2014, соняшник, Карнобат, 4 сухі роки (1987, 1990, 1994, 2001): контроль 86 кг/да, у Т2 в середньому 81 кг/да (Табл. 4: 1990 Т0 46 кг/да, Т1–Т3 76/67/80%; 2001 Т0 109, 94/92/85%; 1987 Т0 108, 103/95/91%; 1994 Т0 80, 108/111/90%). "
      "Збігається з джерелом, автор сам пише, що в сухі роки ефект добрив від'ємний. Але в цьому досліді P і K зростають разом з N (N50P20K20 … N150P80K80), тому основу AE змінено на NPK. "
      "bg#17 Gerasimova 2024a, пшениця: нульового N немає, порівнюються N60P50 і N120P100 (середнє 8 комірок 3,845 і 3,748 т/га). "
      "Різниця −0,10 т/га лежить у межах розкиду між станціями (від −0,33 до +0,07 т/га), тобто подвоєння дози N і P врожаю не змінило; це не шкода від азоту. Основу AE змінено на NPK. "
      "Разом зі зміною основи досліди Koteva 2013–2014 (пшениця, ячмінь, соняшник) і архівні досліди ІПАЗР виключено зі зведених кривих N.")
    P("")

    # --- висновки
    def pv(cn, crop, w="богара"):
        return pa.get((cn, crop, w))
    ae_med = lambda cn, crop: (lambda a: med(a) if len(a) >= 3 else None)(ae_pool([r for r in rows if r["country_name"] == cn and r["crop_n"] == crop]))
    P("## 9. Висновки")
    P("")
    cl = []
    big = sum(1 for p in pts if p["crop"] in ("пшениця озима", "кукурудза на зерно") and p["cc"] in ("ro", "bg"))
    cl.append(f"Охоплення нерівне. Є {tot_st} досліджень і {len(pts)} точок, з яких {big} ({100 * big / len(pts):.0f}%) припадає на озиму пшеницю і кукурудзу в Румунії та Болгарії. "
              f"У Франції точок {npt['Франція']}, і лише {ntr3['Франція']} з {ntr['Франція']} дослідів мають три дози й більше: французькі джерела здебільшого описують моделі й баланс, польових серій доз у них мало.")
    for cn in CNAMES:
        v = pv(cn, "пшениця озима")
        a_ = ae_med(cn, "пшениця озима")
    v1, v2, v3 = pv("Румунія", "пшениця озима"), pv("Болгарія", "пшениця озима"), pv("Франція", "пшениця озима")
    cl.append(f"Озима пшениця. Зведений Nmax: Румунія {nm_txt(v1)}; Болгарія {nm_txt(v2)}; Франція {nm_txt(v3)}. "
              f"Медіана AE від нуля (лише при n ≥ 3): Румунія {fmt(ae_med('Румунія', 'пшениця озима'), 1)}, Франція {fmt(ae_med('Франція', 'пшениця озима'), 1)}, Болгарія {fmt(ae_med('Болгарія', 'пшениця озима'), 1)} кг/кг. "
              f"Французька оцінка AE спирається на {len(ae_pool([r for r in rows if r['cc'] == 'fr' and r['crop_n'] == 'пшениця озима']))} рядків.")
    m1, m2, m3 = pv("Румунія", "кукурудза на зерно"), pv("Болгарія", "кукурудза на зерно"), pv("Румунія", "кукурудза на зерно", "зрошення")
    cl.append(f"Кукурудза. Румунія, богара: {nm_txt(m1)}; Румунія, зрошення: {nm_txt(m3)}; Болгарія: {nm_txt(m2)}. "
              "Коли максимум лежить за межами випробуваних доз, зведена крива говорить лише про те, що відгук триває до верхньої дози.")
    oth = []
    for crop in ("соняшник", "ріпак озимий", "ячмінь озимий", "ячмінь ярий"):
        for cn in CNAMES:
            v = pv(cn, crop)
            if v:
                oth.append(f"{cn}, {crop}: {nm_txt(v)}, дослідів {v['n_trials']}")
    cl.append("Соняшник, ріпак і ячмінь. Зведені криві є лише для: " + "; ".join(oth) + ". Для решти комбінацій країна × культура зведену криву не побудовано (причини в таблицях країн).")
    cl.append(f"Фактори. Рік і погода є змінною в {G2('year_weather')} з {tot_st} досліджень, опади в {G2('precipitation')}, фосфор і калій у {G2('p_k')}, сорт у {G2('cultivar_hybrid')}. "
              f"Тип ґрунту описано в {GE('soil_type')} дослідженнях, але як змінну його беруть у {G2('soil_type')}, гранулометрію в {G2('texture')}. "
              "Тому вплив ґрунту на Nmax за цими статтями кількісно оцінити не можна, його видно лише в окремих випадках (Houlès 2004, Gerasimova 2024a). Порівняння країн за частотою факторів читати з огляду на те, що французькі статті в основному методичні.")
    cl.append(f"Вода. Опади названо в {GE('precipitation')} дослідженнях, зрошення чи доступну воду в {GE('irrigation_water')}, клімат у {GE('climate_zone')} (підрозділ 5.1). "
              "Кількісно вплив води на Nmax видно лише там, де в одній країні є обидва режими або кілька років на одній станції; числа в підрозділі.")
    cl.append(f"Моделі. У {sum(1 for r in rows if r['cc'] in ('ro', 'bg') and r['model_primary'] == 'none')} з {sum(1 for r in rows if r['cc'] in ('ro', 'bg'))} румунських і болгарських рядків моделі немає; "
              f"авторську криву доза → урожай з рівнянням дають {len(crv)} записів. Французькі роботи працюють із балансом COMIFER (члени Pf, Pi, Ri, Rf, Mh, Mr, Nirr, X, L та інші), NNI і STICS.")
    if both:
        d = [r["Різниця AE"] for r in cmp_rows]
        cl.append(f"Порівняння з Україною. Пар з ≥5 дослідами в обох наборах {len(cmp_rows)}; AE на спільному діапазоні відрізняється від {min(d):+.1f} до {max(d):+.1f} кг/кг, максимум у межах доз в обох наборах лише в {len(both)} парах. "
                  "Зони-аналоги присвоєно за ґрунтом і описом автора, річні опади є не для всіх станцій, тому це орієнтир, а не еквівалентність.")
    else:
        cl.append(f"Порівняння з Україною. Пар з ≥5 дослідами в обох наборах {len(cmp_rows)}; максимум у межах доз в обох наборах немає в жодній, тому порівнюється AE на спільному діапазоні. Зони-аналоги присвоєно за ґрунтом і описом автора, тож це орієнтир, а не еквівалентність.")
    cl.append(f"Прогалини. Лише за рефератом {len({r['study'] for r in absr})} досліджень; повторна перевірка {len(acc)} записів про недоступні джерела дала такі причини: " + ", ".join(f"{k} {v}" for k, v in catc.most_common()) + ". "
              "Для кукурудзи, ячменю і твердої пшениці у Франції та соняшнику в Румунії польових доз у відкритих джерелах не знайдено.")
    for i, t in enumerate(cl, 1):
        P(f"{i}. {t}")
    P("")

    # --- додаток
    P("## Додаток. Список досліджень")
    P("")
    for cn in CNAMES:
        P(f"### {cn} ({nst[cn]})")
        P("")
        for s in sorted([s for s in allst if s["country"] == cn], key=lambda s: s["label"]):
            P(f"- {s['label']}: {', '.join(s['crops'])}; {doi_url(s['doi'], s['url']) or 'без DOI/URL'}; {'повний текст' if s['full'] else 'реферат'}")
        P("")
    (HERE / "review.md").write_text("\n".join(L) + "\n", encoding="utf-8")


def main():
    PNG.mkdir(exist_ok=True)
    rows = prepare_rows(load_rows())
    pts_all, unlinked = load_points(rows)
    recode = recode_factors(rows, pts_all)
    pts, bad = clean_points(pts_all)
    trials, meta, trow, pooled_a, pooled_b = run_fits(pts)
    ua = ukraine()
    studies = study_agg(rows)
    S = dict(rows=rows, pts=pts, pts_all=pts_all, bad=bad, unlinked=unlinked, trials=trials, trow=trow,
             pooled_a=pooled_a, pooled_b=pooled_b, ua=ua, studies=studies, eff=effects_table(rows),
             access=load_access(), recode=recode, sites=site_criteria(rows))
    S["cmp"], S["cmp_dropped"] = compare_ukraine(pooled_b, ua)
    S["ov"] = overview(rows, pts, trow, pooled_a)
    for f in PNG.glob("*.png"):
        f.unlink()
    S["plots"] = []
    for (cn, crop, water), v in pooled_a.items():
        if v["n_trials"] >= 3 and v["n3"] >= 3:
            fn = f"{EN[cn]}_{fc.safe(crop)}_{fc.safe(water)}.png"
            plot_pooled(cn, crop, water, v, PNG / fn)
            S["plots"].append((cn, crop, water, fn))
    plot_nmax(pooled_a, ua, PNG / "nmax_comparison.png")
    plot_ae(S["cmp"], PNG / "ae_comparison.png")
    with open(HERE / "recode_factors.tsv", "w", encoding="utf-8") as f:
        f.write("rid\tcountry\tstudy\tcrop\tfactor\told\tnew\treason\n")
        for c in recode:
            f.write("\t".join(str(c[k]) for k in ("rid", "country", "label", "crop", "factor", "old", "new", "reason")) + "\n")
    write_xlsx(S)
    write_review(S)
    print(f"рядків {len(rows)}, джерел {len(studies)}, точок у файлах {len(pts_all)}, після фільтра {len(pts)} (відкинуто {len(bad)}, без зв'язку з рядком {unlinked}), "
          f"дослідів {len(trow)}, зведених кривих {len(pooled_a)}, PNG зведених {len(S['plots'])}, змінено кодів факторів {len(recode)}")


if __name__ == "__main__":
    main()
