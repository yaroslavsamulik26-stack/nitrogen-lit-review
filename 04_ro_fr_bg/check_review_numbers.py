#!/usr/bin/env python3
"""Незалежна перевірка чисел у review.md за ro_fr_bg_review.xlsx (читає лише xlsx і review.md, скрипт збірки не імпортує).

Запуск: python3 -I 04_ro_fr_bg/check_review_numbers.py
"""
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
md = (HERE / "review.md").read_text(encoding="utf-8")
wb = load_workbook(HERE / "ro_fr_bg_review.xlsx", read_only=True, data_only=True)
CN = ["Румунія", "Франція", "Болгарія"]
fails, oks = [], 0


def sheet(name, header_row=1):
    rows = list(wb[name].iter_rows(values_only=True))
    h = rows[header_row - 1]
    return [dict(zip(h, r)) for r in rows[header_row:] if any(v is not None for v in r)]


def tables(text):
    """Усі md-таблиці як (заголовок, рядки)."""
    out, cur = [], None
    for line in text.splitlines():
        if line.startswith("|"):
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if cur is None:
                cur = [cells, []]
            elif all(re.fullmatch(r":?-+:?", c) for c in cells):
                continue
            else:
                cur[1].append(cells)
        else:
            if cur:
                out.append(cur)
            cur = None
    if cur:
        out.append(cur)
    return out


def check(name, a, b):
    global oks
    if str(a) == str(b):
        oks += 1
    else:
        fails.append(f"{name}: review.md {a} != xlsx {b}")


T = tables(md)
find = lambda first: next(t for t in T if t[0][0] == first)

# 1. таблиця охоплення
rows_sh = sheet("Дослідження")
mat = sheet("Фактори (матриця)", header_row=5)
pts = sheet("Точки")
trl = sheet("Криві по дослідах")
cur = sheet("Криві (наші підгонки)")
t = find("Країна")
hdr = t[0]
for r in t[1]:
    cn = r[0]
    if cn == "Разом":
        continue
    d = dict(zip(hdr, r))
    nrows = sum(1 for x in rows_sh if x["Країна"] == cn)
    nst = sum(1 for x in mat if x["Країна"] == cn)
    npt = sum(1 for x in pts if x["Країна"] == cn)
    tr = [x for x in trl if x["Країна"] == cn]
    pooled = [x for x in cur if x["Рівень"] == "країна × культура × вода" and x["Країна"] == cn]
    check(f"{cn} досліджень", d["Досліджень"], nst)
    check(f"{cn} рядків", d["Рядків"], nrows)
    check(f"{cn} точок після фільтра", d["Точок після фільтра"], npt)
    check(f"{cn} trial_id", d["Дослідів (trial_id)"], len(tr))
    check(f"{cn} ≥3 дози", d["з них ≥3 дози"], sum(1 for x in tr if x["Доз"] >= 3))
    check(f"{cn} дослідів у зведених", d["Дослідів у зведених кривих"], sum(x["Дослідів"] for x in pooled))
    check(f"{cn} зведених кривих", d["Зведених кривих"], len(pooled))
    cl = {x["Дослідо-рік (cluster)"] for x in tr if not x["Виключено зі зведеної"] and x["Доз"] >= 2}
    full = sum(1 for x in rows_sh if x["Країна"] == cn and x["Верифікація"] == "full_text")
    check(f"{cn} повний текст", d["З повним текстом"].split()[0], full)
tot = next(r for r in t[1] if r[0] == "Разом")
check("Разом досліджень", tot[1], len(mat))
check("Разом рядків", tot[2], len(rows_sh))
check("Разом точок після фільтра", tot[5], len(pts))
check("Разом trial_id", tot[6], len(trl))

# 2. частоти факторів
fr = {x["Фактор"]: x for x in sheet("Фактори (частота)")}
t = find("Фактор")
for r in t[1][:21]:
    name = r[0]
    if name not in fr:
        continue
    x = fr[name]
    ge = [v for k, v in x.items() if k.startswith("Усі: згадано або змінна")][0]
    check(f"фактор {name} усі", r[1], f"{ge} ({x['Усі: змінна (2)']})")
    for i, cn in enumerate(CN):
        a = [v for k, v in x.items() if k.startswith(f"{cn}: ≥1")][0]
        check(f"фактор {name} {cn}", r[2 + i], f"{a} ({x[f'{cn}: змінна (2)']})")
    check(f"фактор {name} записів ефекту", r[5], x["Записів ефекту"])
# студії: максимум з матриці
FK = [c for c in mat[0] if isinstance(c, str) and "\n" in c]
for c in FK:
    nm = c.split("\n")[1]
    if nm in fr:
        n1 = sum(1 for x in mat if (x[c] or 0) >= 1)
        n2 = sum(1 for x in mat if (x[c] or 0) == 2)
        ge = [v for k, v in fr[nm].items() if k.startswith("Усі: згадано або змінна")][0]
        check(f"матриця {nm} ≥1", n1, ge)
        check(f"матриця {nm} =2", n2, fr[nm]["Усі: змінна (2)"])

# 3. ефекти
eff = sheet("Ефекти факторів")
m = re.search(r"має (\d+) унікальних записів \(ще (\d+).*?З них (\d+) отримано в досліді, (\d+) у моделі, (\d+) лише згадано; записів, де величина містить число: (\d+)", md, re.S)
cnt = Counter(e["Як отримано"] for e in eff)
check("ефектів усього", m.group(1), len(eff))
check("ефектів дослід", m.group(3), cnt["дослід (змінна)"])
check("ефектів модель", m.group(4), cnt["модель"])
check("ефектів згадано", m.group(5), cnt["згадано"])
check("ефектів із числом", m.group(6), sum(1 for e in eff if re.search(r"\d", str(e["Величина"] or ""))))
# дублікатів немає в таблиці
keys = Counter((e["Дослідження"], e["Фактор (як у джерелі)"], e["Як отримано"], e["Напрям"], e["Величина"], e["Сторінка/таблиця"]) for e in eff)
check("дублікатів ефектів у xlsx", 0, sum(v - 1 for v in keys.values() if v > 1))

# 4. країни: зведений Nmax у таблицях і в висновках
poolA = {(x["Країна"], x["Культура"], x["Вода"]): x for x in cur if x["Рівень"] == "країна × культура × вода"}
for cn in CN:
    sec = md.split(f"## {2 + CN.index(cn)}. {cn}")[1].split("\n## ")[0]
    tb = tables(sec)[0]
    for r in tb[1]:
        crop = r[0]
        key = next((k for k in poolA if k[0] == cn and k[1] == crop and k[2] == "богара"), None) or next((k for k in poolA if k[0] == cn and k[1] == crop), None)
        last = r[-1]
        if key is None:
            check(f"{cn} {crop} зведена", last, "кривої немає")
            continue
        x = poolA[key]
        if x["Nmax, кг/га"] is None:
            check(f"{cn} {crop} Nmax", "максимуму немає" in last, True)
            check(f"{cn} {crop} верхня доза", f"найбільша доза {x['Макс. доза']:.0f}" in last, True)
        else:
            check(f"{cn} {crop} Nmax", last.startswith(f"{x['Nmax, кг/га']:.0f}"), True)
            if x["≥98% макс. врожаю при N, від"] is not None and x["≥98% макс. врожаю при N, до"] is not None and "плато пласке" in last:
                check(f"{cn} {crop} плато98", f"N {x['≥98% макс. врожаю при N, від']:.0f}–{x['≥98% макс. врожаю при N, до']:.0f}" in last, True)
        # дослідів: усього / у зведеній / дослідо-років
        tot_, inp, clu = [int(v) for v in re.findall(r"\d+", r[3])[:3]]
        trs = [z for z in trl if z["Країна"] == cn and z["Культура"] == crop]
        check(f"{cn} {crop} дослідів усього", tot_, len(trs))
        incells = [z for z in trs if not z["Виключено зі зведеної"] and z["Доз"] >= 2]
        check(f"{cn} {crop} дослідів у зведеній", inp, sum(v["Дослідів"] for k, v in poolA.items() if k[0] == cn and k[1] == crop))

# 5. доступ
acc = sheet("Доступ до джерел")
catc = Counter(a["Причина (категорія)"] for a in acc)
sec = md.split("Підсумок за причинами:")[1].split("Повна таблиця")[0]
for r in tables(sec)[0][1]:
    check(f"доступ {r[0]}", r[1], catc[r[0]])
check("доступ записів", len(acc), len(tables(md.split("Повна таблиця")[1])[0][1]))

# 6. порівняння з Україною
cmpx = sheet("Україна (порівняння)")
sec = md.split("## 7.")[1].split("## 8.")[0]
tb = [t for t in tables(sec) if t[0][0] == "Країна" and "AE наша" in t[0]][0]
check("пар з Україною", len(tb[1]), len(cmpx))
for r, x in zip(tb[1], cmpx):
    check(f"UA {x['Країна']} {x['Культура']} {x['Аналог зони']} AE", tuple(round(float(v), 1) for v in (r[6], r[7], r[8])),
          tuple(round(float(v), 1) for v in (x["AE наша, кг/кг"], x["AE Україна, кг/кг"], x["Різниця AE"])))
    check(f"UA {x['Країна']} {x['Культура']} діапазон", r[5], x["Спільний діапазон N, кг/га"])

# 7. звірка з журналами
sec = md.split("Звірка підсумків журналів агентів зі скриптом:")[1].split("Перевірку AE")[0]
for r in tables(sec)[0][1]:
    check(f"журнал {r[0]} {r[1]}", r[4], "збігається")
    check(f"журнал {r[0]} {r[1]} числа", r[2], r[3])

# 8. висновки: Nmax озимої пшениці
for cn in CN[:3]:
    x = poolA.get((cn, "пшениця озима", "богара"))
    if x and x["Nmax, кг/га"] is not None:
        check(f"висновок {cn} пшениця", f"{cn} {x['Nmax, кг/га']:.0f} кг/га" in md, True)

# 9. політика перевірки: кількості в тексті
m = re.search(r"У файлах `points` лежить (\d+) точок; (\d+) з них пройшли фільтр і дають (\d+) дослідів", md)
check("точок у файлі", m.group(1), sum(1 for _ in open(HERE / "points" / "ro.jsonl")) + sum(1 for _ in open(HERE / "points" / "fr.jsonl")) + sum(1 for _ in open(HERE / "points" / "bg.jsonl")))
check("точок після фільтра", m.group(2), len(pts))
check("дослідів", m.group(3), len(trl))

print(f"перевірок пройдено: {oks}, розбіжностей: {len(fails)}")
for f in fails:
    print("РОЗБІЖНІСТЬ:", f)
sys.exit(1 if fails else 0)
