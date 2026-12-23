#!/usr/bin/env python3
"""Перевірка інваріантів після аудиту raw/*.jsonl (поля з audit/AUDIT_SPEC.md).

Запуск: python3 01_ukraine_review/audit/validate.py  → друкує порушення, код виходу 1, якщо є помилки.
"""
import glob, json, re, sys, os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXPECTED = {"a1": 41, "a2": 46, "a3": 35, "a4": 32, "a5": 39, "a6": 30}
NEW = ["y0_t_ha", "yN_t_ha", "n_low", "n_high", "ae_value", "nmax_value", "ae_basis", "anomaly_note"]
YMAX = {"кукурудза": 18, "соняшник": 5.5, "соя": 5.5, "ріпак": 7, "пшениця": 11,
        "ячмінь": 10, "жито": 9, "овес": 9}
AEMAX = {"кукурудза": 60, "соняшник": 20, "соя": 25, "ріпак": 25, "пшениця": 45,
         "ячмінь": 45, "жито": 40, "овес": 40}


def fam(crop):
    c = (crop or "").lower()
    for k in YMAX:
        if k in c:
            return k
    return None


def num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def lead(s):
    m = re.match(r"\s*[≈~]?\s*(-?−?\d+(?:[.,]\d+)?)", str(s or ""))
    return float(m.group(1).replace(",", ".").replace("−", "-")) if m else None


errs, warns = [], []
for f in sorted(glob.glob(os.path.join(ROOT, "raw", "a*.jsonl"))):
    b = os.path.basename(f)[:2]
    lines = open(f, encoding="utf-8").read().splitlines()
    if b in EXPECTED and len(lines) != EXPECTED[b]:
        warns.append(f"{b}: рядків {len(lines)}, було {EXPECTED[b]} (перевір журнал видалень)")
    for i, l in enumerate(lines):
        tag = f"{b}#{i}"
        try:
            r = json.loads(l)
        except Exception as e:
            errs.append(f"{tag}: не JSON ({e})"); continue
        miss = [k for k in NEW if k not in r]
        if miss:
            errs.append(f"{tag}: немає полів {miss}"); continue
        y0, yn, lo, hi, ae = (r[k] for k in ("y0_t_ha", "yN_t_ha", "n_low", "n_high", "ae_value"))
        fm = fam(r.get("crop"))
        if all(num(v) for v in (y0, yn, lo, hi)):
            if hi <= lo:
                errs.append(f"{tag}: n_high {hi} <= n_low {lo}")
            elif num(ae):
                calc = (yn - y0) / (hi - lo) * 1000
                if abs(calc - ae) > 0.15:
                    errs.append(f"{tag}: ae_value {ae} ≠ формула {calc:.2f}")
            else:
                errs.append(f"{tag}: є врожаї й дози, але ae_value порожнє")
            if fm and max(y0, yn) > YMAX[fm]:
                errs.append(f"{tag}: врожай {max(y0, yn)} т/га > межі {YMAX[fm]} для {fm} (одиниці? біомаса?)")
            if min(y0, yn) <= 0:
                errs.append(f"{tag}: врожай <= 0")
        elif num(ae) and r["ae_basis"] == "N":
            warns.append(f"{tag}: ae_value {ae} без повного набору y0/yN/n (звідки?)")
        if num(ae):
            if ae < 0 and not r["anomaly_note"]:
                errs.append(f"{tag}: від'ємна AE {ae} без anomaly_note")
            if fm and ae > AEMAX[fm] and not r["anomaly_note"]:
                errs.append(f"{tag}: AE {ae} > {AEMAX[fm]} без anomaly_note")
            t = lead(r.get("ae_kg_per_kg_n"))
            if t is not None and abs(t - ae) > 0.15 and r["ae_basis"] == "N":
                errs.append(f"{tag}: текст AE починається з {t}, а ae_value {ae}")
        if r["ae_basis"] not in ("N", None) and num(ae):
            if "змішан" not in str(r.get("ae_kg_per_kg_n", "")).lower():
                errs.append(f"{tag}: ae_basis={r['ae_basis']}, а в тексті AE немає «змішане»")
        nm = r["nmax_value"]
        if nm is not None:
            if not num(nm) or not (20 <= nm <= 300):
                errs.append(f"{tag}: nmax_value {nm} поза 20–300")
            t = lead(r.get("agronomic_max_n"))
            if t is not None and num(nm) and abs(t - nm) > 0.5:
                warns.append(f"{tag}: текст стелі починається з {t}, а nmax_value {nm}")
        t = lead(r.get("control_yield_t_ha"))
        if t is not None and num(y0) and num(lo) and lo == 0 and abs(t - y0) > 0.05:
            warns.append(f"{tag}: control_yield_t_ha починається з {t}, а y0 {y0}")

for e in errs:
    print("ПОМИЛКА", e)
for w in warns:
    print("увага  ", w)
print(f"\nпомилок {len(errs)}, попереджень {len(warns)}")
sys.exit(1 if errs else 0)
