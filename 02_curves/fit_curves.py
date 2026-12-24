#!/usr/bin/env python3
"""Квадратичні криві відгуку на азот: Y = b0 + b1·N − b2·N².

Вхід: 02_curves/points_*.jsonl (специфікація в 02_curves/POINTS_SPEC.md).
Вихід: 02_curves/nitrogen_curves.xlsx і 02_curves/png/*.png.

1. Крива на кожен дослід (trial_id), якщо в ньому >= 3 різні дози.
2. Зведена крива на культуру × зону × водний режим: форма (b1, b2) спільна,
   підігнана з фіксованим зсувом на кожен дослід; b0 окремо для групи
   попередника = медіана врожаю в контролі (N = 0) дослідів цієї групи.
   Nmax = b1 / (2·b2) від b0 не залежить, тому однаковий для всіх попередників.
"""
import glob, json, os, re, statistics, sys, textwrap
from collections import defaultdict

import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patheffects as pe
from matplotlib.ticker import FuncFormatter
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PNG = os.path.join(HERE, "png")

# групи попередника за тим, скільки азоту й води він лишає і як рано звільняє поле
G1, G2, G3 = "пар, бобові", "ріпак, колосові, силосна кукурудза", "соняшник, кукурудза на зерно"


def group_of(p):
    pc, txt = p.get("precursor_class", "н/д"), str(p.get("precursor", "")).lower()
    if pc in ("пар", "бобові"):
        return G1
    if "силос" in txt:
        return G2  # збирають рано, поле звільняється як після колосових
    if "кукурудз" in txt and pc in ("зернові", "монокультура"):
        return G3
    if pc in ("зернові", "ріпак", "монокультура"):
        return G2
    if pc in ("соняшник", "технічні інші"):
        return G3
    return "н/д"


GROUPS = [G1, G2, G3, "н/д"]
# перші три слоти перевіреної категоріальної палітри (all-pairs OK) + нейтральний для н/д
COLOR = {G1: "#257de0", G2: "#f47230", G3: "#00b894", "н/д": "#8c8c8c"}
INK, INK2, GRID = "#1f1f1f", "#6b6b6b", "#e6e6e6"
YMAX = {"кукурудза": 18, "соняшник": 5.5, "соя": 5.5, "ріпак": 7, "пшениця": 11,
        "ячмінь": 10, "жито": 9, "овес": 9}


def zone_base(z):
    z = (z or "").replace("аналог:", "").strip()
    for n in ("Лісостеп", "Полісся", "Степ"):
        if n.lower() in z.lower():
            return n
    return "н/д"


def fam(crop):
    for k in YMAX:
        if k in crop.lower():
            return k
    return None


def load():
    pts, bad = [], []
    for f in sorted(glob.glob(os.path.join(HERE, "points_*.jsonl"))):
        for i, line in enumerate(open(f, encoding="utf-8")):
            if not line.strip():
                continue
            try:
                p = json.loads(line)
                n, y = float(p["n_kg_ha"]), float(p["yield_t_ha"])
            except Exception as e:
                bad.append(f"{os.path.basename(f)}:{i} {e}")
                continue
            fm = fam(p.get("crop", ""))
            if n < 0 or n > 400 or y <= 0 or (fm and y > YMAX[fm]):
                bad.append(f"{os.path.basename(f)}:{i} поза межами N={n} Y={y}")
                continue
            p["n"], p["y"] = n, y
            p["zone_b"] = zone_base(p.get("zone"))
            p["water"] = "зрошення" if "зрош" in str(p.get("water", "")).lower() else "богара"
            p["group"] = group_of(p)
            p["src"] = os.path.basename(f)
            pts.append(p)
    # дублікати (та сама точка в двох блоках)
    seen, out = set(), []
    for p in pts:
        k = (p["trial_id"], p["n"], round(p["y"], 3))
        if k not in seen:
            seen.add(k)
            out.append(p)
    return out, bad


def by_trial(pts):
    t = defaultdict(list)
    for p in pts:
        t[p["trial_id"]].append(p)
    for k in t:
        # кілька точок з однією дозою (напр. різні строки) усереднюємо
        d = defaultdict(list)
        for p in t[k]:
            d[p["n"]].append(p["y"])
        t[k] = {"pts": t[k], "n": np.array(sorted(d)), "y": np.array([np.mean(d[n]) for n in sorted(d)])}
    return t


def classify(b0, b1, c, nmax_dose):
    """c = коефіцієнт при N² (для опуклої вниз параболи c < 0, b2 = −c)."""
    if c >= 0:
        return None, "немає спаду віддачі в межах доз: парабола не має максимуму"
    nm = -b1 / (2 * c)
    if nm <= 0:
        return nm, "азот не підвищив врожай (максимум при N ≤ 0)"
    if nm > nmax_dose * 1.1:
        return nm, f"максимум за межами випробуваних доз (> {nmax_dose:.0f}): екстраполяція"
    if nm > nmax_dose * 0.95:
        return nm, "!на межі доз: максимум збігається з найбільшою випробуваною дозою, справжній може бути вищим"
    return nm, ""


def fit_trial(n, y):
    X = np.column_stack([np.ones_like(n), n, n ** 2])
    coef, *_ = np.linalg.lstsq(X, y, rcond=None)
    pred = X @ coef
    ss = ((y - y.mean()) ** 2).sum()
    r2 = 1 - ((y - pred) ** 2).sum() / ss if ss > 0 else float("nan")
    return coef, r2


def fit_pooled(trials):
    """Спільні b1, c; окремий зсув на кожен дослід (фіксовані ефекти)."""
    ids = list(trials)
    rows, ys = [], []
    for j, tid in enumerate(ids):
        for n, y in zip(trials[tid]["n"], trials[tid]["y"]):
            d = np.zeros(len(ids)); d[j] = 1
            rows.append(np.concatenate([d, [n, n ** 2]])); ys.append(y)
    X, Y = np.array(rows), np.array(ys)
    coef, *_ = np.linalg.lstsq(X, Y, rcond=None)
    pred = X @ coef
    # R² усередині дослідів (форма кривої), без внеску зсувів
    within = Y - np.array([trials[ids[int(np.argmax(r[:len(ids)]))]]["y"].mean() for r in rows])
    resid = Y - pred
    r2w = 1 - (resid ** 2).sum() / (within ** 2).sum() if (within ** 2).sum() > 0 else float("nan")
    return coef[-2], coef[-1], dict(zip(ids, coef[:len(ids)])), r2w


def style(ax):
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    for s in ("left", "bottom"):
        ax.spines[s].set_color(INK2)
    ax.tick_params(colors=INK2, labelsize=8)
    ax.grid(axis="y", color=GRID, lw=0.8)
    ax.set_axisbelow(True)


# --- графіки для читача-нефахівця -------------------------------------------------------------
TXT, TXT2, GRID2, DOT, UA_GRAY = "#191919", "#666666", "#e6e6e6", "#bdbdbd", "#555555"
CROP_UA = {"пшениця озима": "озима пшениця", "пшениця яра": "яра пшениця", "ячмінь озимий": "озимий ячмінь",
           "ячмінь ярий": "ярий ячмінь", "ріпак озимий": "озимий ріпак", "ріпак ярий": "ярий ріпак"}


def dec(v, d=1):
    return f"{v:.{d}f}".replace(".", ",").replace("-", "−")


def signed(v):
    return ("+" if v >= 0.05 else "") + dec(0.0 if abs(v) < 0.05 else v)


def plural(n, one, few, many):
    if n % 10 == 1 and n % 100 != 11:
        return f"{n} {one}"
    if 2 <= n % 10 <= 4 and not 12 <= n % 100 <= 14:
        return f"{n} {few}"
    return f"{n} {many}"


def base_style(ax, grid="y"):
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:g}".replace(".", ",")))
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color("#999999")
    ax.tick_params(colors=TXT2, labelsize=8.5)
    ax.grid(axis=grid, color=GRID2, lw=0.8)
    ax.set_axisbelow(True)


def typical_chart(path, head, subtitle, sub, b0, b1, c, nm, color, ci=None, caveats=()):
    """Один «типовий дослід» на тлі всіх точок. head = «Країна, культура»; sub: {trial: {n, y}};
    b0 = медіанний зсув; nm = Nmax (None, якщо максимуму в межах доз немає)."""
    ns = np.concatenate([t["n"] for t in sub.values()])
    ys = np.concatenate([t["y"] for t in sub.values()])
    lo, top = float(ns.min()), float(ns.max())
    f = lambda x: b0 + b1 * x + c * x ** 2
    y0 = float(f(0))
    xmax = max(top, nm or 0) * 1.08
    end = nm or top
    if nm:
        ymx = float(f(nm))
        if nm > top * 0.95:
            take = f"врожай росте майже до найбільшої дози, максимум ≈{nm:.0f} кг N/га"
        else:
            tail = "далі майже не змінюється" if f(top) >= 0.95 * ymx else "далі знижується"
            take = f"врожай росте до ≈{nm:.0f} кг N/га, {tail}"
    elif f(top) - y0 < 0.05:
        take = "прибавки врожаю від азоту не видно"
    else:
        take = f"максимуму не досягнуто до {top:.0f} кг N/га"

    fig = plt.figure(figsize=(8, 5.8), dpi=200, facecolor="white")
    take = re.sub(r"(\d+) кг( N/га)?", lambda m: m.group(0).replace(" ", "\xa0"), take)  # число не відривати від одиниць
    title = textwrap.fill(f"{head}: {take}", 68)
    ty = 0.975 - 0.047 * (title.count("\n") + 1)
    fig.text(0.02, 0.975, title, fontsize=12.5, color=TXT, fontweight="bold", va="top", linespacing=1.25)
    fig.text(0.02, ty - 0.006, subtitle[:1].upper() + subtitle[1:], fontsize=9, color=TXT2, va="top")

    notes = ["Точки: окремі досліди. Лінія: квадратична крива для типового досліду; пунктир: поза випробуваними дозами."]
    second = []
    if ci and nm:
        second.append(f"Інтервал Nmax 5–95 %: {ci[0]:.0f}–{ci[1]:.0f} кг.")
    second.append("Вісь врожаю починається не з нуля.")
    second += list(caveats)
    notes.append(" ".join(second))
    foot = "\n".join(textwrap.fill(t, 118) for t in notes)
    fig.text(0.02, 0.018, foot, fontsize=7.8, color=TXT2, va="bottom", linespacing=1.35)
    bottom = 0.018 + 0.027 * (foot.count("\n") + 1) + 0.085
    ax = fig.add_axes([0.085, bottom, 0.89, ty - 0.06 - bottom])
    base_style(ax)

    rng = max(float(ys.max() - min(ys.min(), y0)), 0.5)
    ymin = max(0.0, min(float(ys.min()), y0) - 0.14 * rng)
    ymax = max(float(ys.max()), float(f(end))) + 0.27 * rng
    ax.set_xlim(-0.025 * xmax, xmax)
    ax.set_ylim(ymin, ymax)
    ax.plot(ns, ys, "o", ms=3.2, color=DOT, alpha=0.6, mec="none", zorder=2)

    halo = [pe.withStroke(linewidth=3.5, foreground="white")]
    box = dict(boxstyle="round,pad=0.35", fc="white", ec="none", alpha=0.92)
    frac = lambda x: (x + 0.025 * xmax) / (1.025 * xmax)

    if nm:
        half = float(np.sqrt(0.02 * f(nm) / -c))
        p1, p2 = max(0.0, nm - half), nm + half
        ax.axvspan(p1, min(p2, xmax), color=color, alpha=0.12, lw=0, zorder=1)
        mid = (p1 + min(p2, xmax)) / 2
        ax.text(min(max(frac(mid), 0.2), 0.8), 0.025, f"≥98 % максимуму: {p1:.0f}–{p2:.0f} кг", transform=ax.transAxes,
                ha="center", va="bottom", fontsize=8.5, color=TXT, bbox=box, zorder=6)

    xs = np.linspace(lo, top, 300)
    ax.plot(xs, f(xs), color=color, lw=2.5, solid_capstyle="round", zorder=4, path_effects=halo)
    if lo > 0:
        x0 = np.linspace(0, lo, 50)
        ax.plot(x0, f(x0), color=color, lw=1.8, ls=":", zorder=4)
    if xmax > top:
        x1 = np.linspace(top, xmax * 0.99, 50)
        ax.plot(x1, f(x1), color=color, lw=1.8, ls=":", zorder=4)

    lead = dict(arrowstyle="-", color="#888888", lw=0.8, shrinkA=0, shrinkB=5)
    ax.plot(0, y0, "o", ms=7, color=color, mec="white", mew=1.2, zorder=5)
    zero = f"без азоту\n≈{dec(y0)} т/га" + ("\n(розрахунок)" if lo > 0 else "")
    ax.annotate(zero, (0, y0), xytext=(0.015, 0.975), textcoords="axes fraction", ha="left", va="top",
                fontsize=9, color=TXT, bbox=box, arrowprops=lead, zorder=6)

    yend = float(f(end))
    ax.plot(end, yend, "o", ms=8 if nm else 7, color=color if nm else "white", mec="white" if nm else color,
            mew=1.5 if nm else 2, zorder=5)
    if nm:
        lab = f"максимум ≈{nm:.0f} кг N/га, {dec(yend)} т/га\nприбавка до «без азоту»: {signed(yend - y0)} т/га"
    else:
        lab = (f"максимуму не досягнуто до {top:.0f} кг\n"
               f"при {top:.0f} кг: {dec(yend)} т/га, прибавка {signed(yend - y0)} т/га")
    fx = frac(end)
    if fx > 0.6:
        tx, ha = min(fx + 0.04, 0.995), "right"
    else:
        tx, ha = max(fx, 0.24), "left"
    ax.annotate(lab, (end, yend), xytext=(tx, 0.975), textcoords="axes fraction", ha=ha, va="top",
                fontsize=9, color=TXT, bbox=box, arrowprops=lead, zorder=6)
    ax.set_xlabel("Доза азоту, кг д.р./га", color=TXT2, fontsize=9.5)
    ax.set_ylabel("Врожай, т/га", color=TXT2, fontsize=9.5)
    fig.savefig(path, facecolor="white")
    plt.close(fig)


def safe(s):
    return re.sub(r"[^\w]+", "_", s, flags=re.U).strip("_")[:80]


def main():
    os.makedirs(PNG, exist_ok=True)
    pts, bad = load()
    trials = by_trial(pts)
    meta = {tid: t["pts"][0] for tid, t in trials.items()}

    # --- 1. криві на дослід ---
    trial_rows = {}
    for tid, t in trials.items():
        m = meta[tid]
        row = {"trial_id": tid, "Культура": m["crop"], "Зона": m["zone_b"], "Країна": m.get("country", ""),
               "Ґрунт": m.get("soil_type", ""), "Попередник": m.get("precursor", ""), "Група попередника": m["group"],
               "Вода": m["water"], "Рік": m.get("year", ""), "P/K фон": m.get("pk_background", ""),
               "Доз": len(t["n"]), "Дози": ", ".join(f"{v:g}" for v in t["n"]),
               "Врожай": ", ".join(f"{v:.2f}" for v in t["y"]), "Y0 (контроль), т/га": None,
               "b0": None, "b1": None, "b2": None, "R²": None, "Nmax, кг/га": None, "Ymax, т/га": None,
               "Примітка до кривої": "", "Джерело": m.get("source_key", ""), "Де в тексті": m.get("anchor", ""),
               "З графіка": "так" if any(p.get("from_figure") for p in t["pts"]) else "",
               "Рядок огляду": m.get("row_id", ""), "Примітка": "; ".join(sorted({p.get("note", "") for p in t["pts"] if p.get("note")}))}
        if 0 in t["n"]:
            row["Y0 (контроль), т/га"] = round(float(t["y"][list(t["n"]).index(0)]), 3)
        if len(t["n"]) >= 3:
            (b0, b1, c), r2 = fit_trial(t["n"], t["y"])
            nm, why = classify(b0, b1, c, t["n"].max())
            row.update({"b0": round(b0, 3), "b1": round(b1, 5), "b2": round(-c, 7), "R²": round(r2, 3),
                        "Примітка до кривої": why})
            if nm is not None and (not why or why.startswith("!")):
                why = why.lstrip("!")
                row["Примітка до кривої"] = why
                row["Nmax, кг/га"] = round(nm)
                row["Ymax, т/га"] = round(b0 + b1 * nm + c * nm ** 2, 2)
            if len(t["n"]) == 3:
                row["Примітка до кривої"] = ("3 дози: парабола проходить точно через точки, R² не інформативний. " + row["Примітка до кривої"]).strip()
        else:
            row["Примітка до кривої"] = "менше 3 доз: крива не будується"
        if m.get("basis") == "DM":
            row["Примітка до кривої"] += " Врожай у сухій речовині."
        if m.get("pk_background") == "змінюється":
            row["Примітка до кривої"] += " P/K вносили лише з N: перша прибавка завищена."
        trial_rows[tid] = row

    # --- 2. зведені криві ---
    # у зведену форму йдуть і дводозові досліди: з фіксованим зсувом кожен дає справжню прибавку.
    # Де P/K вносили лише з N, контрольну точку відкидаємо (вона без P/K), решта точок порівнянні.
    cells = defaultdict(list)
    shape = {}
    for tid, t in trials.items():
        m = meta[tid]
        if m.get("basis") == "DM":
            continue
        n, y = t["n"], t["y"]
        if m.get("pk_background") == "змінюється":
            keep = n > 0
            n, y = n[keep], y[keep]
        if len(n) < 2:
            continue
        shape[tid] = {"n": n, "y": y, "pk_cut": m.get("pk_background") == "змінюється"}
        cells[(m["crop"], m["zone_b"], m["water"])].append(tid)
    pooled, curves = [], []
    for (crop, zone, water), ids in sorted(cells.items()):
        sub = {i: shape[i] for i in ids}
        doses = {float(v) for i in ids for v in sub[i]["n"]}
        if len(ids) < 2 and len(doses) < 3 or len(doses) < 3:
            continue
        b1, c, off, r2w = fit_pooled(sub)
        nmax_dose = max(sub[i]["n"].max() for i in ids)
        nm, why = classify(0, b1, c, nmax_dose)
        ok = nm is not None and (not why or why.startswith("!"))
        why = why.lstrip("!")
        controls = defaultdict(list)
        for i in ids:
            if 0 in sub[i]["n"]:
                controls[meta[i]["group"]].append((float(sub[i]["y"][list(sub[i]["n"]).index(0)]), meta[i].get("source_key")))
        b0g = {g: statistics.median([y for y, _ in v]) for g, v in controls.items()}
        base = {"Культура": crop, "Зона": zone, "Вода": water, "Дослідів": len(ids),
                "з них ≥3 доз": sum(len(sub[i]["n"]) >= 3 for i in ids),
                "з них без контролю (P/K лише з N)": sum(sub[i]["pk_cut"] for i in ids),
                "Точок": sum(len(sub[i]["n"]) for i in ids),
                "Різних доз": len(doses),
                "Джерел": len({meta[i].get("source_key") for i in ids}),
                "b1": round(b1, 5), "b2": round(-c, 7), "R² форми": round(r2w, 3),
                "Nmax, кг/га": round(nm) if ok else None,
                "Максимальна випробувана доза": round(nmax_dose), "Примітка": why}
        for g in GROUPS:
            if g in b0g:
                yr = (b0g[g] + b1 * nm + c * nm ** 2) if ok else None
                base[f"b0 «{g}», т/га (дослідів/джерел)"] = f"{b0g[g]:.2f} ({len(controls[g])}/{len({k for _, k in controls[g]})})"
                base[f"Ymax «{g}», т/га"] = round(yr, 2) if yr else None
        srcs = {g: {k for _, k in v} for g, v in controls.items() if g != "н/д"}
        if len(srcs) >= 2 and not any(len([g for g in srcs if k in srcs[g]]) >= 2 for k in set().union(*srcs.values())):
            base["Примітка"] = ("Групи попередника взято з різних джерел: різниця b0 між ними змішана з різницею полів і років. "
                               "Див. аркуш «Попередник у межах джерела». " + base["Примітка"]).strip()
        base["Дослідження"] = "; ".join(sorted(ids))
        pooled.append((base, sub, b1, c, b0g, nm, why))
        plot_pooled(crop, zone, water, sub, meta, b1, c, nm if ok else None, off)
        curves.append({"crop": crop, "zone": zone, "water": water, "b0": statistics.median(off.values()), "b1": b1, "c": c,
                       "nm": nm if ok else None, "lo": min(t["n"].min() for t in sub.values()), "top": nmax_dose})

    plot_overviews(curves)
    for crop in sorted({meta[t]["crop"] for t in trials}):
        plot_trials(crop, [t for t in trials if meta[t]["crop"] == crop and len(trials[t]["n"]) >= 3], trials, trial_rows)

    paired = precursor_within_source(trials, meta)
    write_xlsx(pts, trial_rows, [p[0] for p in pooled], bad, paired)
    print(f"точок {len(pts)}, дослідів {len(trials)}, з кривою {sum(1 for r in trial_rows.values() if r['b0'] is not None)}, зведених {len(pooled)}, відкинуто {len(bad)}")
    for b in bad:
        print("  відкинуто:", b)


def precursor_within_source(trials, meta):
    """Порівнює врожай без N між групами попередника лише всередині одного джерела й року:
    так поле, ґрунт і погода однакові, і різниця належить попереднику."""
    cell = defaultdict(lambda: defaultdict(list))
    for tid, t in trials.items():
        m = meta[tid]
        if 0 not in t["n"] or m["group"] == "н/д" or m.get("basis") == "DM":
            continue
        y0 = float(t["y"][list(t["n"]).index(0)])
        cell[(m["crop"], m["zone_b"], m.get("source_key", ""), str(m.get("year", "")))][m["group"]].append(y0)
    out = []
    for (crop, zone, src, year), g in sorted(cell.items()):
        if len(g) < 2:
            continue
        means = {k: statistics.mean(v) for k, v in g.items()}
        ref = means.get(G2)
        row = {"Культура": crop, "Зона": zone, "Джерело": src, "Рік": year,
               "Контроль за групами, т/га": "; ".join(f"{k}: {means[k]:.2f} (n={len(g[k])})" for k in GROUPS if k in means)}
        for k in GROUPS[:3]:
            row[f"«{k}» мінус «{G2}», т/га"] = round(means[k] - ref, 2) if (ref is not None and k in means and k != G2) else None
        out.append(row)
    return out


def plot_pooled(crop, zone, water, sub, meta, b1, c, nm, off):
    b0 = statistics.median(off.values())
    n = len(sub)
    foreign = any(meta[t].get("country") not in ("Україна", None, "") for t in sub)
    src = len({meta[t].get("source_key") for t in sub})
    pts = sum(len(t["n"]) for t in sub.values())
    subtitle = " · ".join(["зрошення" if water == "зрошення" else "без зрошення", plural(n, "дослід", "досліди", "дослідів"),
                           plural(src, "джерело", "джерела", "джерел"), plural(pts, "точка", "точки", "точок")])
    caveats = []
    if foreign:
        subtitle += " · Україна та зони-аналоги за кордоном"
    top = max(t["n"].max() for t in sub.values())
    if nm and nm > top * 0.95:
        caveats.append("Максимум на межі доз: орієнтир.")
    if n < 5:
        caveats.append("Дослідів дуже мало: не узагальнювати.")
    head = f"{zone}, {CROP_UA.get(crop, crop)}" + (" (зрошення)" if water == "зрошення" else "")
    typical_chart(os.path.join(PNG, f"zv_{safe(crop)}_{safe(zone)}_{safe(water)}.png"), head, subtitle,
                  sub, b0, b1, c, nm, UA_GRAY, caveats=caveats)


ZCOL = {"Лісостеп": "#222222", "Степ": "#b0760a", "Полісся": "#7b5cb8", "н/д": "#999999"}
OVERVIEWS = [["пшениця озима", "пшениця яра", "ячмінь озимий", "ячмінь ярий"],
             ["кукурудза на зерно", "овес"], ["ріпак озимий", "ріпак ярий"], ["соняшник", "соя"]]
# ручне місце підпису (доза, врожай, вирівнювання), де автоматичне накладається на сусідню криву
LABEL_AT = {("кукурудза на зерно", "Лісостеп", "богара"): (150, 11.55, "right"),
            ("кукурудза на зерно", "Степ", "богара"): (318, 11.0, "left"),
            ("кукурудза на зерно", "Степ", "зрошення"): (205, 10.55, "left")}


def plot_overviews(curves):
    """overview_1..4.png: типові криві по культурах, лінія на зону."""
    for num, crops in enumerate(OVERVIEWS, 1):
        rows = (len(crops) + 1) // 2
        height = 0.9 + 3.3 * rows + 0.55
        fig, axes = plt.subplots(rows, 2, figsize=(8, height), dpi=200, squeeze=False, facecolor="white")
        for ax, crop in zip(axes.flat, crops):
            base_style(ax)
            ends = []
            items = [v for v in curves if v["crop"] == crop]
            xmax = max((v["top"] for v in items), default=100)
            for v in items:
                col, ls = ZCOL.get(v["zone"], "#999999"), "-" if v["water"] == "богара" else "--"
                f = lambda x, v=v: v["b0"] + v["b1"] * x + v["c"] * x ** 2
                xs = np.linspace(v["lo"], v["top"], 200)
                ax.plot(xs, f(xs), color=col, lw=2.2, ls=ls)
                if v["lo"] > 0:
                    x0 = np.linspace(0, v["lo"], 40)
                    ax.plot(x0, f(x0), color=col, lw=1.4, ls=":")
                if v["nm"] and v["nm"] <= v["top"]:
                    ax.plot(v["nm"], f(v["nm"]), "o", ms=7, color=col, mec="white", mew=1.2)
                name = v["zone"] + (", зрош." if v["water"] != "богара" else "")
                ends.append([float(f(v["top"])), v["top"], name, col, LABEL_AT.get((crop, v["zone"], v["water"]))])
            ax.set_xlim(0, xmax * 1.55)
            ax.margins(y=0.12)
            y1, y2 = ax.get_ylim()
            gap = (y2 - y1) * 0.085
            ends.sort()
            last = -1e9
            for y, x, name, col, at in ends:  # підписи на кінцях ліній без накладання
                if at:
                    lx, ly, ha = at
                else:
                    lx, ly, ha = x + xmax * 0.06, max(y, last + gap), "left"
                    last = ly
                ax.annotate(name, (x, y), xytext=(lx, ly), textcoords="data", va="center", ha=ha, fontsize=8.5,
                            color=TXT, arrowprops=dict(arrowstyle="-", color=col, lw=0.8, shrinkA=0, shrinkB=2))
            ax.set_ylim(y1, max(y2, last + gap / 2))
            ax.set_title(CROP_UA.get(crop, crop).capitalize(), loc="left", fontsize=11, color=TXT, fontweight="bold")
            ax.set_xlabel("Доза азоту, кг д.р./га", color=TXT2, fontsize=8.5)
            ax.set_ylabel("Врожай, т/га", color=TXT2, fontsize=8.5)
        for ax in list(axes.flat)[len(crops):]:
            ax.axis("off")
        fig.text(0.02, 1 - 0.12 / height, "Типовий відгук урожаю на азот за зонами", fontsize=13, fontweight="bold", color=TXT, va="top")
        fig.text(0.02, 1 - 0.45 / height, "Україна та зони-аналоги. Крапка: доза максимального врожаю; без крапки: максимуму не досягнуто.",
                 fontsize=9, color=TXT2, va="top")
        fig.text(0.02, 0.1 / height, "Суцільна лінія: без зрошення; штрихова: зрошення; дрібний пунктир: поза випробуваними дозами.\n"
                 "Осі врожаю починаються не з нуля і різні для культур.", fontsize=8, color=TXT2, va="bottom")
        fig.tight_layout(rect=(0, 0.55 / height, 1, 1 - 0.75 / height), h_pad=2.0, w_pad=1.5)
        fig.savefig(os.path.join(HERE, f"overview_{num}.png"), facecolor="white")
        plt.close(fig)


def plot_trials(crop, ids, trials, rows):
    if not ids:
        return
    k = len(ids)
    cols = min(4, k)
    rws = (k + cols - 1) // cols
    fig, axes = plt.subplots(rws, cols, figsize=(3.2 * cols, 2.6 * rws), dpi=130, squeeze=False)
    for ax, tid in zip(axes.flat, sorted(ids)):
        style(ax)
        t, r = trials[tid], rows[tid]
        ax.plot(t["n"], t["y"], "o", ms=5, color=INK2, mec="white", mew=0.6)
        if r["b0"] is not None:
            xs = np.linspace(0, t["n"].max(), 100)
            ax.plot(xs, r["b0"] + r["b1"] * xs - r["b2"] * xs ** 2, color="#257de0", lw=2)
            if r["Nmax, кг/га"]:
                ax.axvline(r["Nmax, кг/га"], color=INK2, lw=0.8, ls="--")
        lab = f'{tid[:38]}\n{r["Зона"]}, {r["Вода"]}; Nmax {r["Nmax, кг/га"] or "—"}'
        ax.set_title(lab, fontsize=7, color=INK, loc="left")
    for ax in list(axes.flat)[k:]:
        ax.axis("off")
    fig.supxlabel("Доза N, кг д.р./га", fontsize=9, color=INK2)
    fig.supylabel("Врожай, т/га", fontsize=9, color=INK2)
    fig.tight_layout()
    fig.savefig(os.path.join(PNG, f"doslidy_{safe(crop)}.png"))
    plt.close(fig)


def sheet(ws, rows, widths=None):
    if not rows:
        ws.append(["немає даних"]); return
    hdr = list(dict.fromkeys(k for r in rows for k in r))
    ws.append(hdr)
    for r in rows:
        ws.append([r.get(h) for h in hdr])
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDE7D0")
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for i, h in enumerate(hdr, 1):
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, min(max(10, len(h) + 2), 30))
    ws.freeze_panes = "B2"; ws.auto_filter.ref = ws.dimensions


def write_xlsx(pts, trial_rows, pooled, bad, paired):
    wb = Workbook()
    ws = wb.active; ws.title = "Зведені криві"
    sheet(ws, pooled, {"Примітка": 40, "Дослідження": 60})
    sheet(wb.create_sheet("Криві по дослідах"),
          sorted(trial_rows.values(), key=lambda r: (r["Культура"], r["Зона"], r["trial_id"])),
          {"trial_id": 40, "Примітка до кривої": 45, "Примітка": 40, "Джерело": 30, "Дози": 25, "Врожай": 30})
    keys = ["trial_id", "row_id", "crop", "zone", "country", "site", "soil_type", "precursor", "precursor_class", "water",
            "year", "n_kg_ha", "yield_t_ha", "basis", "pk_background", "n_form_timing", "anchor", "from_figure", "source_key", "note"]
    sheet(wb.create_sheet("Точки"), [{k: p.get(k) for k in keys} for p in pts], {"trial_id": 40, "note": 40, "anchor": 25})
    sheet(wb.create_sheet("Попередник у межах джерела"), paired, {"Джерело": 30, "Контроль за групами, т/га": 60})
    m = wb.create_sheet("Методика")
    for line in (__doc__ or "").splitlines() + ["", "Відкинуті точки:"] + bad:
        m.append([line])
    m.column_dimensions["A"].width = 130
    wb.save(os.path.join(HERE, "nitrogen_curves.xlsx"))


if __name__ == "__main__":
    main()
