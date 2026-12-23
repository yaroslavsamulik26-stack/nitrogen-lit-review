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
import glob, json, os, re, statistics, sys
from collections import defaultdict

import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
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
    pooled = []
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
        plot_pooled(crop, zone, water, sub, meta, b1, c, b0g, nm if ok else None, why, off)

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


def plot_pooled(crop, zone, water, sub, meta, b1, c, b0g, nm, why, off):
    fig, ax = plt.subplots(figsize=(7, 4.4), dpi=150)
    style(ax)
    nmax_dose = max(t["n"].max() for t in sub.values())
    xs = np.linspace(0, nmax_dose, 200)
    for tid, t in sub.items():
        g = meta[tid]["group"]
        ax.plot(t["n"], t["y"], "o", ms=4, color=COLOR[g], alpha=0.35, mec="white", mew=0.6)
    ends = []
    lines = {g: b0g[g] for g in GROUPS if g in b0g}
    with_ctrl = sum(0 in t["n"] for t in sub.values())
    if with_ctrl * 2 < len(sub):  # контроль N0 має менше половини дослідів: додаємо криву середнього досліду
        lines["середній дослід (медіана зсувів)"] = statistics.median(off.values())
    for g, b0 in lines.items():
        ys = b0 + b1 * xs + c * xs ** 2
        lo = min(t["n"].min() for t in sub.values())
        col = COLOR.get(g, INK2)
        ax.plot(xs[xs >= lo], ys[xs >= lo], color=col, lw=2, ls="--" if g.startswith("серед") else "-")
        if lo > 0:  # нижче найменшої дози даних немає
            ax.plot(xs[xs <= lo], ys[xs <= lo], color=col, lw=1.2, ls=":")
        ends.append((ys[-1], g))
    ends.sort()
    last = -1e9
    for y, g in ends:  # підписи на кінцях ліній без накладання
        yy = max(y, last + (ax.get_ylim()[1] - ax.get_ylim()[0]) * 0.06)
        ax.text(nmax_dose * 1.01, yy, g if g.startswith("серед") else f"після: {g}", color=INK, fontsize=8, va="center")
        last = yy
    from matplotlib.lines import Line2D
    present = [g for g in GROUPS if any(meta[t]["group"] == g for t in sub)]
    ax.legend([Line2D([], [], ls="", marker="o", ms=5, color=COLOR[g], alpha=0.6) for g in present],
              [f"попередник: {g}" for g in present], loc="lower right", fontsize=7, frameon=False)
    if nm:
        ax.axvline(nm, color=INK2, lw=1, ls="--")
        ax.text(nm, ax.get_ylim()[1], f" Nmax ≈ {nm:.0f} кг/га", color=INK, fontsize=8, va="top")
    ax.set_xlabel("Доза N, кг д.р./га", color=INK2, fontsize=9)
    ax.set_ylabel("Врожай, т/га", color=INK2, fontsize=9)
    title = f"{crop}: {zone}, {water}"
    sub_t = f"{len(sub)} дослідів; " + ("лінії: спільна форма, b0 = медіана контролю за попередником" if b0g else "контролю N0 немає: пунктир = середній дослід")
    if b0g and with_ctrl * 2 < len(sub):
        sub_t += f"\nконтроль N0 лише в {with_ctrl} з {len(sub)}: пунктир = середній дослід"
    if why:
        sub_t += f"\n{why}"
    ax.text(0, 1.02, sub_t, transform=ax.transAxes, fontsize=7.5, color=INK2, va="bottom")
    ax.set_title(title, loc="left", color=INK, fontsize=11, pad=12 + 11 * (sub_t.count("\n") + 1))
    ax.set_xlim(0, nmax_dose * 1.35)
    fig.tight_layout()
    fig.savefig(os.path.join(PNG, f"zv_{safe(crop)}_{safe(zone)}_{safe(water)}.png"))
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
