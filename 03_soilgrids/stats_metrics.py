#!/usr/bin/env python3
"""Механічна статистика по растрах SoilGrids: лише числа, без інтерпретації.

Побудова grid і читання растрів — з soilgrids_oblasts.py (імпорт, сам той файл не змінюється).
Вихід: 03_soilgrids/stats/*.csv (UTF-8, кома, крапка як десятковий роздільник).
Запуск: python3 03_soilgrids/stats_metrics.py
"""
import os
import sys

import numpy as np
import pandas as pd
from rasterio.features import geometry_mask
from shapely.geometry import mapping

import soilgrids_oblasts as S
import worldcover_mask as WC

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "stats")
ZONES = ["Полісся", "Лісостеп", "Степ", "Карпати і Прикарпаття"]
ZONE_ORDER = {z: i for i, z in enumerate(ZONES)}
RAW_PROPS = ["nitrogen", "soc", "clay", "sand", "bdod", "wv0033", "wv1500"]
UNITS = {"nitrogen": "г/кг", "soc": "г/кг", "clay": "%", "sand": "%", "bdod": "г/см³",
         "wv0033": "об.%", "wv1500": "об.%"}
NKEY = "N загальний, г/кг"
AWC_SG = "Доступна волога 5–30 см, мм"
AWC_SR = "Доступна волога 5–30 см за Saxton–Rawls 2006, мм"
HUMUS = "Гумус (SOC×1,724), %"
CN = "C:N"
SAND = "Пісок, %"
CLAY = "Глина, %"


def zone_of(k):
    return S.ZONE.get(k, "?")


def build():
    for p in S.PROPS:
        for d, _ in S.DEPTHS:
            f = os.path.join(S.RAW, f"{p}_{d}.tif")
            if not os.path.exists(f):
                sys.exit(f"немає растра {f}")
    layers = {p: {d: S.read(p, d)[0] for d, _ in S.DEPTHS} for p in S.PROPS}
    _, tr = S.read("nitrogen", "0-5cm")
    grid = S.make_grid(layers, tr)  # та сама побудова, що й у soilgrids_oblasts.main(): шар 5–30 см
    obl = S.oblasts()
    label = np.full((S.H, S.W), "", dtype=object)
    for k, geom in obl.items():
        m = ~geometry_mask([mapping(geom)], out_shape=(S.H, S.W), transform=tr, all_touched=False)
        label[m] = k
    return grid, layers, label


def stats(s):
    s = pd.Series(s, dtype="float64").dropna()
    n = len(s)
    mean = s.mean()
    sd = s.std(ddof=1)
    return {"n пікселів": n, "середнє": mean, "медіана": s.median(),
            "P10": s.quantile(0.10), "P25": s.quantile(0.25), "P75": s.quantile(0.75), "P90": s.quantile(0.90),
            "стандартне відхилення": sd, "CV %": 100 * sd / mean if mean else np.nan}


def write_csv(df, name):
    df.round(4).to_csv(os.path.join(OUT, name), index=False, encoding="utf-8", lineterminator="\n")
    print(f"{name}: {len(df)} рядків")


def main():
    os.makedirs(OUT, exist_ok=True)
    grid, layers, label = build()
    base = (label != "") & np.isfinite(grid[NKEY])
    keys = list(grid)
    names = label[base]
    df = pd.DataFrame({"oblast_key": names,
                       "Область": [S.UA_NAME.get(k, k) for k in names],
                       "Зона": [zone_of(k) for k in names]})
    for key in keys:
        df[key] = grid[key][base]

    # 1. zone_metrics.csv
    rows = []
    for z in ZONES:
        sub = df[df["Зона"] == z]
        for key in keys:
            rows.append({"Зона": z, "Показник": key, **stats(sub[key])})
    write_csv(pd.DataFrame(rows), "zone_metrics.csv")

    # 2. oblast_metrics.csv
    rows = []
    obl_list = sorted(df["oblast_key"].unique(), key=lambda k: (ZONE_ORDER.get(zone_of(k), 9), S.UA_NAME.get(k, k)))
    for k in obl_list:
        sub = df[df["oblast_key"] == k]
        for key in keys:
            rows.append({"Область": S.UA_NAME.get(k, k), "Зона": zone_of(k),
                         "Міський анклав (не для рейтингів)": "так" if k in ("ua-kc", "ua-sc") else "ні",
                         "Показник": key, **stats(sub[key])})
    write_csv(pd.DataFrame(rows), "oblast_metrics.csv")

    # 3. corr_spearman.csv (вся Україна) і по трьох зонах (повні випадки по всіх показниках)
    complete = df[keys].dropna()
    write_csv(complete.corr(method="spearman").rename_axis("Показник").reset_index(), "corr_spearman.csv")
    for z in ["Полісся", "Лісостеп", "Степ"]:
        c = df[df["Зона"] == z][keys].dropna()
        write_csv(c.corr(method="spearman").rename_axis("Показник").reset_index(), f"corr_spearman_{z}.csv")

    # 4. depth_profile.csv: медіана сирих показників у звичних одиницях по шарах і зонах
    rows = []
    for z in ZONES:
        sel = (base & np.isin(label, [k for k in obl_list if zone_of(k) == z]))
        for p in RAW_PROPS:
            for d, _ in S.DEPTHS:
                v = layers[p][d][sel]
                v = v[np.isfinite(v)]
                rows.append({"Зона": z, "Показник": p, "Одиниця": UNITS[p], "Шар": d.replace("cm", " см"),
                             "n пікселів": int(v.size), "медіана": float(np.median(v)) if v.size else np.nan})
    write_csv(pd.DataFrame(rows), "depth_profile.csv")

    # 5. awc_compare.csv
    sg_all, sr_all = grid[AWC_SG], grid[AWC_SR]
    rows = []
    for k in obl_list:
        sel = label == k
        sg = sg_all[sel & base]
        sr = sr_all[sel & base]
        ok = np.isfinite(sg) & np.isfinite(sr)
        msg, msr = float(np.nanmedian(sg[ok])), float(np.nanmedian(sr[ok]))
        rows.append({"Область": S.UA_NAME.get(k, k), "Зона": zone_of(k), "n пікселів": int(ok.sum()),
                     "медіана SoilGrids, мм": msg, "медіана Saxton–Rawls, мм": msr,
                     "різниця (SoilGrids − S–R), мм": msg - msr,
                     "частка пікселів SoilGrids > S–R, %": 100 * float(np.mean(sg[ok] > sr[ok]))})
    write_csv(pd.DataFrame(rows), "awc_compare.csv")

    # 6. sanity.csv
    rows = []
    for z in ZONES:
        sub = df[df["Зона"] == z]
        def share(s, cond):
            s = s.dropna()
            return 100 * float(cond(s).mean()) if len(s) else np.nan
        rows.append({"Зона": z, "n пікселів": len(sub),
                     "гумус >8 %": share(sub[HUMUS], lambda s: s > 8),
                     "C:N >12": share(sub[CN], lambda s: s > 12),
                     "пісок >50 %": share(sub[SAND], lambda s: s > 50),
                     "глина >40 %": share(sub[CLAY], lambda s: s > 40)})
    write_csv(pd.DataFrame(rows), "sanity.csv")

    # 7. маска ріллі WorldCover
    cropland_outputs(grid, layers, label, base, obl_list)


def cropland_outputs(grid, layers, label, base, obl_list):
    """Рілля (WorldCover клас 40) і ліс (клас 10): медіани по зонах і областях, порівняння, чутливість 50/70 %."""
    wc = WC.load()
    crop, tree = wc["crop"], wc["tree"]
    keys = list(grid)
    ratio = {"N 0–5 / 5–30 см": layers["nitrogen"]["0-5cm"] / grid[NKEY],
             "SOC 0–5 / 5–30 см": layers["soc"]["0-5cm"] / grid["SOC, г/кг"]}
    inz = lambda z: base & np.isin(label, [k for k in obl_list if zone_of(k) == z])
    # 1. cropland_zone_metrics.csv: пороги 50 і 70 %
    rows = []
    for thr in (0.5, 0.7):
        for z in ZONES:
            zm = inz(z)
            kept = zm & (crop > thr)
            for key in keys:
                rows.append({"Поріг ріллі, %": int(thr * 100), "Зона": z, "Показник": key,
                             "комірок у зоні": int(zm.sum()), "комірок ріллі": int(kept.sum()),
                             "частка комірок ріллі, %": 100 * kept.sum() / max(zm.sum(), 1),
                             **stats(grid[key][kept])})
    write_csv(pd.DataFrame(rows), "cropland_zone_metrics.csv")
    # 2. cropland_oblast_metrics.csv (поріг 50 %)
    rows = []
    for k in obl_list:
        om = base & (label == k)
        kept = om & (crop > 0.5)
        for key in keys:
            rows.append({"Область": S.UA_NAME.get(k, k), "Зона": zone_of(k), "Показник": key,
                         "комірок в області": int(om.sum()), "комірок ріллі (>50%)": int(kept.sum()),
                         "частка комірок ріллі, %": 100 * kept.sum() / max(om.sum(), 1),
                         "середня частка ріллі, % площі": 100 * float(crop[om].mean()),
                         **stats(grid[key][kept])})
    write_csv(pd.DataFrame(rows), "cropland_oblast_metrics.csv")
    # 3. cropland_compare.csv: усі комірки / рілля >50 / рілля >70 / ліс >50 / ліс >70, медіани по зонах
    groups = {"усі комірки": lambda m: m, "рілля >50%": lambda m: m & (crop > 0.5), "рілля >70%": lambda m: m & (crop > 0.7),
              "ліс >50%": lambda m: m & (tree > 0.5), "ліс >70%": lambda m: m & (tree > 0.7)}
    metrics = {"N загальний 5–30 см, г/кг": grid[NKEY], "SOC 5–30 см, г/кг": grid["SOC, г/кг"], "Гумус 5–30 см, %": grid[HUMUS],
               "Глина 5–30 см, %": grid[CLAY], "Доступна волога SoilGrids, мм": grid[AWC_SG],
               "Доступна волога Saxton–Rawls, мм": grid[AWC_SR], **ratio}
    rows = []
    for gname, f in groups.items():
        for z in ZONES + ["Україна (всі зони)"]:
            zm = base if z.startswith("Україна") else inz(z)
            sel = f(zm)
            for mname, arr in metrics.items():
                v = arr[sel]
                v = v[np.isfinite(v)]
                rows.append({"Група": gname, "Зона": z, "Показник": mname, "комірок у групі": int(sel.sum()),
                             "частка комірок зони, %": 100 * sel.sum() / max(zm.sum(), 1),
                             "медіана": float(np.median(v)) if v.size >= 5 else np.nan})
    write_csv(pd.DataFrame(rows), "cropland_compare.csv")
    # 4. sanity: частка ріллі по зонах
    rows = []
    for z in ZONES + ["Україна (всі зони)"]:
        zm = base if z.startswith("Україна") else inz(z)
        rows.append({"Зона": z, "комірок": int(zm.sum()), "середня частка ріллі, % площі": 100 * float(crop[zm].mean()),
                     "середня частка лісу, % площі": 100 * float(tree[zm].mean()),
                     "середня частка боліт, % площі": 100 * float(wc["wetland"][zm].mean()),
                     "середня частка забудови, % площі": 100 * float(wc["built"][zm].mean()),
                     "комірок з ріллею >50%, %": 100 * float((crop[zm] > 0.5).mean()),
                     "комірок з лісом >50%, %": 100 * float((tree[zm] > 0.5).mean())})
    write_csv(pd.DataFrame(rows), "cropland_sanity.csv")
    # 5. N по областях: рілля vs усі (hotspots)
    rows = []
    for k in obl_list:
        om = base & (label == k)
        kept = om & (crop > 0.5)
        if kept.sum() < 5:
            continue  # м. Севастополь: майже без ріллі
        rows.append({"Область": S.UA_NAME.get(k, k), "Зона": zone_of(k),
                     "N 5–30 см, усі комірки, медіана": float(np.nanmedian(grid[NKEY][om])),
                     "N 5–30 см, рілля >50%, медіана": float(np.nanmedian(grid[NKEY][kept])),
                     "комірок ріллі": int(kept.sum())})
    write_csv(pd.DataFrame(rows), "cropland_n_by_oblast.csv")


def check():
    bad = []
    for f in sorted(os.listdir(OUT)):
        if not f.endswith(".csv"):
            continue
        df = pd.read_csv(os.path.join(OUT, f), encoding="utf-8")
        if df.empty:
            bad.append(f"{f}: порожній")
            continue
        num = df.select_dtypes("number")
        if not np.isfinite(num.to_numpy()).all():
            bad.append(f"{f}: нескінченні або NaN числа")
    if bad:
        sys.exit("ПЕРЕВІРКА НЕ ПРОЙДЕНА:\n" + "\n".join(bad))
    print("перевірка: всі файли непорожні, числа скінченні")


if __name__ == "__main__":
    main()
    check()
