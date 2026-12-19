#!/usr/bin/env python3
"""Механічна статистика по растрах SoilGrids: лише числа, без інтерпретації.

Побудова grid і читання растрів — з soilgrids_oblasts.py (імпорт, сам той файл не змінюється).
Вихід: soilgrids/stats/*.csv (UTF-8, кома, крапка як десятковий роздільник).
Запуск: python3 soilgrids/stats_metrics.py
"""
import os
import sys

import numpy as np
import pandas as pd
from rasterio.features import geometry_mask
from shapely.geometry import mapping

import soilgrids_oblasts as S

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "stats")
ZONES = ["Полісся", "Лісостеп", "Степ", "Карпати"]
ZONE_LABEL = {"Карпати (Закарпаття)": "Карпати"}
ZONE_ORDER = {z: i for i, z in enumerate(ZONES)}
RAW_PROPS = ["nitrogen", "soc", "clay", "sand", "bdod", "wv0033", "wv1500"]
UNITS = {"nitrogen": "г/кг", "soc": "г/кг", "clay": "%", "sand": "%", "bdod": "г/см³",
         "wv0033": "об.%", "wv1500": "об.%"}
NKEY = "N загальний, г/кг"
AWC_SG = "Доступна волога 0–30 см, мм"
AWC_SR = "Доступна волога 0–30 см за Saxton–Rawls 2006, мм"
HUMUS = "Гумус (SOC×1,724), %"
CN = "C:N"
SAND = "Пісок, %"
CLAY = "Глина, %"


def zone_of(k):
    z = S.ZONE.get(k, "?")
    return ZONE_LABEL.get(z, z)


def build():
    for p in S.PROPS:
        for d, _ in S.DEPTHS:
            f = os.path.join(S.RAW, f"{p}_{d}.tif")
            if not os.path.exists(f):
                sys.exit(f"немає растра {f}")
    # та сама побудова grid, що й у soilgrids_oblasts.main()
    layers = {p: {d: S.read(p, d)[0] for d, _ in S.DEPTHS} for p in S.PROPS}
    _, tr = S.read("nitrogen", "0-5cm")
    thick = dict(S.DEPTHS)
    tot = sum(thick.values())

    def wmean(p):
        return sum(layers[p][d] * thick[d] for d in thick) / tot
    grid = {
        "N загальний, г/кг": wmean("nitrogen"),
        "SOC, г/кг": wmean("soc"),
        "Гумус (SOC×1,724), %": wmean("soc") * 1.724 / 10,
        "Глина, %": wmean("clay"),
        "Пісок, %": wmean("sand"),
        "Щільність, г/см³": wmean("bdod"),
        "Польова вологоємність (−33 кПа), об.%": wmean("wv0033"),
        "Вологість в'янення (−1500 кПа), об.%": wmean("wv1500"),
        "Доступна волога 0–30 см, мм": sum((layers["wv0033"][d] - layers["wv1500"][d]) * thick[d] * 10 / 100 for d in thick),
        "Запас N загального 0–30 см, т/га": sum(layers["nitrogen"][d] * layers["bdod"][d] * thick[d] * 100 for d in thick) / 1000,
        "C:N": wmean("soc") / wmean("nitrogen"),
        "Доступна волога 0–30 см за Saxton–Rawls 2006, мм": sum(S.saxton_awc(layers["sand"][d], layers["clay"][d], layers["soc"][d]) * thick[d] * 10 for d in thick),
    }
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
            rows.append({"Область": S.UA_NAME.get(k, k), "Зона": zone_of(k), "Показник": key, **stats(sub[key])})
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
