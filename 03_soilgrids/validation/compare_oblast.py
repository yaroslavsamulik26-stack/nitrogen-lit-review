#!/usr/bin/env python3
"""Порівняння SoilGrids 2.0 з виміряним гумусом агрохімічної паспортизації (обласний і зональний рівень).

Виміряне: validation/reference_ua.csv (IX тур 2006-2010 — лише 5 областей з тексту; X тур 2011-2015; XI тур 2016-2020).
Гумус → SOC: SOC г/кг = гумус% × 10 / 1,724 (основне); чутливість: /2,0.
Поправка на метод (припущення: Тюрін занижує C проти сухого спалювання; джерела для множників 1,1 і 1,3 немає) ×1,1 і ×1,3 — показана окремо, не основна.
SoilGrids: SOC dg/kg ÷10 → г/кг; N cg/kg ÷100 → г/кг (через read() із soilgrids_oblasts.py).
Варіанти глибини (комірки 0,025°, зважування по шарах 0–5, 5–15, 15–30):
  a_0-20: (5·L0 + 10·L1 + 5·L2)/20  — ОСНОВНЕ порівняння: гумус орного шару (приблизно 0–20 см) проти того ж шару SoilGrids
                                        (15–30 см береться як 5 см з 15, приблизно)
  b_0-30: (5·L0 + 10·L1 + 15·L2)/30 — ОСНОВНЕ для глибини 0–30 см
  c_5-30: (10·L1 + 15·L2)/25        — ЧУТЛИВІСТЬ: без шару 0–5 см (відомий артефакт SoilGrids у верхніх 5 см ріллі);
                                        це не збіг глибин з виміром, тому не основна метрика
Глибина відбору в доповідях Держґрунтохорони не названа; орний шар 0–20 см прийнято як припущення.
Агрегація по області: медіана по комірках всередині області; рілля = комірки з часткою ріллі WorldCover > 50% (мінімум 5 комірок);
для довідки — всі комірки.
Зона — за зоною з доповіді (примітка в reference_ua.csv: Закарпатська й Івано-Франківська віднесені до Полісся); SoilGrids по зоні —
медіана по комірках усіх областей, що входять до зони в цьому турі (X тур: Степ включає Донецьку і Луганську; XI: ні).
Корнфілд (легкогідролізований N) — інша величина, ніж N загальний: лише ранговий Spearman.
Запуск: python3 03_soilgrids/validation/compare_oblast.py
"""
import os, sys
import numpy as np, pandas as pd
from scipy import stats
HERE = os.path.dirname(os.path.abspath(__file__))
SG = os.path.dirname(HERE)
sys.path.insert(0, SG)
import soilgrids_oblasts as S
from rasterio.features import geometry_mask
from shapely.geometry import mapping

THR, MIN_CELLS = 0.5, 5
DEPTH_ROLE = {"a_0-20": "основна (збіг з орним шаром)", "b_0-30": "основна (0-30 см)", "c_5-30": "чутливість (без 0-5 см)"}
DEPTHS = {"a_0-20": (5, 10, 5), "b_0-30": (5, 10, 15), "c_5-30": (0, 10, 15)}
CONV = {"гумус/1,724 (основне)": 1 / 1.724 * 10, "гумус/2,0 (чутливість)": 10 / 2.0,
        "гумус/1,724 ×1,1 (поправка на метод)": 10 / 1.724 * 1.1, "гумус/1,724 ×1,3 (поправка на метод)": 10 / 1.724 * 1.3}
TOURS = {"IX 2006-2010": "IX тур", "X 2011-2015": "X тур", "XI 2016-2020": "XI тур"}
ZOLD = ["Полісся", "Лісостеп", "Степ"]


def depth_layer(layers, prop, w):
    ws = dict(zip(("0-5cm", "5-15cm", "15-30cm"), w))
    return sum(layers[prop][d] * ws[d] for d in ws) / sum(ws.values())


def main():
    layers = {p: {d: S.read(p, d)[0] for d, _ in S.DEPTHS} for p in ("soc", "nitrogen")}
    _, tr = S.read("nitrogen", "0-5cm")
    crop = S.WC.load()["crop"]
    obl = S.oblasts()
    name2key = {v: k for k, v in S.UA_NAME.items()}
    masks = {}
    for k, g in obl.items():
        masks[k] = ~geometry_mask([mapping(g)], out_shape=(S.H, S.W), transform=tr, all_touched=False)
    sg = {}  # (depth, prop) -> array
    for dn, w in DEPTHS.items():
        for p in ("soc", "nitrogen"):
            sg[(dn, p)] = depth_layer(layers, p, w)

    def agg(arr, m, cropland):
        mm = m & np.isfinite(arr) & ((crop > THR) if cropland else True)
        v = arr[mm]
        if v.size < (MIN_CELLS if cropland else 1):
            return np.nan, np.nan, int(v.size)
        return float(np.median(v)), float(np.mean(v)), int(v.size)

    ref = pd.read_csv(os.path.join(HERE, "reference_ua.csv"))
    ref = ref[ref.level.isin(["oblast", "zone"])].copy()
    ref["value"] = pd.to_numeric(ref.value)
    ref["tour"] = ref.sampling_years.map(lambda s: next((k for k, t in TOURS.items() if t in s), None))
    ref = ref[ref.tour.notna() & ref.name.map(lambda n: "часовий ряд" not in n)]
    ob = ref[(ref.level == "oblast") & (ref.indicator == "humus_pct")].copy()
    ob["zone"] = ob.note.str.extract(r"зона (Полісся|Лісостеп|Степ)")[0]
    zmap = ob.dropna(subset=["zone"]).drop_duplicates("name").set_index("name").zone  # IX тур: зона з X/XI турів
    ob["zone"] = ob["zone"].fillna(ob["name"].map(zmap))
    unmatched = sorted(set(ob.name) - set(name2key))
    print("Неспіставлені назви:", unmatched or "немає")

    rows = []
    for _, r in ob.iterrows():
        k = name2key[r["name"]]
        row = {"tour": r.tour, "oblast": r["name"], "zone_report": r.zone, "zone_geojson": S.ZONE[k],
               "humus_pct": r.value}
        for c, f in CONV.items():
            pass
        row["SOC_measured_gkg"] = round(r.value * 10 / 1.724, 2)
        for dn in DEPTHS:
            for tag, cropland in (("crop", True), ("all", False)):
                med, mean, n = agg(sg[(dn, "soc")], masks[k], cropland)
                row[f"SG_SOC_{dn}_{tag}_median"] = round(med, 2) if med == med else np.nan
                row[f"SG_SOC_{dn}_{tag}_mean"] = round(mean, 2) if mean == mean else np.nan
                med, mean, n2 = agg(sg[(dn, "nitrogen")], masks[k], cropland)
                row[f"SG_N_{dn}_{tag}_median"] = round(med, 3) if med == med else np.nan
                row[f"SG_N_{dn}_{tag}_mean"] = round(mean, 3) if mean == mean else np.nan
                row[f"cells_{tag}"] = n
        rows.append(row)
    df = pd.DataFrame(rows)
    df.to_csv(os.path.join(HERE, "compare_oblast.csv"), index=False, encoding="utf-8-sig")

    # зональний рівень
    zref = ref[(ref.level == "zone") & (ref.indicator == "humus_pct")].copy()
    zref["zone"] = zref.name.str.extract(r"^(Полісся|Лісостеп|Степ)")[0]
    zrows = []
    for _, r in zref.iterrows():
        members = ob[ob.tour == r.tour]
        members = members[members.zone == r.zone] if r.tour != "IX 2006-2010" else ob[(ob.zone == r.zone) & (ob.tour == "X 2011-2015")]
        keys = [name2key[n] for n in members.name]
        m = np.zeros((S.H, S.W), bool)
        for k in keys:
            m |= masks[k]
        n_meas = int(((ob.tour == r.tour) & (ob.zone == r.zone)).sum())
        n_tour = int((ob.tour == r.tour).sum())
        z = {"tour": r.tour, "zone": r.zone, "humus_pct": r.value, "SOC_measured_gkg": r.value * 10 / 1.724,
             "n_oblasts_in_zone": len(keys),
             "n_oblasts_measured_this_tour": n_meas,
             "n_oblasts_measured_tour_total": n_tour,
             "SG_zone_composition_from": "X 2011-2015" if r.tour == "IX 2006-2010" else r.tour}
        for dn in DEPTHS:
            for tag, cropland in (("crop", True), ("all", False)):
                z[f"SG_SOC_{dn}_{tag}_median"] = agg(sg[(dn, "soc")], m, cropland)[0]
                z[f"SG_N_{dn}_{tag}_median"] = agg(sg[(dn, "nitrogen")], m, cropland)[0]
        zrows.append(z)
    zdf = pd.DataFrame(zrows)

    # метрики
    def metr(meas, est):
        meas, est = np.asarray(meas, float), np.asarray(est, float)
        ok = np.isfinite(meas) & np.isfinite(est)
        meas, est = meas[ok], est[ok]
        n = len(meas)
        o = {"n": n}
        if n == 0:
            return o
        e = est - meas
        o.update(mean_error_gkg=e.mean(), rel_bias_pct=100 * e.sum() / meas.sum(), rmse_gkg=np.sqrt((e ** 2).mean()))
        if n >= 4:
            o["spearman"] = stats.spearmanr(meas, est)[0]
            o["pearson"] = stats.pearsonr(meas, est)[0]
            o["slope_SG_on_measured"] = stats.linregress(meas, est).slope
        return o
    mrows = []
    for level, d in (("oblast", df), ("zone", zdf)):
        for tour in TOURS:
            dd = d[d.tour == tour]
            for dn in DEPTHS:
                for tag in ("crop", "all"):
                    for cn, f in CONV.items():
                        meas = dd.humus_pct * f
                        for stat in (("median",) if level == "zone" else ("median", "mean")):
                            col = f"SG_SOC_{dn}_{tag}_{stat}"
                            o = metr(meas, dd[col])
                            mrows.append({"level": level, "tour": tour, "depth": dn, "depth_role": DEPTH_ROLE[dn], "cells": tag, "SG_stat": stat,
                                          "humus_to_SOC": cn, **o})
    met = pd.DataFrame(mrows)
    # N: SoilGrids total N vs Корнфілд — лише Spearman
    kj = ref[(ref.level == "oblast") & (ref.indicator == "n_hydrolysable_mg_kg")].copy()
    kj_rows = []
    for dn in DEPTHS:
        for tag in ("crop", "all"):
            sgn = []
            for n in kj.name:
                k = name2key[n]
                sgn.append(agg(sg[(dn, "nitrogen")], masks[k], tag == "crop")[0])
            kj[f"SG_N_{dn}_{tag}"] = sgn
            ok = np.isfinite(sgn)
            rho, p = stats.spearmanr(kj.value[ok], np.array(sgn)[ok])
            kj_rows.append({"level": "oblast", "tour": "XI 2016-2020", "depth": dn, "cells": tag, "SG_stat": "median",
                            "humus_to_SOC": "РАНГОВЕ порівняння: Корнфілд (гідролізований N, мг/кг) vs SoilGrids N загальний (г/кг); інші величини, лише Spearman",
                            "n": int(ok.sum()), "spearman": rho, "spearman_p": p})
    # довідка: Корнфілд проти виміряного гумусу тих самих областей (XI тур) і SoilGrids SOC проти того ж гумусу
    hxi = ob[ob.tour == "XI 2016-2020"].set_index("name").value
    kh = kj.set_index("name").value
    common = [n for n in kh.index if n in hxi.index]
    rho, p = stats.spearmanr(kh[common], hxi[common])
    kj_rows.append({"level": "oblast", "tour": "XI 2016-2020", "depth": "-", "cells": "-", "SG_stat": "-",
                    "humus_to_SOC": "ДОВІДКА: Корнфілд (мг/кг) проти виміряного гумусу (%) тих самих областей, без SoilGrids",
                    "n": len(common), "spearman": rho, "spearman_p": p})
    met = pd.concat([met, pd.DataFrame(kj_rows)], ignore_index=True)
    met = met.round(3)
    met.to_csv(os.path.join(HERE, "compare_oblast_metrics.csv"), index=False, encoding="utf-8-sig")
    zdf.round(3).to_csv(os.path.join(HERE, "compare_zone.csv"), index=False, encoding="utf-8-sig")
    kj.round(3).to_csv(os.path.join(HERE, "compare_kornfield_oblast.csv"), index=False, encoding="utf-8-sig")
    plots(df, zdf)
    print(met[(met.humus_to_SOC.str.contains("основне")) & (met.cells == "crop") & (met.SG_stat == "median")].to_string())
    print(met[met.humus_to_SOC.str.startswith("РАНГ")].to_string())
    print(zdf.round(2).to_string())


def plots(df, zdf):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    col = {"Полісся": "#2a9d8f", "Лісостеп": "#e9a820", "Степ": "#c1440e"}
    fig, axs = plt.subplots(3, 3, figsize=(13, 12), dpi=130)
    for i, dn in enumerate(DEPTHS):
        for j, tour in enumerate(TOURS):
            ax = axs[i, j]
            d = df[df.tour == tour]
            for z, g in d.groupby("zone_report"):
                ax.scatter(g.SOC_measured_gkg, g[f"SG_SOC_{dn}_crop_median"], c=col[z], s=28, label=z)
            for _, r in d.iterrows():
                ax.annotate(r.oblast[:5], (r.SOC_measured_gkg, r[f"SG_SOC_{dn}_crop_median"]), fontsize=6, xytext=(2, 2),
                            textcoords="offset points")
            ax.plot([5, 35], [5, 35], "k--", lw=0.8)
            ax.set_xlim(5, 35); ax.set_ylim(5, 35)
            ok = d[["SOC_measured_gkg", f"SG_SOC_{dn}_crop_median"]].dropna()
            t = f"{tour} тур, SG {dn}, рілля (n={len(ok)})"
            if len(ok) >= 4:
                t += f"\nSpearman={stats.spearmanr(*ok.T.values)[0]:.2f}, зміщення={100*(ok.iloc[:,1].sum()-ok.iloc[:,0].sum())/ok.iloc[:,0].sum():+.0f}%"
            ax.set_title(t, fontsize=8, loc="left")
            ax.set_xlabel("виміряний SOC (гумус/1,724), г/кг", fontsize=8)
            ax.set_ylabel("SoilGrids SOC, г/кг", fontsize=8)
            if i == 0 and j == 0:
                ax.legend(fontsize=7)
    fig.text(0.01, 0.005, "Пунктир: 1:1. Медіана по комірках ріллі (>50%) в області. IX тур: лише 5 областей з тексту звіту. Зона за доповіддю.", fontsize=7)
    fig.tight_layout(rect=(0, 0.015, 1, 1))
    fig.savefig(os.path.join(SG, "png", "validation_humus_oblast.png"))
    plt.close(fig)
    fig, axs = plt.subplots(1, 3, figsize=(13, 4.2), dpi=130, sharey=True)
    for ax, tour in zip(axs, TOURS):
        d = zdf[zdf.tour == tour]
        x = np.arange(len(d))
        ax.bar(x - 0.3, d.SOC_measured_gkg, 0.15, label="виміряний (гумус/1,724)", color="#444")
        for q, dn in enumerate(DEPTHS):
            ax.bar(x - 0.15 + 0.15 * q, d[f"SG_SOC_{dn}_crop_median"], 0.15, label=f"SoilGrids {dn}")
        ax.set_xticks(x); ax.set_xticklabels(d.zone)
        ax.set_title(tour + (" (лише Степ)" if tour.startswith("IX") else ""), fontsize=9, loc="left")
        ax.set_ylabel("SOC, г/кг")
    axs[0].legend(fontsize=7)
    fig.tight_layout()
    fig.savefig(os.path.join(SG, "png", "validation_humus_zone.png"))
    plt.close(fig)


if __name__ == "__main__":
    main()
