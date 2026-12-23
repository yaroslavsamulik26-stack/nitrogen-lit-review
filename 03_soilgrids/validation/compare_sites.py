#!/usr/bin/env python3
"""Порівняння SoilGrids 2.0 із виміряним загальним N, гумусом/SOC і C:N на окремих дослідних ділянках,
та зведення порівняння з профілями WoSIS по зонах і глибинах.

Вхід: validation/reference_ua.csv (рядки level=site), validation/reference_profiles.csv, raw/*.tif (0,025°).
Вихід: validation/compare_sites.csv, validation/compare_profiles_summary.csv, png/validation_n_sites.png,
       validation/sites_sg_cache.json (кеш відповідей rest.isric.org, щоб повторний запуск не потребував мережі).

Ділянки з координатами. Координати відомі лише наближено (до 10-15 км), тому точкове порівняння слабке. Основне:
околиця радіусом 15 км (і 10 км як варіант) у растрі 0,025°: для ріллі комірки з часткою ріллі WorldCover понад 50 %,
для решти угідь усі комірки (не менше 5); медіана і 10-90-й процентилі комірок. Додатково (перевірка в точці):
запит rest.isric.org (250 м) у центрі й у 4 точках навколо (±0,02° за широтою, ±0,03° за довготою, приблизно 2,2 км).
Це кільце ~2 км менше за похибку координат і нічого не лікує, тому лишене лише як довідка.
Координати: UA03 з тексту статті (формат градуси + десяткові хвилини, інтерпретація автора звіту); решта ділянок без координат
у джерелі, взято центр найближчого населеного пункту або заповідника з OpenStreetMap (Nominatim) і позначено як наближене.
UA09 (Кіровоградська обл., 14 розрізів, координат немає): виміряні значення порівнюються з розподілом комірок ріллі
(WorldCover > 50 %) області в растрі 0,025°: медіана і міжквартильний розмах.

Глибина: виміряний інтервал [a, b] (обрізаний до 30 см) зіставляється з SoilGrids як середнє шарів 0-5, 5-15, 15-30 см,
зважене на довжину перекриття з інтервалом. Це ОСНОВНЕ порівняння (глибини збігаються, шар 0-5 см входить).
Варіант «без 0-5 см» (колонки *_no05_*) лише чутливість: для виміряного 0-20 см він порівнює 0-20 з 5-20.
Одиниці: N % x 10 = г/кг; SOC г/кг = гумус % x 10 / 1,724 (чутливість: / 2,0); C:N SoilGrids = SOC / N у тих самих одиницях.

Запуск: python3 03_soilgrids/validation/compare_sites.py
"""
import json, os, re, sys, time, urllib.request
import numpy as np, pandas as pd
from scipy import stats

HERE = os.path.dirname(os.path.abspath(__file__))
SG = os.path.dirname(HERE)
sys.path.insert(0, SG)
import soilgrids_oblasts as S
from rasterio.features import geometry_mask
from shapely.geometry import mapping, Point

CACHE = os.path.join(HERE, "sites_sg_cache.json")
LAYERS = [("0-5cm", 0, 5), ("5-15cm", 5, 15), ("15-30cm", 15, 30)]
RING = [(0, 0), (0.02, 0), (-0.02, 0), (0, 0.03), (0, -0.03)]  # (dlat, dlon); перший = центр
PEAT_SOC, PEAT_N = 100, 10
NB_RADII = (10, 15)  # км, околиця для порівняння (координати наближені)
MIN_NB_CELLS = 5

# координати ділянок без координат у джерелі (наближено, OpenStreetMap Nominatim, 2026-12-23)
APPROX = {
    "UA02": (49.7172, 36.8167, "наближено: с. Гракове, Чугуївський р-н (OSM); ділянка досліду в статті без координат"),
    "UA10": (46.4799, 33.8505, "наближено: біосферний заповідник «Асканія-Нова» (OSM); місце відбору в статті не вказано"),
    "UA11": (47.2886, 38.1761, "наближено: заповідник «Хомутовський степ» (OSM); місце відбору в статті не вказано"),
    "UA12": (50.1781, 30.3175, "наближено: м. Васильків (OSM); Агрономічна дослідна станція НУБіП у Васильківському р-ні, точка станції не знайдена, похибка до ~10-15 км"),
}
SITE_LABEL = {"UA02": "Граківське (ННЦ ІГА), Харківська обл.", "UA03": "Маркеєвський стаціонар, Херсонська обл.",
              "UA09": "Кіровоградська обл., 14 розрізів", "UA10": "Асканія-Нова, Херсонська обл.",
              "UA11": "Хомутовський степ, Донецька обл.", "UA12": "Агрономічна станція НУБіП, Васильківський р-н"}


# ---------- SoilGrids точковий запит ----------
def rest_point(lat, lon, cache):
    key = f"{lat:.4f},{lon:.4f}"
    if key in cache:
        return cache[key]
    url = ("https://rest.isric.org/soilgrids/v2.0/properties/query?lon=%.4f&lat=%.4f&property=nitrogen&property=soc"
           "&depth=0-5cm&depth=5-15cm&depth=15-30cm&value=mean&value=Q0.05&value=Q0.95" % (lon, lat))
    for attempt in range(6):
        try:
            with urllib.request.urlopen(url, timeout=60) as r:
                js = json.load(r)
            break
        except Exception as e:  # 429 або тайм-аут: чекаємо
            print("повтор", key, e)
            time.sleep(20)
    else:
        raise RuntimeError("rest.isric.org недоступний для " + key)
    out = {}
    for lay in js["properties"]["layers"]:
        f = lay["unit_measure"]["d_factor"]
        for d in lay["depths"]:
            for q, v in d["values"].items():
                out[f"{lay['name']}|{d['label']}|{q}"] = None if v is None else v / f
    cache[key] = out
    json.dump(cache, open(CACHE, "w"), indent=0)
    time.sleep(13)  # ліміт сервера: 5 запитів за хвилину
    return out


def weight_layers(vals, prop, q, a, b, skip0=False):
    """середнє по шарах SoilGrids, зважене на перекриття з [a, b]; None, якщо хоч один шар порожній"""
    b = min(b, 30)
    num = den = 0.0
    for lab, t, u in LAYERS:
        w = max(0.0, min(b, u) - max(a, t))
        if w <= 0 or (skip0 and t == 0):
            continue
        v = vals.get(f"{prop}|{lab}|{q}")
        if v is None:
            return np.nan
        num += w * v
        den += w
    return num / den if den else np.nan


def parse_depth(s):
    m = re.match(r"^(\d+)-(\d+)$", str(s))
    return (int(m.group(1)), int(m.group(2))) if m else (None, None)


# ---------- виміряні дані ----------
def load_sites():
    d = pd.read_csv(os.path.join(HERE, "reference_ua.csv"))
    d = d[(d.level == "site") & d.source_id.isin(SITE_LABEL)].copy()
    d["value"] = pd.to_numeric(d.value)
    rows = {}
    for _, r in d.iterrows():
        if r.indicator not in ("humus_pct", "n_total_pct", "soc_g_kg", "cn"):
            continue
        k = (r.source_id, r["name"].split(": ")[0] if r.source_id in ("UA10", "UA11") else r["name"], r.land_use, r.depth_cm)
        e = rows.setdefault(k, {"source_id": r.source_id, "site_name": r["name"], "land_use": r.land_use,
                                "depth_cm": r.depth_cm, "lat": r.lat, "lon": r.lon, "years": r.sampling_years})
        e[r.indicator] = r.value
    return pd.DataFrame(rows.values())


def main():
    sites = load_sites()
    cache = json.load(open(CACHE)) if os.path.exists(CACHE) else {}

    # растр: розподіл комірок ріллі Кіровоградської області
    layers = {p: {dd: S.read(p, dd)[0] for dd, _ in S.DEPTHS} for p in ("soc", "nitrogen")}
    _, tr = S.read("nitrogen", "0-5cm")
    crop = S.WC.load()["crop"]
    obl = S.oblasts()
    kh = ~geometry_mask([mapping(obl["ua-kh"])], out_shape=(S.H, S.W), transform=tr, all_touched=False)

    def raster_depth(prop, a, b, skip0=False):
        b = min(b, 30)
        num = 0
        den = 0
        for dd, t, u in LAYERS:
            w = max(0.0, min(b, u) - max(a, t))
            if skip0 and t == 0:
                w = 0.0
            num = num + w * layers[prop][dd.replace("cm", "cm")]
            den += w
        return num / den

    # координати центрів комірок растра для околиці
    ii, jj = np.indices((S.H, S.W))
    cell_lon = tr.c + (jj + 0.5) * tr.a
    cell_lat = tr.f + (ii + 0.5) * tr.e
    depth_cache = {}

    def rdepth(prop, a, b, skip0):
        k = (prop, a, b, skip0)
        if k not in depth_cache:
            depth_cache[k] = raster_depth(prop, a, b, skip0)
        return depth_cache[k]

    def neighbourhood(lat0, lon0, R, cropland, prop, a, b, skip0=False):
        dx = (cell_lon - lon0) * np.cos(np.radians(lat0)) * 111.32
        dy = (cell_lat - lat0) * 110.57
        m = (np.hypot(dx, dy) <= R) & (crop > 0.5 if cropland else True)
        v = rdepth(prop, a, b, skip0)[m]
        v = v[np.isfinite(v)]
        if v.size < MIN_NB_CELLS:
            return np.nan, np.nan, np.nan, int(v.size)
        return float(np.median(v)), float(np.percentile(v, 10)), float(np.percentile(v, 90)), int(v.size)

    rows = []
    for _, r in sites.iterrows():
        a, b = parse_depth(r.depth_cm)
        humus = r.get("humus_pct", np.nan)
        soc = r.get("soc_g_kg", np.nan)
        soc_src = "soc_g_kg (виміряно)" if soc == soc else ""
        soc_h2 = np.nan
        if soc != soc and humus == humus:
            soc = humus * 10 / 1.724
            soc_h2 = humus * 10 / 2.0
            soc_src = "гумус/1,724"
        n = r.get("n_total_pct", np.nan) * 10 if r.get("n_total_pct", np.nan) == r.get("n_total_pct", np.nan) else np.nan
        cn, cn_src = r.get("cn", np.nan), "наведено в статті або розраховано автором джерела"
        if cn != cn:
            if soc == soc and n == n:
                cn, cn_src = soc / n, "розрахунок SOC/N (SOC з гумусу/1,724)"
            else:
                cn_src = ""
        row = {"site_id": r.source_id, "site": SITE_LABEL[r.source_id], "name_in_source": r.site_name,
               "land_use": r.land_use, "depth_cm": r.depth_cm, "sampling_years": r.years,
               "arable": int(str(r.land_use).startswith("рілля")),
               "humus_pct": humus, "SOC_meas_gkg": soc, "SOC_meas_gkg_humus_div_2_0": soc_h2, "SOC_source": soc_src,
               "N_meas_gkg": n, "CN_meas": cn, "CN_source": cn_src}
        if r.source_id == "UA09":
            # розподіл комірок ріллі Кіровоградщини в шарі 0-20 см
            m = kh & (crop > 0.5)
            socr = raster_depth("soc", a, b)[m]
            nr = raster_depth("nitrogen", a, b)[m]
            ok = np.isfinite(socr) & np.isfinite(nr)
            socr, nr = socr[ok], nr[ok]
            cnr = socr / nr
            row.update(coords="немає (порівняння з розподілом комірок ріллі області)", coord_status="немає", sg_cells=int(ok.sum()))
            socr5 = raster_depth("soc", a, b, True)[m][ok]
            nr5 = raster_depth("nitrogen", a, b, True)[m][ok]
            row["SG_SOC_no05_median"], row["SG_N_no05_median"] = np.median(socr5), np.median(nr5)
            for nm, v in (("SOC", socr), ("N", nr), ("CN", cnr)):
                row[f"SG_{nm}_median"] = np.median(v)
                row[f"SG_{nm}_q25"], row[f"SG_{nm}_q75"] = np.percentile(v, [25, 75])
            rows.append(row)
            continue
        if r.source_id == "UA03":
            lat, lon, cs = r.lat, r.lon, "з тексту статті (градуси + десяткові хвилини, інтерпретація автора звіту)"
        else:
            lat, lon, cs = APPROX[r.source_id]
        pts = [rest_point(round(lat + dy, 4), round(lon + dx, 4), cache) for dy, dx in RING]
        row.update(lat=lat, lon=lon, coord_status=cs)
        if r.source_id == "UA10" and str(r.land_use) == "рілля":
            row["meas_note"] = "N 0,13 % у шарах 0-10, 10-20, 20-30 см: так у табл. 2 джерела (звірено з текстом), справжнє значення"
        cropland = bool(row["arable"])
        row["nb_cells_type"] = "комірки ріллі >50 %" if cropland else "усі комірки"
        for R in NB_RADII:
            for prop, nm in (("soc", "SOC"), ("nitrogen", "N")):
                med, p10, p90, nc = neighbourhood(lat, lon, R, cropland, prop, a, b)
                row[f"SG_{nm}_nb{R}_median"], row[f"SG_{nm}_nb{R}_p10"], row[f"SG_{nm}_nb{R}_p90"] = med, p10, p90
                row[f"nb{R}_cells"] = nc
                row[f"SG_{nm}_nb{R}_no05_median"] = neighbourhood(lat, lon, R, cropland, prop, a, b, True)[0]
            row[f"SG_CN_nb{R}_median"] = row[f"SG_SOC_nb{R}_median"] / row[f"SG_N_nb{R}_median"]
        for prop, nm in (("soc", "SOC"), ("nitrogen", "N")):
            vals = np.array([weight_layers(p, prop, "mean", a, b) for p in pts])
            q05 = weight_layers(pts[0], prop, "Q0.05", a, b)
            q95 = weight_layers(pts[0], prop, "Q0.95", a, b)
            row[f"SG_{nm}_center"] = vals[0]
            row[f"SG_{nm}_ring_median"] = np.nanmedian(vals) if np.isfinite(vals).any() else np.nan
            row[f"SG_{nm}_ring_min"] = np.nanmin(vals) if np.isfinite(vals).any() else np.nan
            row[f"SG_{nm}_ring_max"] = np.nanmax(vals) if np.isfinite(vals).any() else np.nan
            row[f"SG_{nm}_q05_center"], row[f"SG_{nm}_q95_center"] = q05, q95
            v5 = np.array([weight_layers(p, prop, "mean", a, b, True) for p in pts])
            row[f"SG_{nm}_no05_ring_median"] = np.nanmedian(v5) if np.isfinite(v5).any() else np.nan
        cnv = np.array([weight_layers(p, "soc", "mean", a, b) / weight_layers(p, "nitrogen", "mean", a, b) for p in pts])
        row["SG_CN_center"] = cnv[0]
        row["SG_CN_ring_median"] = np.nanmedian(cnv) if np.isfinite(cnv).any() else np.nan
        row["SG_CN_ring_min"] = np.nanmin(cnv) if np.isfinite(cnv).any() else np.nan
        row["SG_CN_ring_max"] = np.nanmax(cnv) if np.isfinite(cnv).any() else np.nan
        rows.append(row)
    df = pd.DataFrame(rows)

    # похідні: відношення і попадання в інтервал
    def ratio(m, s):
        return np.where((df[m] > 0) & df[s].notna(), df[s] / df[m], np.nan)
    for R in NB_RADII:
        for nm in ("N", "SOC"):
            mc = f"{nm}_meas_gkg"
            for q in ("median", "p10", "p90", "no05_median"):
                df[f"{nm}_ratio_nb{R}_{q}"] = ratio(mc, f"SG_{nm}_nb{R}_{q}")
            df[f"{nm}_meas_in_nb{R}_p10_p90"] = np.where(df[f"SG_{nm}_nb{R}_p10"].notna() & df[mc].notna(),
                ((df[mc] >= df[f"SG_{nm}_nb{R}_p10"]) & (df[mc] <= df[f"SG_{nm}_nb{R}_p90"])).astype(float), np.nan)
    df["N_ratio_SG_to_meas"] = ratio("N_meas_gkg", "SG_N_ring_median")
    df["SOC_ratio_SG_to_meas"] = ratio("SOC_meas_gkg", "SG_SOC_ring_median")
    df["CN_ratio_SG_to_meas"] = ratio("CN_meas", "SG_CN_ring_median")
    for nm in ("N", "SOC"):
        meas = df[f"{nm}_meas_gkg"]
        df[f"{nm}_in_q05_q95_center"] = np.where(df[f"SG_{nm}_q05_center"].notna() & meas.notna(),
                                                  ((meas >= df[f"SG_{nm}_q05_center"]) & (meas <= df[f"SG_{nm}_q95_center"])).astype(float), np.nan)
    # UA09: попадання виміряного в IQR комірок ріллі
    u = df.site_id == "UA09"
    for nm, mc in (("N", "N_meas_gkg"), ("SOC", "SOC_meas_gkg"), ("CN", "CN_meas")):
        df.loc[u, f"{nm}_meas_in_SG_IQR"] = ((df.loc[u, mc] >= df.loc[u, f"SG_{nm}_q25"]) & (df.loc[u, mc] <= df.loc[u, f"SG_{nm}_q75"])).astype(int)
        df.loc[u, f"{nm}_ratio_SG_to_meas"] = df.loc[u, f"SG_{nm}_median"] / df.loc[u, mc]
    df = df.sort_values(["site_id", "arable", "land_use", "depth_cm"], ascending=[True, False, True, True]).reset_index(drop=True)
    num = df.select_dtypes("number").columns
    df[num] = df[num].round(3)
    df.to_csv(os.path.join(HERE, "compare_sites.csv"), index=False, encoding="utf-8-sig")
    print(df[~u.reindex(df.index, fill_value=False)][["site_id", "land_use", "depth_cm", "N_meas_gkg", "SG_N_ring_median", "SOC_meas_gkg", "SG_SOC_ring_median", "CN_meas", "SG_CN_ring_median"]].to_string())
    ua9 = df[df.site_id == "UA09"]
    print(ua9[["land_use", "N_meas_gkg", "SG_N_median", "SG_N_q25", "SG_N_q75", "SOC_meas_gkg", "SG_SOC_median", "CN_meas", "SG_CN_median"]].to_string())

    summary_sites(df)
    summary_profiles()
    plot_sites(df)


def summary_sites(df):
    """зведення по ділянках: рядки з координатами (UA02, UA03, UA10, UA11, UA12) і розрізи UA09 проти комірок області"""
    out = []
    c = df[df.site_id != "UA09"]
    groups = [("ділянки з координатами: усі рядки", c), ("ділянки з координатами: лише рілля", c[c.arable == 1]),
              ("ділянки з координатами: цілина, переліг, ліс, парк", c[c.arable == 0])]
    for sid in sorted(c.site_id.unique()):
        groups.append((f"ділянка {sid}: рілля", c[(c.site_id == sid) & (c.arable == 1)]))
    for ind, mc, sc, s5 in (("N", "N_meas_gkg", "SG_N_ring_median", "SG_N_no05_ring_median"),
                            ("SOC", "SOC_meas_gkg", "SG_SOC_ring_median", "SG_SOC_no05_ring_median"),
                            ("CN", "CN_meas", "SG_CN_ring_median", None)):
        for name, g in groups:
            g = g[g[mc].notna() & g[sc].notna()]
            if g.empty:
                continue
            e = g[sc] - g[mc]
            row = {"indicator": ind, "group": name, "n_rows": len(g), "n_sites": g.site_id.nunique(),
                   "meas_mean": g[mc].mean(), "SG_mean": g[sc].mean(),
                   "ME_SG_minus_meas": e.mean(), "rel_bias_pct": 100 * e.sum() / g[mc].sum(), "RMSE": np.sqrt((e ** 2).mean()),
                   "median_ratio_SG_to_meas": (g[sc] / g[mc]).median(), "share_SG_above_meas": (e > 0).mean()}
            if s5:
                e5 = g[s5] - g[mc]
                row["SG_mean_without_0_5cm"] = g[s5].mean()
                row["rel_bias_pct_without_0_5cm"] = 100 * e5.sum() / g[mc].sum()
            if ind in ("N", "SOC"):
                row["share_in_q05_q95_center"] = g[f"{ind}_in_q05_q95_center"].mean()
                # основне: околиця (медіана, 10-й і 90-й процентилі), глибини збігаються
                for R in NB_RADII:
                    gg = g[g[f"SG_{ind}_nb{R}_median"].notna()]
                    if gg.empty:
                        continue
                    row[f"n_rows_nb{R}"] = len(gg)
                    for q in ("median", "p10", "p90", "no05_median"):
                        col = f"SG_{ind}_nb{R}_{q}"
                        row[f"rel_bias_pct_nb{R}_{q}"] = 100 * (gg[col] - gg[mc]).sum() / gg[mc].sum()
                    row[f"SG_mean_nb{R}_median"] = gg[f"SG_{ind}_nb{R}_median"].mean()
                    row[f"median_ratio_nb{R}"] = (gg[f"SG_{ind}_nb{R}_median"] / gg[mc]).median()
                    row[f"share_meas_in_nb{R}_p10_p90"] = gg[f"{ind}_meas_in_nb{R}_p10_p90"].mean()
            out.append(row)
    u = df[df.site_id == "UA09"]
    for ind, mc, sc, s5 in (("N", "N_meas_gkg", "SG_N_median", "SG_N_no05_median"), ("SOC", "SOC_meas_gkg", "SG_SOC_median", "SG_SOC_no05_median"),
                            ("CN", "CN_meas", "SG_CN_median", None)):
        for name, g in (("UA09 Кіровоградська: усі 14 розрізів", u), ("UA09 Кіровоградська: рілля (7 розрізів)", u[u.arable == 1])):
            row = {"indicator": ind, "group": name, "n_rows": len(g), "meas_mean": g[mc].mean(), "meas_median": g[mc].median(),
                   "meas_q25": g[mc].quantile(.25), "meas_q75": g[mc].quantile(.75),
                   "SG_median": g[sc].iloc[0], "SG_q25": g[f"SG_{ind}_q25"].iloc[0], "SG_q75": g[f"SG_{ind}_q75"].iloc[0],
                   "median_ratio_SG_to_meas": g[sc].iloc[0] / g[mc].median(), "share_meas_in_SG_IQR": g[f"{ind}_meas_in_SG_IQR"].mean()}
            if s5:
                row["SG_median_without_0_5cm"] = g[s5].iloc[0]
                row["median_ratio_without_0_5cm"] = g[s5].iloc[0] / g[mc].median()
            out.append(row)
    res = pd.DataFrame(out)
    num = res.select_dtypes("number").columns.difference(["n_rows"])
    res[num] = res[num].round(3)
    res.to_csv(os.path.join(HERE, "compare_sites_summary.csv"), index=False, encoding="utf-8-sig")
    print(res.to_string())


# ---------- профілі WoSIS ----------
def summary_profiles():
    p = pd.read_csv(os.path.join(HERE, "reference_profiles.csv"))
    n_all = len(p)
    p = p[p.duplicate_of.isna()].copy()
    obl = S.oblasts()
    zone_of = {}

    def zone(lat, lon):
        k = (lat, lon)
        if k not in zone_of:
            pt = Point(lon, lat)
            z = "поза межами областей"
            for key, g in obl.items():
                if g.contains(pt):
                    z = S.ZONE[key]
                    break
            zone_of[k] = z
        return zone_of[k]
    p["zone"] = [zone(a, b) for a, b in zip(p.lat, p.lon)]
    mid = (p.depth_top.clip(0, 30) + p.depth_bottom.clip(0, 30)) / 2
    p["depth_class"] = np.where(mid < 10, "0-10", np.where(mid < 20, "10-20", "20-30"))
    p["point"] = p.lat.round(4).astype(str) + "," + p.lon.round(4).astype(str)
    p["cn_meas"] = p.soc_g_kg / p.n_total_g_kg
    p["sg_cn"] = p.sg_soc_mean / p.sg_n_mean
    p["era"] = np.where(p.year.isna(), "рік невідомий", np.where(p.year < 1970, "до 1970", "1970-1997"))
    p["pos_class"] = p.positional_uncertainty.map({"Circa 100 m": "<=1 км", "1 km - 10 km": "1-10 км", "Over 10 km": ">10 км"})
    PFILT = (("усі профілі", ["<=1 км", "1-10 км", ">10 км"]), ("позиція <=10 км", ["<=1 км", "1-10 км"]), ("позиція <=1 км", ["<=1 км"]))

    def aggregate(m, mcol, scol, mode):
        """layer: один рядок на шар; profile_band: одне значення на профіль у кожному діапазоні глибини (середнє шарів);
        profile: одне значення на профіль (середнє шарів, зважене на перекриття з 0-30 см)"""
        if mode == "layer":
            return m.assign(meas=m[mcol], sg=m[scol])
        keys = ["profile_id", "depth_class"] if mode == "profile_band" else ["profile_id"]
        rows = []
        for k, g in m.groupby(keys):
            w = g.sg_overlap_cm.values.astype(float)
            r = {"profile_id": g.profile_id.iloc[0], "depth_class": g.depth_class.iloc[0] if mode == "profile_band" else "0-30",
                 "zone": g.zone.iloc[0], "point": g.point.iloc[0], "era": g.era.iloc[0], "pos_class": g.pos_class.iloc[0],
                 "meas": np.average(g[mcol], weights=w), "sg": np.average(g[scol], weights=w), "n_src_layers": len(g)}
            rows.append(r)
        return pd.DataFrame(rows)

    out = []
    for ind, mcol, scol, lo, hi, pk in (("SOC", "soc_g_kg", "sg_soc_mean", "sg_soc_q05", "sg_soc_q95", PEAT_SOC),
                                        ("N", "n_total_g_kg", "sg_n_mean", "sg_n_q05", "sg_n_q95", PEAT_N),
                                        ("CN", "cn_meas", "sg_cn", None, None, None)):
        m0 = p[(p.sg_layer_fraction >= 0.8) & p[mcol].notna() & p[scol].notna()]
        if ind == "CN":
            m0 = m0[(m0.soc_g_kg < PEAT_SOC) & (m0.n_total_g_kg < PEAT_N) & (m0.n_total_g_kg > 0)]
        else:
            m0 = m0[m0[mcol] < pk]
        for fname, classes in PFILT:
            m = m0[m0.pos_class.isin(classes)]
            for mode in ("layer", "profile_band", "profile"):
                if m.empty:
                    continue
                d = aggregate(m, mcol, scol, mode)
                groups = [("всі", d)]
                groups += [(f"зона: {z}", g) for z, g in d.groupby("zone")]
                if mode != "profile":
                    groups += [(f"глибина: {z}", g) for z, g in d.groupby("depth_class")]
                groups += [(f"період: {z}", g) for z, g in d.groupby("era")]
                if mode == "layer":
                    for z, g in d.groupby("zone"):
                        for dcl, gg in g.groupby("depth_class"):
                            groups.append((f"зона: {z}; глибина: {dcl}", gg))
                for name, g in groups:
                    e = g.sg - g.meas
                    row = {"indicator": ind, "aggregation": mode, "pos_filter": fname, "group": name, "n_units": len(g),
                           "n_layers_source": int(len(m[m.profile_id.isin(g.profile_id)])) if mode != "layer" else len(g),
                           "n_profiles": g.profile_id.nunique(), "n_points": g.point.nunique(),
                           "meas_mean": g.meas.mean(), "SG_mean": g.sg.mean(), "meas_median": g.meas.median(), "SG_median": g.sg.median(),
                           "ME_SG_minus_meas": e.mean(), "rel_bias_pct": 100 * e.sum() / g.meas.sum(),
                           "RMSE": np.sqrt((e ** 2).mean()), "median_ratio_SG_to_meas": (g.sg / g.meas).median(),
                           "share_SG_above_meas": (e > 0).mean()}
                    if len(g) >= 4:
                        row["spearman"] = stats.spearmanr(g.meas, g.sg)[0]
                    if lo and mode == "layer":
                        row["share_in_q05_q95"] = ((g[mcol] >= g[lo]) & (g[mcol] <= g[hi])).mean()
                    out.append(row)
    res = pd.DataFrame(out)
    num = res.select_dtypes("number").columns.difference(["n_units", "n_layers_source", "n_profiles", "n_points"])
    res[num] = res[num].round(3)
    res.to_csv(os.path.join(HERE, "compare_profiles_summary.csv"), index=False, encoding="utf-8-sig")
    print(f"WoSIS: рядків {n_all}, після видалення дублів {len(p)}")
    print(res[(res.group == "всі")].to_string())


def plot_sites(df):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    col = {"UA02": "#6a4c93", "UA03": "#1982c4", "UA10": "#c1440e", "UA11": "#8ac926", "UA12": "#e9a820", "UA09": "#444"}
    fig, axs = plt.subplots(1, 3, figsize=(15, 4.8), dpi=130)
    for ax, (nm, mc, unit, lim) in zip(axs, (("N", "N_meas_gkg", "г/кг", 5), ("SOC", "SOC_meas_gkg", "г/кг", 50), ("CN", "CN_meas", "", 16))):
        for sid, g in df.groupby("site_id"):
            if sid == "UA09":
                a = g[g.arable == 1]
                x, y = a[mc], a[f"SG_{nm}_median"]
                ax.errorbar([a[mc].median()], [a[f"SG_{nm}_median"].median()],
                            xerr=[[a[mc].median() - a[mc].quantile(.25)], [a[mc].quantile(.75) - a[mc].median()]],
                            yerr=[[a[f"SG_{nm}_median"].median() - a[f"SG_{nm}_q25"].median()], [a[f"SG_{nm}_q75"].median() - a[f"SG_{nm}_median"].median()]],
                            fmt="s", color=col[sid], ms=7, capsize=3, label="UA09 рілля, n=%d (медіана, міжквартильний розмах)" % len(a))
                continue
            g = g.dropna(subset=[mc, f"SG_{nm}_ring_median"])
            if g.empty:
                continue
            for ar, mk in ((1, "o"), (0, "^")):
                gg = g[g.arable == ar]
                if gg.empty:
                    continue
                sc_ = f"SG_{nm}_nb15_median" if nm != "CN" else "SG_CN_ring_median"
                lo_ = f"SG_{nm}_nb15_p10" if nm != "CN" else "SG_CN_ring_min"
                hi_ = f"SG_{nm}_nb15_p90" if nm != "CN" else "SG_CN_ring_max"
                ax.errorbar(gg[mc], gg[sc_],
                            yerr=[(gg[sc_] - gg[lo_]).clip(lower=0), (gg[hi_] - gg[sc_]).clip(lower=0)],
                            fmt=mk, color=col[sid], ms=5, alpha=.85, lw=.8, label=f"{sid} {'рілля' if ar else 'інше'}")
        ax.plot([0, lim], [0, lim], "k--", lw=.8)
        ax.set_xlim(0, lim); ax.set_ylim(0, lim)
        ax.set_xlabel(f"виміряний {nm} {unit}".strip()); ax.set_ylabel(f"SoilGrids {nm} {unit}".strip())
        ax.set_title({"N": "N загальний", "SOC": "SOC (гумус/1,724 або виміряний С)", "CN": "C:N"}[nm], fontsize=9, loc="left")
    axs[0].legend(fontsize=6, ncol=2)
    fig.text(0.01, 0.005, "Круги: рілля, трикутники: цілина, переліг, ліс, лісосмуга, парк. Вуса для N і SOC: 10-90-й процентилі комірок у радіусі 15 км (координати наближені); для C:N мін-макс по 5 точках (~2 км). "
             "Квадрат UA09: медіана і міжквартильний розмах виміряних розрізів ріллі проти медіани і IQR комірок ріллі Кіровоградської обл. Пунктир: 1:1.", fontsize=6.5)
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(os.path.join(SG, "png", "validation_n_sites.png"))
    plt.close(fig)


if __name__ == "__main__":
    main()
