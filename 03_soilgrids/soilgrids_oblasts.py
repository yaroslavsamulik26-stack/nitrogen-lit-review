#!/usr/bin/env python3
"""SoilGrids 2.0 по областях і природних зонах України, шар 5–30 см.

Дані: ISRIC SoilGrids 2.0 (Poggio et al., 2021, SOIL 7:217–240), WCS maps.isric.org,
середні прогнози (mean), растр у EPSG:4326 з кроком 0,025° (оригінал 250 м).
Крок растру: 0,025° ≈ 2,8 км за широтою × 1,9 км за довготою; запит WCS з SCALESIZE, метод ресемплінгу сервера не задано (ймовірно найближчий сусід), пікселі рівноваги без поправки на площу.
Межі областей: Highcharts map collection (ua-oblasts-highcharts.geo.json), перераховані в широту/довготу.

Показники і перерахунок одиниць (з одиниць SoilGrids у звичні):
  nitrogen  cg/kg  ÷100 → г/кг загального N
  soc       dg/kg  ÷10  → г/кг органічного C; гумус ≈ SOC × 1,724
  clay,sand g/kg   ÷10  → %
  bdod      cg/cm³ ÷100 → г/см³ щільність
  wv0033, wv1500  10⁻³ см³/см³ ÷10 → об. % вологи при −33 кПа (польова вологоємність)
                  і −1500 кПа (вологість в'янення)
Похідні:
  доступна волога, мм у 5–30 см = (wv0033 − wv1500) по шарах × товщина шару (мм) / 100
  доступна волога за Saxton & Rawls (2006) — та сама величина, але з глини, піску й органіки
    (альтернативний розрахунок з тих самих вхідних даних SoilGrids (не незалежна перевірка); див. 03_soilgrids/README.md, чому вони розходяться)
  запас загального N, т/га у 5–30 см = Σ N(г/кг) × bdod(г/см³) × товщина(см) × 100 / 1000
  запас N рахується для дрібнозему без поправки на кам'янистість (cfvo)
Основні показники (grid) рахуються лише з шарів 5–15 і 15–30 см, зважених товщиною (10 і 15 см).
Доступна волога і запас N — для шару 5–30 см (товщина 25 см).
Шар 0–5 см у основні таблиці не входить: у SoilGrids він має азот і органічний вуглець
у 2,5–4,2 раза для N і 2,1–2,5 раза для SOC (за stats/depth_profile.csv) вищі, ніж 5–15 см, навіть у Степу, де майже вся площа — рілля, переорана на 20–30 см,
тож для ріллі цей шар ненадійний. Його медіани виведені окремим аркушем (лише для перевірки).

Запуск: python3 soilgrids_oblasts.py  (качає растри в 03_soilgrids/raw/, якщо їх ще нема)
Маска ріллі: ESA WorldCover 2021 v200 (клас 40), частки на сітці SoilGrids — worldcover_mask.py → raw/worldcover_fractions.npz.
Вихід: 03_soilgrids/soilgrids_ukraine.xlsx, 03_soilgrids/png/*.png
"""
import json, os, subprocess, sys
import worldcover_mask as WC
import numpy as np
import rasterio
from rasterio.features import geometry_mask
from shapely.geometry import shape, mapping
from shapely.ops import transform as stransform  # noqa
from pyproj import Transformer
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.join(HERE, "raw")
BBOX = (22.0, 44.3, 40.3, 52.4)  # lon_min, lat_min, lon_max, lat_max
W, H = 733, 324
PROPS = {"nitrogen": 100, "soc": 10, "clay": 10, "sand": 10, "bdod": 100, "wv0033": 10, "wv1500": 10}
DEPTHS = [("0-5cm", 5), ("5-15cm", 10), ("15-30cm", 15)]
MAIN = [("5-15cm", 10), ("15-30cm", 15)]  # основний шар 5–30 см (0–5 см ненадійний для ріллі)

UA_NAME = {"ua-vo": "Волинська", "ua-rv": "Рівненська", "ua-zt": "Житомирська", "ua-ch": "Чернігівська",
           "ua-kv": "Київська", "ua-kc": "м. Київ", "ua-sm": "Сумська", "ua-lv": "Львівська", "ua-tp": "Тернопільська",
           "ua-km": "Хмельницька", "ua-vi": "Вінницька", "ua-ck": "Черкаська", "ua-pl": "Полтавська",
           "ua-kk": "Харківська", "ua-if": "Івано-Франківська", "ua-cv": "Чернівецька", "ua-zk": "Закарпатська",
           "ua-my": "Одеська", "ua-mk": "Миколаївська", "ua-ks": "Херсонська", "ua-zp": "Запорізька",
           "ua-dp": "Дніпропетровська", "ua-dt": "Донецька", "ua-lh": "Луганська", "ua-kh": "Кіровоградська",
           "ua-kr": "АР Крим", "ua-sc": "м. Севастополь"}
# переважна природна зона області; межі зон перетинають області, тож це спрощення
ZONE = {**{k: "Полісся" for k in ("ua-vo", "ua-rv", "ua-zt", "ua-ch")},
        **{k: "Лісостеп" for k in ("ua-kv", "ua-kc", "ua-sm", "ua-lv", "ua-tp", "ua-km", "ua-vi", "ua-ck",
                                    "ua-pl", "ua-kk")},
        **{k: "Степ" for k in ("ua-my", "ua-mk", "ua-ks", "ua-zp", "ua-dp", "ua-dt", "ua-lh", "ua-kh", "ua-kr", "ua-sc")},
        **{k: "Карпати і Прикарпаття" for k in ("ua-if", "ua-cv", "ua-zk")}}


def url(prop, depth):
    return ("https://maps.isric.org/mapserv?map=/map/{p}.map&SERVICE=WCS&VERSION=2.0.1&REQUEST=GetCoverage"
            "&COVERAGEID={p}_{d}_mean&FORMAT=GEOTIFF_INT16&SUBSET=long({x0},{x1})&SUBSET=lat({y0},{y1})"
            "&SUBSETTINGCRS=http://www.opengis.net/def/crs/EPSG/0/4326&OUTPUTCRS=http://www.opengis.net/def/crs/EPSG/0/4326"
            "&SCALESIZE=long({w}),lat({h})").format(p=prop, d=depth, x0=BBOX[0], x1=BBOX[2], y0=BBOX[1], y1=BBOX[3], w=W, h=H)


def fetch():
    os.makedirs(RAW, exist_ok=True)
    for p in PROPS:
        for d, _ in DEPTHS:
            f = os.path.join(RAW, f"{p}_{d}.tif")
            if os.path.exists(f) and os.path.getsize(f) > 10000:
                continue
            for attempt in range(3):
                r = subprocess.run(["curl", "-s", "--max-time", "180", "-o", f, "-w", "%{http_code}", url(p, d)],
                                   capture_output=True, text=True)
                if r.stdout == "200" and os.path.getsize(f) > 10000:
                    break
            else:
                sys.exit(f"не вдалося завантажити {p} {d}: HTTP {r.stdout}")
            print("ok", p, d)


def read(p, d):
    with rasterio.open(os.path.join(RAW, f"{p}_{d}.tif")) as src:
        a = src.read(1).astype("float64")
        nod = src.nodata
        tr = src.transform
    a[(a <= 0) | ((a == nod) if nod is not None else False)] = np.nan  # 0 = маска (міста, вода) у SoilGrids
    return a / PROPS[p], tr


def oblasts():
    d = json.load(open(os.path.join(HERE, "ua-oblasts-highcharts.geo.json"), encoding="utf-8"))
    t = d["hc-transform"]["default"]
    tr = Transformer.from_crs(t["crs"], "EPSG:4326", always_xy=True)

    def inv(x, y, z=None):
        X = (np.asarray(x) - t["jsonmarginX"]) / t["jsonres"] / t["scale"] + t["xoffset"]
        Y = (np.asarray(y) - t["jsonmarginY"]) / t["jsonres"] / t["scale"] + t["yoffset"]
        return tr.transform(X, Y)
    out = {}
    for f in d["features"]:
        k = f["properties"]["hc-key"]
        out[k] = stransform(inv, shape(f["geometry"]))
    return out


def saxton_awc(sand_pct, clay_pct, soc_gkg):
    """Saxton & Rawls 2006 (SSSAJ 70:1569): θ(−33 кПа) − θ(−1500 кПа), м³/м³.
    Альтернативний розрахунок з тих самих вхідних даних SoilGrids (не незалежна перевірка): рахує вологу з гранскладу й органіки, а не з карт wv0033/wv1500.
    OM обмежено 8 % (межа застосовності рівнянь)."""
    S, C = sand_pct / 100, clay_pct / 100
    OM = np.minimum(soc_gkg * 1.724 / 10, 8.0)
    t15 = -0.024 * S + 0.487 * C + 0.006 * OM + 0.005 * S * OM - 0.013 * C * OM + 0.068 * S * C + 0.031
    th15 = t15 + (0.14 * t15 - 0.02)
    t33 = -0.251 * S + 0.195 * C + 0.011 * OM + 0.006 * S * OM - 0.027 * C * OM + 0.452 * S * C + 0.299
    th33 = t33 + (1.283 * t33 ** 2 - 0.374 * t33 - 0.015)
    return th33 - th15


def make_grid(layers, tr=None):
    """Основні показники з шарів 5–15 і 15–30 см (зважені товщиною). Спільна для stats_metrics.py."""
    thick = dict(MAIN)
    tot = sum(thick.values())

    def wmean(p):
        return sum(layers[p][d] * thick[d] for d in thick) / tot
    return {
        "N загальний, г/кг": wmean("nitrogen"),
        "N загальний 15–30 см, г/кг": layers["nitrogen"]["15-30cm"],
        "SOC, г/кг": wmean("soc"),
        "Гумус (SOC×1,724), %": wmean("soc") * 1.724 / 10,
        "Гумус 15–30 см, %": layers["soc"]["15-30cm"] * 1.724 / 10,
        "Глина, %": wmean("clay"),
        "Пісок, %": wmean("sand"),
        "Щільність, г/см³": wmean("bdod"),
        "Польова вологоємність (−33 кПа), об.%": wmean("wv0033"),
        "Вологість в'янення (−1500 кПа), об.%": wmean("wv1500"),
        "Доступна волога 5–30 см, мм": sum((layers["wv0033"][d] - layers["wv1500"][d]) * thick[d] * 10 / 100 for d in thick),
        "Запас N загального 5–30 см, т/га": sum(layers["nitrogen"][d] * layers["bdod"][d] * thick[d] * 100 for d in thick) / 1000,
        "C:N": wmean("soc") / wmean("nitrogen"),
        "Доступна волога 5–30 см за Saxton–Rawls 2006, мм": sum(saxton_awc(layers["sand"][d], layers["clay"][d], layers["soc"][d]) * thick[d] * 10 for d in thick),
    }


def main():
    fetch()
    layers = {p: {d: read(p, d)[0] for d, _ in DEPTHS} for p in PROPS}
    _, tr = read("nitrogen", "0-5cm")
    grid = make_grid(layers, tr)
    top = {"N загальний, г/кг": layers["nitrogen"]["0-5cm"],
           "SOC, г/кг": layers["soc"]["0-5cm"],
           "Гумус (SOC×1,724), %": layers["soc"]["0-5cm"] * 1.724 / 10}
    obl = oblasts()
    wc = WC.load()  # частки класів ESA WorldCover на сітці SoilGrids
    crop = wc["crop"]
    rows, zone_px, top_rows = [], {}, []
    oblast_px = {}
    for k, geom in obl.items():
        m = ~geometry_mask([mapping(geom)], out_shape=(H, W), transform=tr, all_touched=False)
        valid = m & ~np.isnan(grid["N загальний, г/кг"])
        row = {"Область": UA_NAME.get(k, k), "Зона (переважна)": ZONE.get(k, "?"),
               "Міський анклав (не для рейтингів)": "так" if k in ("ua-kc", "ua-sc") else "ні",
               "Пікселів з даними": int(valid.sum()),
               "Частка площі без даних, %": round(100 * (1 - valid.sum() / max(m.sum(), 1)), 1),
               "Частка ріллі (WorldCover клас 40), % площі": round(100 * float(np.mean(crop[valid])), 1) if valid.any() else None}
        oblast_px[k] = valid
        for name, g in grid.items():
            v = g[valid]
            row[name] = round(float(np.nanmedian(v)), 2) if v.size else None
        rows.append(row)
        zone_px.setdefault(ZONE.get(k, "?"), np.zeros((H, W), bool))
        zone_px[ZONE.get(k, "?")] |= valid
        tr_row = {"Тип": "Область", "Назва": UA_NAME.get(k, k), "Пікселів": int(valid.sum())}
        for name, g in top.items():
            v = g[valid]
            tr_row[name] = round(float(np.nanmedian(v)), 2) if np.isfinite(v).any() else None
        top_rows.append(((ZONE.get(k, "?")), tr_row))
    zones = []
    for z, msk in zone_px.items():
        row = {"Зона": z, "Пікселів": int(msk.sum())}
        for name, g in grid.items():
            v = g[msk]
            v = v[~np.isnan(v)]
            row[name] = round(float(np.median(v)), 2)
            row[name + " (P10–P90)"] = f"{np.percentile(v, 10):.2f}–{np.percentile(v, 90):.2f}"
        zones.append(row)
    order = {"Полісся": 0, "Лісостеп": 1, "Степ": 2, "Карпати і Прикарпаття": 3}
    rows.sort(key=lambda r: (order.get(r["Зона (переважна)"], 9), r["Область"]))
    zones.sort(key=lambda r: order.get(r["Зона"], 9))
    top_zone = []
    for z, msk in zone_px.items():
        r = {"Тип": "Зона", "Назва": z, "Пікселів": int(msk.sum())}
        for name, g in top.items():
            v = g[msk]
            v = v[np.isfinite(v)]
            r[name] = round(float(np.median(v)), 2) if v.size else None
        top_zone.append(r)
    top_zone.sort(key=lambda r: order.get(r["Назва"], 9))
    top_sheet = top_zone + [r for _, r in sorted(top_rows, key=lambda t: (order.get(t[0], 9), t[1]["Назва"]))]
    crop_sheets = cropland_sheets(grid, top, crop, obl, oblast_px, zone_px)
    write(rows, zones, top_sheet, crop_sheets)
    plot(grid, obl, crop)
    for z in zones:
        print(z["Зона"], z["N загальний, г/кг"], z["Гумус (SOC×1,724), %"], z["Доступна волога 5–30 см, мм"], z["Глина, %"])


CROP_THR = 0.5


def cropland_sheets(grid, top, crop, obl, oblast_px, zone_px, thr=CROP_THR):
    """Медіани по областях і зонах лише для комірок з часткою ріллі > thr (WorldCover клас 40)."""
    order = {"Полісся": 0, "Лісостеп": 1, "Степ": 2, "Карпати і Прикарпаття": 3}
    out = {}
    for tag, metrics in (("main", grid), ("top", top)):
        data = []
        units = [("Зона", z, m) for z, m in zone_px.items()] + [("Область", UA_NAME.get(k, k), m) for k, m in oblast_px.items()]
        for typ, name, m in units:
            kept = m & (crop > thr)
            r = {"Тип": typ, "Назва": name,
                 "Зона": name if typ == "Зона" else ZONE.get([k for k in UA_NAME if UA_NAME[k] == name][0], "?"),
                 "Комірок з даними": int(m.sum()), "Комірок ріллі (>%d%%)" % round(100 * thr): int(kept.sum()),
                 "Частка комірок ріллі, %": round(100 * kept.sum() / max(m.sum(), 1), 1)}
            for key, g in metrics.items():
                v = g[kept]
                v = v[np.isfinite(v)]
                r[key + " (медіана, лише рілля)"] = round(float(np.median(v)), 2) if v.size >= 5 else None
            data.append(r)
        data.sort(key=lambda r: (r["Тип"] != "Зона", order.get(r["Зона"], 9), r["Назва"]))
        out[tag] = data
    return out


def write(rows, zones, top_sheet, crop_sheets=None):
    wb = Workbook()
    for title, data in (("Області", rows), ("Зони", zones)):
        ws = wb.active if title == "Області" else wb.create_sheet(title)
        ws.title = title
        hdr = list(data[0].keys())
        ws.append(hdr)
        for r in data:
            ws.append([r[h] for h in hdr])
        for c in ws[1]:
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDE7D0")
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for i, h in enumerate(hdr, 1):
            ws.column_dimensions[get_column_letter(i)].width = 16 if i > 1 else 22
        ws.freeze_panes = "B2"
    t = wb.create_sheet("Шар 0–5 см (ненадійний)")
    t.append(["Шар 0–5 см ненадійний для ріллі: у SoilGrids він має азот і органічний вуглець у 2,5–4,2 раза для N і 2,1–2,5 раза для SOC (за stats/depth_profile.csv) вищі, ніж 5–15 см, навіть у Степу, де рілля переорана на 20–30 см. Не використовувати для висновків."])
    t["A1"].font = Font(bold=True, color="9C0006")
    th = ["Тип", "Назва", "Пікселів", "N загальний 0–5 см, г/кг (медіана)", "SOC 0–5 см, г/кг (медіана)", "Гумус 0–5 см, % (медіана)"]
    t.append(th)
    for c in t[2]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDE7D0")
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in top_sheet:
        t.append([r["Тип"], r["Назва"], r["Пікселів"], r["N загальний, г/кг"], r["SOC, г/кг"], r["Гумус (SOC×1,724), %"]])
    for i, w in enumerate([10, 24, 12, 26, 24, 22], 1):
        t.column_dimensions[get_column_letter(i)].width = w
    t.freeze_panes = "A3"
    for tag, title, note in (("main", "Лише рілля (>50% ріллі)", "Шар 5–30 см; лише комірки 0,025°, де частка ріллі (ESA WorldCover 2021, клас 40) > 50%."),
                             ("top", "Рілля, шар 0–5 см (>50%)", "Шар 0–5 см (ненадійний, лише для порівняння); лише комірки з часткою ріллі > 50%.")):
        if not crop_sheets:
            break
        data = crop_sheets[tag]
        ws = wb.create_sheet(title)
        ws.append([note])
        ws["A1"].font = Font(bold=True)
        hdr = list(data[0].keys())
        ws.append(hdr)
        for c in ws[2]:
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDE7D0")
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for r in data:
            ws.append([r[h] for h in hdr])
        for i, h in enumerate(hdr, 1):
            ws.column_dimensions[get_column_letter(i)].width = 22 if i == 2 else 16
        ws.freeze_panes = "C3"
    m = wb.create_sheet("Методика")
    for line in (__doc__ or "").splitlines():
        m.append([line])
    m.column_dimensions["A"].width = 120
    wb.save(os.path.join(HERE, "soilgrids_ukraine.xlsx"))


def plot(grid, obl, crop=None):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    os.makedirs(os.path.join(HERE, "png"), exist_ok=True)
    ext = (BBOX[0], BBOX[2], BBOX[1], BBOX[3])
    _, tr = read("nitrogen", "0-5cm")
    inside = ~geometry_mask([mapping(g) for g in obl.values()], out_shape=(H, W), transform=tr)
    AWC_WV = "Доступна волога 5–30 см, мм"
    AWC_SR = "Доступна волога 5–30 см за Saxton–Rawls 2006, мм"
    # спільна шкала для двох карт вологи: 2–98 перцентиль, обчислений по обох разом
    both = np.concatenate([np.where(inside, grid[k], np.nan).ravel() for k in (AWC_WV, AWC_SR)])
    awc_lo, awc_hi = np.nanpercentile(both, [2, 98])
    jobs = [("N загальний, г/кг", "Greens", "n_total", "SoilGrids 2.0: N загальний, г/кг (шар 5–30 см)", None, None),
            (AWC_WV, "Blues", "awc_wv", "SoilGrids 2.0: доступна волога, карти wv (шар 5–30 см), мм", awc_lo, awc_hi),
            (AWC_SR, "Blues", "awc_saxton", "Доступна волога, Saxton–Rawls (шар 5–30 см), мм", awc_lo, awc_hi),
            ("Гумус (SOC×1,724), %", "YlOrBr", "humus", "SoilGrids 2.0: гумус (шар 5–30 см), %", None, None),
            ("Глина, %", "Purples", "clay", "SoilGrids 2.0: глина (шар 5–30 см), %", None, None)]
    for name, cmap, fn, title, vlo, vhi in jobs:
        fig, ax = plt.subplots(figsize=(8, 4.6), dpi=150)
        a = np.where(inside, grid[name], np.nan)
        if vlo is None:
            vlo, vhi = np.nanpercentile(a, [2, 98])
        im = ax.imshow(a, extent=ext, cmap=cmap, origin="upper", aspect=1.45, vmin=vlo, vmax=vhi)
        for g in obl.values():
            for poly in getattr(g, "geoms", [g]):
                x, y = poly.exterior.xy
                ax.plot(x, y, color="#4d4d4d", lw=0.5)
        ax.set_xlim(BBOX[0], BBOX[2]); ax.set_ylim(BBOX[1], BBOX[3])
        ax.set_axis_off()
        ax.set_title(title, loc="left", fontsize=10)
        cb = fig.colorbar(im, ax=ax, shrink=0.7)
        cb.ax.tick_params(labelsize=7)
        note = "Білі ділянки: міста й водойми (маска SoilGrids). Крок растру 0,025° ≈ 2,8 × 1,9 км. "
        note += ("Шкала спільна для обох карт вологи, обрізана по 2–98 перцентилю обох." if vlo is not None
                 else "Шкала обрізана по 2–98 перцентилю.")
        fig.text(0.01, 0.02, note, fontsize=7, color="#6b6b6b")
        fig.tight_layout()
        fig.savefig(os.path.join(HERE, "png", f"{fn}.png"))
        plt.close(fig)
    if crop is not None:
        for fn, arr, cmap, title, vlo, vhi, note in (
                ("cropland_share", np.where(inside, crop, np.nan), "YlGn", "Частка ріллі в комірці 0,025° (ESA WorldCover 2021, клас 40)", 0, 1,
                 "Частка пікселів 10 м класу «Cropland» у комірці."),
                ("n_total_cropland", np.where(inside & (crop > CROP_THR), grid["N загальний, г/кг"], np.nan), "Greens",
                 "N загальний, г/кг (шар 5–30 см), лише комірки з часткою ріллі > 50%", None, None,
                 "Білі комірки: рілля ≤ 50% або немає даних. Шкала по 2–98 перцентилю.")):
            fig, ax = plt.subplots(figsize=(8, 4.6), dpi=150)
            if vlo is None:
                vlo, vhi = np.nanpercentile(arr, [2, 98])
            im = ax.imshow(arr, extent=ext, cmap=cmap, origin="upper", aspect=1.45, vmin=vlo, vmax=vhi)
            for g in obl.values():
                for poly in getattr(g, "geoms", [g]):
                    x, y = poly.exterior.xy
                    ax.plot(x, y, color="#4d4d4d", lw=0.5)
            ax.set_xlim(BBOX[0], BBOX[2]); ax.set_ylim(BBOX[1], BBOX[3])
            ax.set_axis_off()
            ax.set_title(title, loc="left", fontsize=10)
            cb = fig.colorbar(im, ax=ax, shrink=0.7)
            cb.ax.tick_params(labelsize=7)
            fig.text(0.01, 0.02, note + " Крок растру 0,025° ≈ 2,8 × 1,9 км.", fontsize=7, color="#6b6b6b")
            fig.tight_layout()
            fig.savefig(os.path.join(HERE, "png", f"{fn}.png"))
            plt.close(fig)


if __name__ == "__main__":
    main()
