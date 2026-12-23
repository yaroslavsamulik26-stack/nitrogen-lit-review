#!/usr/bin/env python3
"""Маска ріллі з ESA WorldCover 2021 v200 для сітки SoilGrids (0,025°, 733×324).

Тайли COG (3°×3°, 10 м) читаються через /vsicurl/ на рівні оглядів (overview), без завантаження повних
тайлів: out_shape = 4500×4500 на тайл, тобто піксель ≈ 0,00067° ≈ 74 м × 52 м (рівень 8 з 1:8).
Для кожної комірки сітки SoilGrids (make_grid: BBOX, W×H) рахуємо частку пікселів класів
10 (дерева), 40 (рілля), 50 (забудова), 90 (трав'яні болота) від усіх пікселів комірки
(у знаменнику всі класи, включно з водою 80 і морем 0/відсутніми тайлами).
Ресемплінг оглядів у самому COG — найближчий сусід/режим на стороні постачальника; ми додатково не усереднюємо.
Кеш: raw/worldcover_cache/{тайл}.npy (масив оглядів), raw/worldcover_fractions.npz.
Запуск: python3 worldcover_mask.py   (вихід: raw/worldcover_fractions.npz з ключами crop, tree, wetland, built, valid)
"""
import os

os.environ.setdefault("CURL_CA_BUNDLE", "/root/.ccr/ca-bundle.crt")
os.environ.setdefault("SSL_CERT_FILE", "/root/.ccr/ca-bundle.crt")
import numpy as np
import rasterio
from rasterio.errors import RasterioIOError

HERE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.join(HERE, "raw")
CACHE = os.path.join(RAW, "worldcover_cache")
OUTF = os.path.join(RAW, "worldcover_fractions.npz")
BBOX = (22.0, 44.3, 40.3, 52.4)  # як у soilgrids_oblasts.py
W, H = 733, 324
DX, DY = (BBOX[2] - BBOX[0]) / W, (BBOX[3] - BBOX[1]) / H
OV = 4500  # пікселів на тайл (3°) -> 0,00067°
BASE = "https://esa-worldcover.s3.eu-central-1.amazonaws.com/v200/2021/map/ESA_WorldCover_10m_2021_v200_{n}_Map.tif"
CLASSES = {"crop": 40, "tree": 10, "wetland": 90, "built": 50}


def tile_name(lat, lon):
    return f"N{lat:02d}E{lon:03d}"


def get_tile(lat, lon):
    """Масив оглядів тайла (OV×OV, uint8) або None, якщо тайла немає (море)."""
    n = tile_name(lat, lon)
    f = os.path.join(CACHE, n + ".npy")
    if os.path.exists(f):
        a = np.load(f)
        return None if a.size == 1 else a
    os.makedirs(CACHE, exist_ok=True)
    try:
        with rasterio.Env(GDAL_DISABLE_READDIR_ON_OPEN="EMPTY_DIR", CPL_VSIL_CURL_ALLOWED_EXTENSIONS=".tif",
                          GDAL_HTTP_MAX_RETRY="3", GDAL_HTTP_RETRY_DELAY="2"):
            with rasterio.open("/vsicurl/" + BASE.format(n=n)) as src:
                a = src.read(1, out_shape=(OV, OV), resampling=rasterio.enums.Resampling.nearest)
    except RasterioIOError as e:
        print("немає тайла", n, str(e)[:80])
        np.save(f, np.zeros(1, "uint8"))
        return None
    np.save(f, a)
    print("ok", n)
    return a


def main():
    ncell = W * H
    cnt = {k: np.zeros(ncell, np.int64) for k in CLASSES}
    tot = np.zeros(ncell, np.int64)
    step = 3.0 / OV
    for lat in range(42, 54, 3):
        for lon in range(21, 42, 3):
            if lat + 3 <= BBOX[1] or lat >= BBOX[3] or lon + 3 <= BBOX[0] or lon >= BBOX[2]:
                continue
            a = get_tile(lat, lon)
            if a is None:
                continue
            lats = lat + 3 - (np.arange(OV) + 0.5) * step
            lons = lon + (np.arange(OV) + 0.5) * step
            row = np.floor((BBOX[3] - lats) / DY).astype(int)
            col = np.floor((lons - BBOX[0]) / DX).astype(int)
            rok, cok = (row >= 0) & (row < H), (col >= 0) & (col < W)
            sub = a[np.ix_(rok, cok)]
            idx = (row[rok][:, None] * W + col[cok][None, :])
            tot += np.bincount(idx.ravel(), minlength=ncell)
            for k, c in CLASSES.items():
                cnt[k] += np.bincount(idx[sub == c], minlength=ncell)
    out = {k: (v / np.maximum(tot, 1)).reshape(H, W).astype("float32") for k, v in cnt.items()}
    out["valid"] = (tot > 0).reshape(H, W)
    np.savez_compressed(OUTF, **out)
    print("збережено", OUTF, {k: round(float(out[k][out["valid"]].mean()), 3) for k in CLASSES})


def load():
    z = np.load(OUTF)
    return {k: z[k] for k in z.files}


if __name__ == "__main__":
    main()
