"""Автоматичний пошук підозрілих значень у raw/*.jsonl. Пише audit/anomalies.tsv."""
import json, glob, re, sys
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
LEAD = re.compile(r"^\s*[≈~]?\s*([-−–])?\s*(\d+(?:[.,]\d+)?)(?:\s*[-–]\s*(\d+(?:[.,]\d+)?))?")
def lead(s):
    s = str(s).strip(); m = LEAD.match(s)
    if not m: return None
    a = float(m.group(2).replace(",", "."))
    if m.group(3): return (a + float(m.group(3).replace(",", "."))) / 2
    return -a if m.group(1) in ("-", "−") else a
def nums(s): return [float(x.replace(",", ".")) for x in re.findall(r"\d+(?:[.,]\d+)?", str(s))]
# типові межі врожаю т/га
YMAX = {"кукурудза": 18, "соняшник": 5.5, "соя": 5.5, "ріпак": 6.5, "пшениця": 11, "ячмінь": 10, "жито": 9, "овес": 8}
AEMAX = {"кукурудза": 60, "соняшник": 20, "соя": 25, "ріпак": 25, "пшениця": 45, "ячмінь": 45, "жито": 40, "овес": 40}
out = []
for f in sorted(glob.glob(str(ROOT / "raw/*.jsonl"))):
    for i, l in enumerate(open(f, encoding="utf-8"), 1):
        if not l.strip(): continue
        d = json.loads(l); rid = f"{Path(f).stem[:2]}#{i}"
        crop = d.get("crop", "").lower(); key = next((k for k in YMAX if k in crop), None)
        ae = lead(d.get("ae_kg_per_kg_n", "")); y0 = lead(d.get("control_yield_t_ha", "")); g = lead(d.get("yield_gain_t_ha", ""))
        nmax = lead(d.get("agronomic_max_n", "")); iv = nums(d.get("n_interval", ""))
        flags = []
        if ae is not None and ae < 0: flags.append(f"AE від'ємна ({ae})")
        if ae is not None and key and ae > AEMAX[key]: flags.append(f"AE завелика для культури ({ae} > {AEMAX[key]})")
        if y0 is not None and key and y0 > YMAX[key]: flags.append(f"контроль {y0} т/га > норми {YMAX[key]}: можливо ц/га або біомаса")
        if y0 is not None and y0 < 0.5: flags.append(f"контроль {y0} т/га дуже низький")
        if nmax is not None and (nmax < 20 or nmax > 300): flags.append(f"стеля N поза 20–300 ({nmax})")
        if ae is not None and g is not None and len(iv) >= 2 and iv[1] > iv[0]:
            exp = ae * (iv[1] - iv[0]) / 1000
            if exp > 0 and abs(g - exp) / max(exp, 0.05) > 0.5 and abs(g - exp) > 0.3:
                flags.append(f"прибавка {g} не узгоджується з AE×доза ({exp:.2f}) для інтервалу {iv[0]:g}-{iv[1]:g}")
        if ae is not None and not y0 and "змішан" not in (d.get("ae_kg_per_kg_n","") + d.get("notes","")).lower() and d.get("verification") != "full_text":
            flags.append("AE без контролю і не з повного тексту")
        if d.get("verification") == "snippet" and (ae is not None or nmax is not None): flags.append("число лише зі сніпета")
        if not d.get("url"): flags.append("немає посилання")
        for fl in flags: out.append((rid, d.get("crop",""), d.get("zone",""), f'{d.get("authors","").split(",")[0]} {d.get("pub_year","")}', fl, d.get("verification","")))
(ROOT / "audit/anomalies.tsv").write_text("id\tкультура\tзона\tджерело\tпроблема\tверифікація\n" + "\n".join("\t".join(map(str, r)) for r in out), encoding="utf-8")
from collections import Counter
print(len(out), "прапорців у", len({r[0] for r in out}), "рядках")
for k, v in Counter(r[4].split(" (")[0].split(" ")[0:3].__str__() for r in out).most_common(): pass
for k, v in Counter(re.sub(r"[\d.,()>\-–×]+", "", r[4]).strip()[:45] for r in out).most_common(): print(v, k)
