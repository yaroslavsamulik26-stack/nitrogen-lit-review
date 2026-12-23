"""Завантажує відкриті повні тексти за DOI/URL і переводить у текст.

Використання: python3 fetch_fulltext.py <файл зі списком DOI або URL> <тека виходу>
Для кожного рядка пише <тека>/<safe>.txt. Невдачі пише в <тека>/_fail.tsv.
Шлях: OpenAlex best_oa_location -> pdf_url / landing -> doi.org -> citation_pdf_url / OJS download -> текст HTML.
"""
import json, os, re, subprocess, sys, urllib.parse, urllib.request

UA = "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"


def safe(s):
    return re.sub(r"[^a-z0-9]+", "_", s.lower())[:120]


def curl(url, out):
    p = subprocess.run(["curl", "-sL", "--max-time", "45", "-A", UA, "-o", out, "-w", "%{http_code}\t%{content_type}\t%{url_effective}", url],
                       capture_output=True, text=True)
    parts = (p.stdout or "000\t\t").split("\t")
    return parts[0], parts[1] if len(parts) > 1 else "", parts[2] if len(parts) > 2 else url


def pdf_to_txt(pdf, txt):
    subprocess.run(["pdftotext", "-layout", pdf, txt], capture_output=True)
    return os.path.exists(txt) and os.path.getsize(txt) > 2000


def html_pdf_links(html, base):
    links = re.findall(r'<meta[^>]+name="citation_pdf_url"[^>]+content="([^"]+)"', html)
    links += re.findall(r'href="([^"]*/article/download/[^"]+)"', html)
    for v in re.findall(r'href="([^"]*/article/view/\d+/\d+)"', html):
        links.append(v.replace("/article/view/", "/article/download/"))
    links += re.findall(r'href="([^"]+\.pdf[^"]*)"', html)[:3]
    return [urllib.parse.urljoin(base, l.replace("&amp;", "&")) for l in links]


def html_text(html):
    t = re.sub(r"<script.*?</script>|<style.*?</style>", " ", html, flags=re.S)
    t = re.sub(r"<[^>]+>", " ", t)
    return re.sub(r"\s+", " ", t)


def openalex(doi):
    try:
        w = json.load(urllib.request.urlopen(
            f"https://api.openalex.org/works/doi:{urllib.parse.quote(doi)}?select=best_oa_location", timeout=30))
        b = w.get("best_oa_location") or {}
        return [u for u in (b.get("pdf_url"), b.get("landing_page_url")) if u]
    except Exception:
        return []


def fetch(item, outdir):
    item = item.strip()
    doi = item.lower().split("doi.org/")[-1] if ("doi.org/" in item or item.startswith("10.")) else ""
    name = safe(doi or item)
    txt = os.path.join(outdir, name + ".txt")
    if os.path.exists(txt):
        return True, "cached"
    tmp = os.path.join(outdir, "_tmp_" + name)
    cands = (openalex(doi) + ["https://doi.org/" + doi]) if doi else [item]
    last = ""
    for url in cands:
        code, ctype, eff = curl(url, tmp)
        last = f"{code} {eff}"
        if code != "200":
            continue
        if "pdf" in ctype and pdf_to_txt(tmp, txt):
            return True, eff
        if "html" in ctype:
            html = open(tmp, errors="ignore").read()
            for l in html_pdf_links(html, eff):
                c2, t2, e2 = curl(l, tmp + ".pdf")
                if c2 == "200" and "pdf" in t2 and pdf_to_txt(tmp + ".pdf", txt):
                    return True, e2
            t = html_text(html)
            if len(t) > 15000:
                open(txt, "w").write(t)
                return True, eff + " (html)"
    return False, last


def main(listfile, outdir):
    os.makedirs(outdir, exist_ok=True)
    ok, fails = 0, []
    for line in open(listfile):
        if not line.strip():
            continue
        good, info = fetch(line, outdir)
        if good:
            ok += 1
        else:
            fails.append(f"{line.strip()}\t{info}")
    for f in os.listdir(outdir):
        if f.startswith("_tmp_"):
            os.remove(os.path.join(outdir, f))
    open(os.path.join(outdir, "_fail.tsv"), "w").write("\n".join(fails))
    print(f"ok={ok} fail={len(fails)}")


if __name__ == "__main__":
    main(*sys.argv[1:3])
