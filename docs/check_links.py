"""Перевіряє посилання у всіх .md репозиторію.

1. Markdown-посилання [текст](шлях) і [текст](шлях#якір): шлях відносно теки файлу, має існувати. Зовнішні http(s) пропускаються.
2. Шляхи в зворотних лапках (`01_ukraine_review/build.py`, `raw/a1.jsonl`): шлях з розширенням файлу або з префіксом
   пронумерованої теки перевіряється відносно кореня репозиторію або теки файлу. Шаблони (*, {, <) пропускаються.
   Невизначені шляхи без префікса дають лише попередження.

Запуск: python3 docs/check_links.py   (код виходу 1, якщо є зламані посилання).
"""
import re
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
SKIP_DIRS = {".git", "__pycache__", "node_modules"}
EXT = (".md", ".py", ".xlsx", ".csv", ".tsv", ".jsonl", ".json", ".png", ".txt", ".tif", ".npz")
PREFIX = re.compile(r"^(0\d_\w+|docs|archive)/")
LINK = re.compile(r"\[[^\]]*\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)")
TICK = re.compile(r"`([^`\n]+)`")
# Теки, які не лежать у git (відтворюються скриптами) або є прикладами в тексті
GENERATED = ("work/pdf", "work/txt", "work/t.pdf", "work/bak", "work/a1", "raw/worldcover_cache", "/home/", "work/norms", "work/user_src", "work/soilval")


def md_files():
    for p in sorted(REPO.rglob("*.md")):
        if not (set(p.relative_to(REPO).parts) & SKIP_DIRS):
            yield p


def main():
    broken, warn, total = [], [], 0
    for md in md_files():
        rel = md.relative_to(REPO)
        text = md.read_text(encoding="utf-8")
        for m in LINK.finditer(text):
            tgt = m.group(1)
            if re.match(r"^(https?:|mailto:|#)", tgt):
                continue
            path = tgt.split("#")[0]
            total += 1
            if path and not (md.parent / path).exists():
                broken.append(f"{rel}: [{m.group(0)[:60]}] -> {path}")
        for m in TICK.finditer(text):
            tok = m.group(1).strip().rstrip(".,;:")
            tok = re.sub(r":\d+(?:[-–]\d+)?$", "", tok)  # path:line
            if any(c in tok for c in "*{<>|()= ") or tok.startswith(("http", "-", "/")) and not tok.startswith("/home"):
                continue
            if "/" not in tok and not tok.endswith(EXT):
                continue
            if not (PREFIX.match(tok) or tok.endswith(EXT) or tok.endswith("/")):
                continue
            if any(g in tok for g in GENERATED):
                continue
            total += 1
            cands = [REPO / tok, md.parent / tok]
            if any(c.exists() for c in cands):
                continue
            (broken if PREFIX.match(tok) else warn).append(f"{rel}: `{tok}`")
    print(f"перевірено посилань: {total}; зламаних: {len(broken)}; попереджень: {len(warn)}")
    for b in broken:
        print("ЗЛАМАНО", b)
    if "-v" in sys.argv:
        for w in warn:
            print("увага", w)
    return 1 if broken else 0


if __name__ == "__main__":
    sys.exit(main())
