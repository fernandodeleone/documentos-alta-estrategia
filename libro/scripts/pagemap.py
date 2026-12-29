import json, re, subprocess, sys

META = "/tmp/claude-0/s/703608120789/scratchpad/toc_meta.json"
pdf, out = sys.argv[1], sys.argv[2]
meta = json.load(open(META, encoding="utf-8"))

n = int(re.search(r"Pages:\s+(\d+)", subprocess.run(["pdfinfo", pdf], capture_output=True, text=True).stdout).group(1))
pages = []
for p in range(1, n + 1):
    t = subprocess.run(["pdftotext", "-f", str(p), "-l", str(p), pdf, "-"], capture_output=True, text=True).stdout
    # se ignoran las líneas con puntos de guía (índice)
    lines = [l.strip() for l in t.split("\n") if l.strip() and not re.search(r"\.{4}", l)]
    pages.append(lines)


def find(pat, start=0):
    for i in range(start, len(pages)):
        for l in pages[i]:
            if re.search(pat, l):
                return i + 1
    return None


def roman(k):
    vals = [(10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
    r = ""
    for v, s in vals:
        while k >= v:
            r += s
            k -= v
    return r


intro = find(r"^1\. Introducción y cómo usar")
res = {}
missing = []
for e in meta:
    idx = find(e["detect"], 0 if e["kind"] == "front" else intro - 1)
    if idx is None:
        missing.append(e["key"])
        continue
    res[e["key"]] = roman(idx) if e["kind"] == "front" else str(idx - intro + 1)
json.dump(res, open(out, "w", encoding="utf-8"), ensure_ascii=False)
print("páginas PDF:", n, "| intro en PDF:", intro, "| encontradas:", len(res), "| no encontradas:", missing)
