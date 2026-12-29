import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
from matplotlib.font_manager import FontProperties
from PIL import Image, ImageChops
import os
R = FontProperties(fname=os.path.expanduser("~/.fonts/Montserrat-Regular.ttf"))
B = FontProperties(fname=os.path.expanduser("~/.fonts/MontserratBold-Regular.ttf"))
I = FontProperties(fname=os.path.expanduser("~/.fonts/Montserrat-Italic.ttf"))
fig, ax = plt.subplots(figsize=(12, 9.6), dpi=150)
ax.set_xlim(0, 12); ax.set_ylim(0, 9.6); ax.axis("off")
def box(x, y, w, h, fill, lines, fp, size):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.12",
                                fc=fill, ec="black", lw=2.2))
    ax.text(x + w / 2, y + h / 2, "\n".join(lines), ha="center", va="center",
            fontproperties=fp, fontsize=size, linespacing=1.35)
def arrow(x1, y1, x2, y2):
    ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                arrowprops=dict(arrowstyle="-|>", lw=2.2, color="black", mutation_scale=22))
box(0.9, 8.3, 10.2, 1.15, "#E8E8E8", ["Responde las 5 preguntas del autodiagnóstico", "(Sí o No)"], B, 17)
arrow(6, 8.3, 6, 7.62)
box(1.9, 6.75, 8.2, 0.85, "white", ["¿Cuántas respuestas Sí tienes?"], B, 17)
cols = [(0.15, 3.75), (4.125, 3.75), (8.1, 3.75)]
labels = ["0 a 2 Sí", "3 Sí", "4 o 5 Sí"]
texts = [["Prioriza la Fase 1", "(tácticas 1 a 17)", "y la Fase 2", "(tácticas 18 a 25)"],
         ["Desarrolla la Fase 3", "(tácticas 26 a 36)"],
         ["Fortalece las Fases 4", "(tácticas 37 a 46)", "y 5 (tácticas 47 a 50)", "sin abandonar", "las anteriores"]]
top = 5.45; h = 2.6; y0 = top - h
for (x, w), lab, t in zip(cols, labels, texts):
    cx = x + w / 2
    ax.plot([cx, cx], [6.75, top + 0.35], color="black", lw=2.2) if False else None
    arrow(cx if abs(cx - 6) < 0.01 else (6 + (cx - 6) * 0.55), 6.75, cx, top + 0.02)
    ax.text(cx + (0.0 if abs(cx - 6) < 0.01 else 0), top + 0.42, "", fontproperties=B)
    lx = cx + 0.35 if abs(cx - 6) < 0.01 else (cx - 0.15 if cx < 6 else cx + 0.15)
    ha = "left" if abs(cx - 6) < 0.01 else ("right" if cx < 6 else "left")
    ax.text(lx, top + 0.62, lab, ha=ha, va="center", fontproperties=B, fontsize=16)
    box(x, y0, w, h, "white", t, R, 14.5)
    arrow(cx, y0, 6 + (cx - 6) * 0.25, 1.92)
box(0.6, 0.75, 10.8, 1.15, "#E8E8E8", ["Ejercicio inicial y entregable: diagnóstico con línea base", "y tres prioridades para las próximas dos semanas"], R, 15)
ax.text(6, 0.35, "Fuente: sección 2 del libro (Autodiagnóstico)", ha="center", va="center",
        fontproperties=I, fontsize=13, color="#444444")
fig.savefig("diagrama_tmp.png", facecolor="white")
im = Image.open("diagrama_tmp.png").convert("RGB")
bg = Image.new("RGB", im.size, "white")
bbox = ImageChops.difference(im, bg).getbbox()
im.crop((max(bbox[0]-12,0), max(bbox[1]-12,0), min(bbox[2]+12, im.width), min(bbox[3]+12, im.height))).save("diagrama_decision.png")
print("ok")
