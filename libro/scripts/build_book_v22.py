import re, json, os, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = "/tmp/claude-0/s/703608120789/scratchpad"
SRC = f"{BASE}/guia_v22.md"
OUT = "/mnt/user-data/outputs/LinkedIn_para_tomadores_de_decisiones_Libro_v22.docx"
META = f"{BASE}/toc_meta.json"
BOOK = "LinkedIn para tomadores de decisiones"
PAGEMAP = sys.argv[1] if len(sys.argv) > 1 else ""
pagemap = json.load(open(PAGEMAP, encoding="utf-8")) if PAGEMAP and os.path.exists(PAGEMAP) else {}

AZUL_P = RGBColor(0x00, 0x30, 0x87)
AZUL_S = RGBColor(0x1E, 0x4A, 0x9C)
NEGRO = RGBColor(0x1C, 0x25, 0x26)
GRIS_T = RGBColor(0x9C, 0xA3, 0xAF)
BLANCO = RGBColor(0xFF, 0xFF, 0xFF)
FONT = "Montserrat"
FONT_SB = "Montserrat SemiBold"
FONT_XB = "Montserrat ExtraBold"
FONT_MD = "Montserrat Medium"
FONT_LT = "Montserrat Light"
ITAL_RE = re.compile(r"(\b(?:prompts?|pipeline|networking|feed|checklist|social selling)\b)", re.I)

PARTS = [
    ("I", "Tu perfil: tu activo digital", 1, 17),
    ("II", "Tu red: networking de alto valor", 18, 25),
    ("III", "Tu interacción: autoridad y posicionamiento", 26, 36),
    ("IV", "Tu negocio: convierte relaciones en oportunidades", 37, 46),
    ("V", "Tu marca: reputación, medición y constancia", 47, 50),
]
ANEXOS = {
    "A": "Plantillas listas para adaptar",
    "B": "Herramientas, rutina y tablero de implementación",
    "C": "Checklist imprimible de implementación",
}

src = open(SRC, encoding="utf-8").read().split("\n")
titles = {}
for l in src:
    m = re.match(r"^### (\d+)\. (.*)$", l.strip())
    if m:
        titles[int(m.group(1))] = m.group(2).strip().replace("\\.", ".")

# ---------- Metadatos del índice (para la paginación en dos pasadas) ----------
meta = [
    dict(key="prologo", label="Prólogo", level=1, kind="front", detect=r"^Prólogo$"),
    dict(key="intro", label="1. Introducción y cómo usar esta guía", level=1, kind="body",
         detect=r"^1\. Introducción"),
    dict(key="auto", label="2. Autodiagnóstico: ¿cuál es tu punto de partida?", level=1, kind="body",
         detect=r"^2\. Autodiagnóstico"),
]
for roman, ptitle, a, b in PARTS:
    meta.append(dict(key="P" + roman, label=f"Parte {roman}. {ptitle}", level=1, kind="body",
                     detect=rf"^Parte {roman}$"))
    for n in range(a, b + 1):
        t = titles[n]
        meta.append(dict(key=f"T{n}", label=f"{n}. {t}", level=2, kind="body",
                         detect=rf"^{n}\. {re.escape(t[:18])}"))
meta.append(dict(key="epi", label="Epílogo", level=1, kind="body", detect=r"^Epílogo$"))
for L, t in ANEXOS.items():
    meta.append(dict(key="anexo" + L, label=f"Anexo {L}. {t}", level=1, kind="body", detect=rf"^Anexo {L}$"))
meta.append(dict(key="glo", label="Glosario", level=1, kind="body", detect=r"^Glosario$"))
meta.append(dict(key="autor", label="Sobre el autor", level=1, kind="body", detect=r"^Sobre el autor$"))
json.dump(meta, open(META, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# ---------- Documento y helpers ----------
doc = Document()

def _settings_insert(tag, before_tags):
    st = doc.settings.element
    el = OxmlElement(tag)
    for bt in before_tags:
        ref = st.find(qn(bt))
        if ref is not None:
            ref.addprevious(el)
            return
    st.append(el)

_settings_insert("w:mirrorMargins", ["w:defaultTabStop"])
_dts = doc.settings.element.find(qn("w:defaultTabStop"))
_ah = OxmlElement("w:autoHyphenation"); _ah.set(qn("w:val"), "true")
_dts.addnext(_ah)
_settings_insert("w:evenAndOddHeaders", ["w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat"])

normal = doc.styles["Normal"]
normal.font.name = FONT
normal.font.size = Pt(10.5)
normal.font.color.rgb = NEGRO
normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
normal.paragraph_format.line_spacing = Pt(15)
normal.paragraph_format.space_after = Pt(6)


def set_font(run, name=FONT, size=10.5, bold=False, italic=False, color=NEGRO, track=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for att in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(att), name)
    if track:
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(track))
        col = rpr.find(qn("w:color"))
        if col is not None:
            col.addnext(sp)
        else:
            rpr.append(sp)


def add_hyperlink(par, display, url, size=10.5, base_font=FONT):
    part = par.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for att in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(att), base_font)
    rpr.append(rfonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(size * 2))); rpr.append(sz)
    col = OxmlElement("w:color"); col.set(qn("w:val"), "1E4A9C"); rpr.append(col)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rpr.append(u)
    run.append(rpr)
    t = OxmlElement("w:t"); t.set(qn("xml:space"), "preserve"); t.text = display
    run.append(t)
    hl.append(run)
    par._p.append(hl)


LINK_RE = re.compile(r"\[([^\]]+)\]\(([^)]+)\)")


def add_inline(par, text, size=10.5, color=NEGRO, base_font=FONT, italic=False):
    for part in re.split(r"(\*\*.+?\*\*|\[[^\]]+\]\([^)]+\))", text):
        if not part:
            continue
        m = LINK_RE.fullmatch(part)
        if m:
            add_hyperlink(par, m.group(1), m.group(2), size, base_font)
            short = re.sub(r"^https?://(www\.)?", "", m.group(2)).rstrip("/")
            if short not in m.group(1):
                set_font(par.add_run(f" ({short})"), FONT, size - 1.5, False, False, GRIS_T)
            continue
        if part.startswith("**") and part.endswith("**"):
            set_font(par.add_run(part[2:-2]), FONT, size, True, italic, color)
        else:
            for seg in ITAL_RE.split(part):
                if not seg:
                    continue
                is_term = bool(ITAL_RE.fullmatch(seg))
                set_font(par.add_run(seg), base_font, size, False, italic or is_term, color)


def bottom_border(par, color="1E4A9C", sz="8"):
    ppr = par._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), sz)
    b.set(qn("w:space"), "1")
    b.set(qn("w:color"), color)
    pbdr.append(b)
    ppr.append(pbdr)


def page_break():
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)


def shade(cell, hex_color):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcpr.append(shd)


def add_field(par, instr, size=8.5, name=FONT, track=None):
    r = par.add_run()
    set_font(r, name, size, False, False, GRIS_T, track=track)
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "1"
    f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end")
    for el in (f1, it, f2, t, f3):
        r._r.append(el)


def set_pgnum(section, fmt, start):
    sp = section._sectPr
    el = sp.find(qn("w:pgNumType"))
    if el is None:
        el = OxmlElement("w:pgNumType")
        sp.append(el)
    el.set(qn("w:fmt"), fmt)
    el.set(qn("w:start"), str(start))


def h2(text, new_page=False):
    """Título de capítulo (H1 de la especificación)."""
    global after_heading
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.page_break_before = new_page
    pf.space_before = Pt(0)
    pf.space_after = Pt(26)
    pf.keep_with_next = True
    pf.line_spacing = Pt(26)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_font(p.add_run(text), FONT_XB, 22, False, False, AZUL_P)
    after_heading = True


def h3(text):
    """Subtítulo secundario (H3 de la especificación)."""
    global after_heading
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(14)
    pf.space_after = Pt(10)
    pf.keep_with_next = True
    pf.line_spacing = Pt(15)
    set_font(p.add_run(text), FONT_SB, 11, False, False, NEGRO)
    after_heading = True


def opener(label, title, top=110, section=None):
    """Página de apertura de parte, anexo o epílogo."""
    if section is not None:
        section()
    if label:
        p = doc.add_paragraph()
        p.paragraph_format.page_break_before = section is None
        p.paragraph_format.space_before = Pt(top)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.line_spacing = Pt(16)
        set_font(p.add_run(label), FONT_SB, 11, False, False, AZUL_S, track=30)
        p2 = doc.add_paragraph()
    else:
        p2 = doc.add_paragraph()
        p2.paragraph_format.page_break_before = section is None
        p2.paragraph_format.space_before = Pt(top)
    p2.paragraph_format.space_after = Pt(26)
    p2.paragraph_format.keep_with_next = True
    p2.paragraph_format.line_spacing = Pt(26)
    p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_font(p2.add_run(title), FONT_XB, 22, False, False, AZUL_P)
    global after_heading
    after_heading = True


def add_table(rows):
    header = [c.strip() for c in rows[0].strip().strip("|").split("|")]
    body = [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows[2:]]
    ncols = len(header)
    t = doc.add_table(rows=1 + len(body), cols=ncols)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = doc.styles["Table Grid"]
    tblpr = t._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0"); e.set(qn("w:color"), "A8B0B8")
        borders.append(e)
    tblpr.append(borders)
    for ci, h in enumerate(header):
        cell = t.rows[0].cells[ci]
        shade(cell, "003087")
        cp = cell.paragraphs[0]
        cp.paragraph_format.space_after = Pt(2)
        set_font(cp.add_run(h.replace("**", "")), FONT, 9, True, False, BLANCO)
        cp.paragraph_format.keep_with_next = True
    for ri, row in enumerate(body, start=1):
        for ci in range(ncols):
            val = row[ci] if ci < len(row) else ""
            cell = t.rows[ri].cells[ci]
            if ri % 2 == 0:
                shade(cell, "EEF0F2")
            cp = cell.paragraphs[0]
            cp.paragraph_format.space_after = Pt(2)
            cp.paragraph_format.line_spacing = 1.0
            cp.paragraph_format.keep_with_next = ri < len(body)
            add_inline(cp, val, size=9)
    for row in t.rows:
        rp = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit"); cs.set(qn("w:val"), "true"); rp.append(cs)
    trpr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trpr.append(th)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_list_item(text, numbered_label=None, checkbox=False):
    global after_heading
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(0.9)
    pf.first_line_indent = Cm(-0.6)
    pf.space_after = Pt(1)
    pf.line_spacing = Pt(13.5)
    pf.keep_together = True
    if checkbox:
        set_font(p.add_run("☐  "), FONT, 10.5, False, False, AZUL_S)
    elif numbered_label:
        set_font(p.add_run(numbered_label + "  "), FONT, 10.5, True, False, AZUL_S)
    else:
        set_font(p.add_run("•  "), FONT, 10.5, True, False, AZUL_S)
    add_inline(p, text)
    after_heading = False
    return p


def roman_ok(_):
    return _



def trim(sec):
    sec.page_width = Cm(15.24)
    sec.page_height = Cm(22.86)
    sec.top_margin = Cm(1.8)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.2)   # interior (espejo)
    sec.right_margin = Cm(1.8)  # exterior


def clear_pgnum(sec):
    el = sec._sectPr.find(qn("w:pgNumType"))
    if el is not None:
        sec._sectPr.remove(el)


def style_section(sec, even_text):
    trim(sec)
    sec.different_first_page_header_footer = False
    sec.header.is_linked_to_previous = False
    hp = sec.header.paragraphs[0]; hp.text = ""; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_font(hp.add_run(BOOK), FONT, 8, False, False, GRIS_T, track=6)
    sec.even_page_header.is_linked_to_previous = False
    ep = sec.even_page_header.paragraphs[0]; ep.text = ""; ep.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_font(ep.add_run(even_text), FONT, 8, False, False, GRIS_T, track=6)
    sec.footer.is_linked_to_previous = False
    fp = sec.footer.paragraphs[0]; fp.text = ""; fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_field(fp, "PAGE", 8, FONT, 6)
    sec.even_page_footer.is_linked_to_previous = False
    efp = sec.even_page_footer.paragraphs[0]; efp.text = ""; efp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_field(efp, "PAGE", 8, FONT, 6)


# ---------- Portada, créditos, índice, prólogo (sección de preliminares) ----------
sec0 = doc.sections[0]
trim(sec0)
sec0.different_first_page_header_footer = True
set_pgnum(sec0, "lowerRoman", 1)
fp0 = sec0.footer.paragraphs[0]
fp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_field(fp0, "PAGE", 8, FONT, 6)
efp0 = sec0.even_page_footer.paragraphs[0]
efp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_field(efp0, "PAGE", 8, FONT, 6)

GRIS_C = RGBColor(0x59, 0x5F, 0x66)
for _ in range(3):
    doc.add_paragraph()
def centered(txt, font, size, color, track=None, after=0, before=0, bold=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    set_font(p.add_run(txt), font, size, bold, False, color, track=track)
    return p
centered("SERIE VENTAS B2B Y ESTRATEGIA DIGITAL", FONT_SB, 9, GRIS_C, track=30, after=22)
centered("LINKEDIN", FONT_XB, 50, AZUL_P, after=0)
centered("PARA", FONT_SB, 17, GRIS_C, track=180, before=2, after=2)
centered("TOMADORES", FONT_XB, 34, AZUL_S)
centered("DE DECISIONES", FONT_XB, 34, AZUL_S)
rule = doc.add_paragraph()
rule.paragraph_format.space_before = Pt(18)
rule.paragraph_format.space_after = Pt(18)
bottom_border(rule, "1E4A9C", "12")
centered("Guía de implementación: 50 tácticas para construir autoridad, desarrollar relaciones y generar oportunidades de negocio", FONT_SB, 14, NEGRO, after=36)
centered("FERNANDO DE LEÓN ESTRADA", FONT_XB, 12, AZUL_P, track=40, after=6)
centered("[SELLO EDITORIAL]", FONT_MD, 9.5, GRIS_C, track=20, after=40)

# Página legal (plantilla con marcadores para completar antes de publicar)
page_break()
LEGAL = [
    ("[TÍTULO DEL LIBRO]", 10.5, True, AZUL_P, 0),
    ("[SUBTÍTULO DEL LIBRO]", 9, False, NEGRO, 6),
    ("© [AÑO] [NOMBRE DEL AUTOR]. Todos los derechos reservados.", 8.5, False, NEGRO, 0),
    ("Primera edición: [MES] de [AÑO]", 8.5, False, NEGRO, 0),
    ("Publicado por [SELLO EDITORIAL], [CIUDAD], [PAÍS]", 8.5, False, NEGRO, 0),
    ("Contacto editorial: [CORREO O SITIO WEB DEL EDITOR]", 8.5, False, NEGRO, 6),
    ("ISBN edición impresa: [ISBN PENDIENTE]", 8.5, False, NEGRO, 0),
    ("ISBN edición digital: [ISBN DIGITAL PENDIENTE]", 8.5, False, NEGRO, 0),
    ("Depósito legal: [DEPÓSITO LEGAL PENDIENTE]", 8.5, False, NEGRO, 6),
    ("Diseño de portada: [RESPONSABLE DE PORTADA]", 8.5, False, NEGRO, 0),
    ("Corrección de estilo: [CORRECTOR PENDIENTE]", 8.5, False, NEGRO, 0),
    ("Impreso en [PAÍS DE IMPRESIÓN]", 8.5, False, NEGRO, 10),
    ("Queda prohibida la reproducción total o parcial de esta obra, su almacenamiento en sistemas de recuperación y su transmisión por cualquier medio, electrónico, mecánico, fotocopia, grabación u otro, sin autorización previa y por escrito del titular de los derechos, salvo citas breves con fines de reseña o análisis que indiquen la fuente.", 8, False, NEGRO, 6),
    ("LinkedIn, Sales Navigator, ChatGPT, Claude, Gemini, Google, HubSpot, Canva y las demás marcas mencionadas pertenecen a sus respectivos titulares. Esta obra es independiente y no está afiliada, patrocinada ni respaldada por LinkedIn Corporation ni por ninguna de esas empresas.", 8, False, NEGRO, 6),
    ("Los ejemplos marcados como «ilustrativos», así como los nombres de personas y empresas que aparecen en ellos, son ficticios. Cualquier parecido con personas u organizaciones reales es coincidencia.", 8, False, NEGRO, 6),
    ("Esta obra tiene fines informativos y formativos; sus tácticas no garantizan resultados comerciales específicos. Las funciones, condiciones de uso y políticas de LinkedIn y de las herramientas citadas cambian con frecuencia: verifica su vigencia, respeta las condiciones de uso de cada plataforma y cumple la normativa de protección de datos personales aplicable antes de implementarlas. Información vigente a [MES Y AÑO DE ÚLTIMA REVISIÓN].", 8, False, NEGRO, 6),
    ("[DECLARACIÓN SOBRE EL USO DE HERRAMIENTAS DE INTELIGENCIA ARTIFICIAL EN LA ELABORACIÓN DE LA OBRA: CONFIRMAR CON EL AUTOR]", 8, False, GRIS_T, 0),
]
for _ in range(2):
    doc.add_paragraph()
for txt, sz, b, col, after in LEGAL:
    q = doc.add_paragraph()
    q.paragraph_format.space_after = Pt(after)
    q.paragraph_format.line_spacing = Pt(sz + 3)
    set_font(q.add_run(txt), FONT, sz, b, False, col)

# Índice
def toc_line(entry):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    lvl1 = entry["level"] == 1
    pf.space_before = Pt(5 if lvl1 else 0)
    pf.space_after = Pt(1)
    pf.left_indent = Cm(0 if lvl1 else 0.6)
    pf.tab_stops.add_tab_stop(Cm(11.2), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    pf.right_indent = Cm(0.9)
    page = pagemap.get(entry["key"], "")
    set_font(p.add_run(entry["label"] + "\t" + str(page)), FONT, 10.5 if lvl1 else 9.5, lvl1, False, NEGRO)


page_break()
h2("Índice")
for e in meta:
    toc_line(e)

# Prólogo (preliminar, en numeración romana)
page_break()
h2("Prólogo")
PROLOGO = [
    "Entré a LinkedIn en 2010 sin saber cómo funcionaba ni para qué podía servirme. Desde entonces recorrí un camino largo: pasé de no saber nada a convertirla en una herramienta de trabajo real, de uso diario.",
    "En estos años he visto cambiar la plataforma varias veces. Algunos cambios la mejoraron; otros eliminaron funciones que, en mi opinión, todavía deberían existir. Esa experiencia me dejó algo claro: LinkedIn no es mío. Es una red que me permite hacer contactos, observar lo que está pasando en mi mercado y aprovechar esas circunstancias para hacerme notar y ganar autoridad. Quien construye su negocio solo dentro de una plataforma ajena depende de reglas que no controla.",
    "He entrenado a miles de personas en su uso, y puedo afirmar que quien aprende a usarla bien mejora sus resultados en prospección y en networking. Pero conviene decirlo desde el principio: esto es B2B. Aquí no se trata de llegar a muchas personas, sino de llegar directamente a la persona con la que quieres iniciar una relación de negocio y, después, llevar esa conversación a un terreno que sea tuyo.",
    "Este libro reúne los pasos previos a ese momento. Son 50 tácticas básicas, de las mejores que he usado, organizadas para que puedas implementarlas una por una. Las fui reuniendo con los años, y hoy las aplico con herramientas digitales e inteligencia artificial, que hacen más rápido lo que antes hacía a mano. La herramienta cambió; el criterio sigue siendo tuyo.",
    "No necesitas aplicarlas todas a la vez. Empieza por el autodiagnóstico, elige la fase que más necesitas y mide lo que cambia.",
]
for i, txt in enumerate(PROLOGO):
    q = doc.add_paragraph()
    q.paragraph_format.space_after = Pt(4)
    q.paragraph_format.line_spacing = Pt(14)
    q.paragraph_format.keep_with_next = i == len(PROLOGO) - 1
    q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if i:
        q.paragraph_format.first_line_indent = Cm(0.5)
    add_inline(q, txt)
firma = doc.add_paragraph()
firma.alignment = WD_ALIGN_PARAGRAPH.RIGHT
firma.paragraph_format.space_before = Pt(8)
set_font(firma.add_run("Fernando de León Estrada"), FONT_SB, 10.5, False, False, AZUL_P)


# ---------- Cuerpo del libro (numeración arábiga desde la Introducción) ----------
def start_body():
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    set_pgnum(sec, "decimal", 1)
    style_section(sec, BOOK)


def new_section(kind, even_text, label=None):
    """kind: 'odd' para partes (página impar) o 'next' para el resto."""
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    clear_pgnum(sec)
    style_section(sec, even_text)


para_buf = []
after_heading = False
_phase_group = []


def flush_phase_group():
    global _phase_group
    if len(_phase_group) > 1:
        for pr in _phase_group[:-1]:
            pr.paragraph_format.keep_with_next = True
    _phase_group = []


def flush_para():
    global para_buf, after_heading
    if para_buf:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_after = Pt(2)
        pf.line_spacing = Pt(13.5)
        pf.keep_together = True
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if not after_heading:
            pf.first_line_indent = Cm(0.5)
        txt = " ".join(x.strip() for x in para_buf)
        if txt.startswith("**"):
            pf.space_before = Pt(3)
            pf.keep_with_next = txt.rstrip().endswith(":**")
        add_inline(p, txt)
        para_buf = []
        after_heading = False


def handle_h2(t):
    if t.startswith("1. Introducción"):
        start_body()
        h2(t)
        return
    if t.startswith("2. Autodiagnóstico"):
        h2(t, new_page=True)
        return
    m = re.match(r"(\d+)\. Fase (\d)", t)
    if m:
        roman, ptitle, _, _ = PARTS[int(m.group(2)) - 1]
        opener("Parte " + roman, ptitle,
               section=lambda: new_section("odd", f"Parte {roman} · {ptitle}"))
        return
    if t.startswith("8. Plantillas"):
        opener("Anexo A", ANEXOS["A"])
    elif t.startswith("9. Herramientas"):
        opener("Anexo B", ANEXOS["B"])
    elif t.startswith("10. Checklist"):
        opener("Anexo C", ANEXOS["C"])
    else:
        h2(t, new_page=True)


def h2_tactic(text, new_page=False):
    """Subtítulo principal (H2 de la especificación)."""
    global after_heading
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.page_break_before = new_page
    pf.space_before = Pt(0)
    pf.space_after = Pt(10)
    pf.keep_with_next = True
    pf.line_spacing = Pt(18)
    m = re.match(r"^(\d+\.)\s+(.*)$", text)
    if m:
        set_font(p.add_run(m.group(1) + "  "), FONT, 14, True, False, AZUL_S)
        set_font(p.add_run(m.group(2)), FONT_SB, 14, False, False, AZUL_S)
    else:
        set_font(p.add_run(text), FONT_SB, 14, False, False, AZUL_S)
    after_heading = True


def render(lines):
    global para_buf
    i = 0
    while i < len(lines):
        line = lines[i]
        s = line.strip()
        if s == "" or s == "---":
            flush_para(); i += 1; continue
        if s.startswith("## "):
            flush_para(); flush_phase_group(); handle_h2(s[3:]); i += 1; continue
        if s.startswith("!["):
            flush_para()
            mm = re.match(r"!\[([^\]]*)\]\(([^)]+)\)", s)
            if mm:
                alt, pth = mm.group(1), mm.group(2)
                ip = doc.add_paragraph(); ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                ip.paragraph_format.space_before = Pt(10); ip.paragraph_format.keep_with_next = True
                ip.paragraph_format.line_spacing = 1.0
                shape = ip.add_run().add_picture(pth, width=Cm(8.6 if "esquema_perfil" in pth else 11.2))
                shape._inline.docPr.set("descr", alt)
                cp_ = doc.add_paragraph(); cp_.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_font(cp_.add_run(alt), FONT_LT, 8.5, False, True, GRIS_T)
            i += 1; continue
        if s.startswith("### "):
            flush_para(); flush_phase_group()
            if re.match(r"### \d+\. ", s):
                h2_tactic(s[4:].replace("\\.", "."), new_page=True)
            else:
                h3(s[4:].replace("\\.", "."))
            i += 1; continue
        if s.startswith("|"):
            flush_para()
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i].strip()); i += 1
            add_table(rows); continue
        if s.startswith(">"):
            flush_para()
            qbuf = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                t_ = lines[i].strip()[1:].strip()
                if t_:
                    qbuf.append(t_)
                i += 1
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.right_indent = Cm(0.3)
            p.paragraph_format.space_after = Pt(8)
            p.paragraph_format.line_spacing = Pt(14)
            p.paragraph_format.keep_together = True
            p.paragraph_format.space_before = Pt(4)
            pPr = p._p.get_or_add_pPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), "F3F5F7")
            pPr.append(shd)
            add_inline(p, " ".join(qbuf), size=10, color=NEGRO, base_font=FONT, italic=False)
            after_heading = False
            continue
        m_cb = re.match(r"^- \[ \] (.*)$", s)
        if m_cb:
            flush_para()
            _phase_group.append(add_list_item(m_cb.group(1).replace("\\.", "."), checkbox=True))
            i += 1; continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", s)
        if m_num:
            flush_para(); add_list_item(m_num.group(2), numbered_label=m_num.group(1) + "."); i += 1; continue
        if s.startswith("- "):
            flush_para(); add_list_item(s[2:]); i += 1; continue
        para_buf.append(line)
        i += 1
    flush_para()
    flush_phase_group()


idx8 = next(i for i, l in enumerate(src) if l.startswith("## 8. Plantillas"))
idxc = next(i for i, l in enumerate(src) if l.startswith("**Compromisos de aplicación:**"))
idx1 = next(i for i, l in enumerate(src) if l.startswith("## 1. Introducción"))
render(src[idx1:idx8])                  # introducción, autodiagnóstico y partes I–V
opener("", "Epílogo", section=lambda: new_section("next", "Epílogo y anexos"))  # compromisos de aplicación
render(src[idxc:])
render(src[idx8:idxc])                  # anexos A, B y C (checklist)
opener("", "Glosario", section=lambda: new_section("next", "Epílogo y anexos"))
glos = [
    ("Acerca de", "sección del perfil donde se resume la especialidad y la propuesta de valor del profesional."),
    ("Analíticas", "datos que LinkedIn ofrece sobre publicaciones y visitas al perfil, usados para observar exposición e interés."),
    ("Autoridad (profesional)", "reconocimiento que una audiencia otorga a quien demuestra conocimiento y resultados de forma sostenida, no por autoproclamación."),
    ("Cadencia editorial", "ritmo de publicación sostenible en el tiempo, preferible a la intensidad ocasional."),
    ("Cohorte", "grupo de contactos o acciones medidos en el mismo período, para comparar resultados con equivalencia."),
    ("CRM", "sistema para registrar cuentas, contactos, oportunidades y seguimientos. Por ejemplo, HubSpot."),
    ("Decisor", "persona con autoridad para aprobar una compra o una alianza."),
    ("Destacado", "sección del perfil donde se muestran publicaciones, casos o recursos seleccionados."),
    ("Entregable", "resultado concreto y verificable de una acción, distinto de haber leído o planeado algo."),
    ("Evidencia verificable", "dato o resultado que un tercero puede confirmar, en contraste con una afirmación genérica."),
    ("Feed", "flujo de publicaciones que aparece en la página de inicio de LinkedIn."),
    ("Hashtag", "etiqueta que agrupa publicaciones por tema; útil solo cuando aporta contexto real a la audiencia."),
    ("Impresiones", "número de veces que una publicación se muestra; indica exposición, no impacto comercial."),
    ("Indicador de implementación", "evidencia bajo control del lector que permite verificar si una táctica se aplicó, más allá de haberla leído."),
    ("Mapa de cuenta", "documento que identifica los roles y relaciones dentro de una empresa objetivo."),
    ("Nicho", "segmento de audiencia definido con precisión por función, sector o necesidad, en lugar de un público genérico."),
    ("Pipeline", "conjunto de oportunidades abiertas, clasificadas por etapa."),
    ("Posicionamiento", "idea específica que una audiencia asocia con una persona cuando surge una necesidad relacionada."),
    ("Prospección", "proceso de identificar e investigar cuentas o contactos relevantes antes de iniciar una conversación comercial."),
    ("Reunión calificada", "reunión con un contacto cuya necesidad, autoridad o influencia están confirmadas y cuyo propósito está definido."),
    ("Sales Navigator", "herramienta de búsqueda avanzada de LinkedIn orientada a ventas, con funciones de pago."),
    ("Tasa de aceptación", "invitaciones aceptadas entre invitaciones enviadas de una misma cohorte, expresado en porcentaje."),
    ("Tasa de conversión", "proporción entre dos etapas de un proceso (por ejemplo, de conversaciones a reuniones), expresada en porcentaje."),
    ("Titular", "línea del perfil, visible en búsquedas y comentarios, que debe explicar a quién ayuda el profesional y qué resultado obtiene."),
    ("URL pública", "dirección personalizable del perfil de LinkedIn, más profesional que la URL numérica predeterminada."),
    ("Visitas al perfil", "número de personas que visitaron el perfil en un período; indica interés, no intención de compra."),
]
for term, d in glos:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(8)
    add_inline(p, f"**{term}:** {d}")
opener("", "Sobre el autor", top=30)
bio = doc.add_table(rows=1, cols=2)
bio.alignment = WD_TABLE_ALIGNMENT.LEFT
bio.autofit = False
left, right = bio.rows[0].cells
for col, w in zip(bio.columns, (3.8, 7.4)):
    col.width = Cm(w)
for c, w in ((left, 3.8), (right, 7.4)):
    c.width = Cm(w)
tblW = bio._tbl.tblPr.find(qn("w:tblW"))
if tblW is None:
    tblW = OxmlElement("w:tblW"); bio._tbl.tblPr.append(tblW)
tblW.set(qn("w:w"), str(int(11.2 / 2.54 * 1440))); tblW.set(qn("w:type"), "dxa")
lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); bio._tbl.tblPr.append(lay)
lp = left.paragraphs[0]
lp.paragraph_format.space_after = Pt(0)
lp.paragraph_format.line_spacing = 1.0
lp.add_run().add_picture(f"{BASE}/foto_autor.png", width=Cm(3.1))
rp = right.paragraphs[0]
rp.paragraph_format.space_after = Pt(2)
set_font(rp.add_run("Fernando de León Estrada"), FONT_SB, 14, False, False, AZUL_P)
rp2 = right.add_paragraph()
rp2.paragraph_format.space_after = Pt(10)
set_font(rp2.add_run("Digital Selling · Alta Estrategia"), FONT_MD, 9.5, False, False, AZUL_S)
for txt, sb in [
    ("Consultor especializado en el diseño de sistemas de prospección, automatización y venta consultiva para equipos comerciales en Latinoamérica.", 0),
    ("Lidera Alta Estrategia, firma dedicada a transformar equipos de ventas mediante la integración de inteligencia artificial generativa, social selling y automatización de procesos comerciales. Su trabajo combina experiencia en marketing digital, educación ejecutiva y gestión de equipos de seguros con el desarrollo de estrategias medibles orientadas a resultados reales.", 8),
    ("Esta guía reúne el sistema que aplica con sus clientes para convertir LinkedIn en una herramienta de prospección y posicionamiento, no solo de presencia.", 8),
]:
    para = right.add_paragraph()
    para.paragraph_format.space_before = Pt(sb)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = Pt(15)
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_inline(para, txt)
rule = doc.add_paragraph()
rule.paragraph_format.space_before = Pt(4)
rule.paragraph_format.space_after = Pt(4)
bottom_border(rule, color="1E4A9C", sz="8")
for label, txt, url in [
    ("LinkedIn", "linkedin.com/in/fernandodeleonestrada", "https://www.linkedin.com/in/fernandodeleonestrada/"),
    ("Sitio personal", "fernandodeleon.com", "https://fernandodeleon.com/"),
    ("Alta Estrategia", "altaestrategia.com", "https://altaestrategia.com/"),
]:
    lk = doc.add_paragraph()
    lk.paragraph_format.space_after = Pt(0)
    set_font(lk.add_run(label + ":  "), FONT_SB, 10.5, False, False, AZUL_S)
    add_hyperlink(lk, txt, url)

cp = doc.core_properties
cp.title = "LinkedIn para tomadores de decisiones: Guía de implementación (libro)"
cp.author = "Fernando de León Estrada"
cp.subject = "Alta Estrategia · Formación y Consultoría"

os.makedirs(os.path.dirname(OUT), exist_ok=True)
doc.save(OUT)
print("OK", OUT, "entradas índice:", len(meta), "con página:", sum(1 for e in meta if e["key"] in pagemap))
