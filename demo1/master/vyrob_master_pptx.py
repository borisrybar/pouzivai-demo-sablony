#!/usr/bin/env python3
"""
Vyrobí master prezentácie DEMO #1 (master/Prezentacia.pptx).

Pravidlá mastra (aby sa dal prefarbiť a naplniť bez zmeny dizajnu):
- Každá farba odkazuje na tému (accent1 hlavná, accent2 druhá farba prechodu, accent3 zvýraznenie,
  dk1 tmavá, dk2 sivý text, lt1 biela, lt2 svetlé pozadie). Žiadna pevná farba okrem podpisu používAI.sk.
- Písma odkazujú na tému (+mj-lt nadpisy, +mn-lt text).
- Texty sú značky {{kluc}}; každá značka je celá v jednom behu textu.
- Tvary, ktoré patria k jednej položke zoznamu, majú meno „blok:<kluc>“; keď údaj chýba, plnič ich zmaže.
- Rámiky na fotky majú meno „foto:<kluc>“; plnič do nich vloží fotku, inak ostane prechod s bodkami.
Master sa dá po vyrobení doladiť ručne v PowerPointe, ak sa dodržia tieto pravidlá.
"""
import io, math, sys
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_THEME_COLOR as TC, MSO_LINE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches as I, Pt

W, H = I(13.333), I(7.5)
A1, A2, A3, D1, D2, L1, L2 = TC.ACCENT_1, TC.ACCENT_2, TC.ACCENT_3, TC.TEXT_1, TC.TEXT_2, TC.BACKGROUND_1, TC.BACKGROUND_2

def png_bodky(w=1600, h=900, krok=24, stred=(0.5, 0.5), dosah=0.6, alfa=60):
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0)); d = ImageDraw.Draw(im)
    for y in range(krok // 2, h, krok):
        for x in range(krok // 2, w, krok):
            r = krok * 0.45 * max(0.0, 1 - math.hypot(x - w * stred[0], y - h * stred[1]) / (w * dosah))
            if r > 0.9:
                d.ellipse([x - r, y - r, x + r, y + r], fill=(255, 255, 255, alfa))
    b = io.BytesIO(); im.save(b, "PNG"); b.seek(0); return b

BODKY = png_bodky().getvalue()
BODKY_ROH = png_bodky(900, 900, 22, (0, 0), 0.9, 70).getvalue()

def farba(cf, tema, jas=0.0):
    cf.theme_color = tema
    if jas:
        cf.brightness = jas

def tvar(s, typ, x, y, w, h, fill=None, jas=0.0, meno=None, zaobl=None, rot=0, ciara=None):
    sh = s.shapes.add_shape(typ, x, y, w, h); sh.shadow.inherit = False
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid(); farba(sh.fill.fore_color, fill, jas)
    if ciara:
        farba(sh.line.color, ciara[0]); sh.line.width = Pt(ciara[1])
    else:
        sh.line.fill.background()
    if zaobl is not None:
        sh.adjustments[0] = zaobl
    if rot:
        sh.rotation = rot
    if meno:
        sh.name = meno
    return sh

def prechod(sh, c1=A2, c2=A1, uhol=40, j1=0.0, j2=0.0):
    f = sh.fill; f.gradient(); f.gradient_angle = uhol
    farba(f.gradient_stops[0].color, c1, j1); farba(f.gradient_stops[1].color, c2, j2)
    return sh

def tien(sh):
    """Jemný tieň pod kartou (čierny s malou priehľadnosťou, nezávislý od farieb)."""
    from pptx.oxml.ns import qn
    from lxml import etree
    spPr = sh._element.spPr
    for stary in spPr.findall(qn("a:effectLst")):  # shadow.inherit=False už pridal prázdny effectLst; dva za sebou PowerPoint odmietne
        spPr.remove(stary)
    el = etree.SubElement(spPr, qn("a:effectLst"))
    sd = etree.SubElement(el, qn("a:outerShdw"), blurRad="190500", dist="38100", dir="5400000", algn="t", rotWithShape="0")
    c = etree.SubElement(sd, qn("a:srgbClr"), val="000000"); etree.SubElement(c, qn("a:alpha"), val="14000")

def txt(s, x, y, w, h, t, size=16, bold=False, c=D1, align=PP_ALIGN.LEFT, nadpis=False, anchor=MSO_ANCHOR.TOP, meno=None, jas=0.0, riadkovanie=None):
    tb = s.shapes.add_textbox(x, y, w, h); tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = I(0.05)
    for i, riadok in enumerate(t.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = align
        if riadkovanie:
            p.line_spacing = riadkovanie
        r = p.add_run(); r.text = riadok; r.font.size = Pt(size); r.font.bold = bold
        r.font.name = "+mj-lt" if nadpis else "+mn-lt"; farba(r.font.color, c, jas)
    if meno:
        tb.name = meno
    return tb

def obrazok(s, data, x, y, w, h, meno=None):
    p = s.shapes.add_picture(io.BytesIO(data), x, y, w, h)
    if meno:
        p.name = meno
    return p

def foto(s, kluc, typ, x, y, w, h, zaobl=None):
    """Rámik na fotku: prechod + bodky; plnič doň vloží fotku (meno foto:<kluc>)."""
    sh = tvar(s, typ, x, y, w, h, A1, meno="foto:" + kluc, zaobl=zaobl)
    prechod(sh, A2, A1, 60, 0.2, -0.1)
    return sh

def podpis(s, svetly=False):
    tb = s.shapes.add_textbox(W - I(3.3), H - I(0.55), I(2.9), I(0.4)); p = tb.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.RIGHT
    tb.name = "podpis"
    for t, k, rgb, b in (("vytvorené s ", 1, "FFFFFF" if svetly else "8A949C", False), ("použív", 1, "FFFFFF" if svetly else "111412", True),
                         ("AI", 1.3, "12A150", True), (".sk", 1, "FFFFFF" if svetly else "111412", True)):
        r = p.add_run(); r.text = t; r.font.size = Pt(10 * k); r.font.bold = b; r.font.name = "Arial"; r.font.color.rgb = RGBColor.from_string(rgb)

def obsahova(prs, nadpis, podnadpis="", cislo=0, pozadie=L2):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, pozadie)
    txt(s, I(0.75), I(0.5), I(8.5), I(0.8), nadpis, 34, True, D1, nadpis=True)
    if podnadpis:
        txt(s, I(0.78), I(1.2), I(8.5), I(0.4), podnadpis, 13, False, D2)
    txt(s, I(0.75), H - I(0.55), I(7), I(0.4), "{{firma}}  ·  {{sluzba}}", 10, False, D2)
    txt(s, W - I(0.75), H - I(0.55), I(0.4), I(0.4), str(cislo), 10, True, A1, PP_ALIGN.RIGHT)
    podpis(s)
    return s

def kosostvorec(s, x, y, n, velkost=I(0.85), meno=None):
    k = tvar(s, MSO_SHAPE.DIAMOND, x, y, velkost, velkost, A1, meno=meno); prechod(k, A2, A1, 90)
    t = txt(s, x, y, velkost, velkost, str(n), 20, True, L1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE, meno=meno)
    return k

def vyrob(cesta):
    prs = Presentation(); prs.slide_width, prs.slide_height = W, H
    L = prs.slide_layouts[6]

    # 1 TITUL
    s = prs.slides.add_slide(L); prechod(tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, A1), A2, A1, 35)
    obrazok(s, BODKY, 0, 0, W, H)
    txt(s, I(0.5), I(1.9), W - I(1), I(0.5), "PONUKA PRE", 16, True, L1, PP_ALIGN.CENTER, True)
    txt(s, I(0.5), I(2.4), W - I(1), I(1.6), "{{firma}}", 60, True, L1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE)
    txt(s, I(0.5), I(4.0), W - I(1), I(0.7), "{{sluzba}}", 26, False, L1, PP_ALIGN.CENTER)
    k = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(4.67), I(5.0), I(4.0), I(0.7), None, zaobl=0.5, ciara=(L1, 3))
    txt(s, I(4.67), I(5.0), I(4.0), I(0.7), "CENOVÁ PONUKA · {{datum}}", 15, True, L1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE)
    podpis(s, True)

    # 2 PROGRAM
    s = obsahova(prs, "Program", "Čo vám ukážeme za 20 minút", 2)
    foto(s, "program", MSO_SHAPE.ROUNDED_RECTANGLE, I(0.75), I(1.9), I(4.6), I(4.6), 0.12)
    body = ["Čo robíte a kde to dnes bolí", "Riešenie a ako bude fungovať", "Rozsah, harmonogram a cena", "Návratnosť investície", "Riziká, spolupráca a ďalší krok"]
    for i, b in enumerate(body):
        y = I(1.95 + i * 0.95)
        kosostvorec(s, I(6.0), y, i + 1, I(0.7))
        txt(s, I(7.0), y, I(5.5), I(0.7), b, 19, True, D1, nadpis=True, anchor=MSO_ANCHOR.MIDDLE)

    # 3 ČO ROBÍTE
    s = obsahova(prs, "Čo robíte", "Čo sme zistili z vášho webu a verejných registrov", 3)
    prechod(tvar(s, MSO_SHAPE.OVAL, I(8.4), I(1.4), I(6.2), I(6.2), A1), A2, A1, 90)
    foto(s, "firma", MSO_SHAPE.OVAL, I(8.9), I(1.9), I(4.0), I(4.0))
    txt(s, I(0.75), I(1.9), I(7.0), I(2.2), "{{popis}}", 16, False, D1, riadkovanie=1.15)
    for i in range(3):
        y = I(4.15 + i * 0.85)
        kar = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(0.75), y, I(7.0), I(0.7), L1, zaobl=0.5, meno=f"blok:citat_{i+1}"); tien(kar)
        tvar(s, MSO_SHAPE.OVAL, I(0.95), y + I(0.2), I(0.3), I(0.3), A1, meno=f"blok:citat_{i+1}")
        txt(s, I(1.4), y, I(6.2), I(0.7), "„{{citat_%d}}“" % (i + 1), 14, False, D1, anchor=MSO_ANCHOR.MIDDLE, meno=f"blok:citat_{i+1}")

    # 4 AKO TO FUNGUJE DNES (5 krokov, šikmé pilulky v odtieňoch)
    s = obsahova(prs, "Ako to funguje dnes", "Postup krok za krokom, ako nám ho opísal váš web a bežná prax", 4)
    jasy = [(A2, -0.1), (A2, -0.35), (A1, 0.25), (A1, 0.0), (A1, -0.3)]
    for i in range(5):
        x = I(0.9 + i * 2.42); m = f"blok:dnes_{i+1}"
        p = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, I(2.6), I(1.9), I(0.95), jasy[i][0], jasy[i][1], meno=m, zaobl=0.5, rot=-40)
        kruh = tvar(s, MSO_SHAPE.OVAL, x + I(0.95), I(1.85), I(1.05), I(1.05), L1, meno=m); tien(kruh)
        txt(s, x + I(0.95), I(1.85), I(1.05), I(1.05), str(i + 1), 26, True, A1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE, meno=m)
        txt(s, x - I(0.1), I(3.9), I(2.25), I(2.5), "{{dnes_%d}}" % (i + 1), 14, False, D1, PP_ALIGN.CENTER, meno=m)

    # 5 KDE TO BOLÍ (prechod + mozaika)
    s = prs.slides.add_slide(L); prechod(tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, A1), A2, A1, 0)
    st = I(1.25)
    for r in range(6):
        for c in range(6, 11):
            t = tvar(s, MSO_SHAPE.RIGHT_TRIANGLE, c * st - I(0.4), r * st, st, st, [A1, A2, D1][(r * 7 + c) % 3], [0, -0.2, 0][(r * 7 + c) % 3])
            if (r + c) % 2:
                t.rotation = 180
    txt(s, I(0.75), I(0.7), I(6.4), I(1.0), "Kde to dnes bolí", 40, True, L1, nadpis=True)
    for i in range(3):
        y = I(2.0 + i * 1.45); m = f"blok:bolest_{i+1}"
        tvar(s, MSO_SHAPE.OVAL, I(0.8), y, I(0.75), I(0.75), L1, meno=m)
        txt(s, I(0.8), y, I(0.75), I(0.75), "!", 24, True, A1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE, meno=m)
        txt(s, I(1.8), y - I(0.05), I(5.2), I(1.2), "{{bolest_%d}}" % (i + 1), 19, True, L1, nadpis=True, meno=m)
    podpis(s, True)

    # 6 RIEŠENIE (oblúk v rohu, 3 ciele s ukazovateľmi)
    s = obsahova(prs, "Riešenie", "{{sluzba}}", 6)
    foto(s, "riesenie", MSO_SHAPE.ROUNDED_RECTANGLE, I(0.75), I(1.9), I(3.6), I(4.6), 0.1)
    txt(s, I(4.9), I(1.85), I(7.7), I(1.6), "{{preco}}", 15, False, D1, riadkovanie=1.15)
    for i in range(3):
        y = I(3.65 + i * 0.95); m = f"blok:ciel_{i+1}"
        txt(s, I(4.9), y, I(7.7), I(0.4), "{{ciel_%d}}" % (i + 1), 15, True, D1, nadpis=True, meno=m)
        tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(4.9), y + I(0.45), I(7.7), I(0.22), L1, zaobl=0.5, meno=m)
        prechod(tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(4.9), y + I(0.45), I(7.7 * (0.55 + 0.15 * i)), I(0.22), A1, zaobl=0.5, meno=m), A2, A1, 0)

    # 7 AKO TO BUDE FUNGOVAŤ (stúpajúce stĺpce)
    s = obsahova(prs, "Ako to bude fungovať", "Po spustení riešenia", 7)
    vysky = [2.2, 2.9, 3.6, 4.3]; jas7 = [(A2, 0), (A2, -0.25), (A1, 0.2), (A1, -0.1)]
    for i in range(4):
        x = I(4.55 + i * 1.12); m = f"blok:buduce_{i+1}"; h = I(vysky[i])
        tvar(s, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, x, H - I(0.8) - h, I(1.0), h, jas7[i][0], jas7[i][1], meno=m, zaobl=0.5)
        txt(s, x, H - I(0.8) - h + I(0.25), I(1.0), I(0.6), str(i + 1), 26, True, L1, PP_ALIGN.CENTER, True, meno=m)
    for i in range(4):
        vlavo = i < 2; m = f"blok:buduce_{i+1}"
        x = I(0.75) if vlavo else I(9.3); y = I(2.3 + (i % 2) * 2.0)
        txt(s, x, y, I(3.4), I(0.45), f"Krok {i+1}", 16, True, A1, PP_ALIGN.RIGHT if vlavo else PP_ALIGN.LEFT, True, meno=m)
        txt(s, x, y + I(0.45), I(3.4), I(1.4), "{{buduce_%d}}" % (i + 1), 13, False, D1, PP_ALIGN.RIGHT if vlavo else PP_ALIGN.LEFT, meno=m)

    # 8 PRÍNOSY (bubliny)
    s = obsahova(prs, "Čo vám to prinesie", "Odhad na základe toho, ako dnes pracujete", 8)
    for i in range(3):
        x = I(1.2 + i * 3.9); m = f"blok:prinos_{i+1}"
        b = prechod(tvar(s, MSO_SHAPE.OVAL, x, I(1.9), I(2.9), I(2.9), A1, meno=m), A2, A1, 45); tien(b)
        txt(s, x, I(1.9), I(2.9), I(2.9), "{{prinos_cislo_%d}}" % (i + 1), 40, True, L1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE, meno=m)
        txt(s, x - I(0.4), I(5.0), I(3.7), I(1.1), "{{prinos_text_%d}}" % (i + 1), 16, False, D1, PP_ALIGN.CENTER, meno=m)

    # 9 ROZSAH (tabuľka v karte + panel)
    s = prs.slides.add_slide(L); tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, L2)
    prechod(tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, I(2.4), A1), A2, A1, 0)
    txt(s, I(0.75), I(0.5), I(8), I(0.8), "Rozsah a výstupy", 34, True, L1, nadpis=True)
    txt(s, I(0.78), I(1.2), I(8), I(0.4), "Čo dostanete v každej položke", 13, False, L1)
    karta = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(0.75), I(1.75), I(8.9), I(5.0), L1, zaobl=0.05); tien(karta)
    tab = s.shapes.add_table(7, 3, I(1.0), I(2.0), I(8.4), I(4.4)); tab.name = "tabulka:polozky"; t = tab.table
    t.first_row = True; t.horz_banding = False
    for j, (h, w) in enumerate(zip(["Položka", "Výstup", "Hodiny"], (2.9, 4.5, 1.0))):
        t.columns[j].width = I(w)
    hl = ["Položka", "Výstup", "Hodiny"]
    for r in range(7):
        for j in range(3):
            c = t.cell(r, j); c.fill.solid(); farba(c.fill.fore_color, L1)
            c.margin_left = c.margin_right = I(0.08)
            tf = c.text_frame; p = tf.paragraphs[0]
            if r == 0:
                hodn = hl[j]
            else:
                hodn = ["{{polozka_%d_nazov}}", "{{polozka_%d_vystup}}", "{{polozka_%d_hodiny}}"][j] % r
            run = p.add_run(); run.text = hodn; run.font.size = Pt(12 if r else 12); run.font.bold = (r == 0 or j == 0)
            run.font.name = "+mn-lt"; farba(run.font.color, A1 if r == 0 else D1)
            if j == 2:
                p.alignment = PP_ALIGN.RIGHT
    panel = prechod(tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(10.0), I(2.9), I(2.6), I(3.0), A1, zaobl=0.12), A2, A1, 90); tien(panel)
    txt(s, I(10.0), I(3.2), I(2.6), I(1.0), "{{hodiny_spolu}}", 44, True, L1, PP_ALIGN.CENTER, True)
    txt(s, I(10.0), I(4.25), I(2.6), I(0.5), "hodín práce", 15, False, L1, PP_ALIGN.CENTER)
    tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(10.45), I(4.95), I(1.7), I(0.5), L1, zaobl=0.5)
    txt(s, I(10.45), I(4.95), I(1.7), I(0.5), "{{tyzdne}} týždňov", 13, True, A1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE)
    txt(s, I(0.75), H - I(0.55), I(7), I(0.4), "{{firma}}  ·  {{sluzba}}", 10, False, D2)
    txt(s, W - I(0.75), H - I(0.55), I(0.4), I(0.4), "9", 10, True, A1, PP_ALIGN.RIGHT)
    podpis(s)

    # 10 HARMONOGRAM (šípky po týždňoch + pruhy; plnič pruhy posunie podľa údajov)
    s = obsahova(prs, "Harmonogram", "Výsledok každej fázy uvidíte hneď po jej skončení", 10)
    x0, sirka = I(3.9), I(8.7)
    for t in range(8):
        sip = tvar(s, MSO_SHAPE.PENTAGON, x0 + int(sirka * t / 8), I(1.85), int(sirka / 8) - I(0.06), I(0.5), A2 if t < 4 else A1, -0.15 * (t % 4), meno=f"tyzden:{t+1}")
        txt(s, x0 + int(sirka * t / 8), I(1.85), int(sirka / 8) - I(0.2), I(0.5), f"T{t+1}", 13, True, L1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE, meno=f"tyzden:{t+1}")
    for i in range(6):
        y = I(2.65 + i * 0.68); m = f"blok:faza_{i+1}"
        txt(s, I(0.75), y, I(3.0), I(0.5), "{{faza_%d}}" % (i + 1), 15, True, D1, nadpis=True, anchor=MSO_ANCHOR.MIDDLE, meno=m)
        tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, x0, y + I(0.08), sirka, I(0.34), L1, zaobl=0.5, meno=m)
        prechod(tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, x0, y + I(0.08), I(1.0), I(0.34), A1, zaobl=0.5, meno=f"pruh:faza_{i+1}"), A2, A1, 0)

    # 11 INVESTÍCIA (veľká cena + podiely položiek ako ukazovatele)
    s = obsahova(prs, "Investícia", "Súhrn z priloženej kalkulácie", 11)
    foto(s, "investicia", MSO_SHAPE.ROUNDED_RECTANGLE, I(0.75), I(1.9), I(3.4), I(4.7), 0.1)
    karta = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(4.5), I(1.9), I(3.4), I(4.7), L1, zaobl=0.08); tien(karta)
    txt(s, I(4.7), I(2.2), I(3.0), I(0.4), "Cena bez DPH", 14, False, D2)
    txt(s, I(4.7), I(2.6), I(3.0), I(1.0), "{{cena_bez_dph}}", 38, True, A1, nadpis=True)
    txt(s, I(4.7), I(3.7), I(3.0), I(1.6), "{{cena_s_dph}} s DPH\n{{zlava_text}}", 14, False, D1)
    for i in range(6):
        y = I(1.95 + i * 0.78); m = f"blok:polozka_{i+1}"
        txt(s, I(8.3), y, I(3.4), I(0.35), "{{polozka_%d_nazov}}" % (i + 1), 13, True, D1, meno=m)
        txt(s, I(11.2), y, I(1.4), I(0.35), "{{polozka_%d_podiel}}" % (i + 1), 13, True, A1, PP_ALIGN.RIGHT, meno=m)
        tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(8.3), y + I(0.4), I(4.3), I(0.16), L1, zaobl=0.5, meno=m)
        prechod(tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(8.3), y + I(0.4), I(2.0), I(0.16), A1, zaobl=0.5, meno=f"podiel:polozka_{i+1}"), A2, A1, 0)

    # 12 NÁVRATNOSŤ (graf + panel)
    s = prs.slides.add_slide(L); tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, L2)
    prechod(tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, I(2.2), A1), A2, A1, 0)
    obrazok(s, BODKY, 0, 0, W, I(2.2))
    txt(s, I(0.75), I(0.5), I(8), I(0.8), "Návratnosť", 34, True, L1, nadpis=True)
    txt(s, I(0.78), I(1.2), I(9), I(0.4), "{{navratnost_predpoklad}}", 13, False, L1)
    karta = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(0.75), I(1.75), I(8.6), I(5.0), L1, zaobl=0.05); tien(karta)
    cd = CategoryChartData(); cd.categories = [str(m) for m in range(13)]
    cd.add_series("Investícia", [3000] * 13); cd.add_series("Úspora spolu", [m * 900 for m in range(13)])
    gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, I(0.95), I(1.95), I(8.2), I(4.6), cd); gf.name = "graf:navratnost"; gr = gf.chart
    gr.has_legend = True; gr.legend.position = XL_LEGEND_POSITION.BOTTOM; gr.legend.include_in_layout = False; gr.legend.font.size = Pt(12)
    gr.value_axis.tick_labels.number_format = '#,##0 "€"'; gr.value_axis.tick_labels.number_format_is_linked = False
    gr.value_axis.tick_labels.font.size = Pt(11); gr.category_axis.tick_labels.font.size = Pt(11)
    gr.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE6, 0xEA)
    gr.category_axis.has_title = True; gr.category_axis.axis_title.text_frame.text = "mesiac"
    for ser, tema, hr in zip(gr.plots[0].series, (D2, A1), (2.25, 4.5)):
        farba(ser.format.line.color, tema); ser.format.line.width = Pt(hr); ser.smooth = False; ser.marker.style = None
    gr.plots[0].series[0].format.line.dash_style = MSO_LINE.DASH
    panel = prechod(tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(9.7), I(2.5), I(2.9), I(3.6), A1, zaobl=0.1), A2, A1, 90); tien(panel)
    txt(s, I(9.7), I(2.75), I(2.9), I(1.0), "{{navratnost}}", 44, True, L1, PP_ALIGN.CENTER, True)
    txt(s, I(9.7), I(3.75), I(2.9), I(0.4), "návratnosť investície", 13, False, L1, PP_ALIGN.CENTER)
    for j, (k, popis) in enumerate((("{{uspora_mesacne}}", "úspora mesačne"), ("{{uspora_rocne}}", "úspora za rok"))):
        y = I(4.35 + j * 0.8)
        tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(9.95), y, I(2.4), I(0.65), L1, zaobl=0.5)
        txt(s, I(9.95), y, I(2.4), I(0.4), k, 15, True, A1, PP_ALIGN.CENTER, True)
        txt(s, I(9.95), y + I(0.33), I(2.4), I(0.3), popis, 10, False, D2, PP_ALIGN.CENTER)
    txt(s, I(0.75), H - I(0.55), I(7), I(0.4), "{{firma}}  ·  {{sluzba}}", 10, False, D2)
    txt(s, W - I(0.75), H - I(0.55), I(0.4), I(0.4), "12", 10, True, A1, PP_ALIGN.RIGHT)
    podpis(s)

    # 13 RIZIKÁ (kosoštvorce na čiare + karta)
    s = obsahova(prs, "Riziká a ako ich riešime", "Na čo myslíme dopredu", 13)
    prechod(tvar(s, MSO_SHAPE.OVAL, I(8.6), I(-3.0), I(7.5), I(7.5), A1), A2, A1, 90)
    tvar(s, MSO_SHAPE.RECTANGLE, I(1.15), I(2.3), I(0.06), I(3.6), A2, -0.1)
    for i in range(3):
        y = I(1.95 + i * 1.5); m = f"blok:riziko_{i+1}"
        kosostvorec(s, I(0.75), y, i + 1, I(0.85), meno=m)
        txt(s, I(1.9), y, I(5.6), I(0.45), "{{riziko_%d}}" % (i + 1), 16, True, D1, nadpis=True, meno=m)
        txt(s, I(1.9), y + I(0.45), I(5.6), I(0.8), "{{opatrenie_%d}}" % (i + 1), 13, False, D2, meno=m)
    karta = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, I(7.9), I(4.6), I(4.7), I(1.6), L1, zaobl=0.5); tien(karta)
    tvar(s, MSO_SHAPE.STAR_5_POINT, I(8.3), I(5.2), I(0.35), I(0.35), A2, -0.2)
    txt(s, I(8.8), I(4.9), I(1.8), I(1.0), "Podpora po spustení", 14, True, D1, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, I(10.4), I(4.75), I(2.1), I(1.3), "{{podpora}}", 28, True, A1, PP_ALIGN.RIGHT, True, MSO_ANCHOR.MIDDLE)

    # 14 ČO POTREBUJEME OD VÁS (karty na prechode s fotkou vľavo)
    s = prs.slides.add_slide(L); prechod(tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, A1), A2, A1, 30)
    foto(s, "spolupraca", MSO_SHAPE.RECTANGLE, 0, 0, I(3.6), H)
    txt(s, I(4.2), I(0.7), I(8.5), I(0.9), "Čo potrebujeme od vás", 36, True, L1, nadpis=True)
    for i in range(3):
        x = I(4.2 + i * 2.95); m = f"blok:od_vas_{i+1}"
        k = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, I(2.2), I(2.7), I(3.4), L1, zaobl=0.08, meno=m); k.fill.transparency = 0.0; tien(k)
        tvar(s, MSO_SHAPE.OVAL, x + I(0.95), I(2.55), I(0.8), I(0.8), A1, meno=m)
        txt(s, x + I(0.95), I(2.55), I(0.8), I(0.8), str(i + 1), 22, True, L1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE, meno=m)
        txt(s, x + I(0.15), I(3.55), I(2.4), I(1.9), "{{od_vas_%d}}" % (i + 1), 14, False, D1, PP_ALIGN.CENTER, meno=m)
    podpis(s, True)

    # 15 PREČO MY (tri fotky s pilulkami)
    s = obsahova(prs, "Prečo práve my", "", 15)
    for i in range(3):
        x = I(1.0 + i * 3.95); m = f"blok:preco_my_{i+1}"
        foto(s, f"tim_{i+1}", MSO_SHAPE.ROUNDED_RECTANGLE, x + I(0.35), I(1.7), I(2.7), I(2.7), 0.08)
        p = tvar(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + I(0.35), I(4.55), I(2.7), I(0.5), A1, [-0.0, -0.0, -0.0][i], meno=m, zaobl=0.15)
        prechod(p, A2, A1, 0)
        txt(s, x + I(0.35), I(4.55), I(2.7), I(0.5), "{{preco_my_nadpis_%d}}" % (i + 1), 14, True, L1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE, meno=m)
        txt(s, x, I(5.15), I(3.4), I(1.2), "{{preco_my_%d}}" % (i + 1), 13, False, D2, PP_ALIGN.CENTER, meno=m)

    # 16 ĎALŠÍ KROK
    s = prs.slides.add_slide(L); prechod(tvar(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, A1), A2, A1, 0)
    for r in range(6):
        for c in range(6, 11):
            t = tvar(s, MSO_SHAPE.RIGHT_TRIANGLE, c * st - I(0.4), r * st, st, st, [A1, A2, D1][(r * 5 + c) % 3], [0, -0.2, 0][(r * 5 + c) % 3])
            if (r * c) % 2:
                t.rotation = 180
    txt(s, I(0.75), I(1.3), I(6.4), I(1.2), "Poďme na to!", 54, True, L1, nadpis=True)
    for i, k in enumerate(["Krátky úvodný hovor", "Potvrdenie rozsahu a podpis ponuky", "Štart prvej fázy"]):
        y = I(2.9 + i * 0.9)
        tvar(s, MSO_SHAPE.OVAL, I(0.8), y, I(0.6), I(0.6), L1)
        txt(s, I(0.8), y, I(0.6), I(0.6), str(i + 1), 18, True, A1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE)
        txt(s, I(1.65), y, I(5.3), I(0.6), k, 20, True, L1, nadpis=True, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, I(0.8), I(5.9), I(6), I(0.5), "Ponuka platí do {{platnost}}", 14, False, L1)
    podpis(s, True)
    prs.save(cesta)

if __name__ == "__main__":
    vyrob(sys.argv[1] if len(sys.argv) > 1 else "Prezentacia.pptx")
