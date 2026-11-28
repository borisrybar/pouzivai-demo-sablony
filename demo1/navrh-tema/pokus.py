"""Pokus: master s farbami a písmami z TÉMY. Zmena firmy = prepis témy (6 farieb, 2 písma) + textov."""
import io, math, re, shutil, sys, zipfile
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.dml import MSO_THEME_COLOR as TC
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

def raster_bodky(w=1600, h=900, krok=26):
    """Neutrálny dekor: biele bodky (halftone) na priehľadnom pozadí, takže sedí na akúkoľvek farbu."""
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0)); d = ImageDraw.Draw(im)
    for y in range(0, h, krok):
        for x in range(0, w, krok):
            r = krok * 0.42 * max(0, 1 - math.hypot(x - w * 0.5, y - h * 0.55) / (w * 0.55))
            if r > 0.8:
                d.ellipse([x - r, y - r, x + r, y + r], fill=(255, 255, 255, 46))
    b = io.BytesIO(); im.save(b, "PNG"); b.seek(0); return b

def gradient(shape, c1=TC.ACCENT_2, c2=TC.ACCENT_1, uhol=45):
    f = shape.fill; f.gradient(); f.gradient_angle = uhol
    f.gradient_stops[0].color.theme_color = c1; f.gradient_stops[1].color.theme_color = c2
    shape.line.fill.background(); shape.shadow.inherit = False

def plna(shape, c):
    shape.fill.solid(); shape.fill.fore_color.theme_color = c; shape.line.fill.background(); shape.shadow.inherit = False

def text(s, x, y, w, h, t, size, bold=False, farba=TC.TEXT_1, align=PP_ALIGN.LEFT, nadpis=False, anchor=MSO_ANCHOR.TOP):
    tb = s.shapes.add_textbox(x, y, w, h); tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    for i, riadok in enumerate(t.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = align
        r = p.add_run(); r.text = riadok; r.font.size = Pt(size); r.font.bold = bold
        r.font.name = "+mj-lt" if nadpis else "+mn-lt"; r.font.color.theme_color = farba
    return tb

def vyrob_master(cesta):
    prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    W, H = prs.slide_width, prs.slide_height; L = prs.slide_layouts[6]
    # 1 titul: prechod 2 farieb + biele bodky
    s = prs.slides.add_slide(L); gradient(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H))
    s.shapes.add_picture(raster_bodky(), 0, 0, W, H)
    text(s, 0, Inches(2.5), W, Inches(1.4), "{{firma}}", 60, True, TC.BACKGROUND_1, PP_ALIGN.CENTER, True)
    text(s, 0, Inches(3.9), W, Inches(0.8), "{{sluzba}}", 26, False, TC.BACKGROUND_1, PP_ALIGN.CENTER)
    kap = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.4), Inches(5.0), Inches(4.5), Inches(0.75)); kap.adjustments[0] = 0.5
    kap.fill.background(); kap.line.color.theme_color = TC.BACKGROUND_1; kap.line.width = Pt(3)
    text(s, Inches(4.4), Inches(5.0), Inches(4.5), Inches(0.75), "CENOVÁ PONUKA", 20, True, TC.BACKGROUND_1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE)
    # 2 obsahová: svetlé pozadie, kosoštvorce s číslami, karta s veľkým číslom, oblúk v rohu
    s = prs.slides.add_slide(L); plna(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H), TC.BACKGROUND_2)
    gradient(s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(8.3), Inches(-3.2), Inches(8), Inches(8)), uhol=90)
    text(s, Inches(0.8), Inches(0.5), Inches(7), Inches(1), "Čo vám to prinesie", 36, True, TC.TEXT_1, nadpis=True)
    for i in range(3):
        y = Inches(1.9 + i * 1.6)
        k = s.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(0.9), y, Inches(1.0), Inches(1.0)); gradient(k)
        text(s, Inches(0.9), y, Inches(1.0), Inches(1.0), str(i + 1), 24, True, TC.BACKGROUND_1, PP_ALIGN.CENTER, True, MSO_ANCHOR.MIDDLE)
        text(s, Inches(2.2), y + Inches(0.05), Inches(5), Inches(0.5), "{{prinos_nadpis_%d}}" % (i + 1), 18, True, TC.TEXT_1, nadpis=True)
        text(s, Inches(2.2), y + Inches(0.5), Inches(5), Inches(0.6), "{{prinos_text_%d}}" % (i + 1), 13, False, TC.TEXT_2)
    karta = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.6), Inches(4.4), Inches(5.2), Inches(1.9)); karta.adjustments[0] = 0.5
    plna(karta, TC.BACKGROUND_1)
    text(s, Inches(7.9), Inches(4.75), Inches(3), Inches(1.2), "{{navratnost_popis}}", 13, False, TC.TEXT_2)
    text(s, Inches(10.4), Inches(4.55), Inches(2.3), Inches(1.4), "{{navratnost}}", 48, True, TC.ACCENT_1, PP_ALIGN.RIGHT, True, MSO_ANCHOR.MIDDLE)
    # 3 záver: mozaika trojuholníkov v dvoch farbách témy
    s = prs.slides.add_slide(L); gradient(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H), uhol=0)
    st = Inches(1.25)
    for r in range(6):
        for c in range(6, 11):
            t = s.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, c * st, r * st, st, st)
            if (r + c) % 3 == 0: t.rotation = 180
            plna(t, [TC.ACCENT_1, TC.ACCENT_2, TC.TEXT_1][(r * 7 + c) % 3])
    text(s, Inches(0.8), Inches(2.3), Inches(6.3), Inches(2.6), "Poďme na to!", 54, True, TC.BACKGROUND_1, PP_ALIGN.CENTER, True)
    prs.save(cesta)

def nastav_temu(zdroj, ciel, farby, nadpis="Montserrat", telo="Open Sans", hodnoty=None):
    """Prepíše farby a písma v ppt/theme/theme1.xml (rovnaký mechanizmus majú .docx aj .xlsx) a tokeny {{...}}."""
    with zipfile.ZipFile(zdroj) as zi, zipfile.ZipFile(ciel, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            if re.match(r"ppt/theme/theme\d+\.xml", it.filename):
                x = data.decode("utf-8")
                for slot, hexf in farby.items():
                    x = re.sub(rf"(<a:{slot}>)(.*?)(</a:{slot}>)", rf'\1<a:srgbClr val="{hexf}"/>\3', x, flags=re.S)
                x = re.sub(r'(<a:majorFont>\s*<a:latin typeface=")[^"]*', rf"\1{nadpis}", x)
                x = re.sub(r'(<a:minorFont>\s*<a:latin typeface=")[^"]*', rf"\1{telo}", x)
                data = x.encode("utf-8")
            elif hodnoty and it.filename.startswith("ppt/slides/slide"):
                x = data.decode("utf-8")
                for k, v in hodnoty.items():
                    x = x.replace("{{%s}}" % k, v)
                data = x.encode("utf-8")
            zo.writestr(it, data)

if __name__ == "__main__":
    vyrob_master("master.pptx")
    texty = {"prinos_nadpis_1": "−12 hodín týždenne", "prinos_text_1": "menej ručného prepisovania žiadostí",
             "prinos_nadpis_2": "Faktúra do 1 dňa", "prinos_text_2": "od dokončenia zákazky",
             "prinos_nadpis_3": "0 stratených žiadostí", "prinos_text_3": "všetko na jednom mieste",
             "navratnost_popis": "Investícia sa vráti za", "navratnost": "3,5 mes."}
    firmy = {
        "A": ({"accent1": "1D5C8C", "accent2": "4FA3D9", "dk1": "14283A", "dk2": "5B6B78", "lt1": "FFFFFF", "lt2": "EEF2F6"},
              "Montserrat", "Open Sans", {"firma": "Vzorová Klima s.r.o.", "sluzba": "Automatizácia objednávok servisu"}),
        "B": ({"accent1": "3FAE5A", "accent2": "C3D63F", "dk1": "1F2A24", "dk2": "5E6B63", "lt1": "FFFFFF", "lt2": "F0F2F1"},
              "Poppins", "Open Sans", {"firma": "Zelená Záhrada s.r.o.", "sluzba": "Automatizácia objednávok"}),
        "C": ({"accent1": "C2410C", "accent2": "F59E0B", "dk1": "2A1A12", "dk2": "6B5A4E", "lt1": "FFFFFF", "lt2": "F7F2EE"},
              "Montserrat", "Open Sans", {"firma": "Pekáreň Vzor s.r.o.", "sluzba": "Objednávky pre odberateľov"}),
    }
    for k, (farby, n, t, h) in firmy.items():
        nastav_temu("master.pptx", f"firma-{k}.pptx", farby, n, t, {**texty, **h})
