"""Plnič prezentácie: master/Prezentacia.pptx + údaje firmy -> hotová prezentácia (len texty, čísla, fotky, téma)."""
import copy, io, os, re
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.oxml.ns import qn
from lxml import etree
import tema

ZNACKA = re.compile(r"\{\{([a-z0-9_]+)\}\}")
MASTER = os.path.join(os.path.dirname(os.path.abspath(__file__)), "master", "Prezentacia.pptx")

def _nahrad_text(tf, hodnoty):
    for p in tf.paragraphs:
        for r in p.runs:
            if "{{" in r.text:
                r.text = ZNACKA.sub(lambda m: str(hodnoty.get(m.group(1), "")), r.text)

def _zmaz(sh):
    sh._element.getparent().remove(sh._element)

def _vloz_foto(slide, sh, cesta):
    """Vyplní tvar fotkou (orez na stred podľa pomeru strán tvaru)."""
    from PIL import Image
    im = Image.open(cesta); iw, ih = im.size; sw, shh = sh.width, sh.height
    r_img, r_sh = iw / ih, sw / shh
    l = t = rr = b = 0
    if r_img > r_sh:
        kr = (1 - r_sh / r_img) / 2; l = rr = int(kr * 100000)
    else:
        kr = (1 - r_img / r_sh) / 2; t = b = int(kr * 100000)
    _, rid = slide.part.get_or_add_image_part(cesta)
    spPr = sh._element.spPr
    for stary in spPr.findall(qn("a:gradFill")) + spPr.findall(qn("a:solidFill")) + spPr.findall(qn("a:noFill")):
        spPr.remove(stary)
    bf = etree.Element(qn("a:blipFill"), rotWithShape="1")
    etree.SubElement(bf, qn("a:blip"), {qn("r:embed"): rid})
    etree.SubElement(bf, qn("a:srcRect"), l=str(l), t=str(t), r=str(rr), b=str(b))
    st = etree.SubElement(bf, qn("a:stretch")); etree.SubElement(st, qn("a:fillRect"))
    geom = spPr.find(qn("a:prstGeom")); geom.addnext(bf)

def vyrob(hodnoty, cesta, sloty_temy, fotky=None, harmonogram=None, podiely=None, graf=None):
    prs = Presentation(MASTER); fotky = fotky or {}
    for slide in prs.slides:
        for sh in list(slide.shapes):
            meno = sh.name or ""
            if meno.startswith("blok:") and not hodnoty.get(meno[5:] if not meno[5:].startswith("polozka_") else meno[5:] + "_nazov"):
                _zmaz(sh); continue
            if meno.startswith("foto:") and fotky.get(meno[5:]):
                _vloz_foto(slide, sh, fotky[meno[5:]])
            if meno.startswith("pruh:") and harmonogram:
                i = int(meno.split("_")[-1]) - 1
                if i >= len(harmonogram["fazy"]):
                    _zmaz(sh); continue
                z, tr = harmonogram["fazy"][i]; n = harmonogram["tyzdne"]
                x0, sirka = harmonogram["x0"], harmonogram["sirka"]
                sh.left = int(x0 + sirka * (z - 1) / n); sh.width = int(sirka * tr / n)
            if meno.startswith("tyzden:") and harmonogram:
                t = int(meno.split(":")[1]); n = harmonogram["tyzdne"]
                if t > n:
                    _zmaz(sh); continue
                x0, sirka = harmonogram["x0"], harmonogram["sirka"]
                sh.left = int(x0 + sirka * (t - 1) / n); sh.width = int(sirka / n) - 54864
            if meno.startswith("podiel:") and podiely is not None:
                i = int(meno.split("_")[-1]) - 1
                if i >= len(podiely):
                    _zmaz(sh); continue
                sh.width = max(int(4.3 * 914400 * podiely[i]), 91440)
            if meno == "graf:navratnost" and graf:
                cd = CategoryChartData(); cd.categories = graf["mesiace"]
                for nazov, hodn in graf["serie"]:
                    cd.add_series(nazov, hodn)
                sh.chart.replace_data(cd)
            if meno == "tabulka:polozky":
                t = sh.table
                for r in range(len(t.rows) - 1, 0, -1):
                    if not hodnoty.get(f"polozka_{r}_nazov"):
                        t._tbl.remove(t._tbl.tr_lst[r])
                for row in t.rows:
                    for c in row.cells:
                        _nahrad_text(c.text_frame, hodnoty)
            if sh.has_text_frame:
                _nahrad_text(sh.text_frame, hodnoty)
    prs.save(cesta)
    tema.zapis_temu(cesta, sloty_temy)
