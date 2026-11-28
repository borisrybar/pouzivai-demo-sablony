#!/usr/bin/env python3
"""
pouzivAI DEMO #1 – šablóna cenovej ponuky v kóde.

Vyrobí tri prepojené dokumenty v dizajne pouzivAI z údajov o firme:
  Kalkulácia <firma>.xlsx   zdroj pravdy čísel (položky, sadzba, zľava, DPH, harmonogram)
  Ponuka <firma>.docx       záväzná ponuka (čerpá z Excelu)
  Prezentácia <firma>.pptx  prezentácia pre konateľa (čerpá z Excelu a Wordu)

Použitie:
  python3 napln.py vytvor data.json [--priecinok .]
  python3 napln.py prepocitaj [--priecinok .] [--firma "<názov>"]

„prepocitaj“ prečíta vstupy z Excelu (ak ich človek zmenil), prepočíta Word a PowerPoint
a zapíše záznam zmien do „zaznam-zmien.json“ (a vypíše ho).
Potrebné knižnice: python-docx, openpyxl, python-pptx  (pip install python-docx openpyxl python-pptx)
"""
import argparse, copy, datetime as dt, json, os, re, sys

try:
    import openpyxl
    from openpyxl.chart import BarChart, PieChart, Reference
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor as PRGB
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.util import Emu, Pt as PPt, Inches
except ImportError as e:  # pragma: no cover
    sys.exit("Chýba knižnica (%s). Spusti: pip install python-docx openpyxl python-pptx" % e)

VERZIA = "1.0"
STAV_SUBOR = "stav-dokumentov.json"
ZAZNAM_SUBOR = "zaznam-zmien.json"
PATA = "Ukážková ponuka vytvorená s Claudom · pouzivAI.sk"
FONT = "Calibri"

# ---------------------------------------------------------------- pomocné

def hexrgb(h):
    h = (h or "#1D4E89").lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))

def svetlejsia(h, k=0.85):
    r, g, b = hexrgb(h)
    return "#%02X%02X%02X" % tuple(int(c + (255 - c) * k) for c in (r, g, b))

def eur(x, des=0):
    s = f"{x:,.{des}f}".replace(",", " ").replace(".", ",")
    return s + " €"

def cislo_sk(x):
    return f"{x:g}".replace(".", ",")

def datum_sk(d):
    return f"{d.day}. {d.month}. {d.year}"

def bezpecne_meno(s):
    return re.sub(r'[\\/:*?"<>|]+', "", s).strip().rstrip(".")

def nazvy_suborov(firma):
    f = bezpecne_meno(firma)
    return {"xlsx": f"Kalkulácia {f}.xlsx", "docx": f"Ponuka {f}.docx", "pptx": f"Prezentácia {f}.pptx"}

def vypocet(d):
    sadzba = float(d["sadzba"])
    polozky = []
    for p in d["polozky"]:
        h = float(p["hodiny"])
        polozky.append(dict(p, hodiny=h, spolu=round(h * sadzba, 2)))
    medzisucet = round(sum(p["spolu"] for p in polozky), 2)
    zlava = round(medzisucet * float(d.get("zlava_pct", 0)) / 100, 2)
    bez = round(medzisucet - zlava, 2)
    dph = round(bez * float(d.get("dph_pct", 23)) / 100, 2)
    hodiny = sum(p["hodiny"] for p in polozky)
    tyzdne = max((int(f["zaciatok_tyzden"]) + int(f["trvanie_tyzdne"]) - 1 for f in d["harmonogram"]), default=0)
    return dict(polozky=polozky, medzisucet=medzisucet, zlava=zlava, bez_dph=bez, dph=dph,
                s_dph=round(bez + dph, 2), hodiny=hodiny, tyzdne=tyzdne, sadzba=sadzba)

# Podpis tvorcu: wordmark používAI.sk vždy vo farbách značky pouzivAI.
PZ_ZELENA, PZ_CIERNA = "#12A150", "#111412"
# Vzhľad dokumentov = značka firmy (paleta z data.json); nastav_paletu() ich prepíše pred výrobou.
ZELENA, ZELENA_TMAVA, ZELENA_SVETLA, CIERNA = "#1D5C8C", "#14283A", "#E4ECF3", "#111412"

def paleta(d):
    p = d.get("paleta") or {}
    return p.get("primarna", "#1D5C8C"), p.get("akcent", "#F2A541"), p.get("tmava", "#14283A")

def nastav_paletu(d):
    global ZELENA, ZELENA_TMAVA, ZELENA_SVETLA
    pri, akc, tma = paleta(d)
    ZELENA, ZELENA_TMAVA, ZELENA_SVETLA = pri, tma, svetlejsia(pri, 0.88)

# ---------------------------------------------------------------- Excel

def vyrob_xlsx(d, v, cesta):
    pri, akc, tma = paleta(d)
    P, A, T = pri.lstrip("#"), akc.lstrip("#"), tma.lstrip("#")
    L = svetlejsia(pri, 0.88).lstrip("#")
    wb = openpyxl.Workbook()
    tenka = Side(style="thin", color="D9DEE3")
    ram = Border(top=tenka, bottom=tenka, left=tenka, right=tenka)
    hlav_font = Font(name=FONT, bold=True, color="FFFFFF", size=11)
    hlav_fill = PatternFill("solid", fgColor=P)
    vstup_fill = PatternFill("solid", fgColor="FFF4D6")

    def titul(ws, text, pod):
        ws["A1"] = text; ws["A1"].font = Font(name=FONT, bold=True, size=18, color=P)
        ws["A2"] = pod; ws["A2"].font = Font(name=FONT, size=10, color="6B7680")
        ws.sheet_view.showGridLines = False

    # Vstupy
    ws = wb.active; ws.title = "Vstupy"; ws.sheet_properties.tabColor = P
    titul(ws, f"Kalkulácia ponuky: {d['firma']['nazov']}", "Žlté bunky sú vstupy. Zmeň ich, ulož a povedz Claudovi „Skontroluj zmeny“.")
    riadky = [("Firma", d["firma"]["nazov"]), ("IČO", d["firma"].get("ico", "")), ("Mesto", d["firma"].get("mesto", "")),
              ("Služba v ponuke", d["sluzba"]["nazov"]), ("Dátum ponuky", d.get("datum", "")),
              ("Platnosť ponuky (dni)", int(d.get("platnost_dni", 14))),
              ("Hodinová sadzba (€)", v["sadzba"]), ("Zľava (%)", float(d.get("zlava_pct", 0))), ("DPH (%)", float(d.get("dph_pct", 23))),
              ("Ušetrené hodiny týždenne", float((d.get("navratnost") or {}).get("usetrene_hodiny_tyzden", 0))),
              ("Hodnota hodiny vo firme (€)", float((d.get("navratnost") or {}).get("hodnota_hodiny", 0)))]
    for i, (k, hod) in enumerate(riadky, start=4):
        ws.cell(i, 1, k).font = Font(name=FONT, color="44505A")
        c = ws.cell(i, 2, hod); c.font = Font(name=FONT, bold=True); c.border = ram
        if k in ("Hodinová sadzba (€)", "Zľava (%)", "DPH (%)", "Platnosť ponuky (dni)", "Ušetrené hodiny týždenne", "Hodnota hodiny vo firme (€)"):
            c.fill = vstup_fill
    ws["B10"].number_format = '#,##0.00 "€"'
    ws.column_dimensions["A"].width = 26; ws.column_dimensions["B"].width = 44

    # Položky
    wp = wb.create_sheet("Položky"); wp.sheet_properties.tabColor = A
    titul(wp, "Rozsah a cena", "Hodiny sú vstupy (žlté). Ceny sa počítajú vzorcami zo sadzby na hárku Vstupy.")
    hl = ["#", "Položka", "Popis", "Hodiny", "Sadzba", "Spolu"]
    for j, h in enumerate(hl, start=1):
        c = wp.cell(4, j, h); c.font = hlav_font; c.fill = hlav_fill; c.alignment = Alignment(horizontal="center", vertical="center")
    r0 = 5
    for i, p in enumerate(v["polozky"]):
        r = r0 + i
        wp.cell(r, 1, i + 1); wp.cell(r, 2, p["nazov"]); wp.cell(r, 3, p.get("popis", ""))
        wp.cell(r, 4, p["hodiny"]).fill = vstup_fill
        wp.cell(r, 5, "=Vstupy!$B$10").number_format = '#,##0.00 "€"'
        wp.cell(r, 6, f"=D{r}*E{r}").number_format = '#,##0.00 "€"'
        for j in range(1, 7):
            c = wp.cell(r, j); c.border = ram; c.font = Font(name=FONT, bold=(j == 2))
            c.alignment = Alignment(vertical="top", wrap_text=(j == 3))
            if i % 2 == 1 and j != 4:
                c.fill = PatternFill("solid", fgColor=L)
    rk = r0 + len(v["polozky"])
    suhrn = [("Medzisúčet", f"=SUM(F{r0}:F{rk - 1})"), ("Zľava", f"=F{rk}*Vstupy!$B$11/100"),
             ("Cena bez DPH", f"=F{rk}-F{rk + 1}"), ("DPH", f"=F{rk + 2}*Vstupy!$B$12/100"), ("Cena s DPH", f"=F{rk + 2}+F{rk + 3}")]
    for i, (k, f) in enumerate(suhrn):
        r = rk + i
        wp.cell(r, 5, k).font = Font(name=FONT, bold=True, color=T)
        c = wp.cell(r, 6, f); c.number_format = '#,##0.00 "€"'; c.font = Font(name=FONT, bold=True)
        if k == "Cena s DPH":
            for j in (5, 6):
                wp.cell(r, j).fill = PatternFill("solid", fgColor=P); wp.cell(r, j).font = Font(name=FONT, bold=True, size=12, color="FFFFFF")
    wp.cell(rk, 3, "Spolu hodín").alignment = Alignment(horizontal="right")
    wp.cell(rk, 4, f"=SUM(D{r0}:D{rk - 1})").font = Font(name=FONT, bold=True)
    for col, w in zip("ABCDEF", (5, 30, 52, 10, 12, 14)):
        wp.column_dimensions[col].width = w
    wp.freeze_panes = "A5"

    # Harmonogram (Gantt)
    wh = wb.create_sheet("Harmonogram"); wh.sheet_properties.tabColor = T
    titul(wh, "Harmonogram", "Začiatok a trvanie sú vstupy v týždňoch. Pruhy sa vyfarbia samy.")
    tyz = max(v["tyzdne"], 6)
    for j, h in enumerate(["Fáza", "Začiatok (týždeň)", "Trvanie (týždne)"], start=1):
        c = wh.cell(4, j, h); c.font = hlav_font; c.fill = hlav_fill
    for t in range(1, tyz + 1):
        c = wh.cell(4, 3 + t, f"T{t}"); c.font = hlav_font; c.fill = hlav_fill; c.alignment = Alignment(horizontal="center")
        wh.cell(3, 3 + t, t)  # pomocné číslo týždňa
        wh.cell(3, 3 + t).font = Font(color="FFFFFF", size=6)
        wh.column_dimensions[get_column_letter(3 + t)].width = 5
    for i, f in enumerate(d["harmonogram"]):
        r = 5 + i
        wh.cell(r, 1, f["faza"]).font = Font(name=FONT, bold=True)
        wh.cell(r, 2, int(f["zaciatok_tyzden"])).fill = vstup_fill
        wh.cell(r, 3, int(f["trvanie_tyzdne"])).fill = vstup_fill
        for t in range(1, tyz + 1):
            wh.cell(r, 3 + t).border = ram
    posl = 4 + len(d["harmonogram"])
    rozsah = f"D5:{get_column_letter(3 + tyz)}{posl}"
    wh.conditional_formatting.add(rozsah, FormulaRule(formula=[f"AND(D$3>=$B5,D$3<$B5+$C5)"], fill=PatternFill("solid", fgColor=P)))
    wh.column_dimensions["A"].width = 34; wh.column_dimensions["B"].width = 16; wh.column_dimensions["C"].width = 16

    # Súhrn s grafmi
    wsu = wb.create_sheet("Súhrn"); wsu.sheet_properties.tabColor = A
    titul(wsu, "Súhrn ponuky", "Grafy sa prepočítajú z hárku Položky.")
    kpi = [("Cena bez DPH", f"='Položky'!F{rk + 2}"), ("Cena s DPH", f"='Položky'!F{rk + 4}"),
           ("Spolu hodín", f"='Položky'!D{rk}"), ("Trvanie (týždne)", v["tyzdne"])]
    for i, (k, f) in enumerate(kpi):
        wsu.cell(4, 1 + i * 2, k).font = Font(name=FONT, color="6B7680")
        c = wsu.cell(5, 1 + i * 2, f); c.font = Font(name=FONT, bold=True, size=16, color=P)
        if "Cena" in k:
            c.number_format = '#,##0 "€"'
    for col in "ABCDEFGH":
        wsu.column_dimensions[col].width = 14
    from openpyxl.chart import DoughnutChart, LineChart
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.series import DataPoint
    from openpyxl.chart.layout import Layout, ManualLayout
    odt = [pri, akc, tma, svetlejsia(pri, 0.45), svetlejsia(akc, 0.4), svetlejsia(tma, 0.45), svetlejsia(pri, 0.7), svetlejsia(akc, 0.7)]
    n_pol = len(v["polozky"])

    def farby_bodov(seria):
        for i in range(n_pol):
            bod = DataPoint(idx=i); bod.graphicalProperties.solidFill = odt[i % len(odt)].lstrip("#")
            bod.graphicalProperties.line.solidFill = "FFFFFF"; seria.dPt.append(bod)

    # 1) cena podľa položiek: farebné stĺpce, hodnoty na stĺpcoch, legenda
    bar = BarChart(); bar.type = "col"; bar.style = 2; bar.title = "Cena podľa položiek (€)"; bar.varyColors = True
    bar.add_data(Reference(wp, min_col=6, min_row=4, max_row=rk - 1), titles_from_data=True)
    bar.set_categories(Reference(wp, min_col=2, min_row=5, max_row=rk - 1))
    farby_bodov(bar.series[0]); bar.gapWidth = 60
    bar.dataLabels = DataLabelList(); bar.dataLabels.showVal = True
    for k in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(bar.dataLabels, k, False)
    bar.y_axis.numFmt = '#,##0 "€"'; bar.y_axis.majorGridlines = None; bar.x_axis.delete = True; bar.y_axis.delete = False
    bar.legend.position = "b"; bar.height, bar.width = 9, 16
    wsu.add_chart(bar, "A8")
    # 2) podiel hodín: prstenec s percentami a legendou
    don = DoughnutChart(); don.title = "Podiel hodín práce"; don.holeSize = 55; don.varyColors = True
    don.add_data(Reference(wp, min_col=4, min_row=4, max_row=rk - 1), titles_from_data=True)
    don.set_categories(Reference(wp, min_col=2, min_row=5, max_row=rk - 1))
    farby_bodov(don.series[0])
    don.dataLabels = DataLabelList(); don.dataLabels.showPercent = True
    for k in ("showSerName", "showCatName", "showLegendKey", "showVal"):
        setattr(don.dataLabels, k, False)
    don.legend.position = "r"; don.height, don.width = 9, 13
    wsu.add_chart(don, "J8")
    # 3) návratnosť: investícia vs. súčet úspor po mesiacoch (vstupy B13, B14 na hárku Vstupy)
    nv = navratnost(d, v)
    mesiacov = max(12, int((nv["mesiace"] or 6) * 2 + 0.999))
    wsu.cell(28, 1, "Návratnosť po mesiacoch").font = Font(name=FONT, bold=True, size=14, color=P)
    for j, h in enumerate(["Mesiac", "Investícia (€)", "Úspora spolu (€)"], start=1):
        c = wsu.cell(29, j, h); c.font = hlav_font; c.fill = hlav_fill
    for m in range(mesiacov + 1):
        r = 30 + m
        wsu.cell(r, 1, m)
        wsu.cell(r, 2, f"='Položky'!F{rk + 2}").number_format = '#,##0 "€"'
        wsu.cell(r, 3, f"=A{r}*Vstupy!$B$13*Vstupy!$B$14*52/12").number_format = '#,##0 "€"'
    ln = LineChart(); ln.title = "Kedy sa investícia vráti"; ln.style = 2
    ln.add_data(Reference(wsu, min_col=2, max_col=3, min_row=29, max_row=30 + mesiacov), titles_from_data=True)
    ln.set_categories(Reference(wsu, min_col=1, min_row=30, max_row=30 + mesiacov))
    for seria, farba, hrubka in zip(ln.series, (tma.lstrip("#"), P), (28000, 38000)):
        seria.graphicalProperties.line.solidFill = farba; seria.graphicalProperties.line.width = hrubka; seria.smooth = False
    ln.series[0].graphicalProperties.line.dashStyle = "dash"
    ln.x_axis.title = "mesiac"; ln.y_axis.numFmt = '#,##0 "€"'; ln.x_axis.delete = False; ln.y_axis.delete = False
    ln.legend.position = "b"; ln.height, ln.width = 9, 16
    wsu.add_chart(ln, "E28")
    for hárok in wb.worksheets:  # tlač a náhľad: na šírku, celá šírka na jednu stranu
        hárok.page_setup.orientation = "landscape"; hárok.page_setup.paperSize = 9
        hárok.sheet_properties.pageSetUpPr.fitToPage = True; hárok.page_setup.fitToWidth = 1; hárok.page_setup.fitToHeight = 0
    wb.save(cesta)

def precitaj_xlsx(cesta, d):
    """Prečíta vstupné bunky z Excelu (to, čo človek mohol zmeniť) a vráti upravené údaje."""
    wb = openpyxl.load_workbook(cesta, data_only=False)
    n = copy.deepcopy(d)
    ws = wb["Vstupy"]
    n["platnost_dni"] = int(ws["B9"].value or n.get("platnost_dni", 14))
    n["sadzba"] = float(ws["B10"].value)
    n["zlava_pct"] = float(ws["B11"].value or 0)
    n["dph_pct"] = float(ws["B12"].value or 23)
    if ws["A13"].value:
        n["navratnost"] = {"usetrene_hodiny_tyzden": float(ws["B13"].value or 0), "hodnota_hodiny": float(ws["B14"].value or 0)}
    wp = wb["Položky"]
    for i, p in enumerate(n["polozky"]):
        r = 5 + i
        if wp.cell(r, 2).value:
            p["nazov"] = str(wp.cell(r, 2).value)
        p["popis"] = str(wp.cell(r, 3).value or p.get("popis", ""))
        p["hodiny"] = float(wp.cell(r, 4).value or 0)
    wh = wb["Harmonogram"]
    for i, f in enumerate(n["harmonogram"]):
        r = 5 + i
        f["zaciatok_tyzden"] = int(wh.cell(r, 2).value or f["zaciatok_tyzden"])
        f["trvanie_tyzdne"] = int(wh.cell(r, 3).value or f["trvanie_tyzdne"])
    return n

# ---------------------------------------------------------------- Word

def tien(bunka, hexfarba):
    tcPr = bunka._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hexfarba.lstrip("#"))
    tcPr.append(shd)

def okraje_bunky(bunka, cm=0.25):
    tcPr = bunka._tc.get_or_add_tcPr(); mar = OxmlElement("w:tcMar")
    for s in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{s}"); e.set(qn("w:w"), str(int(cm * 567))); e.set(qn("w:type"), "dxa"); mar.append(e)
    tcPr.append(mar)

def bez_ramu(tab):
    tblPr = tab._tbl.tblPr; b = OxmlElement("w:tblBorders")
    for s in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{s}"); e.set(qn("w:val"), "nil"); b.append(e)
    tblPr.append(b)

def text(par, t, size=11, bold=False, farba=None, italic=False):
    r = par.add_run(t); r.font.size = Pt(size); r.font.bold = bold; r.font.italic = italic; r.font.name = FONT
    if farba:
        r.font.color.rgb = RGBColor(*hexrgb(farba))
    return r

def cislo_strany(par):
    r = par.add_run()
    for typ, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if typ:
            f = OxmlElement("w:fldChar"); f.set(qn("w:fldCharType"), typ); r._r.append(f)
        else:
            it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = txt; r._r.append(it)

def wordmark_docx(par, size=14):
    text(par, "použív", size, True, PZ_CIERNA); text(par, "AI", size * 1.3, True, PZ_ZELENA); text(par, ".sk", size, True, PZ_CIERNA)

def navratnost(d, v):
    n = d.get("navratnost") or {}
    h, c = float(n.get("usetrene_hodiny_tyzden", 0)), float(n.get("hodnota_hodiny", 0))
    mes = round(h * c * 52 / 12, 2)
    return dict(hodiny=h, hodnota=c, mesacne=mes, rocne=round(mes * 12, 2),
                mesiace=(round(v["bez_dph"] / mes, 1) if mes else None))

def vyrob_docx(d, v, cesta):
    nastav_paletu(d)
    doc = Document()
    st = doc.styles["Normal"]; st.font.name = FONT; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    for s in doc.sections:
        s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Cm(2.2), Cm(2), Cm(2.3), Cm(2.3)
    f = d["firma"]; sl = d["sluzba"]; nv = navratnost(d, v)
    datum = dt.date.fromisoformat(d.get("datum", dt.date.today().isoformat()))
    platnost = datum + dt.timedelta(days=int(d.get("platnost_dni", 14)))

    def zlom():
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def nadpis(n, t):
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(16); p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        text(p, f"{n:02d}  ", 13, True, ZELENA); text(p, t, 20, True, CIERNA)
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(8); p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr(); b = OxmlElement("w:pBdr"); e = OxmlElement("w:bottom")
        for k, val in (("val", "single"), ("sz", "12"), ("space", "1"), ("color", ZELENA.lstrip("#"))):
            e.set(qn(f"w:{k}"), val)
        b.append(e); pPr.append(b)

    def podnadpis(t):
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(8); p.paragraph_format.keep_with_next = True
        text(p, t, 12, True, ZELENA_TMAVA)

    def odsek(t, size=11, farba=None):
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(6); p.paragraph_format.line_spacing = 1.25
        text(p, t, size, False, farba)

    def odrazky(zoz, styl="List Bullet"):
        for i, z in enumerate(zoz, 1):
            if styl == "List Number":  # vlastné číslovanie, aby každý zoznam začínal od 1
                p = doc.add_paragraph(); p.paragraph_format.left_indent = Cm(0.9); p.paragraph_format.first_line_indent = Cm(-0.6)
                text(p, f"{i}.  ", 11, True, ZELENA)
            else:
                p = doc.add_paragraph(style=styl)
            p.paragraph_format.space_after = Pt(3); p.paragraph_format.line_spacing = 1.2
            text(p, z, 11)

    def box(nazov, riadky, fill=ZELENA_SVETLA, italic=False):
        t = doc.add_table(rows=1, cols=1); bez_ramu(t); c = t.cell(0, 0); tien(c, fill); okraje_bunky(c, 0.4)
        c.paragraphs[0].text = ""; text(c.paragraphs[0], nazov, 9, True, ZELENA_TMAVA)
        for r in riadky:
            p = c.add_paragraph(); p.paragraph_format.space_before = Pt(4); text(p, r, 11, False, CIERNA, italic=italic)
        doc.add_paragraph()

    def kpi(polozky):
        t = doc.add_table(rows=1, cols=len(polozky)); bez_ramu(t)
        for j, (cislo, popis) in enumerate(polozky):
            c = t.cell(0, j); tien(c, ZELENA if j == 0 else ZELENA_SVETLA); okraje_bunky(c, 0.35)
            c.paragraphs[0].text = ""; text(c.paragraphs[0], cislo, 20, True, "#FFFFFF" if j == 0 else ZELENA_TMAVA)
            text(c.add_paragraph(), popis, 9.5, False, "#FFFFFF" if j == 0 else CIERNA)
        doc.add_paragraph()

    def tabulka(hlavicka, riadky, sirky, sucet=None, tucny_stlpec=None):
        tb = doc.add_table(rows=1, cols=len(hlavicka)); tb.alignment = WD_TABLE_ALIGNMENT.CENTER; tb.style = "Table Grid"
        for j, h in enumerate(hlavicka):
            c = tb.rows[0].cells[j]; tien(c, CIERNA); c.paragraphs[0].text = ""; text(c.paragraphs[0], h, 10, True, "#FFFFFF")
        for i, rw in enumerate(riadky):
            cells = tb.add_row().cells
            for j, val in enumerate(rw):
                cells[j].paragraphs[0].text = ""; text(cells[j].paragraphs[0], str(val), 10, j == tucny_stlpec)
                if i % 2 == 1:
                    tien(cells[j], "#F4F8F5")
        if sucet:
            cells = tb.add_row().cells
            for j, val in enumerate(sucet):
                tien(cells[j], ZELENA); cells[j].paragraphs[0].text = ""; text(cells[j].paragraphs[0], str(val), 10.5, True, "#FFFFFF")
        tb.autofit = False
        for j, w in enumerate(sirky):
            tb.columns[j].width = Cm(w)
        for rw in tb.rows:
            for j, w in enumerate(sirky):
                rw.cells[j].width = Cm(w)
        doc.add_paragraph()
        return tb

    # ---- titulná strana
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(90); text(p, "CENOVÁ PONUKA", 12, True, ZELENA)
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(6); text(p, f["nazov"], 36, True, CIERNA)
    p = doc.add_paragraph(); text(p, sl["nazov"], 18, False, ZELENA_TMAVA)
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(36)
    kpi([(eur(v["bez_dph"]), "cena bez DPH"), (f"{v['hodiny']:.0f} h", "práce"), (f"{v['tyzdne']} týž.", "do spustenia")]
        + ([(f"{cislo_sk(nv['mesiace'])} mes.", "návratnosť")] if nv["mesiace"] else []))
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(60)
    text(p, f"{f['nazov']}" + (f" · IČO {f['ico']}" if f.get("ico") else "") + (f" · {f['mesto']}" if f.get("mesto") else ""), 10, False, "#5B6660")
    p = doc.add_paragraph(); text(p, f"Dátum: {datum_sk(datum)} · platnosť do {datum_sk(platnost)}", 10, False, "#5B6660")
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(18); text(p, "Vytvorené s  ", 9, False, "#5B6660"); wordmark_docx(p, 11)
    zlom()

    # ---- obsah a zhrnutie
    p = doc.add_paragraph(); text(p, "Obsah", 20, True, CIERNA)
    kapitoly = ["Čo sme o vás zistili", "Ako to funguje dnes", "Návrh riešenia", "Rozsah a výstupy", "Harmonogram",
                "Cena", "Návratnosť", "Riziká a ako ich riešime", "Čo potrebujeme od vás", "Prečo práve my", "Podmienky", "Ďalší postup a podpisy"]
    for i, k in enumerate(kapitoly, 1):
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(1)
        text(p, f"{i:02d}   ", 11, True, ZELENA); text(p, k, 11, False, CIERNA)
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(24); text(p, "Zhrnutie pre vedenie", 20, True, CIERNA)
    zhrnutie = (f"{f['nazov']} dnes rieši {sl['nazov'].lower()} prevažne ručne. Navrhujeme to za {v['tyzdne']} týždňov "
                f"zautomatizovať v {len(v['polozky'])} krokoch za {eur(v['bez_dph'])} bez DPH.")
    if nv["mesiace"]:
        zhrnutie += (f" Firme to ušetrí približne {nv['hodiny']:g} hodín práce týždenne, teda asi {eur(nv['mesacne'])} mesačne. "
                     f"Investícia sa tak vráti približne za {cislo_sk(nv['mesiace'])} mesiaca.")
    odsek(zhrnutie)
    if sl.get("prinosy"):
        kpi([(pr["cislo"], pr["text"]) for pr in sl["prinosy"][:3]])
    zlom()

    # ---- 01 zistenia, 02 dnešný stav
    nadpis(1, "Čo sme o vás zistili")
    odsek(f["popis"])
    if f.get("citaty"):
        box("Z VÁŠHO WEBU", [f"„{q}“" for q in f["citaty"][:3]], italic=True)
    if d.get("obrat"):
        o = d["obrat"]
        odsek(f"Podľa verejného {o.get('zdroj', 'registra')} dosiahla spoločnosť v roku {o.get('rok', '')} obrat {eur(float(o['suma']))}. "
              f"Rozsah aj cenu ponuky sme prispôsobili veľkosti firmy.")
    if f.get("zdroje"):
        podnadpis("Zdroje"); odrazky(f["zdroje"])
    nadpis(2, "Ako to funguje dnes")
    if sl.get("sucasny_stav"):
        odrazky(sl["sucasny_stav"], "List Number")
    if sl.get("vyzvy"):
        podnadpis("Kde to dnes bolí"); odrazky(sl["vyzvy"])
    zlom()

    # ---- 03 návrh
    nadpis(3, "Návrh riešenia")
    odsek(sl.get("preco", ""))
    if sl.get("buduci_stav"):
        podnadpis("Ako to bude fungovať"); odrazky(sl["buduci_stav"], "List Number")
    if sl.get("ciele"):
        podnadpis("Ciele spolupráce"); odrazky(sl["ciele"])
    if sl.get("prinosy"):
        podnadpis("Čo vám to prinesie"); kpi([(pr["cislo"], pr["text"]) for pr in sl["prinosy"][:3]])
    zlom()

    # ---- 04 rozsah, 05 harmonogram
    nadpis(4, "Rozsah a výstupy")
    tabulka(["#", "Položka", "Čo dostanete", "Hodiny"],
            [[i + 1, p["nazov"], p.get("popis", "") + ("\nVýstup: " + p["vystup"] if p.get("vystup") else ""), f"{p['hodiny']:.0f}"]
             for i, p in enumerate(v["polozky"])],
            [1, 4.2, 9.3, 1.9], ["", "Spolu", "", f"{v['hodiny']:.0f}"], tucny_stlpec=1)
    nadpis(5, "Harmonogram")
    tyz = max(v["tyzdne"], 1)
    hl = ["Fáza"] + [f"T{t}" for t in range(1, tyz + 1)]
    tb = doc.add_table(rows=1, cols=len(hl)); tb.style = "Table Grid"; tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(hl):
        c = tb.rows[0].cells[j]; tien(c, CIERNA); c.paragraphs[0].text = ""; text(c.paragraphs[0], h, 9.5, True, "#FFFFFF")
    for h in d["harmonogram"]:
        cells = tb.add_row().cells; cells[0].paragraphs[0].text = ""; text(cells[0].paragraphs[0], h["faza"], 10, True)
        z, tr = int(h["zaciatok_tyzden"]), int(h["trvanie_tyzdne"])
        for t in range(1, tyz + 1):
            if z <= t < z + tr:
                tien(cells[t], ZELENA)
    tb.autofit = False
    sirka_t = min(1.6, 11.0 / tyz)
    for rw in tb.rows:
        rw.cells[0].width = Cm(5.2)
        for t in range(1, tyz + 1):
            rw.cells[t].width = Cm(sirka_t)
    doc.add_paragraph()
    odsek(f"Spustenie celého riešenia trvá {tyz} týždňov. Výsledok každej fázy vidíte hneď po jej skončení.", 10, "#5B6660")
    zlom()

    # ---- 06 cena, 07 návratnosť
    nadpis(6, "Cena")
    odsek(f"Cenu sme vypočítali v kalkulácii, ktorá je prílohou ponuky ({nazvy_suborov(f['nazov'])['xlsx']}). "
          "Tu je jej súhrn. Hodiny, sadzbu a výpočet každej položky nájdete v kalkulácii.")
    rows = [[p["nazov"], eur(p["spolu"])] for p in v["polozky"]]
    if v["zlava"]:
        rows.append([f"Zľava {d.get('zlava_pct', 0):g} %", "− " + eur(v["zlava"])])
    rows.append(["Cena bez DPH", eur(v["bez_dph"])])
    rows.append([f"DPH {d.get('dph_pct', 23):g} %", eur(v["dph"])])
    tabulka(["Položka", "Suma"], rows, [12.4, 4.4], ["Cena s DPH", eur(v["s_dph"])], tucny_stlpec=0)
    if nv["mesiace"]:
        nadpis(7, "Návratnosť")
        odsek(f"Rátame s úsporou {nv['hodiny']:g} hodín práce týždenne pri hodnote {eur(nv['hodnota'])} za hodinu práce vo vašej firme.")
        kpi([(eur(nv["mesacne"]), "úspora mesačne"), (eur(nv["rocne"]), "úspora za rok"), (f"{cislo_sk(nv['mesiace'])} mes.", "návratnosť investície")])
        odsek("Predpoklady úspory sú v Kalkulácii medzi vstupmi. Keď ich zmeníte, prepočíta sa aj táto časť.", 9.5, "#5B6660")
    zlom()

    # ---- 08 riziká, 09 od vás, 10 prečo my
    nadpis(8, "Riziká a ako ich riešime")
    rizika = d.get("rizika") or [
        {"riziko": "Tím si nové riešenie neosvojí", "opatrenie": "Zaučenie po každej fáze a mesiac podpory po spustení"},
        {"riziko": "Výpadok napojenej služby", "opatrenie": "Záložný ručný postup a upozornenie zodpovednej osobe"},
        {"riziko": "Zmena požiadaviek počas práce", "opatrenie": "Zmeny oceníme vopred podľa sadzby v kalkulácii"}]
    tabulka(["Riziko", "Ako ho riešime"], [[r["riziko"], r["opatrenie"]] for r in rizika], [6.2, 10.6], tucny_stlpec=0)
    nadpis(9, "Čo potrebujeme od vás")
    odrazky(d.get("od_vas") or ["Kontaktnú osobu, ktorá rozhoduje o procese.", "Prístupy k nástrojom, ktoré dnes používate.",
                                "Hodinu času týždenne na kontrolu výsledkov."])
    nadpis(10, "Prečo práve my")
    odrazky(d.get("preco_my") or ["Riešenie stavané na mieru vašej firmy, nie krabicový produkt.",
                                   "Pracujeme po etapách, výsledok vidíte po každom kroku.",
                                   "Po odovzdaní vás zaučíme, aby ste riešenie vedeli používať sami."])
    zlom()

    # ---- 11 podmienky, 12 podpisy
    nadpis(11, "Podmienky")
    odrazky([f"Ponuka platí do {datum_sk(platnost)}.",
             "Platba 50 % pri podpise, 50 % pri odovzdaní, splatnosť faktúr 14 dní.",
             "Zmeny rozsahu oceníme podľa hodinovej sadzby uvedenej v kalkulácii.",
             "Zdrojové nastavenia a dokumentácia patria po zaplatení vám.",
             "Obe strany zachovajú dôvernosť poskytnutých informácií."])
    nadpis(12, "Ďalší postup a podpisy")
    odrazky(["Krátky úvodný hovor a potvrdenie rozsahu.", "Podpis ponuky a štart prvej fázy.",
             "Priebežné odovzdávanie podľa harmonogramu."], "List Number")
    t = doc.add_table(rows=2, cols=2); bez_ramu(t)
    for j, k in enumerate(["Za objednávateľa", "Za dodávateľa"]):
        t.cell(0, j).paragraphs[0].text = ""; p = t.cell(0, j).paragraphs[0]; p.paragraph_format.space_before = Pt(50)
        text(p, "_______________________", 11, False, "#5B6660")
        text(t.cell(1, j).paragraphs[0], k + (f"\n{f['nazov']}" if j == 0 else "\nUkážkový dodávateľ"), 10, False, CIERNA)

    for s in doc.sections:
        s.different_first_page_header_footer = True
        hp = s.header.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT; text(hp, f["nazov"] + " · " + sl["nazov"], 8.5, True, ZELENA)
        p = s.footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        text(p, PATA + " · strana ", 8, False, "#8A949C"); cislo_strany(p)
    doc.save(cesta)


# ---------------------------------------------------------------- PowerPoint

SNIMKY = {"rozsah": 9, "harmonogram": 10, "cena": 11, "navratnost": 12}

def vyrob_pptx(d, v, cesta):
    pri, akc, tma = paleta(d)
    P, A, T = (PRGB(*hexrgb(x)) for x in (pri, akc, tma))
    L = PRGB(*hexrgb(svetlejsia(pri, 0.88)))
    BIELA, SIVA, TMSIVA = PRGB(255, 255, 255), PRGB(0x6B, 0x76, 0x80), PRGB(0x2B, 0x33, 0x3B)
    prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    W, H = prs.slide_width, prs.slide_height
    prazdny = prs.slide_layouts[6]
    f = d["firma"]; sl = d["sluzba"]; nv = navratnost(d, v)
    cislo = [1]

    def obdlznik(s, x, y, w, h, farba, tvar=MSO_SHAPE.RECTANGLE):
        sh = s.shapes.add_shape(tvar, x, y, w, h); sh.fill.solid(); sh.fill.fore_color.rgb = farba; sh.line.fill.background(); sh.shadow.inherit = False
        return sh

    def txt(s, x, y, w, h, t, size=18, bold=False, farba=TMSIVA, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
        tb = s.shapes.add_textbox(x, y, w, h); tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
        for i, riadok in enumerate(t.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = align
            r = p.add_run(); r.text = riadok; r.font.size = PPt(size); r.font.bold = bold; r.font.color.rgb = farba; r.font.name = FONT
        return tb

    def podpis(s, farba=None):  # malý podpis tvorcu vpravo dole
        tb = s.shapes.add_textbox(W - Inches(3.6), H - Inches(0.62), Inches(2.6), Inches(0.4)); p = tb.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.RIGHT
        for t, k, c in (("vytvorené s ", 1, farba or SIVA), ("použív", 1, farba or PRGB(*hexrgb(PZ_CIERNA))), ("AI", 1.3, PRGB(*hexrgb(PZ_ZELENA))), (".sk", 1, farba or PRGB(*hexrgb(PZ_CIERNA)))):
            r = p.add_run(); r.text = t; r.font.size = PPt(10 * k); r.font.bold = t != "vytvorené s "; r.font.color.rgb = c; r.font.name = FONT

    def snimka(nadpis_t):
        cislo[0] += 1
        s = prs.slides.add_slide(prazdny)
        obdlznik(s, 0, 0, Inches(0.35), H, P)
        txt(s, Inches(0.8), Inches(0.45), Inches(10.5), Inches(0.9), nadpis_t, 32, True, T)
        obdlznik(s, Inches(0.8), Inches(1.32), Inches(1.2), Inches(0.08), A)
        txt(s, Inches(0.8), H - Inches(0.6), Inches(7), Inches(0.4), f["nazov"] + " · " + sl["nazov"], 10, False, SIVA)
        txt(s, W - Inches(0.95), H - Inches(0.6), Inches(0.5), Inches(0.4), str(cislo[0]), 10, True, P, PP_ALIGN.RIGHT)
        podpis(s)
        return s

    def karty(s, polozky, y=Inches(1.9), vyska=Inches(4.2), plne=True):
        n = len(polozky); medz = Inches(0.25); sirka = int((Inches(11.7) - medz * (n - 1)) / n)
        for i, (hore, dole) in enumerate(polozky):
            x = Inches(0.8) + i * (sirka + medz)
            obdlznik(s, x, y, sirka, vyska, P if plne else L, MSO_SHAPE.ROUNDED_RECTANGLE)
            txt(s, x, y + Inches(0.4), sirka, Inches(1.3), hore, 44 if plne else 22, True, A if plne else P, PP_ALIGN.CENTER)
            txt(s, x + Inches(0.25), y + Inches(1.9), sirka - Inches(0.5), vyska - Inches(2.1), dole, 16, False, BIELA if plne else TMSIVA, PP_ALIGN.CENTER)

    def tok(s, kroky, y=Inches(2.1)):
        n = len(kroky); medz = Inches(0.35); sirka = int((Inches(11.7) - medz * (n - 1)) / n)
        for i, k in enumerate(kroky):
            x = Inches(0.8) + i * (sirka + medz)
            obdlznik(s, x, y, sirka, Inches(3.4), L, MSO_SHAPE.ROUNDED_RECTANGLE)
            obdlznik(s, x + Inches(0.25), y + Inches(0.25), Inches(0.7), Inches(0.7), P, MSO_SHAPE.OVAL)
            txt(s, x + Inches(0.25), y + Inches(0.25), Inches(0.7), Inches(0.7), str(i + 1), 20, True, BIELA, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
            txt(s, x + Inches(0.2), y + Inches(1.1), sirka - Inches(0.4), Inches(2.2), k, 15, False, TMSIVA)
            if i < n - 1:
                sip = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, x + sirka + Inches(0.03), y + Inches(1.5), Inches(0.29), Inches(0.4))
                sip.fill.solid(); sip.fill.fore_color.rgb = A; sip.line.fill.background()

    def zoznam(s, polozky, y0=1.9, krok=1.2, size=22):
        for i, z in enumerate(polozky):
            y = Inches(y0 + i * krok)
            obdlznik(s, Inches(0.8), y + Inches(0.1), Inches(0.5), Inches(0.5), P, MSO_SHAPE.OVAL)
            txt(s, Inches(0.8), y + Inches(0.1), Inches(0.5), Inches(0.5), str(i + 1), 14, True, BIELA, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
            txt(s, Inches(1.6), y, Inches(11), Inches(1), z, size)

    # 1 titul
    s = prs.slides.add_slide(prazdny); obdlznik(s, 0, 0, W, H, P)
    obdlznik(s, Inches(0.8), Inches(2.2), Inches(1.6), Inches(0.1), A)
    txt(s, Inches(0.8), Inches(1.5), Inches(11), Inches(0.6), "PONUKA PRE", 16, True, BIELA)
    txt(s, Inches(0.8), Inches(2.5), Inches(11.5), Inches(1.6), f["nazov"], 54, True, BIELA)
    txt(s, Inches(0.8), Inches(4.1), Inches(11.5), Inches(1), sl["nazov"], 28, False, A)
    podpis(s, BIELA)
    # 2 program
    s = snimka("Program")
    body = ["Čo robíte a kde to dnes bolí", "Riešenie a ako bude fungovať", "Rozsah, harmonogram a cena", "Návratnosť investície", "Riziká, spolupráca a ďalší krok"]
    zoznam(s, body, 1.9, 0.95, 22)
    # 3 čo robíte
    s = snimka("Čo robíte")
    txt(s, Inches(0.8), Inches(1.8), Inches(6.8), Inches(4.5), f["popis"], 18)
    obdlznik(s, Inches(8.1), Inches(1.8), Inches(4.5), Inches(4.4), L, MSO_SHAPE.ROUNDED_RECTANGLE)
    txt(s, Inches(8.4), Inches(2.0), Inches(3.9), Inches(0.5), "Z vášho webu", 14, True, P)
    txt(s, Inches(8.4), Inches(2.6), Inches(3.9), Inches(3.4), "\n\n".join(f"„{q}“" for q in (f.get("citaty") or [])[:3]), 16, False, TMSIVA)
    # 4 dnes
    if sl.get("sucasny_stav"):
        s = snimka("Ako to funguje dnes"); tok(s, sl["sucasny_stav"][:5])
    # 5 výzva
    s = snimka("Kde to dnes bolí")
    zoznam(s, (sl.get("vyzvy") or [])[:4], 1.9, 1.3, 22)
    # 6 riešenie
    s = snimka("Riešenie: " + sl["nazov"])
    txt(s, Inches(0.8), Inches(1.8), Inches(11.5), Inches(1.6), sl.get("preco", ""), 18)
    karty(s, [("Cieľ " + str(i + 1), c) for i, c in enumerate((sl.get("ciele") or [])[:3])], Inches(3.6), Inches(2.6), plne=False)
    # 7 ako to bude fungovať
    if sl.get("buduci_stav"):
        s = snimka("Ako to bude fungovať"); tok(s, sl["buduci_stav"][:5])
    # 8 prínosy
    s = snimka("Čo vám to prinesie")
    karty(s, [(pr["cislo"], pr["text"]) for pr in (sl.get("prinosy") or [])[:3]])
    # 9 rozsah
    s = snimka("Rozsah")
    rows = len(v["polozky"]) + 1
    tbl = s.shapes.add_table(rows, 3, Inches(0.8), Inches(1.8), Inches(11.7), Inches(0.6 * rows)).table
    for j, (h, w) in enumerate(zip(["Položka", "Čo dostanete", "Hodiny"], (3.4, 7.1, 1.2))):
        tbl.columns[j].width = Inches(w); c = tbl.cell(0, j); c.text = h; c.fill.solid(); c.fill.fore_color.rgb = P
        rr = c.text_frame.paragraphs[0].runs[0]; rr.font.color.rgb = BIELA; rr.font.bold = True; rr.font.size = PPt(14)
    for i, p in enumerate(v["polozky"], start=1):
        for j, val in enumerate([p["nazov"], p.get("vystup") or p.get("popis", ""), f"{p['hodiny']:.0f}"]):
            c = tbl.cell(i, j); c.text = val; c.fill.solid(); c.fill.fore_color.rgb = L if i % 2 == 0 else BIELA
            for r in c.text_frame.paragraphs[0].runs:
                r.font.size = PPt(13); r.font.color.rgb = TMSIVA; r.font.bold = (j == 0)
    # 10 harmonogram
    s = snimka("Harmonogram")
    tyz = max(v["tyzdne"], 1); x0, sirka = Inches(4.3), Inches(8.2); krok = sirka / tyz
    for t in range(tyz):
        txt(s, int(x0 + krok * t), Inches(1.75), int(krok), Inches(0.4), f"T{t + 1}", 12, True, SIVA, PP_ALIGN.CENTER)
    for i, h in enumerate(d["harmonogram"]):
        y = Inches(2.3 + i * 0.85)
        txt(s, Inches(0.8), y, Inches(3.4), Inches(0.6), h["faza"], 16, True, TMSIVA, anchor=MSO_ANCHOR.MIDDLE)
        obdlznik(s, int(x0 + krok * (int(h["zaciatok_tyzden"]) - 1)), y + Inches(0.08), int(krok * int(h["trvanie_tyzdne"])), Inches(0.45),
                 P if i % 2 == 0 else A, MSO_SHAPE.ROUNDED_RECTANGLE)
    # 11 investícia
    s = snimka("Investícia")
    txt(s, Inches(0.8), Inches(1.8), Inches(5), Inches(0.5), "Cena bez DPH", 18, False, SIVA)
    txt(s, Inches(0.8), Inches(2.3), Inches(5.5), Inches(1.3), eur(v["bez_dph"]), 60, True, P)
    txt(s, Inches(0.8), Inches(3.7), Inches(5.5), Inches(1.5),
        f"{eur(v['s_dph'])} s DPH\n{v['hodiny']:.0f} hodín práce" + (f"\nzľava {d.get('zlava_pct', 0):g} %" if v["zlava"] else ""), 18)
    cd = CategoryChartData(); cd.categories = [p["nazov"] for p in v["polozky"]]; cd.add_series("Cena", [p["spolu"] for p in v["polozky"]])
    gr = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(6.6), Inches(1.6), Inches(6.2), Inches(5), cd).chart
    gr.has_legend = True; gr.legend.position = XL_LEGEND_POSITION.RIGHT; gr.legend.include_in_layout = False; gr.legend.font.size = PPt(11)
    odtiene = [pri, akc, tma, svetlejsia(pri, 0.45), svetlejsia(akc, 0.4), svetlejsia(tma, 0.45), svetlejsia(pri, 0.7), svetlejsia(akc, 0.7)]
    for i, bod in enumerate(gr.plots[0].series[0].points):
        bod.format.fill.solid(); bod.format.fill.fore_color.rgb = PRGB(*hexrgb(odtiene[i % len(odtiene)]))
    # 12 návratnosť
    if nv["mesiace"]:
        s = snimka("Návratnosť")
        for i, (hodn, popis) in enumerate([(eur(nv["mesacne"]), "úspora mesačne"), (eur(nv["rocne"]), "úspora za rok"),
                                           (f"{cislo_sk(nv['mesiace'])} mes.", "a investícia sa vráti")]):
            y = Inches(1.8 + i * 1.5)
            txt(s, Inches(0.8), y, Inches(4.3), Inches(0.8), hodn, 40, True, P if i < 2 else A)
            txt(s, Inches(0.8), y + Inches(0.75), Inches(4.3), Inches(0.5), popis, 15, False, SIVA)
        txt(s, Inches(0.8), Inches(6.1), Inches(4.5), Inches(0.6), f"pri úspore {nv['hodiny']:g} h týždenne a {eur(nv['hodnota'])} za hodinu", 12, False, SIVA)
        mesiacov = max(12, int(nv["mesiace"] * 2 + 0.999))
        cd = CategoryChartData(); cd.categories = [str(m) for m in range(mesiacov + 1)]
        cd.add_series("Investícia", [v["bez_dph"]] * (mesiacov + 1))
        cd.add_series("Úspora spolu", [round(nv["mesacne"] * m) for m in range(mesiacov + 1)])
        gr = s.shapes.add_chart(XL_CHART_TYPE.LINE, Inches(5.3), Inches(1.6), Inches(7.6), Inches(5.0), cd).chart
        gr.has_legend = True; gr.legend.position = XL_LEGEND_POSITION.BOTTOM; gr.legend.include_in_layout = False; gr.legend.font.size = PPt(12)
        gr.value_axis.has_major_gridlines = True; gr.value_axis.tick_labels.font.size = PPt(11); gr.value_axis.tick_labels.number_format = '#,##0 "€"'
        gr.value_axis.tick_labels.number_format_is_linked = False
        gr.category_axis.tick_labels.font.size = PPt(11); gr.category_axis.has_title = True
        gr.category_axis.axis_title.text_frame.text = "mesiac"
        for ser, farba, hr in zip(gr.plots[0].series, (tma, pri), (2.25, 4)):
            ser.format.line.color.rgb = PRGB(*hexrgb(farba)); ser.format.line.width = PPt(hr); ser.smooth = False
            ser.marker.style = None
        from pptx.enum.dml import MSO_LINE
        gr.plots[0].series[0].format.line.dash_style = MSO_LINE.DASH
    # 13 riziká
    s = snimka("Riziká a ako ich riešime")
    rizika = d.get("rizika") or [
        {"riziko": "Tím si nové riešenie neosvojí", "opatrenie": "Zaučenie po každej fáze a mesiac podpory po spustení"},
        {"riziko": "Výpadok napojenej služby", "opatrenie": "Záložný ručný postup a upozornenie zodpovednej osobe"},
        {"riziko": "Zmena požiadaviek počas práce", "opatrenie": "Zmeny oceníme vopred podľa sadzby v kalkulácii"}]
    for i, r in enumerate(rizika[:4]):
        y = Inches(1.9 + i * 1.15)
        obdlznik(s, Inches(0.8), y, Inches(4.6), Inches(0.95), L, MSO_SHAPE.ROUNDED_RECTANGLE)
        txt(s, Inches(1.0), y, Inches(4.3), Inches(0.95), r["riziko"], 16, True, T, anchor=MSO_ANCHOR.MIDDLE)
        sip = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(5.55), y + Inches(0.3), Inches(0.5), Inches(0.35)); sip.fill.solid(); sip.fill.fore_color.rgb = A; sip.line.fill.background()
        txt(s, Inches(6.3), y, Inches(6.4), Inches(0.95), r["opatrenie"], 16, False, TMSIVA, anchor=MSO_ANCHOR.MIDDLE)
    # 14 od vás
    s = snimka("Čo potrebujeme od vás")
    zoznam(s, (d.get("od_vas") or ["Kontaktnú osobu, ktorá rozhoduje o procese.", "Prístupy k nástrojom, ktoré dnes používate.",
                                  "Hodinu času týždenne na kontrolu výsledkov."])[:4], 1.9, 1.3, 22)
    # 15 prečo my
    s = snimka("Prečo práve my")
    zoznam(s, (d.get("preco_my") or ["Riešenie na mieru vašej firmy, nie krabicový produkt.", "Výsledok vidíte po každom kroku.",
                                    "Po odovzdaní zaučíme váš tím."])[:4], 1.9, 1.3, 22)
    # 16 ďalší krok
    s = prs.slides.add_slide(prazdny); obdlznik(s, 0, 0, W, H, T)
    txt(s, Inches(0.8), Inches(1.6), Inches(11.5), Inches(1), "Ďalší krok", 40, True, A)
    txt(s, Inches(0.8), Inches(2.8), Inches(11.5), Inches(2.5),
        "1. Krátky úvodný hovor\n2. Potvrdenie rozsahu a podpis ponuky\n3. Štart prvej fázy", 26, False, BIELA)
    podpis(s, BIELA)
    prs.save(cesta)


# ---------------------------------------------------------------- záznam zmien

def porovnaj(stare, nove, vs, vn, mena):
    zmeny = []
    def pridaj(co, a, b, kde):
        if a != b:
            zmeny.append({"co": co, "povodne": a, "teraz": b, "kde": kde})
    pridaj("Hodinová sadzba", eur(vs["sadzba"], 2), eur(vn["sadzba"], 2), [mena["xlsx"] + " (Vstupy)", mena["docx"] + " (Cena)", mena["pptx"] + f" (snímky {SNIMKY['cena']} a {SNIMKY['navratnost']})"])
    pridaj("Zľava", f"{stare.get('zlava_pct', 0):g} %", f"{nove.get('zlava_pct', 0):g} %", [mena["docx"] + " (Cena)", mena["pptx"] + f" (snímky {SNIMKY['cena']} a {SNIMKY['navratnost']})"])
    for ps, pn in zip(vs["polozky"], vn["polozky"]):
        pridaj(f"Hodiny: {pn['nazov']}", f"{ps['hodiny']:.0f} h", f"{pn['hodiny']:.0f} h",
               [mena["docx"] + " (Rozsah, Cena)", mena["pptx"] + f" (snímky {SNIMKY['rozsah']} a {SNIMKY['cena']})"])
    for hs, hn in zip(stare["harmonogram"], nove["harmonogram"]):
        pridaj(f"Harmonogram: {hn['faza']}", f"od {hs['zaciatok_tyzden']}. týž., {hs['trvanie_tyzdne']} týž.",
               f"od {hn['zaciatok_tyzden']}. týž., {hn['trvanie_tyzdne']} týž.", [mena["docx"] + " (Harmonogram)", mena["pptx"] + f" (snímka {SNIMKY['harmonogram']})"])
    ns, nn = stare.get("navratnost") or {}, nove.get("navratnost") or {}
    pridaj("Ušetrené hodiny týždenne", f"{ns.get('usetrene_hodiny_tyzden', 0):g} h", f"{nn.get('usetrene_hodiny_tyzden', 0):g} h",
           [mena["docx"] + " (Zhrnutie, Návratnosť)", mena["pptx"] + f" (snímky {SNIMKY['cena']} a {SNIMKY['navratnost']})"])
    pridaj("Hodnota hodiny vo firme", eur(float(ns.get("hodnota_hodiny", 0))), eur(float(nn.get("hodnota_hodiny", 0))),
           [mena["docx"] + " (Zhrnutie, Návratnosť)", mena["pptx"] + f" (snímky {SNIMKY['cena']} a {SNIMKY['navratnost']})"])
    pridaj("Cena bez DPH", eur(vs["bez_dph"], 2), eur(vn["bez_dph"], 2), [mena["docx"] + " (titulná strana, Cena)", mena["pptx"] + f" (snímky {SNIMKY['cena']} a {SNIMKY['navratnost']})"])
    pridaj("Cena s DPH", eur(vs["s_dph"], 2), eur(vn["s_dph"], 2), [mena["docx"] + " (Cena)", mena["pptx"] + f" (snímky {SNIMKY['cena']} a {SNIMKY['navratnost']})"])
    return zmeny

# ---------------------------------------------------------------- príkazy

def vytvor(data_cesta, priecinok):
    d = json.load(open(data_cesta, encoding="utf-8"))
    v = vypocet(d); mena = nazvy_suborov(d["firma"]["nazov"])
    vyrob_xlsx(d, v, os.path.join(priecinok, mena["xlsx"]))
    vyrob_docx(d, v, os.path.join(priecinok, mena["docx"]))
    vyrob_pptx(d, v, os.path.join(priecinok, mena["pptx"]))
    stav = os.path.join(priecinok, STAV_SUBOR)
    vsetky = json.load(open(stav, encoding="utf-8")) if os.path.exists(stav) else {}
    vsetky[d["firma"]["nazov"]] = d
    json.dump(vsetky, open(stav, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps({"vytvorene": list(mena.values()), "cena_bez_dph": v["bez_dph"], "cena_s_dph": v["s_dph"],
                      "hodiny": v["hodiny"], "tyzdne": v["tyzdne"]}, ensure_ascii=False, indent=1))

def prepocitaj(priecinok, firma=None):
    stav = os.path.join(priecinok, STAV_SUBOR)
    vsetky = json.load(open(stav, encoding="utf-8"))
    ciele = [firma] if firma else list(vsetky)
    vysledok = []
    for meno in ciele:
        d = vsetky[meno]; mena = nazvy_suborov(meno)
        n = precitaj_xlsx(os.path.join(priecinok, mena["xlsx"]), d)
        vs, vn = vypocet(d), vypocet(n)
        zmeny = porovnaj(d, n, vs, vn, mena)
        if zmeny:
            vyrob_docx(n, vn, os.path.join(priecinok, mena["docx"]))
            vyrob_pptx(n, vn, os.path.join(priecinok, mena["pptx"]))
            vsetky[meno] = n
        vysledok.append({"firma": meno, "zmeny": zmeny, "cas": dt.datetime.now().isoformat(timespec="seconds")})
    json.dump(vsetky, open(stav, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    json.dump(vysledok, open(os.path.join(priecinok, ZAZNAM_SUBOR), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps(vysledok, ensure_ascii=False, indent=1))

if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="pouzivAI DEMO #1 – cenová ponuka (verzia %s)" % VERZIA)
    sub = ap.add_subparsers(dest="prikaz", required=True)
    a = sub.add_parser("vytvor"); a.add_argument("data"); a.add_argument("--priecinok", default=".")
    b = sub.add_parser("prepocitaj"); b.add_argument("--priecinok", default="."); b.add_argument("--firma")
    arg = ap.parse_args()
    if arg.prikaz == "vytvor":
        vytvor(arg.data, arg.priecinok)
    else:
        prepocitaj(arg.priecinok, arg.firma)
