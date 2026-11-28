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

def paleta(d):
    p = d.get("paleta") or {}
    return p.get("primarna", "#1D4E89"), p.get("akcent", "#F2A541"), p.get("tmava", "#16222E")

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
              ("Hodinová sadzba (€)", v["sadzba"]), ("Zľava (%)", float(d.get("zlava_pct", 0))), ("DPH (%)", float(d.get("dph_pct", 23)))]
    for i, (k, hod) in enumerate(riadky, start=4):
        ws.cell(i, 1, k).font = Font(name=FONT, color="44505A")
        c = ws.cell(i, 2, hod); c.font = Font(name=FONT, bold=True); c.border = ram
        if k in ("Hodinová sadzba (€)", "Zľava (%)", "DPH (%)", "Platnosť ponuky (dni)"):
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
                wp.cell(r, j).fill = PatternFill("solid", fgColor=A); wp.cell(r, j).font = Font(name=FONT, bold=True, size=12)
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
    bar = BarChart(); bar.type = "bar"; bar.style = 10; bar.title = "Cena podľa položiek"; bar.legend = None
    bar.add_data(Reference(wp, min_col=6, min_row=4, max_row=rk - 1), titles_from_data=True)
    bar.set_categories(Reference(wp, min_col=2, min_row=5, max_row=rk - 1))
    bar.series[0].graphicalProperties.solidFill = P
    bar.height, bar.width = 8, 16
    wsu.add_chart(bar, "A8")
    pie = PieChart(); pie.title = "Podiel hodín"
    pie.add_data(Reference(wp, min_col=4, min_row=4, max_row=rk - 1), titles_from_data=True)
    pie.set_categories(Reference(wp, min_col=2, min_row=5, max_row=rk - 1))
    pie.height, pie.width = 8, 13
    from openpyxl.chart.series import DataPoint
    odt = [pri, akc, tma, svetlejsia(pri, 0.45), svetlejsia(akc, 0.45), svetlejsia(tma, 0.5), svetlejsia(pri, 0.7), svetlejsia(akc, 0.7)]
    for i in range(len(v["polozky"])):
        bod = DataPoint(idx=i); bod.graphicalProperties.solidFill = odt[i % len(odt)].lstrip("#"); pie.series[0].dPt.append(bod)
    wsu.add_chart(pie, "J8")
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

def vyrob_docx(d, v, cesta):
    pri, akc, tma = paleta(d)
    doc = Document()
    st = doc.styles["Normal"]; st.font.name = FONT; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    for s in doc.sections:
        s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Cm(2.2), Cm(2), Cm(2.3), Cm(2.3)
    f = d["firma"]; sl = d["sluzba"]
    datum = dt.date.fromisoformat(d.get("datum", dt.date.today().isoformat()))
    platnost = datum + dt.timedelta(days=int(d.get("platnost_dni", 14)))

    # titulná strana: farebný blok
    t = doc.add_table(rows=1, cols=1); bez_ramu(t); c = t.cell(0, 0); tien(c, pri); okraje_bunky(c, 1.0)
    p = c.paragraphs[0]; text(p, "CENOVÁ PONUKA", 12, True, "#FFFFFF")
    p = c.add_paragraph(); p.paragraph_format.space_before = Pt(18); text(p, f["nazov"], 34, True, "#FFFFFF")
    p = c.add_paragraph(); text(p, sl["nazov"], 18, False, akc)
    p = c.add_paragraph(); p.paragraph_format.space_before = Pt(36)
    text(p, f"{datum_sk(datum)} · platnosť do {datum_sk(platnost)}", 11, False, "#FFFFFF")
    p = c.add_paragraph(); p.paragraph_format.space_after = Pt(30); text(p, PATA, 9, False, svetlejsia(pri, 0.6))
    c.paragraphs[0].paragraph_format.space_before = Pt(30)
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(26)
    text(p, "Cena bez DPH  ", 12, False, "#6B7680"); text(p, eur(v["bez_dph"]), 26, True, pri)
    p = doc.add_paragraph(); text(p, f"{eur(v['s_dph'])} s DPH · {v['hodiny']:.0f} hodín práce · {v['tyzdne']} týždňov", 11, False, "#44505A")
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(24); text(p, "Obsah", 14, True, pri)
    for i, k in enumerate(["Čo sme o vás zistili", "Návrh riešenia", "Rozsah a výstupy", "Harmonogram", "Cena", "Prečo práve my", "Podmienky", "Ďalší postup a podpisy"], 1):
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(2); text(p, f"{i}   {k}", 11, False, "#2B333B")
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def nadpis(n, t):
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(14); p.paragraph_format.space_after = Pt(6)
        text(p, f"{n}  ", 20, True, akc); text(p, t, 20, True, pri)

    def odsek(t):
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(6); p.paragraph_format.line_spacing = 1.2; text(p, t, 11)

    def odrazky(zoz):
        for z in zoz:
            p = doc.add_paragraph(style="List Bullet"); p.paragraph_format.space_after = Pt(3); text(p, z, 11)

    def tabulka(hlavicka, riadky, sirky, sucet=None):
        tb = doc.add_table(rows=1, cols=len(hlavicka)); tb.alignment = WD_TABLE_ALIGNMENT.CENTER; tb.style = "Table Grid"
        for j, h in enumerate(hlavicka):
            c = tb.rows[0].cells[j]; tien(c, pri); c.paragraphs[0].text = ""; text(c.paragraphs[0], h, 10, True, "#FFFFFF")
        for i, rw in enumerate(riadky):
            cells = tb.add_row().cells
            for j, val in enumerate(rw):
                cells[j].paragraphs[0].text = ""; text(cells[j].paragraphs[0], str(val), 10, j == 1 and len(hlavicka) > 3)
                if i % 2 == 1:
                    tien(cells[j], svetlejsia(pri, 0.9))
        if sucet:
            cells = tb.add_row().cells
            for j, val in enumerate(sucet):
                tien(cells[j], akc); cells[j].paragraphs[0].text = ""; text(cells[j].paragraphs[0], str(val), 10, True, tma)
        tb.autofit = False
        for j, w in enumerate(sirky):
            tb.columns[j].width = Cm(w)
        for rw in tb.rows:
            for j, w in enumerate(sirky):
                rw.cells[j].width = Cm(w)
        doc.add_paragraph()
        return tb

    nadpis(1, "Čo sme o vás zistili")
    odsek(f["popis"])
    if f.get("citaty"):
        t = doc.add_table(rows=1, cols=1); bez_ramu(t); c = t.cell(0, 0); tien(c, svetlejsia(pri, 0.9)); okraje_bunky(c, 0.4)
        c.paragraphs[0].text = ""; text(c.paragraphs[0], "Z vášho webu", 9, True, pri)
        for q in f["citaty"][:3]:
            p = c.add_paragraph(); text(p, f"„{q}“", 11, False, "#2B333B", italic=True)
        doc.add_paragraph()
    if d.get("obrat"):
        o = d["obrat"]
        odsek(f"Podľa verejného {o.get('zdroj', 'registra')} dosiahla spoločnosť v roku {o.get('rok', '')} ročný obrat {eur(float(o['suma']))}. "
              f"Rozsah ponuky sme prispôsobili veľkosti firmy.")
    nadpis(2, "Návrh riešenia")
    odsek(sl.get("preco", ""))
    if sl.get("ciele"):
        p = doc.add_paragraph(); text(p, "Ciele spolupráce", 12, True, tma); odrazky(sl["ciele"])
    if sl.get("prinosy"):
        t = doc.add_table(rows=1, cols=len(sl["prinosy"][:3])); bez_ramu(t)
        for j, pr in enumerate(sl["prinosy"][:3]):
            c = t.cell(0, j); tien(c, svetlejsia(pri, 0.88)); okraje_bunky(c, 0.35)
            c.paragraphs[0].text = ""; text(c.paragraphs[0], pr["cislo"], 22, True, pri)
            text(c.add_paragraph(), pr["text"], 10, False, "#2B333B")
        doc.add_paragraph()
    nadpis(3, "Rozsah a výstupy")
    tabulka(["#", "Položka", "Popis", "Hodiny"],
            [[i + 1, p["nazov"], p.get("popis", ""), f"{p['hodiny']:.0f}"] for i, p in enumerate(v["polozky"])],
            [1, 4.5, 9, 2], ["", "Spolu", "", f"{v['hodiny']:.0f}"])
    nadpis(4, "Harmonogram")
    tabulka(["Fáza", "Týždeň", "Trvanie"],
            [[h["faza"], f"od {h['zaciatok_tyzden']}. týždňa", f"{h['trvanie_tyzdne']} týž."] for h in d["harmonogram"]],
            [9, 4, 3.5])
    nadpis(5, "Cena")
    rows = [[p["nazov"], f"{p['hodiny']:.0f} h × {eur(v['sadzba'])}", eur(p["spolu"], 2)] for p in v["polozky"]]
    rows.append(["Medzisúčet", "", eur(v["medzisucet"], 2)])
    if v["zlava"]:
        rows.append([f"Zľava {d.get('zlava_pct', 0):g} %", "", "− " + eur(v["zlava"], 2)])
    rows.append(["Cena bez DPH", "", eur(v["bez_dph"], 2)])
    rows.append([f"DPH {d.get('dph_pct', 23):g} %", "", eur(v["dph"], 2)])
    tabulka(["Položka", "Výpočet", "Suma"], rows, [8, 5, 3.5], ["Cena s DPH", "", eur(v["s_dph"], 2)])
    p = doc.add_paragraph(); text(p, "Všetky sumy pochádzajú zo súboru Kalkulácia (zdroj pravdy čísel).", 9, False, "#6B7680", italic=True)
    nadpis(6, "Prečo práve my")
    odrazky(d.get("preco_my") or ["Riešenie stavané na mieru vašej firmy, nie krabicový produkt.",
                                   "Pracujeme po etapách, výsledok vidíte po každom kroku.",
                                   "Po odovzdaní vás zaučíme, aby ste riešenie vedeli používať sami."])
    nadpis(7, "Podmienky")
    odrazky([f"Ponuka platí do {datum_sk(platnost)}.",
             "Platba 50 % pri podpise, 50 % pri odovzdaní, splatnosť faktúr 14 dní.",
             "Zmeny rozsahu oceníme podľa hodinovej sadzby uvedenej v kalkulácii.",
             "Obe strany zachovajú dôvernosť poskytnutých informácií."])
    nadpis(8, "Ďalší postup a podpisy")
    odrazky(["Krátky úvodný hovor a potvrdenie rozsahu.", "Podpis ponuky a štart prvej fázy.", "Priebežné odovzdávanie podľa harmonogramu."])
    t = doc.add_table(rows=2, cols=2); bez_ramu(t)
    for j, k in enumerate(["Za objednávateľa", "Za dodávateľa"]):
        t.cell(0, j).paragraphs[0].text = ""; p = t.cell(0, j).paragraphs[0]; p.paragraph_format.space_before = Pt(40)
        text(p, "_______________________", 11, False, "#6B7680")
        text(t.cell(1, j).paragraphs[0], k + (f"\n{f['nazov']}" if j == 0 else "\nUkážkový dodávateľ"), 10, False, "#44505A")
    # päta
    for s in doc.sections:
        p = s.footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        text(p, PATA + " · strana ", 8, False, "#8A949C"); cislo_strany(p)
    doc.save(cesta)

# ---------------------------------------------------------------- PowerPoint

def vyrob_pptx(d, v, cesta):
    pri, akc, tma = paleta(d)
    P, A, T = (PRGB(*hexrgb(x)) for x in (pri, akc, tma))
    BIELA, SIVA, TMSIVA = PRGB(255, 255, 255), PRGB(0x6B, 0x76, 0x80), PRGB(0x2B, 0x33, 0x3B)
    prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    W, H = prs.slide_width, prs.slide_height
    prazdny = prs.slide_layouts[6]
    f = d["firma"]; sl = d["sluzba"]

    def obdlznik(s, x, y, w, h, farba, tvar=MSO_SHAPE.RECTANGLE):
        sh = s.shapes.add_shape(tvar, x, y, w, h); sh.fill.solid(); sh.fill.fore_color.rgb = farba; sh.line.fill.background(); sh.shadow.inherit = False
        return sh

    def txt(s, x, y, w, h, t, size=18, bold=False, farba=TMSIVA, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
        tb = s.shapes.add_textbox(x, y, w, h); tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
        for i, riadok in enumerate(t.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = align
            r = p.add_run(); r.text = riadok; r.font.size = PPt(size); r.font.bold = bold; r.font.color.rgb = farba; r.font.name = FONT
        return tb

    def snimka(nadpis_t, cislo):
        s = prs.slides.add_slide(prazdny)
        obdlznik(s, 0, 0, Inches(0.35), H, P)
        txt(s, Inches(0.8), Inches(0.45), Inches(10.5), Inches(0.9), nadpis_t, 32, True, P)
        obdlznik(s, Inches(0.8), Inches(1.32), Inches(1.2), Inches(0.08), A)
        txt(s, Inches(0.8), H - Inches(0.55), Inches(9), Inches(0.4), PATA, 10, False, SIVA)
        txt(s, W - Inches(1.3), H - Inches(0.55), Inches(0.8), Inches(0.4), str(cislo), 10, False, SIVA, PP_ALIGN.RIGHT)
        return s

    # 1 titul
    s = prs.slides.add_slide(prazdny); obdlznik(s, 0, 0, W, H, P)
    obdlznik(s, Inches(0.8), Inches(2.2), Inches(1.6), Inches(0.1), A)
    txt(s, Inches(0.8), Inches(1.5), Inches(11), Inches(0.6), "PONUKA PRE", 16, True, BIELA)
    txt(s, Inches(0.8), Inches(2.5), Inches(11.5), Inches(1.6), f["nazov"], 54, True, BIELA)
    txt(s, Inches(0.8), Inches(4.1), Inches(11.5), Inches(1), sl["nazov"], 28, False, A)
    txt(s, Inches(0.8), H - Inches(1.1), Inches(11), Inches(0.5), PATA, 12, False, BIELA)
    # 2 kto ste
    s = snimka("Čo robíte", 2)
    txt(s, Inches(0.8), Inches(1.8), Inches(6.8), Inches(4.5), f["popis"], 18)
    obdlznik(s, Inches(8.1), Inches(1.8), Inches(4.5), Inches(4.4), PRGB(*hexrgb(svetlejsia(pri, 0.88))), MSO_SHAPE.ROUNDED_RECTANGLE)
    txt(s, Inches(8.4), Inches(2.0), Inches(3.9), Inches(0.5), "Z vášho webu", 14, True, P)
    txt(s, Inches(8.4), Inches(2.6), Inches(3.9), Inches(3.4), "\n\n".join(f"„{q}“" for q in (f.get("citaty") or [])[:3]), 16, False, TMSIVA)
    # 3 výzva
    s = snimka("Výzva", 3)
    vyzvy = sl.get("vyzvy") or ["Rutinná práca berie čas, ktorý chýba na zákazníkov.", "Informácie sú rozhádzané v e-mailoch a tabuľkách.", "Rast firmy naráža na kapacitu ľudí."]
    for i, vz in enumerate(vyzvy[:3]):
        y = Inches(1.9 + i * 1.45)
        obdlznik(s, Inches(0.8), y, Inches(0.9), Inches(0.9), A, MSO_SHAPE.OVAL)
        txt(s, Inches(0.8), y, Inches(0.9), Inches(0.9), str(i + 1), 24, True, T, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        txt(s, Inches(2.0), y + Inches(0.12), Inches(10.5), Inches(1), vz, 22)
    # 4 riešenie
    s = snimka("Riešenie: " + sl["nazov"], 4)
    txt(s, Inches(0.8), Inches(1.8), Inches(11.5), Inches(1.6), sl.get("preco", ""), 18)
    for i, c in enumerate((sl.get("ciele") or [])[:3]):
        x = Inches(0.8 + i * 4.05)
        obdlznik(s, x, Inches(3.7), Inches(3.8), Inches(2.4), PRGB(*hexrgb(svetlejsia(pri, 0.88))), MSO_SHAPE.ROUNDED_RECTANGLE)
        txt(s, x + Inches(0.25), Inches(3.9), Inches(3.3), Inches(2), c, 18, True, P)
    # 5 prínosy
    s = snimka("Čo vám to prinesie", 5)
    for i, pr in enumerate((sl.get("prinosy") or [])[:3]):
        x = Inches(0.8 + i * 4.05)
        obdlznik(s, x, Inches(1.9), Inches(3.8), Inches(4.2), P, MSO_SHAPE.ROUNDED_RECTANGLE)
        txt(s, x, Inches(2.4), Inches(3.8), Inches(1.4), pr["cislo"], 54, True, A, PP_ALIGN.CENTER)
        txt(s, x + Inches(0.3), Inches(4.0), Inches(3.2), Inches(1.8), pr["text"], 18, False, BIELA, PP_ALIGN.CENTER)
    # 6 rozsah
    s = snimka("Rozsah", 6)
    rows = len(v["polozky"]) + 1
    tbl = s.shapes.add_table(rows, 3, Inches(0.8), Inches(1.8), Inches(11.7), Inches(0.5 * rows)).table
    for j, (h, w) in enumerate(zip(["Položka", "Čo dostanete", "Hodiny"], (3.6, 6.8, 1.3))):
        tbl.columns[j].width = Inches(w); c = tbl.cell(0, j); c.text = h; c.fill.solid(); c.fill.fore_color.rgb = P
        c.text_frame.paragraphs[0].runs[0].font.color.rgb = BIELA; c.text_frame.paragraphs[0].runs[0].font.bold = True; c.text_frame.paragraphs[0].runs[0].font.size = PPt(14)
    for i, p in enumerate(v["polozky"], start=1):
        for j, val in enumerate([p["nazov"], p.get("popis", ""), f"{p['hodiny']:.0f}"]):
            c = tbl.cell(i, j); c.text = val; c.fill.solid()
            c.fill.fore_color.rgb = PRGB(*hexrgb(svetlejsia(pri, 0.9))) if i % 2 == 0 else BIELA
            for r in c.text_frame.paragraphs[0].runs:
                r.font.size = PPt(12); r.font.color.rgb = TMSIVA; r.font.bold = (j == 0)
    # 7 harmonogram
    s = snimka("Harmonogram", 7)
    tyz = max(v["tyzdne"], 1); x0, sirka = Inches(4.3), Inches(8.2); krok = sirka / tyz
    for t in range(tyz):
        txt(s, int(x0 + krok * t), Inches(1.75), int(krok), Inches(0.4), f"T{t + 1}", 12, True, SIVA, PP_ALIGN.CENTER)
    for i, h in enumerate(d["harmonogram"]):
        y = Inches(2.3 + i * 0.85)
        txt(s, Inches(0.8), y, Inches(3.4), Inches(0.6), h["faza"], 16, True, TMSIVA, anchor=MSO_ANCHOR.MIDDLE)
        obdlznik(s, int(x0 + krok * (int(h["zaciatok_tyzden"]) - 1)), y + Inches(0.08), int(krok * int(h["trvanie_tyzdne"])), Inches(0.45),
                 P if i % 2 == 0 else A, MSO_SHAPE.ROUNDED_RECTANGLE)
    # 8 cena
    s = snimka("Investícia", 8)
    txt(s, Inches(0.8), Inches(1.8), Inches(5), Inches(0.5), "Cena bez DPH", 18, False, SIVA)
    txt(s, Inches(0.8), Inches(2.3), Inches(5.5), Inches(1.3), eur(v["bez_dph"]), 60, True, P)
    txt(s, Inches(0.8), Inches(3.7), Inches(5.5), Inches(1.5),
        f"{eur(v['s_dph'])} s DPH\n{v['hodiny']:.0f} hodín · {eur(v['sadzba'])} za hodinu" + (f"\nzľava {d.get('zlava_pct', 0):g} %" if v["zlava"] else ""), 18)
    cd = CategoryChartData(); cd.categories = [p["nazov"] for p in v["polozky"]]; cd.add_series("Cena", [p["spolu"] for p in v["polozky"]])
    gr = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(6.6), Inches(1.6), Inches(6.2), Inches(5), cd).chart
    gr.has_legend = True; gr.legend.position = XL_LEGEND_POSITION.RIGHT; gr.legend.include_in_layout = False; gr.legend.font.size = PPt(11)
    odtiene = [pri, akc, tma, svetlejsia(pri, 0.45), svetlejsia(akc, 0.45), svetlejsia(tma, 0.5), svetlejsia(pri, 0.7), svetlejsia(akc, 0.7)]
    for i, bod in enumerate(gr.plots[0].series[0].points):
        bod.format.fill.solid(); bod.format.fill.fore_color.rgb = PRGB(*hexrgb(odtiene[i % len(odtiene)]))
    # 9 prečo my
    s = snimka("Prečo práve my", 9)
    for i, z in enumerate((d.get("preco_my") or ["Riešenie na mieru vašej firmy.", "Výsledok po každom kroku.", "Zaučenie vášho tímu."])[:3]):
        y = Inches(1.9 + i * 1.45)
        obdlznik(s, Inches(0.8), y + Inches(0.15), Inches(0.5), Inches(0.5), P, MSO_SHAPE.OVAL)
        txt(s, Inches(1.6), y, Inches(11), Inches(1.1), z, 22)
    # 10 ďalší krok
    s = prs.slides.add_slide(prazdny); obdlznik(s, 0, 0, W, H, T)
    txt(s, Inches(0.8), Inches(1.6), Inches(11.5), Inches(1), "Ďalší krok", 40, True, A)
    txt(s, Inches(0.8), Inches(2.8), Inches(11.5), Inches(2.5),
        "1. Krátky úvodný hovor\n2. Potvrdenie rozsahu a podpis ponuky\n3. Štart prvej fázy", 26, False, BIELA)
    txt(s, Inches(0.8), H - Inches(1.1), Inches(11), Inches(0.5), PATA, 12, False, BIELA)
    prs.save(cesta)

# ---------------------------------------------------------------- záznam zmien

def porovnaj(stare, nove, vs, vn, mena):
    zmeny = []
    def pridaj(co, a, b, kde):
        if a != b:
            zmeny.append({"co": co, "povodne": a, "teraz": b, "kde": kde})
    pridaj("Hodinová sadzba", eur(vs["sadzba"], 2), eur(vn["sadzba"], 2), [mena["xlsx"] + " (Vstupy)", mena["docx"] + " (Cena)", mena["pptx"] + " (snímka 8)"])
    pridaj("Zľava", f"{stare.get('zlava_pct', 0):g} %", f"{nove.get('zlava_pct', 0):g} %", [mena["docx"] + " (Cena)", mena["pptx"] + " (snímka 8)"])
    for ps, pn in zip(vs["polozky"], vn["polozky"]):
        pridaj(f"Hodiny: {pn['nazov']}", f"{ps['hodiny']:.0f} h", f"{pn['hodiny']:.0f} h",
               [mena["docx"] + " (Rozsah, Cena)", mena["pptx"] + " (snímky 6 a 8)"])
    for hs, hn in zip(stare["harmonogram"], nove["harmonogram"]):
        pridaj(f"Harmonogram: {hn['faza']}", f"od {hs['zaciatok_tyzden']}. týž., {hs['trvanie_tyzdne']} týž.",
               f"od {hn['zaciatok_tyzden']}. týž., {hn['trvanie_tyzdne']} týž.", [mena["docx"] + " (Harmonogram)", mena["pptx"] + " (snímka 7)"])
    pridaj("Cena bez DPH", eur(vs["bez_dph"], 2), eur(vn["bez_dph"], 2), [mena["docx"] + " (titulná strana, Cena)", mena["pptx"] + " (snímka 8)"])
    pridaj("Cena s DPH", eur(vs["s_dph"], 2), eur(vn["s_dph"], 2), [mena["docx"] + " (Cena)", mena["pptx"] + " (snímka 8)"])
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
