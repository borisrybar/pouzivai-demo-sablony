"""Téma dokumentu: z farieb firmy odvodí 7 farieb témy a zapíše ich (aj písma) do .pptx, .docx alebo .xlsx."""
import colorsys, re, zipfile, shutil, os

PISMO = "Arial"  # bežne dostupné písmo (Boris 28. 11.)

def _hex(h): h = h.lstrip("#"); return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
def _out(rgb): return "".join(f"{max(0, min(255, round(c * 255))):02X}" for c in rgb)

def _lum(rgb):
    f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = map(f, rgb); return 0.2126 * r + 0.7152 * g + 0.0722 * b

def kontrast(a, b):
    la, lb = sorted((_lum(a), _lum(b)), reverse=True); return (la + 0.05) / (lb + 0.05)

def farby_temy(paleta):
    """paleta: primarna (povinná), akcent, tmava (voliteľné). Vráti sloty témy."""
    pri = _hex(paleta.get("primarna", "#1D5C8C"))
    h, l, s = colorsys.rgb_to_hls(*pri)
    # biele písmo na hlavnej farbe musí byť čitateľné (aspoň 3:1 pre veľké písmo)
    while kontrast(colorsys.hls_to_rgb(h, l, s), (1, 1, 1)) < 3.0 and l > 0.15:
        l -= 0.03
    a1 = colorsys.hls_to_rgb(h, l, s)
    # druhá farba prechodu: susedný odtieň, svetlejšia (ako lime -> zelená v predlohe)
    h2 = (h + (0.07 if paleta.get("smer_prechodu", 1) > 0 else -0.07)) % 1
    a2 = colorsys.hls_to_rgb(h2, min(0.62, l + 0.14), min(1, s * 1.05))
    a3 = _hex(paleta["akcent"]) if paleta.get("akcent") else colorsys.hls_to_rgb((h + 0.5) % 1, 0.55, 0.8)
    dk1 = _hex(paleta["tmava"]) if paleta.get("tmava") else colorsys.hls_to_rgb(h, 0.13, min(0.5, s))
    dk2 = colorsys.hls_to_rgb(h, 0.38, 0.08)
    lt2 = colorsys.hls_to_rgb(h, 0.955, 0.18)
    return {"dk1": _out(dk1), "lt1": "FFFFFF", "dk2": _out(dk2), "lt2": _out(lt2),
            "accent1": _out(a1), "accent2": _out(a2), "accent3": _out(a3),
            "accent4": _out(colorsys.hls_to_rgb(h, min(0.8, l + 0.3), s)), "accent5": _out(dk1), "accent6": _out(a3)}

def zapis_temu(cesta, sloty, pismo=PISMO):
    """Prepíše theme1.xml v súbore Office na mieste (farby + písma nadpisov a textu)."""
    tmp = cesta + ".tmp"
    with zipfile.ZipFile(cesta) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            if re.search(r"(^|/)theme/theme\d+\.xml$", it.filename):
                x = data.decode("utf-8")
                for slot, hexf in sloty.items():
                    x = re.sub(rf"(<a:{slot}>)(.*?)(</a:{slot}>)", rf'\1<a:srgbClr val="{hexf}"/>\3', x, flags=re.S)
                x = re.sub(r'(<a:majorFont>\s*<a:latin typeface=")[^"]*', rf"\g<1>{pismo}", x)
                x = re.sub(r'(<a:minorFont>\s*<a:latin typeface=")[^"]*', rf"\g<1>{pismo}", x)
                data = x.encode("utf-8")
            zo.writestr(it, data)
    shutil.move(tmp, cesta)
