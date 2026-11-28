# DEMO #1: šablóna cenovej ponuky v kóde

Jeden skript `napln.py` vyrobí z údajov o firme tri prepojené súbory v značke firmy (paleta v data.json) s podpisom „vytvorené s používAI.sk“:
Kalkulácia (Excel, zdroj pravdy čísel), Ponuka (Word) a Prezentácia (PowerPoint, 16 snímok vrátane návratnosti).

    pip install python-docx openpyxl python-pptx
    python3 napln.py vytvor data.json
    python3 napln.py prepocitaj        # po zmene žltých buniek v Exceli

`prepocitaj` prečíta vstupy z Excelu, nanovo vyrobí Word a PowerPoint a zapíše `zaznam-zmien.json`
(čo sa zmenilo, pôvodne, teraz, v ktorom súbore a kde). Vzor údajov a výstupov: `vzor/` (vymyslená firma).
Tvar údajov: `vzor/data.json`. Claude ho vyplní z verejných zdrojov a z rozhovoru.
