#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GENERATEUR DE FACTURE / BON DE LIVRAISON MENSUEL  (v3 - CLI intelligent)

Lancer :   python3 facture_bdl_generator.py
Gabarits : python3 facture_bdl_generator.py --template
Test JSON: python3 facture_bdl_generator.py --test-json fichier.json
XLSX->JSON: python3 facture_bdl_generator.py --xlsx-to-json fichier.xlsx

AUCUNE dependance sauf openpyxl (pip install openpyxl).

ECRAN : a gauche le menu produits + la petite facture en cours, a droite le TOTAL
DU MOIS (toujours visible, mis a jour apres chaque saisie).

SAISIE RAPIDE (tapez, puis Entree) - plusieurs lignes possibles separees par "," :
    guedila 35                -> nom (meme avec fautes) + quantite
    1 35, 2 218               -> numero + quantite
    ifrut 36, manba 1.5 218   -> plusieurs d'un coup
Commandes :
    n  petite facture suivante      u  annuler la derniere ligne
    a  voir TOUTES les factures     v [n]  voir/modifier la facture n (basculer
    c [n] copier la facture n vers      directement: tapez un numero, p/n = prec./suiv.)
       une nouvelle                 w  sauvegarder la session
    ai <texte libre>  (BETA) lecture intelligente avec apercu + validation
    j [fichier]  importer un JSON (fichier ou colle) genere par le prompt Gemini
    t [fichier]  tester un JSON -> xlsx (detail par date + resume par date)
    x [fichier]  convertir un xlsx de test -> JSON
    h  aide                         s  terminer et generer les fichiers

BETA "ai" : utilise un modele LIBRE et LOCAL via Ollama (https://ollama.com), sans
cle ni compte :   ollama pull qwen2.5:1.5b     (licence Apache-2.0)
Si Ollama n'est pas lance, le script utilise automatiquement le lecteur hors-ligne
(correspondance floue). Dans tous les cas : apercu -> vous approuvez -> ajoute.
"""

import calendar
import datetime as dt
import difflib
import json
import os
import re
import shutil
import sys
import unicodedata
import urllib.request
from collections import OrderedDict
from itertools import zip_longest

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# =====================================================================================
# CONFIGURATION -- MODIFIABLE
# =====================================================================================
COMPANY = {
    "activite": "ALIMENTATION GENERALE",
    "nom": "AMOUR SAMIR",
    "adresse": "Cité 3550/300 Logts Bt 03 B LOCAL N°: 48 Corso - BOUMERDES",
    "rc": "RC N° 35/01-3645244 A 09",
    "mf": "MF N° 173161800047199",
    "art_imp": "Art imp N° 351900506665",
    "ville": "Boumerdes",
}
CLIENT = {
    "ligne1": "DOIT: Foyer Des Agents De Protection Civile",
    "ligne2": "Unité Principale 800 logts BOUMERDES",
}
TVA_RATE = 0.19

# Nom -> prix unitaire TTC (DA). Ajoutez / retirez / renommez librement.
PRODUCTS = OrderedDict([
    ("EAUX MINERAL GUEDILA", 220),
    ("EAUX MINERAL MANBAA 1,5L", 190),
    ("EAUX MINERAL 0,5L", 220),
    ("LIMONADE HAMOUD CANETTE (6 BT)", 290),
    ("HAMOUD BOUALEM", 820),
    ("HAMOUD BOUALEM 0.33", 382.6),
    ("IFRUIT 0,33", 520),
    ("CANDIA CHOCO", 920),
    ("JUS ROUIBA 0.20", 640),
    ("JUS DAILY 0.20", 540),
    ("JUS (24 BT)", 920),
    ("STAR ENERGIE", 1420),
    ("V. NATURE", 600),
    ("IZEM 0.33", 640),
    ("BITTER", 575),
])

# --- BETA : lecture intelligente avec un modele libre LOCAL (Ollama, sans cle) ---
AI_ENABLED = True                         # False = commande "ai" utilise seulement le mode hors-ligne
OLLAMA_URL = "http://localhost:11434"
OLLAMA_MODEL = "qwen2.5:1.5b"             # libre (Apache-2.0). Plus precis : "qwen2.5:7b"
AI_TIMEOUT = 60

OUTPUT_DIR = "output"
BASELINE = 0   # n° special : quantites chargees d'un fichier existant
UNUSUAL_FACTOR = 8      # alerte si qte > 8x la plus grande saisie precedente du produit
UNUSUAL_ABS = 500       # ou si qte >= 500

# =====================================================================================
# NOMBRES EN LETTRES (FR)
# =====================================================================================
_U = ["", "un", "deux", "trois", "quatre", "cinq", "six", "sept", "huit", "neuf", "dix",
      "onze", "douze", "treize", "quatorze", "quinze", "seize", "dix-sept", "dix-huit", "dix-neuf"]
_T = ["", "", "vingt", "trente", "quarante", "cinquante", "soixante", "soixante-dix",
      "quatre-vingt", "quatre-vingt-dix"]


def _w2(n):
    if n < 20:
        return _U[n]
    t, u = divmod(n, 10)
    if t in (7, 9):
        base = _T[t - 1]
        if t == 7 and u == 1:
            return f"{base} et onze"
        return f"{base}-{_U[10 + u]}" if u else f"{base}-dix"
    w = _T[t]
    if u == 0:
        return w + ("s" if t == 8 else "")
    if u == 1 and t != 8:
        return f"{w} et un"
    return f"{w}-{_U[u]}"


def _w3(n):
    h, r = divmod(n, 100)
    p = []
    if h:
        p.append("cent" if h == 1 else f"{_U[h]} cent" + ("s" if r == 0 else ""))
    if r:
        p.append(_w2(r))
    return " ".join(p)


def number_to_french_words(n):
    n = int(n)
    if n == 0:
        return "zéro"
    groups = []
    while n:
        n, r = divmod(n, 1000)
        groups.append(r)
    scale = ["", "mille", "million", "milliard"]
    out = []
    for i in range(len(groups) - 1, -1, -1):
        g = groups[i]
        if not g:
            continue
        if i == 0:
            out.append(_w3(g))
        elif i == 1:
            out.append("mille" if g == 1 else f"{_w3(g)} mille")
        else:
            out.append(f"un {scale[i]}" if g == 1 else f"{_w3(g)} {scale[i]}s")
    return " ".join(out)


def montant_en_lettres(total):
    d = int(total)
    c = int(round((total - d) * 100))
    if c == 100:
        d, c = d + 1, 0
    a = number_to_french_words(d)
    b = number_to_french_words(c)
    return f"{a[:1].upper() + a[1:]} Dinars Algériens et {b[:1].upper() + b[1:]} Centimes."


# =====================================================================================
# DATES / EXCEL
# =====================================================================================
def month_interval(m, y):
    return dt.date(y, m, 1), dt.date(y, m, calendar.monthrange(y, m)[1])


def fmt_date(d):
    return d.strftime("%d/%m/%Y")


def document_number(m, y):
    return f"{m:02d}/{y}"


F_B = Font(name="Calibri", size=11, bold=True)
F_N = Font(name="Calibri", size=11)
F_S = Font(name="Calibri", size=9)
F_SB = Font(name="Calibri", size=9, bold=True)
THIN, MED = Side(style="thin"), Side(style="medium")
B_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL_H = PatternFill("solid", fgColor="BDD7EE")
FILL_T = PatternFill("solid", fgColor="DDEBF7")
FILL_E = PatternFill("solid", fgColor="FFF2CC")
CEN = Alignment(horizontal="center", vertical="center")
LEF = Alignment(horizontal="left", vertical="center")
RIG = Alignment(horizontal="right", vertical="center")


def _header(ws, m, y, label, last_col, date_cell):
    s, e = month_interval(m, y)
    for r, v in ((1, COMPANY["activite"]), (2, COMPANY["nom"]), (3, COMPANY["adresse"])):
        ws.merge_cells(f"A{r}:{last_col}{r}")
        ws[f"A{r}"] = v
        ws[f"A{r}"].font, ws[f"A{r}"].alignment = F_B, CEN
    ws[date_cell] = f"{COMPANY['ville']} le : {fmt_date(e)}"
    ws[date_cell].font = F_N
    ws[date_cell].alignment = RIG
    for r, k in ((5, "rc"), (6, "mf"), (7, "art_imp")):
        ws[f"A{r}"] = COMPANY[k]
        ws[f"A{r}"].font = F_B
    ws.merge_cells("A9:B9")
    ws["A9"] = CLIENT["ligne1"]
    ws.merge_cells("A10:B10")
    ws["A10"] = CLIENT["ligne2"]
    # cadre medium autour de A9:B10 : la bordure doit etre posee sur CHAQUE cellule
    for c in ("A9", "A10"):
        ws[c].font, ws[c].alignment = F_B, LEF
    ws["A9"].border = Border(left=MED, top=MED)
    ws["B9"].border = Border(right=MED, top=MED)
    ws["A10"].border = Border(left=MED, bottom=MED)
    ws["B10"].border = Border(right=MED, bottom=MED)
    ws["B12"] = f"{fmt_date(s)}.........AU.........{fmt_date(e)}"
    ws["B12"].font = F_B
    ws["B14"] = f"{label} N°: {document_number(m, y)}"
    ws["B14"].font = F_B
    ws["B14"].border = Border(left=MED, right=MED, top=MED, bottom=MED)
    return 16


def build_facture(entries, m, y, path, template=False):
    wb = Workbook()
    ws = wb.active
    ws.title = f"Facture {m:02d}-{y}"
    for k, w in zip("ABCDE", (6.43, 34, 12.43, 21.43, 13.86)):
        ws.column_dimensions[k].width = w
    hr = _header(ws, m, y, "FACTURE", "E", "D4")
    for i, h in enumerate(["N°", "Produit", "Qté", "P.U", "Montant"]):
        c = ws.cell(row=hr, column=i + 1, value=h)
        c.font, c.alignment, c.fill, c.border = F_N, CEN, FILL_H, B_ALL
    row, n = hr + 1, 1
    for p, ttc in PRODUCTS.items():
        q = entries.get(p, 0)
        if not q and not template:
            continue
        vals = [n, p, None if template else q, ttc / (1 + TVA_RATE), f"=C{row}*D{row}"]
        for i, v in enumerate(vals):
            c = ws.cell(row=row, column=i + 1, value=v)
            c.font, c.border = F_N, B_ALL
            c.alignment = LEF if i == 1 else RIG if i == 4 else CEN
            if i >= 3:
                c.number_format = "0.00"
            if i == 2 and template:
                c.fill = FILL_E
        row, n = row + 1, n + 1
    last = max(row - 1, hr + 1)
    rht, rtv, rtt = row, row + 1, row + 2
    ws.cell(row=rht, column=3, value="TOTAL EN HT")
    ws.cell(row=rht, column=5, value=f"=SUM(E{hr + 1}:E{last})")
    ws.cell(row=rtv, column=3, value=f"TVA {int(TVA_RATE * 100)}%")
    ws.cell(row=rtv, column=5, value=f"=E{rht}*{int(TVA_RATE * 100)}/100")
    ws.cell(row=rtt, column=3, value="TOTAL EN TTC")
    ws.cell(row=rtt, column=5, value=f"=E{rtv}+E{rht}")
    for r in (rht, rtv, rtt):
        for col in (3, 4, 5):
            c = ws.cell(row=r, column=col)
            c.font, c.fill, c.border = F_N, FILL_T, B_ALL
        ws.cell(row=r, column=3).alignment = CEN
        ws.cell(row=r, column=5).alignment = RIG
        ws.cell(row=r, column=5).number_format = "0.00"
    total = 0 if template else round(sum(entries.get(p, 0) * v for p, v in PRODUCTS.items()), 2)
    ws.merge_cells(f"A{rtt + 4}:E{rtt + 4}")
    ws[f"A{rtt + 4}"] = "Arrêté le présent facture en TTC à la somme de :"
    ws[f"A{rtt + 4}"].font = F_S
    ws.merge_cells(f"A{rtt + 5}:E{rtt + 5}")
    ws[f"A{rtt + 5}"] = montant_en_lettres(total)
    ws[f"A{rtt + 5}"].font = F_SB
    ws.print_area = f"A1:E{rtt + 6}"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb.save(path)


def build_bdl(entries, m, y, path, template=False):
    """Bon de livraison : 3 colonnes (N°, Produit, Qté) comme le modele d'octobre."""
    wb = Workbook()
    ws = wb.active
    ws.title = f"Facture {m:02d}-{y}"
    for k, w in zip("ABC", (6.43, 36.29, 19.14)):
        ws.column_dimensions[k].width = w
    hr = _header(ws, m, y, "Bon de liverais", "C", "C4")
    for col, h in ((1, "N°"), (2, "Produit"), (3, "Qté")):
        c = ws.cell(row=hr, column=col, value=h)
        c.font, c.fill, c.alignment, c.border = F_N, FILL_H, CEN, B_ALL
    row, n = hr + 1, 1
    for p in PRODUCTS:
        q = entries.get(p, 0)
        if not q and not template:
            continue
        for col, v in ((1, n), (2, p), (3, None if template else q)):
            c = ws.cell(row=row, column=col, value=v)
            c.font, c.border = F_N, B_ALL
            c.alignment = LEF if col == 2 else CEN
            if col == 3 and template:
                c.fill = FILL_E
        row, n = row + 1, n + 1
    ws.print_area = f"A1:C{row + 2}"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb.save(path)


def read_quantities_from_xlsx(path):
    ws = load_workbook(path, data_only=True).active
    hr = pc = qc = None
    for r in range(1, min(ws.max_row, 25) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and v.strip().lower() == "produit":
                hr, pc = r, c
        if hr:
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=hr, column=c).value
                if isinstance(v, str) and v.strip().lower().startswith("qté"):
                    qc = c
                    break
            break
    if not hr or not qc:
        raise ValueError("colonnes 'Produit' / 'Qté' introuvables")
    names = {p.strip().lower(): p for p in PRODUCTS}
    found, unknown, r = {}, [], hr + 1
    while ws.cell(row=r, column=pc).value not in (None, ""):
        k = str(ws.cell(row=r, column=pc).value).strip().lower()
        q = ws.cell(row=r, column=qc).value or 0
        if k in names:
            found[names[k]] = found.get(names[k], 0) + q
        else:
            unknown.append(k)
        r += 1
    if unknown:
        print("[Attention] produits non reconnus (ignores) :", ", ".join(unknown))
    return found


# =====================================================================================
# SESSION  (history = source de verite : {"id","facture","product","qty"})
# =====================================================================================
def compute_totals(history):
    t = OrderedDict((p, 0) for p in PRODUCTS)
    for e in history:
        if e["product"] in t:
            t[e["product"]] += e["qty"]
    return t


def group_by_facture(history):
    g = OrderedDict()
    for e in history:
        g.setdefault(e["facture"], []).append(e)
    return OrderedDict(sorted(g.items()))


def facture_date(st, fno):
    for e in st["history"]:
        if e["facture"] == fno and e.get("date"):
            return e["date"]
    return None


def save_session(st):
    p = st["session_path"]
    os.makedirs(os.path.dirname(p) or ".", exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump({"month": st["month"], "year": st["year"], "history": st["history"],
                   "next_id": st["next_id"]}, f, ensure_ascii=False, indent=2)


def total_ttc(history):
    return sum(q * PRODUCTS[p] for p, q in compute_totals(history).items())


def nice(x):
    return int(x) if float(x) == int(x) else x


def money(x):
    return f"{x:,.2f}".replace(",", " ")


# =====================================================================================
# LECTURE FLOUE DES SAISIES (hors-ligne)
# =====================================================================================
def norm(s):
    s = unicodedata.normalize("NFKD", s.lower())
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = s.replace(",", ".")
    return re.sub(r"[^a-z0-9. ]+", " ", s).strip()


def toks(s):
    return [t for t in norm(s).split() if t]


def score_product(ref, name):
    rt, pt = toks(ref), toks(name)
    if not rt or not pt:
        return 0.0
    ts = [max(difflib.SequenceMatcher(None, r, p).ratio() for p in pt) for r in rt]
    token_score = sum(ts) / len(ts)
    cover = sum(1 for p in pt if max(difflib.SequenceMatcher(None, r, p).ratio() for r in rt) >= 0.8) / len(pt)
    s = token_score * (0.85 + 0.15 * cover)
    whole = difflib.SequenceMatcher(None, norm(ref), norm(name)).ratio()
    if norm(ref) and norm(ref) in norm(name):
        s = max(s, 0.9)
    return max(s, whole)


def candidates(ref, n=4):
    return sorted(((score_product(ref, p), p) for p in PRODUCTS), reverse=True)[:n]


def resolve(ref):
    """-> (product|None, confident, candidate_list)"""
    ref = ref.strip()
    names = list(PRODUCTS)
    if ref.isdigit():
        i = int(ref)
        return (names[i - 1], True, []) if 1 <= i <= len(names) else (None, False, [])
    c = candidates(ref)
    if not c or c[0][0] < 0.55:
        return None, False, c
    confident = c[0][0] >= 0.75 and (len(c) < 2 or c[0][0] - c[1][0] >= 0.06)
    return c[0][1], confident, c


NUM = r"\d+(?:[.,]\d+)?"


def parse_items(text):
    """'guedila 35, 1 20' -> [(ref, qty)]  (qty = dernier nombre ; sinon 'n° qte')."""
    out = []
    for chunk in re.split(r"[;\n]+|,\s+|,(?!\d)|(?<!\d),", text):
        chunk = chunk.strip()
        if not chunk:
            continue
        nums = re.findall(NUM, chunk)
        if not nums:
            continue
        if re.fullmatch(rf"{NUM}\s+{NUM}", chunk):
            ref, q = nums[0], nums[1]
        else:
            m = re.search(rf"(?:^|\s)({NUM})\s*$", chunk) or re.match(rf"^({NUM})\s+", chunk)
            if not m:
                continue
            q = m.group(1)
            ref = (chunk[:m.start(1)] + chunk[m.end(1):]).strip()
        qty = float(q.replace(",", "."))
        if qty > 0 and ref:
            out.append((ref, nice(qty)))
    return out


# =====================================================================================
# CATALOGUE : noms arabes / variantes -> noms exacts de PRODUCTS
# =====================================================================================
_AR_TRANS = str.maketrans({
    "أ": "ا", "إ": "ا", "آ": "ا", "ٱ": "ا", "ى": "ي", "ة": "ه",
    "ؤ": "و", "ئ": "ي", "ـ": "", "٫": ".",
    **{chr(0x660 + i): str(i) for i in range(10)},
    **{chr(0x6F0 + i): str(i) for i in range(10)},
})


def name_key(s):
    s = unicodedata.normalize("NFKD", str(s).lower())
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = s.translate(_AR_TRANS).replace(",", ".")
    s = re.sub(r"[^a-z0-9.\u0600-\u06FF ]+", " ", s)
    return " ".join(s.split())


_ALIAS_GROUPS = {
    "EAUX MINERAL GUEDILA": [
        "guedila", "guedila water", "water guedila", "eau guedila",
        "eau minerale guedila", "guedila 1.5", "guedila 1.5l",
        "ماء قديلة", "قديلة", "قديله", "ماء قديله", "قاديلة", "قديلا",
    ],
    "EAUX MINERAL MANBAA 1,5L": [
        "water 1.5l", "water 1.5", "eau 1.5l", "eau 1.5", "1.5l water",
        "water big", "water big 1.5l", "big water", "large water", "water large",
        "eau minerale 1.5l", "manbaa", "manbaa 1.5l", "manba 1.5", "manbaa 1.5",
        "ماء 1.5ل", "ماء 1.5", "ماء كبير", "ماء كبير 1.5", "ماء كبير 1.5ل",
        "ماء منبع", "منبع", "منبعة", "ماء", "water", "eau",
    ],
    "EAUX MINERAL 0,5L": [
        "water small", "small water", "small water 0.5l", "water 0.5l",
        "water 0.5", "0.5l water", "eau 0.5l", "eau 0.5", "eau minerale 0.5l",
        "ماء صغير", "ماء 0.5ل", "ماء 0.5", "صغير",
    ],
    "LIMONADE HAMOUD CANETTE (6 BT)": [
        "hamoud canette", "hamoud can", "hamoud cannette", "canette hamoud",
        "limonade hamoud canette", "حمود كانيطة", "حمود كانيط", "حمود كاناط",
        "حمود كانيت", "كانيطة", "كانيط", "حمود كان",
    ],
    "HAMOUD BOUALEM": [
        "hamoud", "hamoud boualem", "boualem", "حمود", "حمود بوعلام", "حامود",
        "بوعلام",
    ],
    "HAMOUD BOUALEM 0.33": [
        "hamoud 0.33", "hamoud boualem 0.33", "hamoud 33", "boualem 0.33",
        "حمود 0.33", "حمود 0.33ل", "حمود بوعلام 0.33", "حامود 0.33",
    ],
    "IFRUIT 0,33": [
        "ifruit", "ifruit 0.33", "ifruit 33", "ifrouit", "ايفروي", "إيفروي",
        "ايفروي 0.33", "ايفرويت",
    ],
    "CANDIA CHOCO": [
        "candia", "candia choco", "choco candia", "candia chocolate", "كونديا",
        "كنديا", "كونديا شوكو",
    ],
    "JUS ROUIBA 0.20": [
        "rouiba", "rouiba juice", "jus rouiba", "رويبة", "رويبه", "عصير رويبة",
    ],
    "JUS DAILY 0.20": [
        "daily", "daily juice", "jus daily", "dailly", "دايلي", "عصير دايلي",
    ],
    "JUS (24 BT)": [
        "jus", "juice", "jus 24", "24 bt", "عصير", "عصير 24", "pack jus",
    ],
    "STAR ENERGIE": [
        "star", "star energy", "star energie", "ستار", "ستار انيرجي",
        "ستار انرجي", "انرجي", "energie", "energy",
    ],
    "V. NATURE": [
        "v nature", "vnature", "vichy", "vichy nature", "فيشي", "فيشي ناتور",
        "فيشي نيتشر", "nature",
    ],
    "IZEM 0.33": [
        "izem", "izem 0.33", "izem 33", "ايزم", "إيزم", "ايزيم", "إيزيم",
    ],
    "BITTER": ["bitter", "bitter 0.33", "بيتر", "بيترة"],
}

ALIAS_TO_PRODUCT = {}
for _prod, _aliases in _ALIAS_GROUPS.items():
    if _prod in PRODUCTS:
        ALIAS_TO_PRODUCT[name_key(_prod)] = _prod
        for _alias in _aliases:
            ALIAS_TO_PRODUCT[name_key(_alias)] = _prod


def _guess_catalog(key):
    if any(w in key for w in ("كانيط", "كانيت", "كانط", "canette", "cannette")) or re.search(r"\bcan\b", key):
        return "LIMONADE HAMOUD CANETTE (6 BT)"
    if any(w in key for w in ("guedil", "qdila", "qadila", "قديل")):
        return "EAUX MINERAL GUEDILA"
    if any(w in key for w in ("ماء", "water", "eau", "mineral")):
        if any(w in key for w in ("صغير", "small", "petit", "0.5")):
            return "EAUX MINERAL 0,5L"
        return "EAUX MINERAL MANBAA 1,5L"
    if any(w in key for w in ("starr", "star", "ستار", "انرجي", "انيرجي", "energie", "energy")):
        return "STAR ENERGIE"
    if any(w in key for w in ("rouiba", "رويب")):
        return "JUS ROUIBA 0.20"
    if any(w in key for w in ("daily", "dail", "دايل")):
        return "JUS DAILY 0.20"
    if any(w in key for w in ("ifruit", "ifrou", "ايفرو")):
        return "IFRUIT 0,33"
    if any(w in key for w in ("candia", "كونديا", "كنديا")):
        return "CANDIA CHOCO"
    if any(w in key for w in ("hamoud", "حمود", "حامود", "boualem", "بوعلام")):
        if any(w in key for w in ("0.33", "0,33", "33", "٠٫٣٣")):
            return "HAMOUD BOUALEM 0.33"
        return "HAMOUD BOUALEM"
    if any(w in key for w in ("izem", "ايزم", "ايزيم")):
        return "IZEM 0.33"
    if any(w in key for w in ("bitter", "بيتر")):
        return "BITTER"
    if any(w in key for w in ("vichy", "فيشي", "nature")):
        return "V. NATURE"
    if any(w in key for w in ("jus", "juice", "عصير")):
        return "JUS (24 BT)"
    return None


def _score_key(a, b):
    if not a or not b:
        return 0.0
    if a in b or b in a:
        return 0.9
    ta, tb = a.split(), b.split()
    if not ta or not tb:
        return 0.0
    ts = [max(difflib.SequenceMatcher(None, x, y).ratio() for y in tb) for x in ta]
    cover = sum(1 for y in tb if max(difflib.SequenceMatcher(None, x, y).ratio() for x in ta) >= 0.8) / len(tb)
    return (sum(ts) / len(ts)) * (0.85 + 0.15 * cover)


def resolve_catalog(raw):
    key = name_key(raw)
    if not key:
        return None
    if key in ALIAS_TO_PRODUCT:
        return ALIAS_TO_PRODUCT[key]
    guess = _guess_catalog(key)
    if guess:
        return guess
    prod, confident, _ = resolve(str(raw))
    if prod and confident:
        return prod
    scores = {}
    for k, p in ALIAS_TO_PRODUCT.items():
        scores[p] = max(scores.get(p, 0.0), _score_key(key, k))
    ranked = sorted(((s, p) for p, s in scores.items()), reverse=True)
    if ranked and ranked[0][0] >= 0.82 and (len(ranked) < 2 or ranked[0][0] - ranked[1][0] >= 0.05):
        return ranked[0][1]
    return None


def _parse_json_qty(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return nice(v) if v > 0 else None
    s = str(v).translate(_AR_TRANS).replace(",", ".")
    m = re.search(r"\d+(?:\.\d+)?", s)
    if not m:
        return None
    q = float(m.group())
    return nice(q) if q > 0 else None


def parse_json_notes(data):
    if isinstance(data, dict):
        if isinstance(data.get("items"), list):
            data = [data]
        else:
            for k in ("notes", "invoices", "data"):
                if isinstance(data.get(k), list):
                    data = data[k]
                    break
            else:
                data = [data]
    if not isinstance(data, list):
        raise ValueError("un tableau JSON de notes est attendu")
    notes = []
    for note in data:
        if not isinstance(note, dict) or not isinstance(note.get("items"), list):
            continue
        raw_date = note.get("date")
        date = str(raw_date).strip() if raw_date not in (None, "") else None
        items = []
        for it in note["items"]:
            name = q = None
            if isinstance(it, dict):
                name = next((it.get(k) for k in ("name", "product", "item", "nom", "produit")
                             if it.get(k) not in (None, "")), None)
                q = next((it.get(k) for k in ("qte", "qty", "quantity", "quantite")
                          if it.get(k) not in (None, "")), None)
            elif isinstance(it, (list, tuple)) and len(it) >= 2:
                name, q = it[0], it[1]
            if name is None:
                continue
            qty = _parse_json_qty(q)
            if qty is not None:
                items.append((str(name), qty))
        if items:
            notes.append({"date": date, "items": items})
    return notes


# =====================================================================================
# IA LOCALE (BETA) via Ollama
# =====================================================================================
def ai_extract(text):
    """Retourne [(texte_produit, qty)] lu par le modele local, ou leve une exception."""
    prompt = (
        "Tu extrais des lignes de commande. Produits connus:\n"
        + "\n".join(f"- {p}" for p in PRODUCTS)
        + "\nLe texte de l'utilisateur peut contenir des fautes. Pour chaque ligne, donne "
        "le produit connu le plus proche (nom EXACT de la liste) et la quantite (nombre). "
        'Reponds uniquement en JSON: {"items":[{"product":"...","qty":0}]}\n'
        f"Texte: {text}"
    )
    body = json.dumps({"model": OLLAMA_MODEL, "prompt": prompt, "stream": False,
                       "format": "json", "options": {"temperature": 0}}).encode()
    req = urllib.request.Request(OLLAMA_URL + "/api/generate", body,
                                 {"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=AI_TIMEOUT) as r:
        data = json.loads(json.loads(r.read())["response"])
    items = []
    for it in data.get("items", []):
        q = float(str(it.get("qty", 0)).replace(",", "."))
        if q > 0:
            items.append((str(it.get("product", "")), nice(q)))
    return items


# =====================================================================================
# AFFICHAGE  (ecran partage : gauche = saisie, droite = total du mois)
# =====================================================================================
B, DIM, CY, GR, YE, RD, RS = "\033[1m", "\033[2m", "\033[36m", "\033[32m", "\033[33m", "\033[31m", "\033[0m"


def width():
    return max(shutil.get_terminal_size((120, 30)).columns, 60)


def clip(s, w):
    return s if len(s) <= w else s[:max(w - 1, 0)] + "…"


def totals_panel(st, w):
    t = compute_totals(st["history"])
    nw = max(w - 19, 10)
    lines = [f"{B}{CY}TOTAL DU MOIS{RS}", f"{DIM}{'Produit':<{nw}} {'Qté':>5} {'TTC':>11}{RS}"]
    shown = False
    for p, q in t.items():
        if q:
            shown = True
            lines.append(f"{clip(p, nw):<{nw}} {q:>5} {money(q * PRODUCTS[p]):>11}")
    if not shown:
        lines.append(f"{DIM}(rien pour le moment){RS}")
    lines += ["-" * (nw + 18), f"{B}{'TOTAL TTC':<{nw}} {'':>5} {money(total_ttc(st['history'])):>11}{RS}"]
    return lines


def menu_panel(st, w):
    nw = max(w - 12, 10)
    lines = [f"{B}{CY}PRODUITS{RS}  {DIM}(n° ou nom + quantité){RS}"]
    for i, (p, pr) in enumerate(PRODUCTS.items(), 1):
        lines.append(f"{i:>2} {clip(p, nw):<{nw}} {pr:>6}")
    return lines


def facture_panel(st, fno, w, title=None):
    lines_ = [e for e in st["history"] if e["facture"] == fno]
    label = title or ("DEPART (fichier charge)" if fno == BASELINE else f"PETITE FACTURE n°{fno}")
    if fno != BASELINE:
        d = facture_date(st, fno)
        if d:
            label += f" ({d})"
    out = [f"{B}{GR}{label}{RS}  {DIM}({len(lines_)} ligne(s)){RS}"]
    if not lines_:
        out.append(f"{DIM}(vide){RS}")
    for i, e in enumerate(lines_, 1):
        out.append(f"{i:>2}) {clip(e['product'], w - 12)} x {e['qty']}")
    return out


def draw(st, left, footer=None):
    W = width()
    s, e = month_interval(st["month"], st["year"])
    print("\033[H\033[2J", end="")
    print(f"{B} FACTURE/BL {document_number(st['month'], st['year'])}{RS}  {fmt_date(s)} → {fmt_date(e)}"
          f"  |  petite facture en cours : {B}n°{st['current']}{RS}  |  TTC : {B}{money(total_ttc(st['history']))} DA{RS}")
    print("=" * W)
    if W >= 100:
        lw = W // 2 - 2
        rw = W - lw - 3
        right = totals_panel(st, rw)
        # le panneau gauche est deja construit pour lw (appelant) ; on aligne
        for a, b in zip_longest(left, right, fillvalue=""):
            pad = lw - len(re.sub(r"\033\[[0-9;]*m", "", a))
            print(a + " " * max(pad, 0) + f" {DIM}│{RS} " + b)
    else:
        for a in left + [""] + totals_panel(st, W):
            print(a)
    print("=" * W)
    for m in st["msgs"][-4:]:
        print(m)
    st["msgs"] = []
    if footer:
        print(f"{DIM}{footer}{RS}")


HELP = ("n suivante | u annuler | a toutes | v [n] voir/modifier | c [n] copier | "
        "j importer JSON | t tester JSON | x xlsx->JSON | w sauver | ai <texte> beta | "
        "h aide | s terminer")


def main_left(st):
    W = width()
    lw = W // 2 - 2 if W >= 100 else W
    return menu_panel(st, lw) + [""] + facture_panel(st, st["current"], lw)


# =====================================================================================
# ACTIONS
# =====================================================================================
def say(st, msg, kind=None):
    col = {"ok": GR, "warn": YE, "err": RD}.get(kind, "")
    st["msgs"].append(f"{col}{msg}{RS if col else ''}")


def read_json_input(arg=""):
    arg = (arg or "").strip()
    if arg:
        p = os.path.expanduser(arg.strip('"').strip("'"))
        if os.path.isfile(p):
            with open(p, encoding="utf-8-sig") as f:
                return json.load(f)
        if not arg.lstrip().startswith(("[", "{")):
            raise FileNotFoundError(f"fichier introuvable : {p}")
        text = arg
    else:
        print(f"{DIM}Chemin d'un fichier .json ou collez le JSON "
              f"(plusieurs lignes ok, ligne vide pour annuler){RS}")
        first = input("JSON> ").strip()
        if not first:
            raise ValueError("annulé")
        p = os.path.expanduser(first.strip('"').strip("'"))
        if os.path.isfile(p):
            with open(p, encoding="utf-8-sig") as f:
                return json.load(f)
        if not first.startswith(("[", "{")):
            raise FileNotFoundError(f"fichier introuvable : {p}")
        text = first
    while True:
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            line = input(f"{DIM}JSON incomplet, collez la suite (ligne vide pour annuler) :{RS} ").strip()
            if not line:
                raise ValueError("JSON incomplet ou annulé")
            text += "\n" + line


def import_notes(st, notes):
    has_current = any(e["facture"] == st["current"] for e in st["history"])
    real = [e["facture"] for e in st["history"] if e["facture"] != BASELINE]
    nxt = st["current"] if not has_current and st["current"] not in real else max(max(real, default=0), st["current"]) + 1
    added_notes = added_items = 0
    skipped = []
    last = None
    for note in notes:
        added = 0
        for raw_name, qty in note["items"]:
            prod = resolve_catalog(raw_name)
            if not prod:
                skipped.append(raw_name)
                continue
            entry = {"id": st["next_id"], "facture": nxt, "product": prod, "qty": qty}
            if note.get("date"):
                entry["date"] = note["date"]
            st["history"].append(entry)
            st["next_id"] += 1
            added += 1
            added_items += 1
        if added:
            added_notes += 1
            last = nxt
            nxt += 1
    if last is not None:
        st["current"] = last
    msg = f"JSON importé : {added_notes} facture(s), {added_items} ligne(s)."
    if skipped:
        shown = ", ".join(skipped[:5]) + ("…" if len(skipped) > 5 else "")
        msg += f" Ignoré (produit inconnu) : {shown}"
    say(st, msg, "ok" if added_items else "warn")
    return added_items


def resolve_json_notes(notes):
    resolved, unknown = [], []
    for note in notes:
        rows = []
        for raw_name, qty in note["items"]:
            prod = resolve_catalog(raw_name)
            if prod:
                rows.append({"name": prod, "raw": raw_name, "qty": qty,
                             "price": PRODUCTS[prod], "known": True})
            else:
                rows.append({"name": raw_name, "raw": raw_name, "qty": qty,
                             "price": None, "known": False})
                unknown.append(raw_name)
        resolved.append({"date": note.get("date"), "rows": rows})
    return resolved, unknown


def build_json_test(notes, path=None):
    resolved, unknown = resolve_json_notes(notes)
    if path is None:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        path = os.path.join(OUTPUT_DIR, f"test_json_{stamp}.xlsx")
        k = 2
        while os.path.exists(path):
            path = os.path.join(OUTPUT_DIR, f"test_json_{stamp}_{k}.xlsx")
            k += 1

    wb = Workbook()
    ws = wb.active
    ws.title = "Détail"
    for col, w in zip("ABCDE", (14, 36, 10, 14, 16)):
        ws.column_dimensions[col].width = w
    ws.merge_cells("A1:E1")
    ws["A1"] = "TEST JSON — ARTICLES ET QUANTITÉS PAR DATE"
    ws["A1"].font, ws["A1"].alignment = F_B, CEN
    ws.merge_cells("A2:E2")
    info = f"{len(resolved)} note(s), {sum(len(n['rows']) for n in resolved)} ligne(s)"
    if unknown:
        info += f", {len(unknown)} produit(s) inconnu(s) (surligné en jaune)"
    ws["A2"] = info
    ws["A2"].font, ws["A2"].alignment = F_S, LEF
    for i, h in enumerate(["Date", "Produit", "Qté", "P.U. TTC", "Montant TTC"], 1):
        c = ws.cell(row=4, column=i, value=h)
        c.font, c.alignment, c.fill, c.border = F_N, CEN, FILL_H, B_ALL
    row, grand = 5, 0.0
    for note in resolved:
        label = note["date"] or "Date inconnue"
        subtotal = 0.0
        for item in note["rows"]:
            amount = round(item["qty"] * item["price"], 2) if item["known"] else None
            vals = [label, item["name"], item["qty"],
                    item["price"] if item["known"] else None, amount]
            for col, v in enumerate(vals, 1):
                c = ws.cell(row=row, column=col, value=v)
                c.font, c.border = F_N, B_ALL
                c.alignment = LEF if col == 2 else RIG if col >= 3 else CEN
                if col >= 4:
                    c.number_format = "0.00"
                if not item["known"]:
                    c.fill = FILL_E
            if item["known"]:
                subtotal += item["qty"] * item["price"]
            row += 1
        ws.cell(row=row, column=2, value=f"Sous-total ({label})")
        ws.cell(row=row, column=5, value=round(subtotal, 2))
        for col in range(1, 6):
            c = ws.cell(row=row, column=col)
            c.font, c.fill, c.border = F_N, FILL_T, B_ALL
            c.alignment = LEF if col == 2 else RIG if col == 5 else CEN
        ws.cell(row=row, column=5).number_format = "0.00"
        grand += subtotal
        row += 1
    ws.cell(row=row, column=2, value="TOTAL GÉNÉRAL TTC")
    ws.cell(row=row, column=5, value=round(grand, 2))
    for col in range(1, 6):
        c = ws.cell(row=row, column=col)
        c.font, c.fill, c.border = F_B, FILL_T, B_ALL
        c.alignment = LEF if col == 2 else RIG if col == 5 else CEN
    ws.cell(row=row, column=5).number_format = "0.00"
    ws.freeze_panes = "A5"
    ws.print_area = f"A1:E{row}"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0

    ws2 = wb.create_sheet("Par date")
    date_labels = []
    for note in resolved:
        label = note["date"] or "Date inconnue"
        if label not in date_labels:
            date_labels.append(label)
    product_rows, seen = [], set()
    for prod in PRODUCTS:
        if any(it["known"] and it["name"] == prod for n in resolved for it in n["rows"]):
            product_rows.append((prod, True))
            seen.add(prod)
    for note in resolved:
        for it in note["rows"]:
            if not it["known"] and it["name"] not in seen:
                product_rows.append((it["name"], False))
                seen.add(it["name"])
    qty_by = {}
    for note in resolved:
        label = note["date"] or "Date inconnue"
        for it in note["rows"]:
            key = (it["name"], label)
            qty_by[key] = qty_by.get(key, 0) + it["qty"]
    ncols = len(date_labels) + 2
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws2["A1"] = "RÉSUMÉ PAR DATE (Qtés)"
    ws2["A1"].font, ws2["A1"].alignment = F_B, CEN
    ws2.cell(row=3, column=1, value="Produit")
    for j, label in enumerate(date_labels, 2):
        ws2.cell(row=3, column=j, value=label)
    ws2.cell(row=3, column=ncols, value="Total")
    for col in range(1, ncols + 1):
        c = ws2.cell(row=3, column=col)
        c.font, c.fill, c.alignment, c.border = F_N, FILL_H, CEN, B_ALL
    row = 4
    for name, known in product_rows:
        c = ws2.cell(row=row, column=1, value=name)
        c.font, c.border, c.alignment = F_N, B_ALL, LEF
        if not known:
            c.fill = FILL_E
        total = 0
        for j, label in enumerate(date_labels, 2):
            q = qty_by.get((name, label))
            c = ws2.cell(row=row, column=j, value=q)
            c.font, c.border, c.alignment = F_N, B_ALL, CEN
            if q:
                total += q
            if not known:
                c.fill = FILL_E
        c = ws2.cell(row=row, column=ncols, value=nice(total))
        c.font, c.border, c.alignment = F_N, B_ALL, CEN
        if not known:
            c.fill = FILL_E
        row += 1
    row += 1
    ws2.cell(row=row, column=1, value="TOTAL TTC")
    ttc_by_date = {label: 0.0 for label in date_labels}
    for note in resolved:
        label = note["date"] or "Date inconnue"
        for it in note["rows"]:
            if it["known"]:
                ttc_by_date[label] += it["qty"] * it["price"]
    grand_ttc = 0.0
    for j, label in enumerate(date_labels, 2):
        val = round(ttc_by_date[label], 2)
        grand_ttc += val
        ws2.cell(row=row, column=j, value=val).number_format = "0.00"
    ws2.cell(row=row, column=ncols, value=round(grand_ttc, 2)).number_format = "0.00"
    for col in range(1, ncols + 1):
        c = ws2.cell(row=row, column=col)
        c.font, c.fill, c.border = F_B, FILL_T, B_ALL
        c.alignment = LEF if col == 1 else RIG
    ws2.column_dimensions["A"].width = 36
    for j in range(2, ncols + 1):
        ws2.column_dimensions[ws2.cell(row=3, column=j).column_letter].width = 13
    ws2.freeze_panes = "B4"
    ws2.print_area = f"A1:{ws2.cell(row=row, column=ncols).coordinate}"
    ws2.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws2.page_setup.fitToWidth, ws2.page_setup.fitToHeight = 1, 0
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb.save(path)
    return path, len(unknown)


def _xlsx_date_to_json(v):
    if isinstance(v, dt.date):
        return f"{v.day:02d}/{v.month:02d}/{v.year % 100:02d}"
    if v is None:
        return None
    s = str(v).strip()
    if not s or s.lower() in ("date inconnue", "inconnue"):
        return None
    m = re.fullmatch(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})", s)
    if m:
        d, mo, y = m.groups()
        if len(y) == 4:
            y = y[-2:]
        return f"{int(d):02d}/{int(mo):02d}/{int(y):02d}"
    return s


def read_json_test_xlsx(path):
    wb = load_workbook(path, data_only=True)
    ws = wb["Détail"] if "Détail" in wb.sheetnames else wb["Detail"] if "Detail" in wb.sheetnames else wb.active
    hr = col_date = col_prod = col_qty = None
    for r in range(1, min(ws.max_row, 30) + 1):
        col_date = col_prod = col_qty = None
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if not isinstance(v, str):
                continue
            key = v.strip().lower()
            if key == "date":
                col_date = c
            elif key == "produit":
                col_prod = c
            elif key.startswith("qt") or key.startswith("quantit"):
                col_qty = c
        if col_prod and col_qty:
            hr = r
            break
    if not hr or not col_prod or not col_qty:
        raise ValueError("colonnes Date / Produit / Qté introuvables")
    notes = []
    current_date = None
    current_items = []

    def flush():
        nonlocal current_items
        if current_items:
            notes.append({"date": current_date, "items": current_items})
            current_items = []

    for r in range(hr + 1, ws.max_row + 1):
        raw_prod = ws.cell(row=r, column=col_prod).value
        prod = str(raw_prod).strip() if raw_prod not in (None, "") else ""
        if not prod:
            continue
        low = prod.lower()
        if low.startswith("sous-total") or low.startswith("total"):
            flush()
            continue
        if low == "produit":
            continue
        qty = _parse_json_qty(ws.cell(row=r, column=col_qty).value)
        if qty is None:
            continue
        raw_date = ws.cell(row=r, column=col_date).value if col_date else None
        date = _xlsx_date_to_json(raw_date)
        if current_items and date != current_date:
            flush()
        if not current_items:
            current_date = date
        current_items.append({"name": prod, "qte": qty})
    flush()
    if not notes:
        raise ValueError("aucune ligne article trouvée dans le xlsx")
    return notes


def write_json_notes(notes, path=None, source_xlsx=None):
    if path is None:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        if source_xlsx:
            stem = os.path.splitext(os.path.basename(source_xlsx))[0]
            base = f"json_from_{stem}"
        else:
            base = f"json_from_xlsx_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}"
        path = os.path.join(OUTPUT_DIR, base + ".json")
        k = 2
        while os.path.exists(path):
            path = os.path.join(OUTPUT_DIR, f"{base}_{k}.json")
            k += 1
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(notes, f, ensure_ascii=False, indent=2)
    return path


def list_output_xlsx():
    out = []
    if os.path.isdir(OUTPUT_DIR):
        for name in os.listdir(OUTPUT_DIR):
            if name.lower().endswith(".xlsx") and not name.startswith("~$"):
                out.append(os.path.join(OUTPUT_DIR, name))
    return sorted(out, key=lambda p: os.path.getmtime(p), reverse=True)


def add_entry(st, product, qty, fno=None, check=True):
    fno = st["current"] if fno is None else fno
    prev = [e["qty"] for e in st["history"] if e["product"] == product]
    if check and (qty >= UNUSUAL_ABS or (prev and qty > UNUSUAL_FACTOR * max(prev))):
        a = input(f"{YE}Quantité inhabituelle : {product} x {qty}. Confirmer ? (o/n) {RS}").strip().lower()
        if a != "o":
            say(st, f"Ignoré : {product} x {qty}", "warn")
            return False
    st["history"].append({"id": st["next_id"], "facture": fno, "product": product, "qty": qty})
    st["next_id"] += 1
    say(st, f"+ {product} x {qty}   (total produit : {nice(compute_totals(st['history'])[product])})", "ok")
    return True


def pick_candidate(ref, cands):
    print(f"{YE}« {ref} » : ambigu / inconnu. Vouliez-vous dire :{RS}")
    for i, (sc, p) in enumerate(cands, 1):
        print(f"   {i}) {p}   {DIM}({int(sc * 100)}%){RS}")
    a = input("   numéro (Entrée = ignorer) : ").strip()
    if a.isdigit() and 1 <= int(a) <= len(cands):
        return cands[int(a) - 1][1]
    return None


def handle_entry_text(st, text, fno=None):
    items = parse_items(text)
    if not items:
        say(st, "Non compris. Exemple : « guedila 35 » ou « 3 10, 5 24 ». Tapez h pour l'aide.", "err")
        return
    for ref, qty in items:
        prod, confident, cands = resolve(ref)
        if prod is None or not confident:
            if ref.isdigit():
                say(st, f"Numéro de produit invalide : {ref}", "err")
                continue
            prod = pick_candidate(ref, cands)
            if not prod:
                say(st, f"Ignoré : « {ref} »", "warn")
                continue
        add_entry(st, prod, qty, fno)


def ai_command(st, text):
    if not text.strip():
        say(st, "Usage : ai guedila 35, manba 1.5 218, ifrut 36", "warn")
        return
    rows, source = [], ""
    if AI_ENABLED:
        try:
            print(f"{DIM}Lecture par le modèle local {OLLAMA_MODEL}…{RS}")
            for txt, q in ai_extract(text):
                prod, conf, cands = resolve(txt)   # validation stricte contre PRODUCTS
                rows.append((txt, prod, q, conf))
            source = f"IA locale ({OLLAMA_MODEL})"
        except Exception as exc:
            say(st, f"IA indisponible ({type(exc).__name__}) -> lecteur hors-ligne. "
                    f"(Ollama lance ? ollama pull {OLLAMA_MODEL})", "warn")
            rows = []
    if not rows:
        for ref, q in parse_items(text):
            prod, conf, cands = resolve(ref)
            rows.append((ref, prod, q, conf))
        source = source or "lecteur hors-ligne"
    rows = [r for r in rows if r[1]]
    if not rows:
        say(st, "Rien de reconnu dans ce texte.", "err")
        return
    while True:
        print(f"\n{B}APERCU ({source}) — rien n'est ajouté avant votre accord{RS}")
        for i, (txt, prod, q, conf) in enumerate(rows, 1):
            flag = f"{GR}ok{RS}" if conf else f"{YE}à vérifier{RS}"
            print(f"  {i}) « {txt} » -> {B}{prod}{RS} x {q}   [{flag}]")
        a = input("  o = tout ajouter | n = annuler | numéros à retirer (ex: 2,3) : ").strip().lower()
        if a == "o":
            for _, prod, q, _c in rows:
                add_entry(st, prod, q)
            return
        if a in ("n", ""):
            say(st, "Annulé.", "warn")
            return
        drop = {int(x) for x in re.findall(r"\d+", a)}
        rows = [r for i, r in enumerate(rows, 1) if i not in drop]
        if not rows:
            say(st, "Plus rien à ajouter.", "warn")
            return


def show_all(st):
    W = width()
    print("\033[H\033[2J", end="")
    print(f"{B}TOUTES LES PETITES FACTURES{RS}  (TTC total : {money(total_ttc(st['history']))} DA)\n")
    for fno, ls in group_by_facture(st["history"]).items():
        ttc = sum(e["qty"] * PRODUCTS.get(e["product"], 0) for e in ls)
        lab = "Départ (fichier chargé)" if fno == BASELINE else f"Facture n°{fno}"
        if fno != BASELINE:
            d = facture_date(st, fno)
            if d:
                lab += f" ({d})"
        print(f"{B}{GR}{lab}{RS}  — {len(ls)} ligne(s) — {money(ttc)} DA")
        for i, e in enumerate(ls, 1):
            print(f"   {i:>2}) {clip(e['product'], W - 20):<40} x {e['qty']}")
        print()
    if not st["history"]:
        print("(aucune saisie)")
    input(f"{DIM}Entrée pour revenir…{RS}")


def edit_facture(st, fno=None):
    groups = group_by_facture(st["history"])
    if not groups:
        say(st, "Aucune facture saisie.", "warn")
        return
    if fno is None or fno not in groups:
        fno = st["current"] if st["current"] in groups else list(groups)[-1]
    while True:
        groups = group_by_facture(st["history"])
        keys = list(groups)
        W = width()
        lw = W // 2 - 2 if W >= 100 else W
        left = [f"{B}{CY}FACTURES{RS}  " + " ".join(
            (f"[{B}{k}{RS}]" if k == fno else str(k)) for k in keys)]
        left += [""] + facture_panel(st, fno, lw)
        left += ["", f"{DIM}q <ligne> <qté> modifier | d <ligne> supprimer | + <produit> <qté> ajouter",
                 f"<n°> aller à cette facture | p/n préc./suiv. | b retour{RS}"]
        draw(st, left)
        cmd = input("edit> ").strip()
        low = cmd.lower()
        lines_ = [e for e in st["history"] if e["facture"] == fno]
        if low in ("b", ""):
            return
        if cmd.isdigit():
            if int(cmd) in groups:
                fno = int(cmd)
            else:
                say(st, "Cette facture n'existe pas.", "err")
        elif low in ("p", "n") and fno in keys:
            i = keys.index(fno) + (-1 if low == "p" else 1)
            fno = keys[i % len(keys)]
        elif re.fullmatch(rf"q\s+\d+\s+{NUM}", low):
            _, i, q = low.split()
            q = nice(float(q.replace(",", ".")))
            if 1 <= int(i) <= len(lines_) and q > 0:
                lines_[int(i) - 1]["qty"] = q
                say(st, f"Modifié -> {lines_[int(i) - 1]['product']} x {q}", "ok")
            else:
                say(st, "Ligne ou quantité invalide.", "err")
        elif re.fullmatch(r"d\s+\d+", low):
            i = int(low.split()[1])
            if 1 <= i <= len(lines_):
                e = lines_[i - 1]
                st["history"].remove(e)
                say(st, f"Supprimé : {e['product']} x {e['qty']}", "ok")
            else:
                say(st, "Ligne invalide.", "err")
        elif low.startswith("+"):
            handle_entry_text(st, cmd[1:], fno)
        else:
            say(st, "Commande non reconnue.", "err")
        save_session(st)


def copy_facture(st, src=None):
    groups = group_by_facture(st["history"])
    if src is None:
        print("Factures :", ", ".join(str(k) for k in groups))
        a = input("Copier laquelle ? ").strip()
        if not a.isdigit():
            return
        src = int(a)
    if src not in groups or not groups[src]:
        say(st, "Facture introuvable ou vide.", "err")
        return
    real = [e["facture"] for e in st["history"] if e["facture"] != BASELINE]
    new = max(max(real, default=0), st["current"]) + 1
    for e in groups[src]:
        st["history"].append({"id": st["next_id"], "facture": new, "product": e["product"], "qty": e["qty"]})
        st["next_id"] += 1
    st["current"] = new
    say(st, f"Facture n°{src} copiée vers la nouvelle n°{new} (modifiez avec v).", "ok")


def run_session(st):
    while True:
        draw(st, main_left(st), HELP)
        raw = input(f"\n{B}[n°{st['current']}]>{RS} ").strip()
        low = raw.lower()
        if not raw:
            continue
        cmd, _, rest = low.partition(" ")
        if cmd == "s":
            if input("Terminer et générer les fichiers ? (o/n) ").strip().lower() == "o":
                return
        elif cmd == "n":
            if any(e["facture"] == st["current"] for e in st["history"]):
                st["current"] += 1
            else:
                say(st, "La facture en cours est vide : ajoutez d'abord des lignes.", "warn")
        elif cmd == "u":
            if st["history"]:
                e = st["history"].pop()
                say(st, f"Annulé : {e['product']} x {e['qty']} (facture n°{e['facture']})", "warn")
            else:
                say(st, "Rien à annuler.", "warn")
        elif cmd == "a":
            show_all(st)
        elif cmd == "v":
            edit_facture(st, int(rest) if rest.strip().isdigit() else None)
        elif cmd == "c":
            copy_facture(st, int(rest) if rest.strip().isdigit() else None)
        elif cmd in ("j", "json", "import"):
            _parts = raw.split(None, 1)
            arg = _parts[1].strip() if len(_parts) > 1 else ""
            try:
                data = read_json_input(arg)
                notes = parse_json_notes(data)
                if not notes:
                    say(st, "Aucune ligne exploitable dans le JSON.", "warn")
                else:
                    import_notes(st, notes)
            except Exception as exc:
                say(st, f"Import JSON impossible : {exc}", "err")
        elif cmd in ("t", "test", "test-json"):
            _parts = raw.split(None, 1)
            arg = _parts[1].strip() if len(_parts) > 1 else ""
            try:
                data = read_json_input(arg)
                notes = parse_json_notes(data)
                if not notes:
                    say(st, "Aucune note exploitable dans le JSON.", "warn")
                else:
                    path, n_unknown = build_json_test(notes)
                    msg = f"JSON testé -> {path} ({len(notes)} note(s))"
                    if n_unknown:
                        msg += f" — {n_unknown} produit(s) inconnu(s) surligné(s)"
                    say(st, msg, "ok")
            except Exception as exc:
                say(st, f"Test JSON impossible : {exc}", "err")
        elif cmd in ("x", "xjson", "from-xlsx", "xlsx-to-json"):
            _parts = raw.split(None, 1)
            arg = _parts[1].strip() if len(_parts) > 1 else ""
            try:
                arg = arg.strip('"').strip("'")
                if not arg:
                    cands = list_output_xlsx()
                    if cands:
                        print(f"\nFichiers .xlsx dans {OUTPUT_DIR}/ :")
                        for i, c in enumerate(cands, 1):
                            print(f"  {i}) {os.path.basename(c)}")
                    arg = input("Numéro ou chemin du .xlsx : ").strip().strip('"').strip("'")
                    if cands and arg.isdigit() and 1 <= int(arg) <= len(cands):
                        arg = cands[int(arg) - 1]
                p = os.path.expanduser(arg)
                if not p or not os.path.isfile(p):
                    raise FileNotFoundError(f"fichier introuvable : {arg}")
                notes = read_json_test_xlsx(p)
                out = write_json_notes(notes, source_xlsx=p)
                items = sum(len(n["items"]) for n in notes)
                say(st, f"JSON généré -> {out} ({len(notes)} note(s), {items} ligne(s))", "ok")
            except Exception as exc:
                say(st, f"Conversion xlsx->JSON impossible : {exc}", "err")
        elif cmd == "w":
            save_session(st)
            say(st, f"Session sauvegardée -> {st['session_path']}", "ok")
        elif cmd == "h":
            say(st, HELP, None)
        elif cmd == "ai" or raw.startswith("?"):
            ai_command(st, raw[2:] if cmd == "ai" else raw[1:])
        else:
            handle_entry_text(st, raw)
        save_session(st)


# =====================================================================================
# DEMARRAGE
# =====================================================================================
def find_candidate_files(base):
    out = []
    for root, dirs, files in os.walk(base):
        dirs[:] = [d for d in dirs if not d.startswith(".") and d != "__pycache__"]
        out += [os.path.join(root, f) for f in files if f.lower().endswith((".json", ".xlsx"))]
    return sorted(out, key=lambda p: os.path.relpath(p, base).lower())


def choose_existing_file(base):
    cands = find_candidate_files(base)
    if cands:
        print("\nFichiers trouvés (.json / .xlsx) :")
        for i, c in enumerate(cands, 1):
            print(f"  {i}) {os.path.relpath(c, base)}")
        sel = input("\nNuméro d'un fichier OU collez un chemin : ").strip().strip('"')
    else:
        sel = input("\nAucun fichier trouvé. Chemin du fichier : ").strip().strip('"')
    if sel.isdigit() and cands and 1 <= int(sel) <= len(cands):
        return cands[int(sel) - 1]
    return sel or None


def ask_month_year():
    while True:
        try:
            m = int(input("Mois (1-12) : "))
            y = int(input("Année (ex: 2026) : "))
            if 1 <= m <= 12 and 2000 <= y <= 2100:
                return m, y
        except ValueError:
            pass
        print("Valeurs invalides.")


def make_templates():
    t = dt.date.today()
    os.makedirs("templates", exist_ok=True)
    build_facture({}, t.month, t.year, "templates/facture_template.xlsx", True)
    build_bdl({}, t.month, t.year, "templates/bdl_template.xlsx", True)
    print("Gabarits : templates/facture_template.xlsx , templates/bdl_template.xlsx")


def run_json_test_cli(arg):
    try:
        data = read_json_input(arg)
        notes = parse_json_notes(data)
        if not notes:
            raise ValueError("aucune note exploitable")
        path, n_unknown = build_json_test(notes)
        print(f"Fichier généré : {path} ({len(notes)} note(s))")
        if n_unknown:
            print(f"Produits inconnus : {n_unknown} (lignes surlignées en jaune)")
        return 0
    except Exception as exc:
        print(f"Erreur JSON : {exc}")
        return 1


def run_xlsx_to_json_cli(arg):
    try:
        p = os.path.expanduser((arg or "").strip().strip('"').strip("'"))
        if not p:
            raise ValueError("chemin .xlsx manquant")
        if not os.path.isfile(p):
            raise FileNotFoundError(f"fichier introuvable : {p}")
        notes = read_json_test_xlsx(p)
        out = write_json_notes(notes, source_xlsx=p)
        items = sum(len(n["items"]) for n in notes)
        print(f"Fichier généré : {out} ({len(notes)} note(s), {items} ligne(s))")
        return 0
    except Exception as exc:
        print(f"Erreur xlsx->JSON : {exc}")
        return 1


def main():
    if "--template" in sys.argv:
        return make_templates()
    if "--test-json" in sys.argv:
        os.system("")  # active les codes ANSI sous Windows
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass
        idx = sys.argv.index("--test-json")
        arg = sys.argv[idx + 1] if idx + 1 < len(sys.argv) else ""
        sys.exit(run_json_test_cli(arg))
    if "--xlsx-to-json" in sys.argv:
        os.system("")  # active les codes ANSI sous Windows
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass
        idx = sys.argv.index("--xlsx-to-json")
        arg = sys.argv[idx + 1] if idx + 1 < len(sys.argv) else ""
        sys.exit(run_xlsx_to_json_cli(arg))
    os.system("")  # active les codes ANSI sous Windows
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    print("=" * 60 + "\n GENERATEUR DE FACTURE / BON DE LIVRAISON MENSUEL\n" + "=" * 60)
    history, next_id = [], 1
    choice = input("\nPartir de zéro (1) ou reprendre un fichier existant .json/.xlsx (2) ? [1/2] : ").strip()
    if choice == "2":
        path = choose_existing_file(os.path.dirname(os.path.abspath(__file__)))
        if not path or not os.path.isfile(path):
            return print("Fichier introuvable.")
        if path.lower().endswith(".json"):
            with open(path, encoding="utf-8") as f:
                d = json.load(f)
            month, year, history, next_id = d["month"], d["year"], d["history"], d.get("next_id", 1)
        elif path.lower().endswith(".xlsx"):
            found = read_quantities_from_xlsx(path)
            month, year = ask_month_year()
            for p, q in found.items():
                if q:
                    history.append({"id": next_id, "facture": BASELINE, "product": p, "qty": q})
                    next_id += 1
        else:
            return print("Extension non reconnue.")
    else:
        month, year = ask_month_year()
    real = [e["facture"] for e in history if e["facture"] != BASELINE]
    st = {"month": month, "year": year, "history": history, "next_id": next_id,
          "current": max(real) if real else 1, "msgs": [],
          "session_path": os.path.join(OUTPUT_DIR, f"session_{month:02d}_{year}.json")}
    if history:
        say(st, "Fichier chargé : les quantités de départ sont dans le panneau de droite.", "ok")
    run_session(st)
    save_session(st)
    totals = compute_totals(st["history"])
    fp = os.path.join(OUTPUT_DIR, f"facture_{month:02d}_{year}.xlsx")
    bp = os.path.join(OUTPUT_DIR, f"bon_de_livraison_{month:02d}_{year}.xlsx")
    build_facture(totals, month, year, fp)
    build_bdl(totals, month, year, bp)
    print(f"\nFichiers générés :\n  - {fp}\n  - {bp}\n  - {st['session_path']} (session, à garder)")
    print(f"TOTAL TTC : {money(total_ttc(st['history']))} DA")


if __name__ == "__main__":
    main()
