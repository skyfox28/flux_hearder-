# -*- coding: utf-8 -*-
"""Génère Flux_Hebdo_PowerQuery.xlsx : l'équivalent Excel de l'app (V1 : VL06O, LIKP, base affrètement).

Les requêtes Power Query (dossier powerquery/*.pq) sont intégrées au classeur (DataMashup) :
dans Excel, Données > Actualiser tout suffit.

    python3 excel/build_excel.py
"""
import base64, io, json, os, re, struct, sys, uuid, zipfile
from datetime import time

from openpyxl import Workbook
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import range_boundaries, get_column_letter, column_index_from_string
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PQ_DIR = os.path.join(HERE, "powerquery")
OUT = os.path.join(HERE, "Flux_Hebdo_PowerQuery.xlsx")          # sans macros
OUT_XLSM = os.path.join(HERE, "Flux_Hebdo_PowerQuery.xlsm")     # avec les boutons « Tout actualiser » et « Coller depuis Access »
VBA_BIN = os.path.join(HERE, "vba", "vbaProject.bin")
APP = os.path.join(ROOT, "index.html")
VERSION = "1.0.0"

FONT = "Arial"
C_TITLE = "1F3A5F"
C_HEAD = "2F5D8A"
C_INPUT = "FFF2CC"     # cellules à renseigner
C_SECTION = "DCE6F1"
C_MUTED = "6B7280"

f_title = Font(name=FONT, size=16, bold=True, color=C_TITLE)
f_sub = Font(name=FONT, size=10, italic=True, color=C_MUTED)
f_h = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_b = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_input = Font(name=FONT, size=10, color="0000FF")
f_sec = Font(name=FONT, size=11, bold=True, color=C_TITLE)
fill_h = PatternFill("solid", fgColor=C_HEAD)
fill_in = PatternFill("solid", fgColor=C_INPUT)
fill_sec = PatternFill("solid", fgColor=C_SECTION)
fill_tot = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="D0D7E2")
box = Border(left=thin, right=thin, top=thin, bottom=thin)

ROOT_FORMULA = '=IFERROR(LEFT(INFO("directory"),FIND("|",SUBSTITUTE(INFO("directory"),"\\","|",3))),"C:\\Users\\VOTRE_NOM\\")'
CIRCUITS = ["Tous", "Entrepot", "GMS", "Export", "Allotie", "MDD", "Interco"]
FMT = {"date": "dd/mm/yyyy", "datetime": "dd/mm/yyyy hh:mm", "int": "#,##0", "dec": "#,##0.00", "pct": "0%", "text": "@"}


# ---------------------------------------------------------------- données de l'app
def app_refs():
    s = open(APP, encoding="utf-8").read()
    ref = json.loads(re.search(r"window\.REF_DEFAULT = (\{.*?\});\s*\n", s).group(1))
    tr = re.search(r"const TRANSP_DEFAULT = \{(.*?)\};", s, re.S).group(1)
    transp = [(int(k), v) for k, v in re.findall(r"(\d+): '([^']*)'", tr)]
    return ref, transp


# ---------------------------------------------------------------- requêtes M
FUNCTIONS = ["fxParam", "fxText", "fxNum", "fxNorm", "fxCompact", "fxArt", "fxDate", "fxTime", "fxCol", "fxPick",
             "fxMotCle", "fxListe", "fxChemin", "fxFichiers"]
CONN_ONLY = ["Articles", "MLGT", "LIKP", "Affretement"]
LOADED = ["Preparation", "Livraisons", "Planning", "Sources"]          # chargées dans un tableau (même nom)
SRC_ROW = 24          # ligne d'en-têtes du tableau Sources (feuille Paramètres)
LOAD_SHEET = {"Preparation": "Préparation", "Livraisons": "Livraisons", "Planning": "Planning", "Sources": "Paramètres"}
LOAD_AT = {"Sources": (SRC_ROW, 1)}  # Paramètres : Source (A), Chemin lu (B), Fichier lu (C), Modifié le (D), Nb fichiers (E), État (F)


def read_pq(name):
    return open(os.path.join(PQ_DIR, name + ".pq"), encoding="utf-8").read().strip()


def split_top(s):
    out, depth, cur, q = [], 0, "", False
    for ch in s:
        if ch == '"':
            q = not q
        if not q:
            if ch in "[({":
                depth += 1
            elif ch in "])}":
                depth -= 1
            elif ch == "," and depth == 0:
                out.append(cur); cur = ""; continue
        cur += ch
    if cur.strip():
        out.append(cur)
    return out


def m_columns(name, marker):
    """Colonnes (nom, type) d'un « type table [...] » de la requête, repéré par le texte qui le précède."""
    src = read_pq(name)
    i = src.index(marker)
    i = src.index("type table [", i) + len("type table [")
    depth, j = 1, i
    while depth:
        depth += {"[": 1, "]": -1}.get(src[j], 0); j += 1
    cols = []
    for part in split_top(src[i:j - 1]):
        k, t = part.split("=", 1)
        k = k.strip()
        k = k[2:-1] if k.startswith('#"') else k
        cols.append((k, t.strip().replace("nullable ", "")))
    return cols


def query_columns():
    prep = m_columns("Preparation", "Calc = Table.FromRecords")
    livr = m_columns("Livraisons", "Type = type table")
    plan = [("Clé", "text"), ("Rang", "number")] + m_columns("Planning", "T0 = Table.FromRecords")
    src = m_columns("Sources", "Table.FromRecords(Lignes")
    return {"Preparation": prep, "Livraisons": livr, "Planning": plan, "Sources": src}


def fmt_for(col, typ):
    if typ == "date":
        return FMT["date"]
    if typ == "datetime":
        return FMT["datetime"]
    if typ == "number":
        if col.startswith("Hr ") or col.startswith("Poids"):
            return FMT["dec"]
        if col == "Avancement":
            return FMT["pct"]
        return FMT["int"]
    return None


# ---------------------------------------------------------------- helpers feuille
def header_row(ws, row, col, labels, widths=None):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=lab)
        c.font, c.fill, c.alignment, c.border = f_h, fill_h, Alignment(horizontal="center", vertical="center", wrap_text=True), box
        if widths:
            ws.column_dimensions[get_column_letter(col + i)].width = widths[i]


def add_table(ws, name, ref, style="TableStyleLight9"):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)
    return t


def data_table(ws, name, row, col, headers, rows, widths=None, input_cols=(), fmts=None):
    header_row(ws, row, col, headers, widths)
    rows = rows or [[None] * len(headers)]
    for r, vals in enumerate(rows, start=1):
        for k, v in enumerate(vals):
            c = ws.cell(row=row + r, column=col + k, value=v)
            c.font = f_input if k in input_cols else f_b
            if k in input_cols:
                c.fill = fill_in
            if fmts and fmts.get(k):
                c.number_format = fmts[k]
    ref = f"{get_column_letter(col)}{row}:{get_column_letter(col + len(headers) - 1)}{row + len(rows)}"
    add_table(ws, name, ref)
    return row + len(rows)


def title(ws, text, sub=None):
    ws["A1"] = text; ws["A1"].font = f_title
    ws.row_dimensions[1].height = 26
    if sub:
        ws["A2"] = sub; ws["A2"].font = f_sub
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90


def section(ws, row, col, text, ncols):
    """Bandeau de section (même style que le tableau de bord)."""
    for cc in range(col, col + ncols):
        ws.cell(row=row, column=cc).fill = fill_sec
    ws.cell(row=row, column=col, value=text).font = f_sec


RED, ORANGE, GREEN = ("FFC7CE", "9C0006"), ("FFEB9C", "9C5700"), ("C6EFCE", "006100")


def tile(ws, c0, c1, row, label, value, fmt, sub, rate=None, alert=None):
    """Tuile : titre (row), grande valeur (row+1), détail (row+2). rate : cellule de taux (vert/orange/rouge) ;
    alert : condition (formule) qui passe la tuile en rouge."""
    edge = Side(style="medium", color="FFFFFF")
    for rr, txt, font, h in ((row, label, Font(name=FONT, size=9, bold=True, color=C_MUTED), 16),
                             (row + 1, value, Font(name=FONT, size=22, bold=True, color=C_TITLE), 34),
                             (row + 2, sub, Font(name=FONT, size=9, color=C_MUTED), 16)):
        ws.row_dimensions[rr].height = h
        if c0 != c1:
            ws.merge_cells(f"{c0}{rr}:{c1}{rr}")
        cell = ws[f"{c0}{rr}"]; cell.value = txt; cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=(rr != row + 1))
        if rr == row + 1:
            cell.number_format = fmt
        for ci in range(column_index_from_string(c0), column_index_from_string(c1) + 1):
            x = ws.cell(row=rr, column=ci); x.fill = PatternFill("solid", fgColor="EEF3F9"); x.border = Border(left=edge, right=edge)
    rng = f"{c0}{row}:{c1}{row + 2}"
    if rate:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({rate}),{rate}>1)"], fill=PatternFill("solid", bgColor=RED[0])))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({rate}),{rate}>=0.85)"], fill=PatternFill("solid", bgColor=ORANGE[0])))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"ISNUMBER({rate})"], fill=PatternFill("solid", bgColor=GREEN[0])))
    if alert:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[alert], fill=PatternFill("solid", bgColor=RED[0])))


def jtxt(x, jour=True):
    """jj/mm (et jour de la semaine) sans TEXT(…,"dd/mm") : les codes de format de TEXT dépendent de la langue d'Excel."""
    j = f'CHOOSE(WEEKDAY({x},2),"lun.","mar.","mer.","jeu.","ven.","sam.","dim.")&" "&' if jour else ""
    return f'{j}TEXT(DAY({x}),"00")&"/"&TEXT(MONTH({x}),"00")'


def dname(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


# ---------------------------------------------------------------- classeur
def build():
    ref, transp = app_refs()
    qcols = query_columns()
    wb = Workbook()
    ws_help = wb.active; ws_help.title = "Mode d'emploi"
    ws_dash = wb.create_sheet("Tableau de bord")
    ws_day = wb.create_sheet("Planning du jour")
    ws_pd = wb.create_sheet("Planning détaillé")
    ws_det = wb.create_sheet("Détail semaine")
    ws_par = wb.create_sheet("Paramètres")
    ws_eq = wb.create_sheet("Équipes")
    ws_aff = wb.create_sheet("Collage affrètement")
    ws_likp = wb.create_sheet("Collage LIKP")
    ws_q = {q: wb.create_sheet(LOAD_SHEET[q]) for q in ["Livraisons", "Planning", "Preparation"]}
    ws_lst = wb.create_sheet("Listes")
    ws_art = wb.create_sheet("Réf Articles")
    ws_mlgt = wb.create_sheet("Réf MLGT")
    ws_m = wb.create_sheet("_M")
    ws_pdh = wb.create_sheet("_PD")

    # ---------------- Paramètres
    ws = ws_par
    title(ws, "Paramètres", "Cellules jaunes à renseigner. Les chemins sont lus par Power Query : après une modification, Données > Actualiser tout.")
    params = [
        ("Racine des dossiers synchronisés", ROOT_FORMULA, "Dossier de votre profil Windows (C:\\Users\\votre_nom\\), calculé automatiquement. Remplacez-le si les chemins ci-dessous sont introuvables."),
        ("Dossier ou fichier VL06O", r"MC CORMICK & COMPANY INC\WeDeliver - Documents\101_Sandbox GP\Flux_hebdo\VL06O", "Dossier SharePoint synchronisé : la dernière extraction (date de modification) est lue. Chemin relatif à la racine ci-dessus, ou chemin complet (C:\\…), ou un fichier précis."),
        ("Dossier ou fichier LIKP", r"MC CORMICK & COMPANY INC\WeDeliver - Documents\101_Sandbox GP\Flux_hebdo\LIKP", "Les extractions récentes du dossier sont lues et se complètent ; la plus récente l'emporte."),
        ("LIKP : extractions lues (jours)", 30, "Seules les extractions LIKP modifiées ces N derniers jours sont lues (au moins la plus récente). 0 = toutes. Moins de fichiers = actualisation plus rapide."),
        ("Fichier Article (optionnel)", "", "FichierArticle.XLSX. Vide = référentiel intégré (feuille Réf Articles)."),
        ("Fichier MLGT (optionnel)", "", "MLGT.XLSX (MATNR, LGPLA). Vide = référentiel intégré (feuille Réf MLGT)."),
        ("Site des départs directs", "Compans", "Livraisons des codes dépôt / clients de la feuille Listes : listées à part, hors totaux."),
        ("Cadence SILO (pal/h)", 18, "Hr SILO = Pal SILO ÷ cadence."),
        ("Cadence picking Entrepôt, GMS, Allotie, Interco (colis/h)", 400, "Hr picking = colis picking ÷ cadence du circuit."),
        ("Cadence picking Export (colis/h)", 750, ""),
        ("Cadence picking MDD (colis/h)", 1300, ""),
        ("Durée d'un créneau LIKP (h)", 2, "L'heure LIKP est le début d'un créneau (8h → 8h–10h)."),
        ("Préparation finie avant le créneau (min)", 30, "Échéance de préparation = début du créneau − marge."),
        ("Échéance calée sur (début / fin du créneau)", "début", "« début » ou « fin »."),
        ("Heure de chargement estimée sans LIKP", "12:00", "Échéance estimée le jour même à cette heure si la livraison n'a pas de créneau."),
        ("Capacité quai expédition (blocs / jour)", 450, "Blocs (places au sol) au quai d'expédition, comparés aux blocs prévus par l'affrètement."),
    ]
    r0 = 4
    header_row(ws, r0, 1, ["Paramètre", "Valeur", "Aide"], [44, 60, 70])
    section(ws, SRC_ROW - 1, 1, "État des sources (mis à jour par le bouton Tout actualiser)", 6)
    ws.column_dimensions["D"].width = 17; ws.column_dimensions["E"].width = 11; ws.column_dimensions["F"].width = 60
    for i, (k, v, h) in enumerate(params, start=1):
        ws.cell(row=r0 + i, column=1, value=k).font = f_b
        c = ws.cell(row=r0 + i, column=2, value=v); c.font, c.fill = f_input, fill_in
        if isinstance(v, str) and not v.startswith("="):
            c.number_format = "@"
        ws.cell(row=r0 + i, column=3, value=h).font = f_sub
    add_table(ws, "tParam", f"A{r0}:C{r0 + len(params)}")
    prow = {k: r0 + i for i, (k, _, _) in enumerate(params, start=1)}
    dname(wb, "pCapaQuai", f"'Paramètres'!$B${prow['Capacité quai expédition (blocs / jour)']}")
    dv = DataValidation(type="list", formula1='"début,fin"', allow_blank=False)
    ws.add_data_validation(dv); dv.add(f"B{prow['Échéance calée sur (début / fin du créneau)']}")

    assert r0 + len(params) < SRC_ROW - 2
    ws.freeze_panes = "A5"

    # équipes et jours (utilisés par les formules du tableau de bord)
    ws = ws_eq
    title(ws, "Équipes, capacités et jours travaillés", "Cellules jaunes modifiables. Utilisées par le tableau de bord (pas besoin d'actualiser).")
    for col_, w_ in zip("ABCDEFGH", [36, 10, 10, 11, 11, 11, 10, 12]):
        ws.column_dimensions[col_].width = w_
    r = 5
    section(ws, r - 1, 1, "Équipes de picking (préparateurs)", 6)
    eq_head = ["Équipe", "Début", "Fin", "Pause début", "Pause fin", "Personnes", "Durée (h)", "Heures / jour"]
    def teams(r, name, rows):
        header_row(ws, r, 1, eq_head)
        for i, (n, d, f, p1, p2, p) in enumerate(rows, start=1):
            rr = r + i
            ws.cell(row=rr, column=1, value=n).font = f_input
            for col, val in ((2, d), (3, f), (4, p1), (5, p2)):
                c = ws.cell(row=rr, column=col, value=val); c.number_format = "hh:mm"; c.font, c.fill = f_input, fill_in
            c = ws.cell(row=rr, column=6, value=p); c.font, c.fill = f_input, fill_in
            c = ws.cell(row=rr, column=7, value=f"=(IF(C{rr}<B{rr},C{rr}+1-B{rr},C{rr}-B{rr})"
                                                 f"-IF(AND(ISNUMBER(D{rr}),ISNUMBER(E{rr})),IF(E{rr}<D{rr},E{rr}+1-D{rr},E{rr}-D{rr}),0))*24")
            c.number_format = "0.00"; c.font = f_b
            c = ws.cell(row=rr, column=8, value=f"=F{rr}*G{rr}"); c.number_format = "0.0"; c.font = f_b
        last = r + len(rows)
        add_table(ws, name, f"A{r}:H{last}")
        return r + 1, last
    a, b = teams(r, "tEquipesPick", [("Matin", time(5, 0), time(12, 30), None, None, 2), ("Après-midi", time(12, 30), time(20, 0), None, None, 2),
                                     ("Journée", time(7, 0), time(15, 16), time(12, 0), time(12, 40), 1)])
    pick_rows = (a, b)
    rs = b + 2
    ws.cell(row=rs, column=1, value="Capacité picking (h / jour travaillé)").font = f_bold
    c = ws.cell(row=rs, column=2, value=f"=SUM(H{a}:H{b})"); c.number_format = "0.0"; c.font = f_bold
    ws.cell(row=rs + 1, column=1, value="Préparateurs sur la journée").font = f_b
    ws.cell(row=rs + 1, column=2, value=f"=SUM(F{a}:F{b})").font = f_b
    ws.cell(row=rs + 2, column=1, value="Durée moyenne d'un poste (h)").font = f_b
    c = ws.cell(row=rs + 2, column=2, value=f"=IF(B{rs + 1}>0,B{rs}/B{rs + 1},7.5)"); c.number_format = "0.0"; c.font = f_b
    dname(wb, "pCapaPick", f"'Équipes'!$B${rs}")
    dname(wb, "pNbPrep", f"'Équipes'!$B${rs + 1}")
    dname(wb, "pHPoste", f"'Équipes'!$B${rs + 2}")

    r = rs + 5
    section(ws, r - 1, 1, "Équipes SILO (caristes)", 6)
    a, b = teams(r, "tEquipesSilo", [("Matin", time(5, 0), time(12, 30), None, None, 1), ("Après-midi", time(12, 30), time(20, 0), None, None, 1),
                                     ("Nuit", time(20, 0), time(3, 30), None, None, 1)])
    silo_rows = (a, b)
    rs2 = b + 2
    ws.cell(row=rs2, column=1, value="Capacité SILO (h / jour travaillé)").font = f_bold
    c = ws.cell(row=rs2, column=2, value=f"=SUM(H{a}:H{b})"); c.number_format = "0.0"; c.font = f_bold
    dname(wb, "pCapaSilo", f"'Équipes'!$B${rs2}")

    r = rs2 + 3
    section(ws, r - 1, 1, "Jours travaillés (1 = oui, 0 = non)", 4)
    header_row(ws, r, 1, ["Jour", "Travaillé"])
    for i, (j, t) in enumerate(zip(["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"], [1, 1, 1, 1, 1, 0, 0]), start=1):
        ws.cell(row=r + i, column=1, value=j).font = f_b
        c = ws.cell(row=r + i, column=2, value=t); c.font, c.fill = f_input, fill_in
    add_table(ws, "tJours", f"A{r}:B{r + 7}")
    dname(wb, "pJours", f"'Équipes'!$B${r + 1}:$B${r + 7}")

    # prévision de fin (aujourd'hui) : comme l'app, on part de l'heure de l'extraction VL06O (ou de maintenant si
    # l'extraction n'est pas du jour) et on enchaîne les heures restantes sur les postes, dans l'ordre des horaires.
    F0 = r + 10
    section(ws, F0 - 1, 1, "Prévision de fin (jour et circuits choisis sur le tableau de bord)", 4)
    vl_at = "INDEX('Paramètres'!$D:$D,MATCH(\"VL06O\",'Paramètres'!$A:$A,0))"
    upto = 'P_Date_chargement,pCritJour,P_Avancement,"A faire",P_Circuit,fCircuit'
    frows = [
        ("Départ du calcul (extraction VL06O)",
         f"=IF(INT(pJour)>TODAY(),INT(pJour),IFERROR(IF(INT({vl_at})=TODAY(),{vl_at},NOW()),NOW()))", "dd/mm hh:mm"),
        ("Picking à faire (h) : jour choisi (+ retards si aujourd'hui)", f"=SUMPRODUCT(SUMIFS(P_Hr_picking,{upto}))", "0.0"),
        ("SILO à faire (h) : jour choisi (+ retards si aujourd'hui)", f"=SUMPRODUCT(SUMIFS(P_Hr_SILO,{upto}))", "0.0"),
        ("Fin picking estimée", None, "ddd hh:mm"),
        ("Fin SILO estimée", None, "ddd hh:mm"),
    ]
    for i, (lab, f, fmt) in enumerate(frows):
        ws.cell(row=F0 + i, column=1, value=lab).font = f_bold if f is None else f_b
        c = ws.cell(row=F0 + i, column=2, value=f); c.number_format = fmt; c.font = f_bold
    T0 = f"(MOD($B${F0},1)*24)"
    # Calcul de la fin (colonnes masquées) : capacité cumulée C(t) = somme des personnes × heures travaillées entre le départ et t
    # (équipes en parallèle, pauses déduites). C(t) est linéaire entre deux bornes (début, fin, pause de chaque équipe) :
    # on cherche l'intervalle où C atteint le travail à faire et on interpole.
    def helper(rows_, work, out_row, c0):
        a_, b_ = rows_
        n = b_ - a_ + 1
        L_ = lambda k: get_column_letter(c0 + k)
        small = Font(name=FONT, size=8, color="A6A6A6")
        for k, h in enumerate(["Début (h)", "Fin (h)", "Pause début (h)", "Pause fin (h)", "Personnes"]):
            c = ws.cell(row=a_ - 1, column=c0 + k, value=h); c.font = Font(name=FONT, size=8, italic=True, color=C_MUTED)
        for rr in range(a_, b_ + 1):
            fx = [f"=B{rr}*24", f"=IF(C{rr}<B{rr},C{rr}+1,C{rr})*24",
                  f"=IF(ISNUMBER(D{rr}),D{rr}*24+IF(D{rr}*24<{L_(0)}{rr},24,0),{L_(0)}{rr})",
                  f"=IF(AND(ISNUMBER(D{rr}),ISNUMBER(E{rr})),E{rr}*24+IF(E{rr}*24<{L_(0)}{rr},24,0),{L_(2)}{rr})", f"=N(F{rr})"]
            for k, f in enumerate(fx):
                c = ws.cell(row=rr, column=c0 + k, value=f); c.number_format = "0.00"; c.font = small
        g0 = c0 + 6                                   # grille des bornes
        G = lambda k: get_column_letter(g0 + k)
        for k, h in enumerate(["Borne (h)", "Capacité cumulée C", "Personnes actives", "Borne suivante", "Fin si dans cet intervalle"]):
            c = ws.cell(row=a_ - 1, column=g0 + k, value=h); c.font = Font(name=FONT, size=8, italic=True, color=C_MUTED)
        bornes = [f"{L_(k)}{rr}" for rr in range(a_, b_ + 1) for k in range(4)] + [T0]
        R0, RN = a_, a_ + len(bornes) - 1
        brg = f"${G(0)}${R0}:${G(0)}${RN}"
        for j, src in enumerate(bornes):
            rr = R0 + j; bc = f"{G(0)}{rr}"
            terms = []
            act = []
            for t in range(a_, b_ + 1):
                hs, he, p1, p2, pe = (f"${L_(k)}${t}" for k in range(5))
                terms.append(f"{pe}*(MAX(0,MIN({he},{bc})-MAX({hs},{T0}))-MAX(0,MIN({p2},{he},{bc})-MAX({p1},{hs},{T0})))")
                act.append(f"{pe}*AND({bc}>={hs},{bc}<{he},NOT(AND({bc}>={p1},{bc}<{p2})))")
            fx = [f"=MAX({src},{T0})", "=" + "+".join(terms), "=" + "+".join(act),
                  f'=IFERROR(1/(1/_xlfn.MINIFS({brg},{brg},">"&{bc})),9E+9)',
                  f'=IF(AND({G(1)}{rr}<{work},{G(2)}{rr}>0),IF({bc}+({work}-{G(1)}{rr})/{G(2)}{rr}<={G(3)}{rr}+1E-9,{bc}+({work}-{G(1)}{rr})/{G(2)}{rr},""),"")']
            for k, f in enumerate(fx):
                c = ws.cell(row=rr, column=g0 + k, value=f); c.number_format = "0.00"; c.font = small
        for k in range(g0 + 5 - c0):
            ws.column_dimensions[get_column_letter(c0 + k)].hidden = True
        crg = f"{G(1)}{R0}:{G(1)}{RN}"; frg = f"{G(4)}{R0}:{G(4)}{RN}"
        fin = (f'=IF({work}<=0,"Rien à faire",IF(COUNT({frg})=0,"Au-delà des équipes (+"&FIXED({work}-MAX({crg}),1)&" h)",'
               f'INT($B${F0})+MIN({frg})/24))')
        ws.cell(row=out_row, column=2, value=fin)
    helper(pick_rows, f"$B${F0 + 1}", F0 + 3, 10)
    helper(silo_rows, f"$B${F0 + 2}", F0 + 4, 22)
    pass  # (note retirée)
    dname(wb, "pFinPick", f"'Équipes'!$B${F0 + 3}")
    dname(wb, "pFinSilo", f"'Équipes'!$B${F0 + 4}")

    # ---------------- Collage affrètement (plage libre nommée rAffretement : avec ou sans en-têtes, colonnes dans n'importe quel ordre)
    ws = ws_aff
    title(ws, "Collage de la base affrètement")
    AFF_H, AFF_N, AFF_W = 12, 3000, 30           # ligne des en-têtes, lignes de données, colonnes de la plage
    steps = [
        ("1.", "Dans Access, ouvrez l'export de la base affrètement, cliquez sur le coin en haut à gauche de la feuille de données (tout sélectionner), puis Ctrl+C."),
        ("2.", f"Cliquez sur le bouton « Coller depuis Access et actualiser » ci-dessus : il efface l'ancien collage, colle en A{AFF_H} avec les en-têtes et relit tout."),
        ("3.", f"Sans le bouton (fichier .xlsx) : cliquez sur A{AFF_H}, Ctrl+Maj+Fin, Suppr, puis Ctrl+V en A{AFF_H}, puis Données > Actualiser tout."),
        ("4.", "Les colonnes sont reconnues par leur nom, dans n'importe quel ordre. Le nombre de livraisons reconnues s'affiche ci-contre."),
    ]
    for i, (n_, t_) in enumerate(steps):
        ws.cell(row=6 + i, column=1, value=n_).font = f_bold
        c = ws.cell(row=6 + i, column=2, value=t_); c.font = f_b
    ws.cell(row=10, column=2, value=f"Sans en-têtes : collez en A{AFF_H + 1}, colonnes dans l'ordre de la ligne {AFF_H} (export complet). La ligne de totaux et les lignes vides sont ignorées. Plage lue : A{AFF_H}:{get_column_letter(AFF_W)}{AFF_H + AFF_N}.").font = f_sub
    ws["I2"] = "Lignes collées"; ws["I2"].font = f_b
    ws["J2"] = f"=MAX(0,COUNTA(A{AFF_H}:A{AFF_H + AFF_N})-1)"; ws["J2"].font = f_bold
    ws["I3"] = "Livraisons reconnues"; ws["I3"].font = f_b
    ws["J3"] = '=IFERROR(INDEX(\'Paramètres\'!$F:$F,MATCH("Affrètement (collage)",\'Paramètres\'!$A:$A,0)),"Actualiser")'; ws["J3"].font = f_bold
    ws["I4"] = "(après actualisation)"; ws["I4"].font = f_sub
    aff_cols = ["affret", "Prep", "Code Depot", "Liv", "Date enlevement", "code transporteur", "Nom transporteur", "CodeClient",
                "nom", "ville", "rue", "rue 4", "cp", "NbPalettes_Ent", "NbCouches_Ent", "NbColis_Detail", "NbCartons_PK",
                "poids taxable", "Pds brut", "blocs", "Palettes", "commentaires"]
    widths = [8, 9, 10, 13, 14, 10, 24, 11, 30, 18, 24, 16, 8, 10, 10, 10, 10, 10, 10, 8, 9, 40]
    header_row(ws, AFF_H, 1, aff_cols, widths)
    ws.column_dimensions["B"].width = 9
    for cc in range(1, AFF_W + 1):
        ws.cell(row=AFF_H - 1, column=cc).fill = fill_in
    ws.cell(row=AFF_H - 1, column=1, value=f"▼ Collez en A{AFF_H} (avec les en-têtes) ▼").font = Font(name=FONT, bold=True, color="9C5700")
    for rr in range(AFF_H + 1, AFF_H + 51):
        ws.cell(row=rr, column=5).number_format = FMT["date"]
    dname(wb, "rAffretement", f"'Collage affrètement'!$A${AFF_H}:${get_column_letter(AFF_W)}${AFF_H + AFF_N}")
    ws.freeze_panes = f"A{AFF_H + 1}"

    # ---------------- Collage LIKP
    ws = ws_likp
    title(ws, "Heures de chargement (LIKP)",
          "Collez ici les livraisons et leurs date / heure de chargement, ou saisissez l'heure d'une livraison sans créneau. Ce tableau est prioritaire sur le fichier LIKP.")
    ws["A3"] = "Exemple de ligne : 80012345 · 01/10/2026 · 08:00 (début du créneau 8h–10h). Les heures « 00:00 » sont ignorées."; ws["A3"].font = f_sub
    data_table(ws, "tLIKP", 4, 1, ["Livraison", "Date de chargement", "Heure de chargement", "Itinéraire"], None,
               [16, 20, 20, 14], input_cols=(0, 1, 2, 3), fmts={0: "@", 1: FMT["date"], 2: "hh:mm"})
    ws.freeze_panes = "A5"

    # ---------------- Listes
    ws = ws_lst
    title(ws, "Listes", "Mots-clés et correspondances modifiables. Comparaison sans espaces ni casse : « Plateforme38 » = « PLATEFORME 38 ».")
    data_table(ws, "tInterco", 4, 1, ["Mot-clé interco"], [["PLATEFORME 38"], ["COMPANS"], ["MCCORMICK"]], [22], input_cols=(0,))
    data_table(ws, "tDepotsExt", 4, 3, ["Code dépôt départ direct"], [["540"]], [24], input_cols=(0,), fmts={0: "@"})
    data_table(ws, "tClientsExt", 4, 5, ["Client départ direct (mot-clé)"], [["COLRUYT"]], [28], input_cols=(0,))
    data_table(ws, "tCreneauxClients", 4, 7, ["Client (mot-clé)", "Début", "Fin", "Prêt pour (début / fin)"],
               [["PLATEFORME 38", time(6, 0), time(8, 0), "début"], ["COMPANS", time(6, 0), time(15, 0), "fin"]],
               [20, 9, 9, 22], input_cols=(0, 1, 2, 3), fmts={1: "hh:mm", 2: "hh:mm"})
    ws.cell(row=3, column=7, value="Créneaux fixes : prioritaires sur la LIKP.").font = f_sub
    data_table(ws, "tSansPicking", 4, 18, ["Client sans picking : tout en SILO (mot-clé)"], [[""]], [34], input_cols=(0,))
    ws.cell(row=3, column=18, value="Facultatif. Pas de picking pour ces clients : palettes SILO arrondies au-dessus (palette incomplète comprise).").font = f_sub
    data_table(ws, "tTransporteurs", 4, 12, ["Code", "Transporteur"], [[k, v] for k, v in transp], [8, 34], input_cols=(0, 1))
    ws.cell(row=3, column=12, value="Utilisé si l'export n'a pas le nom du transporteur.").font = f_sub
    mags = sorted(ref["magasins"].items())
    data_table(ws, "tMagasins", 4, 15, ["Magasin", "Lieu"], [[k, v] for k, v in mags], [10, 16], input_cols=(0, 1), fmts={0: "@"})

    # ---------------- Référentiels intégrés
    ws = ws_art
    title(ws, "Référentiel articles (intégré)", f"Extrait du Fichier Article du {ref['date']} (UQA = PAL, hors ROH et ZNVM). Remplacé par le fichier si le paramètre « Fichier Article » est renseigné.")
    arts = sorted(ref["articles"].items(), key=lambda kv: kv[0])
    data_table(ws, "tArticles", 4, 1, ["Article", "TyAr", "UQA", "UQ", "UQ/PAL", "Marque", "Format"],
               [[k, v[0], v[1], v[2], v[3], v[4], v[5]] for k, v in arts], [20, 8, 7, 7, 9, 18, 14], fmts={0: "@"})
    ws.freeze_panes = "A5"
    ws = ws_mlgt
    title(ws, "Emplacements de picking MLGT (intégré)", "Remplacé par le fichier si le paramètre « Fichier MLGT » est renseigné.")
    data_table(ws, "tMLGT", 4, 1, ["Article", "Emplacement"], [[k, v] for k, v in sorted(ref["mlgt"].items())], [20, 16], fmts={0: "@"})
    ws.freeze_panes = "A5"

    # ---------------- Tableaux chargés par Power Query
    qinfo = {}
    for q in LOADED:
        ws = ws_q[q] if q in ws_q else ws_par
        cols = qcols[q]
        r1, c1 = LOAD_AT.get(q, (1, 1))
        for i, (cn, ct) in enumerate(cols, start=c1):
            c = ws.cell(row=r1, column=i, value=cn)
            c.font = f_bold
            f = fmt_for(cn, ct)
            if f:
                ws.cell(row=r1 + 1, column=i).number_format = f
            if q != "Sources":
                ws.column_dimensions[get_column_letter(i)].width = max(10, min(28, len(cn) + 3))
        if q == "Planning":
            ws.column_dimensions[get_column_letter(len(cols))].width = 60
        ref_ = f"{get_column_letter(c1)}{r1}:{get_column_letter(c1 + len(cols) - 1)}{r1 + 1}"
        add_table(ws, q, ref_, "TableStyleMedium2")
        if q != "Sources":
            ws.freeze_panes = "B2" if q != "Planning" else "D2"
        qinfo[q] = {"sheet": LOAD_SHEET[q], "cols": [c for c, _ in cols], "ref": ref_}

    # noms de colonnes (plages entières : insensibles au nombre de lignes chargées)
    L = {cn: f"'Livraisons'!${get_column_letter(i)}:${get_column_letter(i)}" for i, (cn, _) in enumerate(qcols["Livraisons"], start=1)}
    PL = {cn: f"'Planning'!${get_column_letter(i)}:${get_column_letter(i)}" for i, (cn, _) in enumerate(qcols["Planning"], start=1)}

    def nm(prefix, cn):
        s = cn
        for a_, b_ in (("É", "E"), ("é", "e"), ("è", "e"), ("ê", "e"), ("à", "a"), ("ô", "o"), ("ç", "c"), ("°", "")):
            s = s.replace(a_, b_)
        return prefix + re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")
    used_L = ["Date chargement", "Dans les totaux", "Statut prépa", "Nb postes", "Colis", "Pal SILO", "Pal SILO à faire",
              "Colis picking", "Colis picking à faire", "Hr SILO", "Hr SILO à faire", "Hr picking", "Hr picking à faire",
              "Source créneau", "Affrétée", "Palettes prévues", "Blocs prévus", "Poids brut (kg)", "Interco", "Postes sans fiche article", "Échéance prépa", "Circuit"]
    # colonnes de Livraisons lues ligne à ligne par la feuille Planning détaillé (via la feuille masquée _PD)
    dname(wb, "L_Nb", "MAX(2,COUNTA('Livraisons'!$H:$H))")
    DL = {}
    for cn in ("Date chargement", "Créneau", "Début créneau", "Fin créneau", "Échéance prépa", "Livraison", "Client", "Ville", "Circuit",
               "Statut prépa", "Statut OT", "Colis", "Colis picking à faire", "Hr picking à faire", "Pal SILO à faire", "Hr SILO à faire",
               "Avancement", "Transporteur", "Palettes prévues", "Blocs prévus"):
        col_ = L[cn].split("!")[1].split(":")[0]
        DL[cn] = nm("DL_", cn); dname(wb, DL[cn], L[cn])
    N = {}
    for cn in used_L:
        N[cn] = nm("L_", cn); dname(wb, N[cn], L[cn])
    dname(wb, "PL_Date", PL["Date chargement"]); dname(wb, "PL_Cle", PL["Clé"])
    PR = {cn: f"'Préparation'!${get_column_letter(i)}:${get_column_letter(i)}" for i, (cn, _) in enumerate(qcols["Preparation"], start=1)}
    P_ = {}
    for cn in ("Date chargement", "Circuit", "Avancement", "Avancement SILO", "Colis", "Colis picking", "Pal SILO", "Hr picking", "Hr SILO"):
        P_[cn] = nm("P_", cn); dname(wb, P_[cn], PR[cn])

    # ---------------- Thème 4 : bandeau blanc, filet bleu, bandeau clair (sélecteurs)
    NAVY, BLEU, CLAIR = "1F3A5F", "2F5D8A", "EEF3F9"
    def bandeau(ws, texte, last_col, row_sub=False):
        ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90
        ws.row_dimensions[1].height = 36; ws.row_dimensions[2].height = 4
        c = ws["B1"]; c.value = texte; c.font = Font(name=FONT, size=18, bold=True, color=NAVY)
        c.alignment = Alignment(vertical="center")
        for ci in range(1, last_col + 1):
            ws.cell(row=2, column=ci).fill = PatternFill("solid", fgColor=BLEU)
            if row_sub:
                ws.cell(row=3, column=ci).fill = PatternFill("solid", fgColor=CLAIR)
                ws.cell(row=3, column=ci).border = Border(bottom=Side(style="thin", color=C_SECTION))
    sel_font = Font(name=FONT, size=13, bold=True, color="0000FF")
    lab_font = Font(name=FONT, size=10, color=C_MUTED)
    def selecteur(ws, rng):
        a = rng.split(":")[0]
        if ":" in rng:
            ws.merge_cells(rng)
        for row_ in ws[rng] if ":" in rng else [[ws[a]]]:
            for x in row_:
                x.fill = fill_in; x.border = box
        ws[a].font = sel_font; ws[a].alignment = Alignment(horizontal="center", vertical="center")

    # ---------------- Détail semaine : toute la matrice jour par jour (semaine et circuit choisis sur le tableau de bord)
    ws = ws_det
    bandeau(ws, "Détail semaine", 10)
    ws["B4"] = "Semaine du"; ws["B4"].font = lab_font; ws["B4"].alignment = Alignment(horizontal="right")
    ws["C4"] = "='Tableau de bord'!$F$1"; ws["C4"].number_format = "dd/mm/yyyy"; ws["C4"].font = f_bold
    ws["D4"] = '="Sem. "&WEEKNUM(C4,21)'; ws["D4"].font = f_bold
    ws["E4"] = "Circuit"; ws["E4"].font = lab_font; ws["E4"].alignment = Alignment(horizontal="right")
    ws["F4"] = '=IF(fCircuitTexte="","Tous",fCircuitTexte)'; ws["F4"].font = f_bold
    D0 = 7                      # ligne des en-têtes de jours
    days = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"]
    DC = [get_column_letter(3 + i) for i in range(7)]   # C..I
    WK = "J"
    for col, w in zip("ABCDEFGHIJK", [2, 40, 10.5, 10.5, 10.5, 10.5, 10.5, 9, 9, 12, 3]):
        ws.column_dimensions[col].width = w

    crit = lambda d: f'L_Date_chargement,{d}$%d,L_Dans_les_totaux,"Oui",L_Circuit,fCircuit' % (D0 + 1)
    rows = []          # (label, formula(col) or None for section, fmt, week mode, key)
    def S(lab): rows.append((lab, None, None, None, None))
    def R(key, lab, f, fmt=FMT["int"], wk="sum"): rows.append((lab, f, fmt, wk, key))
    cnt = lambda extra="": (lambda d: f"=COUNTIFS({crit(d)}{extra})")
    sm = lambda col, extra="": (lambda d: f"=SUMIFS({N[col]},{crit(d)}{extra})")
    H1 = "0.0"
    # activité de préparation : lignes VL06O (onglet Préparation), par date de chargement VL06O, comme l'app
    critp = lambda d: f'P_Date_chargement,{d}$%d,P_Circuit,fCircuit' % (D0 + 1)
    pm = lambda col, afaire=False, extra="": (lambda d: f'=SUMIFS({P_[col]},{critp(d)}{extra}' + (',P_Avancement,"A faire")' if afaire else ")"))
    S("Picking : reste à faire (VL06O)")
    R("cpr", "Colis picking à faire", pm("Colis picking", True))
    R("hpr", "Heures picking à faire", pm("Hr picking", True), H1)
    R("cp", "Colis picking (total du jour)", pm("Colis picking"))
    R("hp", "Heures picking (total du jour)", pm("Hr picking"), H1)
    R("hpf", "Heures picking faites", lambda d: f"={d}{{hp}}-{d}{{hpr}}", H1)
    R("capp", "Capacité picking (h)", lambda d: f"=IF({d}${D0 + 2}=1,pCapaPick,0)", H1)
    R("tp", "Taux de charge picking", lambda d: f'=IF({d}{{capp}}>0,{d}{{hp}}/{d}{{capp}},"–")', FMT["pct"], "rate:hp:capp")
    R("need", "Préparateurs nécessaires", lambda d: f"=IF(pHPoste>0,{d}{{hp}}/pHPoste,0)", H1)
    R("dur", "Durée picking avec l'équipe (h)", lambda d: f"=IF(pNbPrep>0,{d}{{hp}}/pNbPrep,0)", H1)
    S("SILO : reste à faire (VL06O)")
    R("palr", "Palettes SILO à faire", pm("Pal SILO", True))
    R("hsr", "Heures SILO à faire", pm("Hr SILO", True), H1)
    R("pal", "Palettes SILO (total du jour)", pm("Pal SILO"))
    R("hs", "Heures SILO (total du jour)", pm("Hr SILO"), H1)
    R("hsf", "Heures SILO faites", lambda d: f"={d}{{hs}}-{d}{{hsr}}", H1)
    R("caps", "Capacité SILO (h)", lambda d: f"=IF({d}${D0 + 2}=1,pCapaSilo,0)", H1)
    R("ts", "Taux de charge SILO", lambda d: f'=IF({d}{{caps}}>0,{d}{{hs}}/{d}{{caps}},"–")', FMT["pct"], "rate:hs:caps")
    R("av", "Avancement (heures faites)", lambda d: f'=IF(({d}{{hs}}+{d}{{hp}})>0,1-({d}{{hsr}}+{d}{{hpr}})/({d}{{hs}}+{d}{{hp}}),"–")', FMT["pct"], "av")
    S("Livraisons à charger (jour de chargement LIKP)")
    R("liv", "Livraisons à charger", cnt())
    R("pretes", "dont prêtes (terminées ou expédiées)", lambda d: f'=COUNTIFS({crit(d)},L_Statut_prepa,"Terminée")+COUNTIFS({crit(d)},L_Statut_prepa,"Expédiée")')
    R("encours", "dont en cours", cnt(',L_Statut_prepa,"En cours"'))
    R("noncom", "dont non commencées", cnt(',L_Statut_prepa,"Non commencée"'))
    S("Expéditions prévues (base affrètement)")
    R("blocs", "Blocs prévus", sm("Blocs prévus"))
    R("capq", "Capacité quai expédition (blocs)", lambda d: f"=IF({d}${D0 + 2}=1,pCapaQuai,0)")
    R("tq", "Taux d'occupation du quai", lambda d: f'=IF({d}{{capq}}>0,{d}{{blocs}}/{d}{{capq}},"–")', FMT["pct"], "rate:blocs:capq")
    R("palp", "Palettes prévues", sm("Palettes prévues"))
    S("Créneaux de chargement (LIKP)")
    R("likp", "Livraisons avec heure LIKP", cnt(',L_Source_creneau,"LIKP"'))
    R("fixe", "Livraisons à créneau fixe client", cnt(',L_Source_creneau,"Créneau fixe*"'))
    R("sans", "Livraisons sans créneau (échéance estimée)", lambda d: f'=COUNTIFS({crit(d)},L_Source_creneau,"Sans créneau")+COUNTIFS({crit(d)},L_Source_creneau,"LIKP sans heure")')
    R("nbc", "Créneaux de chargement (tous circuits)", lambda d: f"=COUNTIFS(PL_Date,{d}${D0 + 1})")
    S("Détail des volumes")
    R("postes", "Postes VL06O", lambda d: f"=COUNTIFS({critp(d)})")
    R("colis", "Colis VL06O", pm("Colis"))
    R("aff", "Livraisons affrétées", cnt(',L_Affretee,"Oui"'))
    R("naff", "Livraisons non affrétées (VL06O seule)", cnt(',L_Affretee,"Non"'))
    R("poids", "Poids prévu (t)", lambda d: f"=SUMIFS({N['Poids brut (kg)']},{crit(d)})/1000", "#,##0.0")
    R("interco", "Envois interco (livraisons)", cnt(',L_Interco,"Oui"'))
    R("ext", "Départs directs (hors totaux)", lambda d: f'=COUNTIFS(L_Date_chargement,{d}${D0 + 1},L_Dans_les_totaux,"Non",L_Circuit,fCircuit)')
    # détail par circuit (priorité VL06O : 1 Entrepot, 2 GMS, 3 Export, 4 Allotie, 6 MDD, 9 Interco)
    for col_, af_, titre, unit in (("Colis picking", True, "Picking par circuit : colis à faire", "colis"),
                                   ("Hr picking", True, "Picking par circuit : heures à faire", "h"),
                                   ("Pal SILO", True, "SILO par circuit : palettes à faire", "pal"),
                                   ("Hr SILO", True, "SILO par circuit : heures à faire", "h"),
                                   ("Hr picking", False, "Picking par circuit : heures totales", "h"),
                                   ("Hr SILO", False, "SILO par circuit : heures totales", "h")):
        S(titre)
        for circ in CIRCUITS[1:]:
            R(f"{col_}|{af_}|{circ}", f"{circ} ({unit})", pm(col_, af_, f',P_Circuit,"{circ}"'), H1 if unit == "h" else FMT["int"])

    rowof = {}
    r = D0 + 3
    for lab, f, fmt, wk, key in rows:
        if key:
            rowof[key] = r
        r += 1

    # ---- en-tête du tableau semaine
    sec_row = D0 - 1
    ws.cell(row=sec_row, column=2, value="Semaine jour par jour").font = f_sec
    pass  # (note retirée)
    header_row(ws, D0, 2, ["Indicateur"] + days + ["Semaine"])
    for col, w in zip("ABCDEFGHIJK", [2, 40, 10.5, 10.5, 10.5, 10.5, 10.5, 9, 9, 12, 3]):
        ws.column_dimensions[col].width = w
    for i, col in enumerate(DC):
        c = ws[f"{col}{D0 + 1}"]; c.value = f"=$C$4+{i}"; c.number_format = "dd/mm"; c.font = f_bold; c.alignment = Alignment(horizontal="center")
    ws[f"B{D0 + 1}"] = "Date"; ws[f"B{D0 + 1}"].font = f_bold
    ws[f"B{D0 + 2}"] = "Jour travaillé"; ws[f"B{D0 + 2}"].font = f_sub
    for i, col in enumerate(DC):
        c = ws[f"{col}{D0 + 2}"]; c.value = f"=INDEX(pJours,{i + 1})"; c.font = f_sub; c.alignment = Alignment(horizontal="center")
    ws[f"{WK}{D0 + 2}"] = f"=SUM(C{D0 + 2}:I{D0 + 2})"; ws[f"{WK}{D0 + 2}"].font = f_sub
    # aujourd'hui surligné dans l'en-tête
    ws.conditional_formatting.add(f"C{D0 + 1}:I{D0 + 1}", FormulaRule(formula=[f"C${D0 + 1}=TODAY()"],
        font=Font(bold=True, color="FFFFFF"), fill=PatternFill("solid", bgColor="ED7D31")))

    # ---- lignes
    r = D0 + 3
    rate_rows = []
    key_font = Font(name=FONT, size=10, bold=True, color=C_TITLE)
    KEYS = {"liv", "hpr", "hsr", "blocs"}
    for lab, f, fmt, wk, key in rows:
        if f is None:
            for cc in range(2, 11):
                ws.cell(row=r, column=cc).fill = fill_sec
            ws.cell(row=r, column=2, value=lab).font = f_sec
            r += 1; continue
        ws.cell(row=r, column=2, value=lab).font = key_font if key in KEYS else f_b
        ws.cell(row=r, column=2).border = box
        for col in DC:
            expr = f(col).replace("{{", "{").replace("}}", "}")
            expr = re.sub(r"\{(\w+)\}", lambda m: str(rowof[m.group(1)]), expr)
            c = ws[f"{col}{r}"]; c.value = expr; c.number_format = fmt; c.border = box
            c.font = key_font if key in KEYS else f_b
        c = ws[f"{WK}{r}"]
        if wk == "sum":
            c.value = f"=SUM(C{r}:I{r})"
        elif wk == "av":
            c.value = f'=IF(({WK}{rowof["hs"]}+{WK}{rowof["hp"]})>0,1-({WK}{rowof["hsr"]}+{WK}{rowof["hpr"]})/({WK}{rowof["hs"]}+{WK}{rowof["hp"]}),"–")'
        else:
            _, a_, b_ = wk.split(":")
            c.value = f'=IF({WK}{rowof[b_]}>0,{WK}{rowof[a_]}/{WK}{rowof[b_]},"–")'
        c.number_format = fmt; c.font = f_bold; c.fill = fill_tot; c.border = box
        if key in ("ts", "tp", "tq"):
            rate_rows.append(r)
        r += 1
    last_row = r - 1
    RED, ORANGE, GREEN = ("FFC7CE", "9C0006"), ("FFEB9C", "9C5700"), ("C6EFCE", "006100")
    for rr in rate_rows:
        rng = f"C{rr}:{WK}{rr}"
        ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["1"], font=Font(name=FONT, bold=True, color=RED[1]), fill=PatternFill("solid", bgColor=RED[0])))
        ws.conditional_formatting.add(rng, CellIsRule(operator="between", formula=["0.85", "1"], font=Font(name=FONT, color=ORANGE[1]), fill=PatternFill("solid", bgColor=ORANGE[0])))
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0.85"], font=Font(name=FONT, color=GREEN[1]), fill=PatternFill("solid", bgColor=GREEN[0])))
    ws.conditional_formatting.add(f"C{rowof['av']}:{WK}{rowof['av']}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="63BE7B"))
    # jours non travaillés grisés
    ws.conditional_formatting.add(f"C{D0 + 3}:I{last_row}", FormulaRule(formula=[f"C${D0 + 2}=0"], font=Font(color="A6A6A6")))
    # week-end replié (groupe de colonnes)
    ws.column_dimensions.group("H", "I", hidden=True, outline_level=1)
    ws.sheet_properties.outlinePr.summaryRight = True
    helper = {}
    hr_ = last_row + 3
    pass  # (note retirée)
    for key in ("capp", "caps", "capq"):
        ws.cell(hr_, 2, f"=B{rowof[key]}")
        for ci in range(3, 10):
            L_ = get_column_letter(ci)
            ws.cell(hr_, ci, f"=IF(N({L_}{rowof[key]})>0,{L_}{rowof[key]},NA())")
        for ci in range(2, 10):
            ws.cell(hr_, ci).font = Font(name=FONT, size=8, color="FFFFFF")
        helper[key] = hr_; hr_ += 1
    ws.conditional_formatting.add(f"C{last_row + 3}:I{hr_ - 1}",
        FormulaRule(formula=[f"ISNA(C{last_row + 3})"], font=Font(color="FFFFFF")))
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.freeze_panes = f"C{D0 + 3}"

    # ---------------- Tableau de bord (thème 4, maquette A)
    ws = ws_dash
    DS = "'Détail semaine'!"
    bandeau(ws, "Flux Hebdo Dépôt", 21)
    for col, w in zip("ABCDEFGHIJKLMNOPQRSTU", [2, 28, 22, 2, 26] + [10] * 7 + [11, 2] + [11] * 7):
        ws.column_dimensions[col].width = w
    ws["E1"] = "Semaine du"; ws["E1"].font = lab_font; ws["E1"].alignment = Alignment(horizontal="right", vertical="center")
    selecteur(ws, "F1:G1"); ws["F1"] = "=TODAY()-WEEKDAY(TODAY(),3)"; ws["F1"].number_format = "dd/mm/yyyy"
    ws["H1"] = '="Sem. "&WEEKNUM(F1,21)'; ws["H1"].font = Font(name=FONT, size=12, bold=True, color=NAVY)
    ws["H1"].alignment = Alignment(horizontal="center", vertical="center")
    ws["I1"] = "Circuit"; ws["I1"].font = lab_font; ws["I1"].alignment = Alignment(horizontal="right", vertical="center")
    selecteur(ws, "J1"); ws["J1"] = "Tous"
    for k in range(9):      # lundis de S-4 à S+4 (colonne AZ masquée)
        c = ws.cell(row=1 + k, column=52, value=f"=TODAY()-WEEKDAY(TODAY(),3)+{7 * (k - 4)}"); c.number_format = "dd/mm/yyyy"
    ws.column_dimensions["AZ"].hidden = True
    dvw = DataValidation(type="list", formula1="$AZ$1:$AZ$9", allow_blank=False, showErrorMessage=False)
    ws.add_data_validation(dvw); dvw.add("F1")
    dvc = DataValidation(type="list", formula1=f'"{",".join(CIRCUITS)}"', allow_blank=False)
    dvc.error = "Choisissez un circuit dans la liste"; ws.add_data_validation(dvc); dvc.add("J1")
    # jour suivi (tuiles du jour, bloc Aujourd'hui, reste par circuit, fin estimée) : liste des 14 jours dès le lundi en cours (colonne BA masquée)
    ws["M1"] = "Jour"; ws["M1"].font = lab_font; ws["M1"].alignment = Alignment(horizontal="right", vertical="center")
    selecteur(ws, "O1:P1"); ws["O1"] = "=TODAY()"; ws["O1"].number_format = "ddd dd/mm"
    for k in range(14):
        c = ws.cell(row=1 + k, column=53, value=f"=TODAY()-WEEKDAY(TODAY(),3)+{k}"); c.number_format = "ddd dd/mm"
    ws.column_dimensions["BA"].hidden = True
    dvj = DataValidation(type="list", formula1="$BA$1:$BA$14", allow_blank=False, showErrorMessage=False)
    ws.add_data_validation(dvj); dvj.add("O1")
    dname(wb, "pJour", "'Tableau de bord'!$O$1")
    # jour du jour : ce jour + les retards ; autre jour : ce jour seulement
    ws["BA20"] = '=IF(INT(pJour)=TODAY(),"<="&INT(pJour),"="&INT(pJour))'
    dname(wb, "pCritJour", "'Tableau de bord'!$BA$20")
    ws.conditional_formatting.add("O1", FormulaRule(formula=["INT($O$1)<>TODAY()"], fill=PatternFill("solid", bgColor="FCE4D6")))
    # filtres cochés (boutons Entrepot / MDD / Export / Interco) : AY14:AY17 = "Oui" ; sans case cochée, la liste Circuit (J1) s'applique
    FILTRES = ["Entrepot", "MDD", "Export", "Interco"]
    nb_coche = 'COUNTIF($AY$14:$AY$17,"Oui")'
    for k, c_ in enumerate(FILTRES):
        r_ = 14 + k
        ws.cell(r_, 51, "")
        if k == 0:
            ws.cell(r_, 52, f'=IF({nb_coche}=0,IF($J$1="Tous","<>(tous)",$J$1),IF($AY${r_}="Oui","{c_}","(aucun)"))')
        else:
            ws.cell(r_, 52, f'=IF($AY${r_}="Oui","{c_}","(aucun)")')
    ws["AZ18"] = (f'=IF({nb_coche}=0,IF($J$1="Tous","",$J$1),MID(' +
                  "&".join(f'IF($AY${14 + k}="Oui"," + {c_}","")' for k, c_ in enumerate(FILTRES)) + ',4,99))')
    ws.column_dimensions["AY"].hidden = True
    dname(wb, "fCircuit", "'Tableau de bord'!$AZ$14:$AZ$17")
    dname(wb, "fCircuitTexte", "'Tableau de bord'!$AZ$18")
    ws.row_dimensions[3].height = 26
    ws["Q3"] = '=IF(fCircuitTexte="","Tous circuits","Circuits : "&fCircuitTexte)'; ws["Q3"].font = Font(name=FONT, size=10, bold=True, color=NAVY)
    ws["Q3"].alignment = Alignment(vertical="center", indent=1)
    ws["E3"] = "Filtres"; ws["E3"].font = lab_font; ws["E3"].alignment = Alignment(horizontal="right", vertical="center")
    ws.conditional_formatting.add("J1", FormulaRule(formula=[f"{nb_coche}>0"], font=Font(color="A6A6A6")))
    W = lambda key: f"{DS}${WK}${rowof[key]}"          # total semaine d'une ligne du détail

    # ---- 5 tuiles : titre, valeur, barre, détail
    TY = 4
    tile_fill = PatternFill("solid", fgColor=CLAIR)
    edge = Side(style="medium", color="FFFFFF")
    tday = 'L_Date_chargement,INT(pJour),L_Dans_les_totaux,"Oui",L_Circuit,fCircuit'
    pas_pret = 'L_Statut_prepa,"<>Terminée",L_Statut_prepa,"<>Expédiée"'
    late_f = f'=COUNTIFS({tday},{pas_pret},L_Echeance_prepa,"<"&NOW())'
    # reste à faire (lignes VL06O non terminées) d'aujourd'hui et des jours passés
    pp = 'P_Date_chargement,pCritJour,P_Avancement,"A faire",P_Circuit,fCircuit'
    pt = 'P_Date_chargement,INT(pJour),P_Circuit,fCircuit'
    fin_txt = lambda nm_: f'IF(ISNUMBER({nm_}),IF(INT({nm_})=INT(pJour),TEXT({nm_},"hh:mm"),{jtxt(nm_, False)}&" "&TEXT({nm_},"hh:mm")),{nm_})'
    av_jour = lambda col: f'IF(SUMIFS({col},{pt})>0,1-SUMIFS({col},{pt},P_Avancement,"A faire")/SUMIFS({col},{pt}),0)'
    tous = '""'
    tiles = [
        ("B", "C", f'="PICKING RESTANT · "&IF(INT(pJour)=TODAY(),"AUJOURD\'HUI + RETARD",UPPER({jtxt("pJour")}))', f"=SUMIFS(P_Colis_picking,{pp})", '#,##0 "colis"', av_jour("P_Hr_picking"),
         f'=FIXED(SUMIFS(P_Hr_picking,{pp}),1)&" h à faire · fin "&{fin_txt("pFinPick")}&{tous}', None,
         ('AND(ISTEXT(pFinPick),LEFT(pFinPick,2)="Au")', "TRUE")),
        ("E", "G", f'="SILO RESTANT · "&IF(INT(pJour)=TODAY(),"AUJOURD\'HUI + RETARD",UPPER({jtxt("pJour")}))', f"=SUMIFS(P_Pal_SILO,{pp})", '#,##0 "pal"', av_jour("P_Hr_SILO"),
         f'=FIXED(SUMIFS(P_Hr_SILO,{pp}),1)&" h à faire · fin "&{fin_txt("pFinSilo")}&{tous}', None,
         ('AND(ISTEXT(pFinSilo),LEFT(pFinSilo,2)="Au")', "TRUE")),
        ("H", "M", "PICKING RESTANT · SEMAINE", f'={W("cpr")}', '#,##0 "colis"', f'IF({W("hp")}>0,{W("hpf")}/{W("hp")},0)',
         f'=FIXED({W("hpr")},1)&" h à faire · total "&FIXED({W("hp")},1)&" h"&IF(ISNUMBER({W("tp")})," · "&FIXED({W("tp")}*100,0)&" % capa.","")', W("tp"), None),
        ("O", "Q", "SILO RESTANT · SEMAINE", f'={W("palr")}', '#,##0 "pal"', f'IF({W("hs")}>0,{W("hsf")}/{W("hs")},0)',
         f'=FIXED({W("hsr")},1)&" h à faire · total "&FIXED({W("hs")},1)&" h"&IF(ISNUMBER({W("ts")})," · "&FIXED({W("ts")}*100,0)&" % capa.","")', W("ts"), None),
        ("R", "T", "LIVRAISONS PRÊTES · SEMAINE", f'=IF({W("liv")}>0,{W("pretes")}/{W("liv")},"–")', FMT["pct"], "self",
         f'={W("pretes")}&" / "&{W("liv")}&" · "&{W("noncom")}&" non commencées"', None, None),
    ]
    for c0, c1, lab, val, fmt, bar_, sub, rate, alert in tiles:
        for rr, txt, font, h in ((TY, lab, Font(name=FONT, size=9, bold=True, color=C_MUTED), 18),
                                 (TY + 1, val, Font(name=FONT, size=24, bold=True, color=NAVY), 36),
                                 (TY + 2, None, None, 9),
                                 (TY + 3, sub, Font(name=FONT, size=9, color=C_MUTED), 18)):
            ws.row_dimensions[rr].height = h
            if c0 != c1:
                ws.merge_cells(f"{c0}{rr}:{c1}{rr}")
            cell = ws[f"{c0}{rr}"]
            if rr == TY + 2:
                if bar_:
                    cell.value = f"=IF(ISNUMBER({c0}{TY + 1}),{c0}{TY + 1},0)" if bar_ == "self" else f"=IF(ISNUMBER({bar_}),MIN(1,{bar_}),0)"
                    cell.number_format = ";;;"
            else:
                cell.value = txt; cell.font = font
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1, shrink_to_fit=(rr != TY + 1))
                if rr == TY + 1:
                    cell.number_format = fmt
            for ci in range(column_index_from_string(c0), column_index_from_string(c1) + 1):
                x = ws.cell(row=rr, column=ci); x.fill = tile_fill; x.border = Border(left=edge, right=edge)
        if bar_:
            ws.conditional_formatting.add(f"{c0}{TY + 2}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1,
                                                                    color="70AD47" if (rate or alert) else "4472C4", showValue=False))
        rng = f"{c0}{TY}:{c1}{TY + 3}"
        if rate:
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({rate}),{rate}>1)"], fill=PatternFill("solid", bgColor=RED[0])))
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({rate}),{rate}>=0.85)"], fill=PatternFill("solid", bgColor=ORANGE[0])))
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"ISNUMBER({rate})"], fill=PatternFill("solid", bgColor=GREEN[0])))
        if alert:
            ws.conditional_formatting.add(rng, FormulaRule(formula=[alert[0]], fill=PatternFill("solid", bgColor=RED[0]), stopIfTrue=True))
            ws.conditional_formatting.add(rng, FormulaRule(formula=[alert[1]], fill=PatternFill("solid", bgColor=GREEN[0])))

    # ---- Reste à faire par circuit (aujourd'hui + retard), lignes 9 à 11, alignées sur les colonnes du tableau semaine
    CR0 = 9
    circ_cols = list(zip(CIRCUITS[1:], ["F", "G", "H", "I", "J", "M"]))   # K:L (week-end) masquées
    ws.merge_cells(f"B{CR0}:D{CR0}")
    ws[f"B{CR0}"] = f'="Reste à faire par circuit · "&IF(INT(pJour)=TODAY(),"aujourd\'hui + retard",{jtxt("pJour")})'
    for col in ["B", "C", "D", "E"] + [c for _, c in circ_cols]:
        x = ws[f"{col}{CR0}"]; x.font = f_h; x.fill = fill_h; x.border = box
        x.alignment = Alignment(horizontal="center" if col not in "BCD" else "left", vertical="center", indent=0 if col not in "BCD" else 1)
    for circ, col in circ_cols:
        ws[f"{col}{CR0}"] = circ
    ws[f"E{CR0}"] = "Total"
    ws.row_dimensions[CR0].height = 18
    reste = 'P_Date_chargement,pCritJour,P_Avancement,"A faire"'
    for k, (lab, colP) in enumerate((("Picking (colis)", "P_Colis_picking"), ("SILO (palettes)", "P_Pal_SILO")), start=1):
        rr = CR0 + k
        ws.merge_cells(f"B{rr}:D{rr}"); x = ws[f"B{rr}"]; x.value = lab; x.font = f_bold
        x.alignment = Alignment(vertical="center", indent=1)
        for col in "BCD":
            ws[f"{col}{rr}"].border = box
        for circ, col in circ_cols:
            x = ws[f"{col}{rr}"]; x.value = f'=SUMIFS({colP},{reste},P_Circuit,"{circ}")'
            x.number_format = '#,##0;-#,##0;"–"'; x.font = Font(name=FONT, size=12, bold=True, color=NAVY)
            x.alignment = Alignment(horizontal="center", vertical="center"); x.border = box
        x = ws[f"E{rr}"]; x.value = "=" + "+".join(f"{c}{rr}" for _, c in circ_cols)
        x.number_format = '#,##0;-#,##0;"–"'; x.font = Font(name=FONT, size=12, bold=True, color=NAVY); x.fill = fill_tot
        x.alignment = Alignment(horizontal="center", vertical="center"); x.border = box
        ws.row_dimensions[rr].height = 22
    ws.conditional_formatting.add(f"E{CR0 + 1}:M{CR0 + 2}", CellIsRule(operator="equal", formula=["0"], font=Font(name=FONT, color="A6A6A6")))

    # ---- Aujourd'hui (cadre bleu marine) : B:C à partir de la ligne 13
    AY = 13
    nav = Side(style="medium", color=NAVY)
    h2 = Font(name=FONT, size=12, bold=True, color=NAVY)
    big = Font(name=FONT, size=22, bold=True, color=NAVY)
    mid = Font(name=FONT, size=16, bold=True, color=NAVY)
    ws.cell(AY, 2, '=IF(INT(pJour)=TODAY(),"Aujourd\'hui","Jour choisi")').font = h2
    c = ws.cell(AY, 3, "=pJour"); c.number_format = "dddd dd/mm"; c.font = h2; c.alignment = Alignment(horizontal="right")
    def tday_k(k):
        return f'L_Date_chargement,INT(pJour),L_Dans_les_totaux,"Oui",L_Circuit,INDEX(fCircuit,{k})'
    prochaine = ("=MIN(" + ",".join(
        f'IFERROR(1/(1/_xlfn.MINIFS(L_Echeance_prepa,{tday_k(k)},{pas_pret},L_Echeance_prepa,">="&NOW())),9E+99)' for k in (1, 2, 3, 4)) + ")")
    ws["AZ20"] = prochaine; ws["AZ20"].number_format = "dd/mm hh:mm"       # prochaine échéance (9E+99 = aucune)
    prochaine = '=IF(N($AZ$20)>=9E+99,"–",$AZ$20)'
    blocs_auj = [
        (AY + 1, "Fin picking estimée", "Fin SILO estimée"),
        (AY + 2, "=IF(ISNUMBER(pFinPick),IF(INT(pFinPick)=INT(pJour),MOD(pFinPick,1),pFinPick),pFinPick)", "=IF(ISNUMBER(pFinSilo),IF(INT(pFinSilo)=INT(pJour),MOD(pFinSilo,1),pFinSilo),pFinSilo)", "[<1]hh:mm;ddd hh:mm", big, 30),
        (AY + 3, "Livraisons à charger", "Prochaine échéance"),
        (AY + 4, f"=COUNTIFS({tday})", prochaine, None, mid, 22),
        (AY + 5, "dont pas encore prêtes", "En retard"),
        (AY + 6, f"=COUNTIFS({tday},{pas_pret})", late_f, FMT["int"], mid, 22),
    ]
    for item in blocs_auj:
        rr = item[0]
        if len(item) == 3:
            for ci, t in ((2, item[1]), (3, item[2])):
                ws.cell(rr, ci, t).font = lab_font
        else:
            _, a_, b_, fmt, fnt, h = item
            ws.row_dimensions[rr].height = h
            for ci, t in ((2, a_), (3, b_)):
                x = ws.cell(rr, ci, t); x.font = fnt; x.alignment = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
            ws.cell(rr, 2).number_format = fmt or FMT["int"]
            ws.cell(rr, 3).number_format = fmt or "hh:mm"
    ws.cell(AY + 4, 2).number_format = FMT["int"]
    ws.conditional_formatting.add(f"C{AY + 6}", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name=FONT, size=16, bold=True, color=RED[1]), fill=PatternFill("solid", bgColor=RED[0])))
    PA = AY + 8
    ws.cell(PA, 2, "Points d'attention").font = h2
    for ci in (2, 3):
        ws.cell(PA, ci).border = Border(bottom=Side(style="medium", color=C_SECTION))
    wk_ = 'L_Date_chargement,">="&$F$1,L_Date_chargement,"<"&$F$1+7,L_Dans_les_totaux,"Oui",L_Circuit,fCircuit'
    def src(col, name):
        x = f'INDEX(\'Paramètres\'!${col}:${col},MATCH("{name}",\'Paramètres\'!$A:$A,0))'
        return f'IFERROR(IF({x}&""="","",{x}),"")'
    att = [
        ("Livraisons sans heure LIKP", f'=COUNTIFS({wk_},L_Source_creneau,"Sans créneau")+COUNTIFS({wk_},L_Source_creneau,"LIKP sans heure")', FMT["int"], True),
        ("Livraisons non affrétées", f"={W('naff')}", FMT["int"], True),
        ("Postes sans fiche article", f"=SUMIFS(L_Postes_sans_fiche_article,{wk_})", FMT["int"], True),
        ("VL06O lue", f'=IF({src("D", "VL06O")}="","non lue",{src("D", "VL06O")})', "dd/mm hh:mm", False),
        ("LIKP lue", f'=IF({src("D", "LIKP")}="","non lue",{src("D", "LIKP")})', "dd/mm hh:mm", False),
    ]
    for i, (lab, f, fmt, warn) in enumerate(att):
        rr = PA + 1 + i
        ws.cell(rr, 2, lab).font = f_b; ws.cell(rr, 2).border = box
        x = ws.cell(rr, 3, f); x.number_format = fmt; x.border = box
        x.font = f_bold if warn else Font(name=FONT, size=10, color=C_MUTED); x.alignment = Alignment(horizontal="right")
        if warn:
            ws.conditional_formatting.add(f"C{rr}", CellIsRule(operator="greaterThan", formula=["0"], font=Font(bold=True, color=ORANGE[1]), fill=PatternFill("solid", bgColor=ORANGE[0])))
    last_auj = PA + len(att)
    for rr in range(AY, last_auj + 1):        # cadre
        for ci in (2, 3):
            x = ws.cell(rr, ci)
            b = x.border
            x.border = Border(left=nav if ci == 2 else b.left, right=nav if ci == 3 else b.right,
                              top=nav if rr == AY else b.top, bottom=nav if rr == last_auj else b.bottom)

    # ---- Semaine jour par jour (E:M), valeurs lues dans « Détail semaine »
    ws.cell(AY, 5, "Semaine jour par jour").font = h2
    HD = AY + 1
    DDC = [get_column_letter(6 + i) for i in range(7)]       # F..L
    header_row(ws, HD, 5, ["Indicateur"] + days + ["Semaine"])
    ws.cell(HD, 5).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.cell(HD + 1, 5, "").border = box
    for i, col in enumerate(DDC):
        x = ws[f"{col}{HD + 1}"]; x.value = f"=$F$1+{i}"; x.number_format = "dd/mm"; x.font = f_bold
        x.alignment = Alignment(horizontal="center"); x.border = box
    ws[f"M{HD + 1}"].border = box
    ws.conditional_formatting.add(f"F{HD}:L{HD + 1}", FormulaRule(formula=[f"F${HD + 1}=TODAY()"],
        font=Font(bold=True, color="FFFFFF"), fill=PatternFill("solid", bgColor="ED7D31")))
    lignes = [("Picking : reste à faire", None), ("cpr", "Colis à faire"), ("hpr", "Heures à faire"), ("tp", "Taux de charge"),
              ("cp", "total du jour (colis)"), ("hp", "total du jour (h)"),
              ("SILO : reste à faire", None), ("palr", "Palettes à faire"), ("hsr", "Heures à faire"), ("ts", "Taux de charge"),
              ("pal", "total du jour (palettes)"), ("hs", "total du jour (h)"),
              ("Livraisons", None), ("liv", "Livraisons à charger"), ("pretes", "dont prêtes"), ("noncom", "non commencées"),
              ("Quai", None), ("blocs", "Blocs prévus"), ("tq", "Occupation")]
    KEY_ROWS = {"cpr", "hpr", "palr", "hsr"}
    MUTED_ROWS = {"cp", "hp", "pal", "hs"}
    f_key = Font(name=FONT, size=11, bold=True, color=NAVY)
    f_mut = Font(name=FONT, size=9, color=C_MUTED)
    fmt_of = {lab_key: fmt for lab, f, fmt, wk, lab_key in rows if lab_key}
    rr = HD + 2
    for key, lab in lignes:
        if lab is None:
            for ci in range(5, 14):
                ws.cell(rr, ci).fill = fill_sec
            ws.cell(rr, 5, key).font = f_sec
        else:
            fnt = f_key if key in KEY_ROWS else f_mut if key in MUTED_ROWS else f_b
            ws.cell(rr, 5, lab).font = fnt; ws.cell(rr, 5).border = box
            ws.cell(rr, 5).alignment = Alignment(indent=3 if key in MUTED_ROWS else 1)
            for i, col in enumerate(DDC + ["M"]):
                src_col = (DC + [WK])[i]
                x = ws[f"{col}{rr}"]; x.value = f"={DS}{src_col}{rowof[key]}"
                x.number_format = fmt_of[key]; x.border = box; x.font = fnt; x.alignment = Alignment(horizontal="right")
            ws[f"M{rr}"].font = fnt if key in MUTED_ROWS else Font(name=FONT, size=fnt.size, bold=True, color=fnt.color)
            ws[f"M{rr}"].fill = fill_tot
            if key in ("tp", "ts", "tq"):
                rng = f"F{rr}:M{rr}"
                ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["1"], font=Font(name=FONT, bold=True, color=RED[1]), fill=PatternFill("solid", bgColor=RED[0])))
                ws.conditional_formatting.add(rng, CellIsRule(operator="between", formula=["0.85", "1"], font=Font(name=FONT, color=ORANGE[1]), fill=PatternFill("solid", bgColor=ORANGE[0])))
                ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0.85"], font=Font(name=FONT, color=GREEN[1]), fill=PatternFill("solid", bgColor=GREEN[0])))
        rr += 1
    last_wk = rr - 1
    ws.column_dimensions.group("K", "L", hidden=True, outline_level=1)
    ws.sheet_properties.outlinePr.summaryRight = True

    # ---- graphiques (données de « Détail semaine »), à droite
    ws_c = ws_det
    cats = Reference(ws_c, min_col=3, max_col=9, min_row=D0)
    def combo(title_, stack_rows, colors, line_row, ytitle, anchor):
        bar = BarChart(); bar.type = "col"; bar.grouping = "stacked"; bar.overlap = 100; bar.gapWidth = 60
        for rr_, colr in zip(stack_rows, colors):
            bar.add_data(Reference(ws_c, min_col=2, max_col=9, min_row=rr_), from_rows=True, titles_from_data=True)
            sp = bar.series[-1].graphicalProperties
            sp.solidFill = colr; sp.line.solidFill = colr
        bar.set_categories(cats)
        ln = LineChart()
        ln.add_data(Reference(ws_c, min_col=2, max_col=9, min_row=helper[line_row]), from_rows=True, titles_from_data=True)
        ln.set_categories(cats)
        s0 = ln.series[0]
        s0.graphicalProperties.line.noFill = True          # pas de trait : un repère par jour
        s0.marker.symbol = "dash"; s0.marker.size = 20
        s0.marker.graphicalProperties.solidFill = "C00000"
        s0.marker.graphicalProperties.line.solidFill = "C00000"
        s0.smooth = False
        for se in list(bar.series) + list(ln.series):   # jours = texte : strRef (sinon 1, 2, 3… sur l'axe)
            se.cat = AxDataSource(strRef=StrRef(f=f"{DS}$C${D0}:$I${D0}"))
        bar += ln
        bar.title = title_; bar.y_axis.title = ytitle
        bar.height, bar.width = 6.6, 15.5
        bar.roundedCorners = False
        bar.legend.position = "b"; bar.legend.overlay = False
        bar.title.overlay = False
        bar.y_axis.title.overlay = False
        bar.x_axis.delete = False; bar.y_axis.delete = False
        bar.x_axis.axPos = "b"
        bar.y_axis.scaling.min = 0
        bar.y_axis.majorGridlines = None
        ws.add_chart(bar, anchor)
    FAIT, AFAIRE = "70AD47", "ED7D31"
    combo("Picking : faites / à faire vs capacité", [rowof["hpf"], rowof["hpr"]], [FAIT, AFAIRE], "capp", "heures", f"O{AY}")
    combo("SILO : faites / à faire vs capacité", [rowof["hsf"], rowof["hsr"]], [FAIT, AFAIRE], "caps", "heures", f"O{AY + 14}")

    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
    ws.print_area = f"A1:U{max(last_auj, last_wk, AY + 30)}"

    # ---------------- Planning du jour (thème 4, maquette P1 : frise colorée par statut)
    ws = ws_day
    H0, H1_ = 5, 22                       # frise de 5h à 22h, 1 colonne = 30 min
    NF = (H1_ - H0) * 2
    FC0 = 4                               # 1re colonne de la frise (D)
    FCL = FC0 + NF - 1
    fl = lambda ci: get_column_letter(ci)
    F0L, FLL = fl(FC0), fl(FCL)
    C_LIV, C_AV, C_CP, C_HP, C_PS, C_HS, C_ST, C_CL, C_NL = [fl(FCL + 1 + k) for k in range(9)]
    C_DEB, C_FIN, C_ECH, C_SRC, C_ECHD = [fl(FCL + 11 + k) for k in range(5)]       # colonnes d'aide masquées
    LASTC = FCL + 9
    bandeau(ws, "Planning du jour", LASTC, row_sub=True)
    ws.row_dimensions[3].height = 26
    ws["B3"] = "Jour"; ws["B3"].font = lab_font; ws["B3"].alignment = Alignment(horizontal="right", vertical="center")
    selecteur(ws, f"C3:{fl(FC0 + 11)}3"); ws["C3"] = "=TODAY()"; ws["C3"].number_format = "dddd dd/mm/yyyy"
    LIST_COL = LASTC + 15
    for k in range(14):        # liste déroulante : 14 jours à partir du lundi de la semaine en cours (colonne masquée)
        c = ws.cell(row=1 + k, column=LIST_COL, value=f"=TODAY()-WEEKDAY(TODAY(),3)+{k}"); c.number_format = "dddd dd/mm/yyyy"
    ws.column_dimensions[fl(LIST_COL)].hidden = True
    dvd = DataValidation(type="list", formula1=f"${fl(LIST_COL)}$1:${fl(LIST_COL)}$14", allow_blank=False, showErrorMessage=False)
    ws.add_data_validation(dvd); dvd.add("C3")
    HR, NMAX = 5, 24
    R1, RN = HR + 2, HR + 1 + NMAX
    TR = RN + 1
    rg = lambda col: f"{col}{R1}:{col}{RN}"
    resume = (f'=COUNTIFS(PL_Date,INT($C$3))&" créneaux · "&SUM({rg(C_LIV)})&" livraisons · "'
              f'&IF(SUM({rg(C_LIV)})>0,FIXED(SUMIFS({PL["Prêtes"]},PL_Date,INT($C$3))/SUMIFS({PL["Livraisons"]},PL_Date,INT($C$3))*100,0)&" % prêtes","")'
              f'&" · picking "&FIXED(SUM({rg(C_CP)}),0)&" colis ("&FIXED(SUM({rg(C_HP)}),1)&" h) · SILO "&FIXED(SUM({rg(C_PS)}),0)&" pal ("&FIXED(SUM({rg(C_HS)}),1)&" h) à faire"'
              f'&IF(INT($C$3)=INT(pJour)," · fin picking "&IF(ISNUMBER(pFinPick),TEXT(pFinPick,"hh:mm"),pFinPick)&" · fin SILO "&IF(ISNUMBER(pFinSilo),TEXT(pFinSilo,"hh:mm"),pFinSilo),"")'
              f'&IF(COUNTIFS(PL_Date,INT($C$3))>{NMAX},"  ({NMAX} premiers affichés, voir la feuille Planning)","")')
    ws.merge_cells(f"{fl(FC0 + 13)}3:{C_NL}3")
    x = ws[f"{fl(FC0 + 13)}3"]; x.value = resume; x.font = Font(name=FONT, size=11, bold=True, color=NAVY)
    x.alignment = Alignment(vertical="center")
    # ligne 4 (masquée) : heure de début de chaque demi-heure de la frise
    for k in range(NF):
        ws.cell(4, FC0 + k, H0 + k / 2)
    ws.row_dimensions[4].hidden = True
    # en-têtes
    heads = [("B", "Créneau", 14), ("C", "Échéance", 9)]
    for col, lab, w in heads:
        ws.column_dimensions[col].width = w
    ws.column_dimensions["A"].width = 2
    for k in range(NF):
        ws.column_dimensions[fl(FC0 + k)].width = 1.9
    for col, lab, w in ((C_LIV, "Liv.", 6), (C_AV, "Avancement", 13), (C_CP, "Colis picking à faire", 10), (C_HP, "Picking à faire (h)", 10),
                        (C_PS, "Pal SILO à faire", 9), (C_HS, "SILO à faire (h)", 9), (C_ST, "Statut", 14), (C_CL, "Clients", 48), (C_NL, "N° livraisons", 55)):
        ws.column_dimensions[col].width = w
    for col in (C_DEB, C_FIN, C_ECH, C_SRC, C_ECHD):
        ws.column_dimensions[col].hidden = True
    for ci in range(2, LASTC + 1):
        x = ws.cell(HR, ci); x.font = f_h; x.fill = fill_h; x.border = box
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[HR].height = 40
    ws["B5"] = "Créneau"; ws["C5"] = "Échéance"
    ws.merge_cells(f"{F0L}{HR}:{FLL}{HR}"); ws[f"{F0L}{HR}"] = f"Frise {H0}h → {H1_}h"
    for col, lab in ((C_LIV, "Liv."), (C_AV, "Avancement"), (C_CP, "Colis picking à faire"), (C_HP, "Picking à faire (h)"),
                     (C_PS, "Pal SILO à faire"), (C_HS, "SILO à faire (h)"),
                     (C_ST, "Statut"), (C_CL, "Clients"), (C_NL, "N° livraisons")):
        ws[f"{col}{HR}"] = lab
    ws[f"{C_CL}{HR}"].alignment = ws[f"{C_NL}{HR}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    # ligne 6 : graduation des heures
    hour_side = Side(style="thin", color="C9D3E0")
    for k in range(NF):
        x = ws.cell(HR + 1, FC0 + k)
        if k % 2 == 0:
            x.value = f"{H0 + k // 2}h"; x.font = Font(name=FONT, size=8, color=C_MUTED)
            x.alignment = Alignment(horizontal="left")
        x.border = Border(left=hour_side if k % 2 == 0 else None, bottom=thin)
    for ci in (2, 3) + tuple(range(FCL + 1, LASTC + 1)):
        ws.cell(HR + 1, ci).border = Border(bottom=thin)
    ws.row_dimensions[HR + 1].height = 13
    # lignes des créneaux
    idx = lambda qc, rr: f'IFERROR(INDEX({PL[qc]},MATCH(INT($C$3)&"|"&{rr - HR - 1},PL_Cle,0)),"")'
    for rr in range(R1, RN + 1):
        ws.row_dimensions[rr].height = 20
        vals = [("B", idx("Créneau", rr) + '&""', None), (C_ECHD, idx("Échéance prépa", rr), "dd/mm hh:mm"),
                ("C", f'=IF(ISNUMBER({C_ECHD}{rr}),{C_ECHD}{rr},"")', "hh:mm"),
                (C_LIV, idx("Livraisons", rr), FMT["int"]), (C_AV, idx("Avancement", rr), FMT["pct"]),
                (C_CP, idx("Colis picking à faire", rr), FMT["int"]), (C_PS, idx("Pal SILO à faire", rr), FMT["int"]),
                (C_HP, idx("Hr picking à faire", rr), "0.0"), (C_HS, idx("Hr SILO à faire", rr), "0.0"),
                (C_CL, idx("Clients", rr) + '&""', None), (C_NL, idx("N° livraisons", rr) + '&""', None),
                (C_DEB, idx("Début (h)", rr), "0.00"), (C_FIN, idx("Fin (h)", rr), "0.00"),
                (C_ECH, f'=IF(ISNUMBER({C_ECHD}{rr}),ROUND(MOD({C_ECHD}{rr},1)*1440,0)/60,"")', "0.00"),
                (C_SRC, idx("Statut", rr) + '&""', None),
                (C_ST, f'=IF($B{rr}="","",IF(OR(LEFT({C_SRC}{rr},4)="Tout",LEFT({C_SRC}{rr},4)="Prêt"),"Tout est prêt",'
                       f'IF(AND(ISNUMBER({C_ECHD}{rr}),{C_ECHD}{rr}<NOW()),"En retard","À préparer")))', None)]
        for col, v, fmt in vals:
            x = ws[f"{col}{rr}"]; x.value = "=" + v if not v.startswith("=") else v
            x.font = f_b; x.alignment = Alignment(vertical="center")
            if fmt:
                x.number_format = fmt
        ws[f"B{rr}"].font = f_bold
        ws[f"C{rr}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{C_ST}{rr}"].font = f_bold; ws[f"{C_ST}{rr}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{C_CL}{rr}"].alignment = Alignment(vertical="center", indent=1, shrink_to_fit=True)
        for ci in [2, 3] + list(range(FCL + 1, LASTC + 1)):
            ws.cell(rr, ci).border = box
        for k in range(NF):
            ws.cell(rr, FC0 + k).border = Border(left=hour_side if k % 2 == 0 else None, bottom=Side(style="thin", color="EDF1F6"))
    ws.cell(TR, 2, "Total").font = f_bold
    for col, fmt in ((C_LIV, FMT["int"]), (C_CP, FMT["int"]), (C_HP, "0.0"), (C_PS, FMT["int"]), (C_HS, "0.0")):
        x = ws[f"{col}{TR}"]; x.value = f"=SUM({rg(col)})"; x.number_format = fmt; x.font = f_bold; x.fill = fill_tot; x.border = box
    # frise : échéance (bleu marine), créneau coloré par statut, demi-heure en cours (orange pâle)
    FR = f"{F0L}{R1}:{FLL}{RN}"
    t_ = f"{F0L}$4"
    ws.conditional_formatting.add(FR, FormulaRule(formula=[f"AND(ISNUMBER(${C_ECH}{R1}),${C_ECH}{R1}>={t_},${C_ECH}{R1}<{t_}+0.5)"],
                                                  fill=PatternFill("solid", bgColor=NAVY), stopIfTrue=True))
    dans = f"ISNUMBER(${C_DEB}{R1}),ISNUMBER(${C_FIN}{R1}),{t_}+0.5>${C_DEB}{R1},{t_}<${C_FIN}{R1}"
    for statut, colr in (("En retard", "C00000"), ("Tout est prêt", "70AD47"), ("À préparer", "ED7D31")):
        ws.conditional_formatting.add(FR, FormulaRule(formula=[f'AND({dans},${C_ST}{R1}="{statut}")'],
                                                      fill=PatternFill("solid", bgColor=colr), stopIfTrue=True))
    ws.conditional_formatting.add(f"{F0L}{HR + 1}:{FLL}{RN}", FormulaRule(
        formula=[f"AND(INT($C$3)=TODAY(),MOD(NOW(),1)*24>={t_},MOD(NOW(),1)*24<{t_}+0.5)"], fill=PatternFill("solid", bgColor="FCE4D6")))
    st_rng = rg(C_ST)
    for statut, (bg, fg) in (("En retard", RED), ("Tout est prêt", GREEN), ("À préparer", ORANGE)):
        ws.conditional_formatting.add(st_rng, FormulaRule(formula=[f'{C_ST}{R1}="{statut}"'],
                                                          font=Font(name=FONT, bold=True, color=fg), fill=PatternFill("solid", bgColor=bg)))
    ws.conditional_formatting.add(rg(C_AV), DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="70AD47"))
    ws.freeze_panes = f"D{R1}"
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.print_area = f"A1:{C_NL}{TR}"

    # ---------------- Planning détaillé : une ligne par livraison, filtres (n° livraison, client, circuit, heure, statut), heure par heure
    ws = ws_pd
    PD_N = 250                                   # livraisons affichées au plus
    PD_LIST = ["Livraison", "Client", "Ville", "Circuit", "ST", "Avancement", "CP", "HP", "PS", "HS", "Colis", "Transporteur",
               "Palettes prévues", "Blocs prévus", "Statut prépa", "Statut OT"]
    pd_lab = {"Livraison": ("N° livraison", 12), "Client": ("Client", 30), "Ville": ("Ville", 16), "Circuit": ("Circuit", 10),
              "ST": ("Statut", 12), "Avancement": ("Avancement", 12), "CP": ("Colis picking à faire", 9), "HP": ("Picking à faire (h)", 8),
              "PS": ("Pal SILO à faire", 8), "HS": ("SILO à faire (h)", 8), "Colis": ("Colis total", 8), "Transporteur": ("Transporteur", 16),
              "Palettes prévues": ("Pal. prévues", 7), "Blocs prévus": ("Blocs", 6), "Statut prépa": ("Statut VL06O", 13), "Statut OT": ("Statut OT", 11)}
    pd_src = {"CP": "Colis picking à faire", "HP": "Hr picking à faire", "PS": "Pal SILO à faire", "HS": "Hr SILO à faire"}
    K = {k: fl(FCL + 1 + i) for i, k in enumerate(PD_LIST)}
    PLAST = FCL + len(PD_LIST)
    for i, k in enumerate(["POS", "DEB", "FIN", "ECH", "ECHD", "HB"]):
        K[k] = fl(PLAST + 1 + i)
    LC = PLAST + 10                              # listes déroulantes (colonne masquée)
    bandeau(ws, "Planning détaillé", PLAST, row_sub=True)
    for ci in range(1, PLAST + 1):
        ws.cell(4, ci).fill = PatternFill("solid", fgColor=CLAIR)
        ws.cell(4, ci).border = Border(bottom=Side(style="thin", color=C_SECTION))
        ws.cell(3, ci).border = Border()
    ws.row_dimensions[3].height = ws.row_dimensions[4].height = 24
    ws.column_dimensions["A"].width = 2; ws.column_dimensions["B"].width = 13; ws.column_dimensions["C"].width = 9.5
    for k in range(NF):
        ws.column_dimensions[fl(FC0 + k)].width = 2.6
    for k in PD_LIST:
        ws.column_dimensions[K[k]].width = pd_lab[k][1]
    for k in ("POS", "DEB", "FIN", "ECH", "ECHD", "HB"):
        ws.column_dimensions[K[k]].hidden = True
    ws.column_dimensions[fl(LC)].hidden = True

    def lab_(rng, text):
        ws.merge_cells(rng); a = ws[rng.split(":")[0]]; a.value = text; a.font = lab_font
        a.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    def entree(rng, val=None, fmt=None):
        selecteur(ws, rng); a = ws[rng.split(":")[0]]
        a.font = Font(name=FONT, size=11, bold=True, color="0000FF")
        if val is not None:
            a.value = val
        if fmt:
            a.number_format = fmt
    ws["B3"] = "Jour"; ws["B4"] = "Circuit"
    for c_ in ("B3", "B4"):
        ws[c_].font = lab_font; ws[c_].alignment = Alignment(horizontal="right", vertical="center")
    entree("C3:N3", "='Planning du jour'!$C$3", "dddd dd/mm/yyyy"); entree("C4:N4", "Tous")
    lab_("P3:T3", "N° livraison"); entree("U3:AD3"); lab_("P4:T4", "Client"); entree("U4:AD4")
    lab_("AE3:AH3", "Heure"); entree("AI3:AL3", "Toutes", '0"h"'); lab_("AE4:AH4", "Statut"); entree("AI4:AL4", "Toutes")
    for a_ in ("U3", "U4"):
        ws[a_].alignment = Alignment(horizontal="left", vertical="center", indent=1); ws[a_].number_format = "@"
    DAY, CIR, LIV, CLI, HEU, STA = "$C$3", "$C$4", "$U$3", "$U$4", "$AI$3", "$AI$4"
    HN = f"${fl(LC)}$60"
    ws[HN.replace("$", "")] = f"=IF(ISNUMBER({HEU}),{HEU},-1)"
    lists = {1: [f"=TODAY()-WEEKDAY(TODAY(),3)+{k}" for k in range(14)], 20: CIRCUITS, 30: ["Toutes"] + list(range(H0, H1_)),
             50: ["Toutes", "À préparer", "En retard", "Prêtes"]}
    for r0, vals in lists.items():
        for i, v in enumerate(vals):
            c = ws.cell(r0 + i, LC, v)
            if r0 == 1:
                c.number_format = "dddd dd/mm/yyyy"
    for cell_, r0 in (("C3", 1), ("C4", 20), ("AI3", 30), ("AI4", 50)):
        dv = DataValidation(type="list", formula1=f"${fl(LC)}${r0}:${fl(LC)}${r0 + len(lists[r0]) - 1}", allow_blank=False, showErrorMessage=False)
        ws.add_data_validation(dv); dv.add(cell_)
    # ligne 6 (masquée) : heure de début de chaque demi-heure de la frise
    for k in range(NF):
        ws.cell(6, FC0 + k, H0 + k / 2)
    ws.row_dimensions[6].hidden = True

    # liste des livraisons
    HB_, R1p = 16, 18
    RNp = R1p + PD_N - 1
    rgp = lambda k: f"${K[k]}${R1p}:${K[k]}${RNp}"
    # feuille masquée _PD : une ligne par ligne de Livraisons (même n° de ligne), 1 si la livraison passe les filtres, puis cumul.
    # Formules simples ligne à ligne (pas de calcul matriciel) : la ligne k de la liste = 1re ligne où le cumul vaut k.
    PD_H = 3000
    PDS = "'Planning détaillé'!"
    fD, fCI, fLV, fCL, fHN, fST = (PDS + a for a in (DAY, CIR, LIV, CLI, HN, STA))
    wh = ws_pdh; wh.sheet_state = "hidden"
    wh["A1"] = "Filtre"; wh["B1"] = 0; wh["C1"] = "Lignes Livraisons lues"; wh["D1"] = "=L_Nb-1"
    wh["E1"] = f'=IF(L_Nb-1>{PD_H},"Attention : seules les {PD_H} premières lignes de Livraisons sont lues","")'
    for r in range(2, PD_H + 2):
        g = lambda cn: f"INDEX({DL[cn]},ROW())"
        st = g("Statut prépa") + '&""'
        pr = f'OR({st}="Terminée",{st}="Expédiée",LEFT({st},6)="Départ")'
        deb, fin = g("Début créneau") + '&""', g("Fin créneau") + '&""'
        wh.cell(r, 1, f'=IF(ROW()>L_Nb,0,IF(AND(INT(N({g("Date chargement")}))=INT({fD}),OR({fCI}="Tous",{g("Circuit")}&""={fCI}),'
                      f'OR(TRIM({fLV})="",ISNUMBER(SEARCH(TRIM({fLV}),{g("Livraison")}&""))),OR(TRIM({fCL})="",ISNUMBER(SEARCH(TRIM({fCL}),{g("Client")}&""))),'
                      f'OR({fHN}<0,AND({deb}<>"",{deb}<TEXT({fHN}+1,"00")&":00",{fin}>TEXT({fHN},"00")&":00")),'
                      f'OR({fST}="Toutes",AND({fST}="Prêtes",{pr}),AND({fST}="À préparer",NOT({pr})),'
                      f'AND({fST}="En retard",NOT({pr}),N({g("Échéance prépa")})>0,N({g("Échéance prépa")})<NOW()))),1,0))')
        wh.cell(r, 2, f"=B{r - 1}+A{r}")
    for ci in range(2, PLAST + 1):
        x = ws.cell(HB_, ci); x.font = f_h; x.fill = fill_h; x.border = box
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[HB_].height = 36
    ws[f"B{HB_}"] = "Créneau"; ws[f"C{HB_}"] = "Échéance"
    ws.merge_cells(f"{F0L}{HB_}:{FLL}{HB_}"); ws[f"{F0L}{HB_}"] = f"Créneau de chargement {H0}h → {H1_}h  (■ échéance de préparation)"
    for k in PD_LIST:
        ws[f"{K[k]}{HB_}"] = pd_lab[k][0]
    hour_side = Side(style="thin", color="C9D3E0")
    for k in range(NF):
        x = ws.cell(HB_ + 1, FC0 + k)
        if k % 2 == 0:
            x.value = f"{H0 + k // 2}h"; x.font = Font(name=FONT, size=8, color=C_MUTED); x.alignment = Alignment(horizontal="left")
        x.border = Border(left=hour_side if k % 2 == 0 else None, bottom=thin)
    for ci in (2, 3) + tuple(range(FCL + 1, PLAST + 1)):
        ws.cell(HB_ + 1, ci).border = Border(bottom=thin)
    ws.row_dimensions[HB_ + 1].height = 13
    num = '#,##0;-#,##0;""'; hrs = '0.0;-0.0;""'
    for i, rr in enumerate(range(R1p, RNp + 1), start=1):
        P = f"${K['POS']}{rr}"
        ix = lambda cn: f'IF({P}="","",INDEX({DL[cn]},{P}))'
        vals = {"POS": (f"=IFERROR(MATCH({i},'_PD'!$B$2:$B${PD_H + 1},0)+1,\"\")", None),
                "B": ("=" + ix("Créneau") + '&""', None),
                "ECHD": (f'=IF({P}="","",IF(N(INDEX({DL["Échéance prépa"]},{P}))>0,INDEX({DL["Échéance prépa"]},{P}),""))', "dd/mm hh:mm"),
                "C": (f'=IF(ISNUMBER({K["ECHD"]}{rr}),{K["ECHD"]}{rr},"")', "hh:mm"),
                "DEB": (f'=IF({P}="","",IFERROR(VALUE(LEFT(INDEX({DL["Début créneau"]},{P}),2))+VALUE(MID(INDEX({DL["Début créneau"]},{P}),4,2))/60,""))', "0.00"),
                "FIN": (f'=IF({P}="","",IFERROR(VALUE(LEFT(INDEX({DL["Fin créneau"]},{P}),2))+VALUE(MID(INDEX({DL["Fin créneau"]},{P}),4,2))/60,""))', "0.00"),
                "ECH": (f'=IF(ISNUMBER({K["ECHD"]}{rr}),ROUND(MOD({K["ECHD"]}{rr},1)*1440,0)/60,"")', "0.00"),
                "HB": (f'=IF(ISNUMBER({K["DEB"]}{rr}),MAX({H0},MIN({H1_ - 1},INT({K["DEB"]}{rr}))),"")', "0"),
                "ST": (f'=IF({P}="","",IF(OR({K["Statut prépa"]}{rr}="Terminée",{K["Statut prépa"]}{rr}="Expédiée"),"Prête",'
                       f'IF(LEFT({K["Statut prépa"]}{rr},6)="Départ",{K["Statut prépa"]}{rr},IF(AND(ISNUMBER({K["ECHD"]}{rr}),{K["ECHD"]}{rr}<NOW()),"En retard",'
                       f'IF({K["Statut prépa"]}{rr}="En cours","En cours","À préparer")))))', None)}
        for k in ("Livraison", "Client", "Ville", "Circuit", "Transporteur", "Statut prépa", "Statut OT"):
            vals[k] = ("=" + ix(k) + '&""', None)
        for k in ("CP", "PS", "Colis", "Palettes prévues", "Blocs prévus"):
            vals[k] = ("=" + ix(pd_src.get(k, k)), num)
        for k in ("HP", "HS"):
            vals[k] = ("=" + ix(pd_src[k]), hrs)
        vals["Avancement"] = ("=" + ix("Avancement"), '0%;-0%;0%')
        ws.row_dimensions[rr].height = 18
        for k, (f, fmt) in vals.items():
            x = ws[f"{K.get(k, k)}{rr}"]; x.value = f; x.font = f_b; x.alignment = Alignment(vertical="center")
            if fmt:
                x.number_format = fmt
        ws[f"B{rr}"].font = f_bold; ws[f"{K['Livraison']}{rr}"].font = f_bold
        ws[f"C{rr}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{K['ST']}{rr}"].font = f_bold; ws[f"{K['ST']}{rr}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{K['Client']}{rr}"].alignment = Alignment(vertical="center", indent=1, shrink_to_fit=True)
        for ci in [2, 3] + list(range(FCL + 1, PLAST + 1)):
            ws.cell(rr, ci).border = box
        for k in range(NF):
            ws.cell(rr, FC0 + k).border = Border(left=hour_side if k % 2 == 0 else None, bottom=Side(style="thin", color="EDF1F6"))
    TRp = RNp + 1
    ws.cell(TRp, 2, "Total").font = f_bold
    for k, fmt in (("CP", num), ("HP", hrs), ("PS", num), ("HS", hrs), ("Colis", num), ("Palettes prévues", num), ("Blocs prévus", num)):
        x = ws[f"{K[k]}{TRp}"]; x.value = f"=SUM({rgp(k)})"; x.number_format = fmt; x.font = f_bold; x.fill = fill_tot; x.border = box
    x = ws[f"{K['Livraison']}{TRp}"]; x.value = f'=COUNTIFS({rgp("POS")},">0")&" liv."'; x.font = f_bold; x.fill = fill_tot; x.border = box
    # frise : échéance (bleu marine), créneau coloré par statut, demi-heure en cours
    FRp = f"{F0L}{R1p}:{FLL}{RNp}"; t_ = f"{F0L}$6"
    ws.conditional_formatting.add(FRp, FormulaRule(formula=[f"AND(ISNUMBER(${K['ECH']}{R1p}),${K['ECH']}{R1p}>={t_},${K['ECH']}{R1p}<{t_}+0.5)"],
                                                   fill=PatternFill("solid", bgColor=NAVY), stopIfTrue=True))
    dans = f"ISNUMBER(${K['DEB']}{R1p}),ISNUMBER(${K['FIN']}{R1p}),{t_}+0.5>${K['DEB']}{R1p},{t_}<${K['FIN']}{R1p}"
    for statut, colr in (("En retard", "C00000"), ("Prête", "70AD47"), ("En cours", "FFC000"), ("À préparer", "ED7D31")):
        ws.conditional_formatting.add(FRp, FormulaRule(formula=[f'AND({dans},${K["ST"]}{R1p}="{statut}")'],
                                                       fill=PatternFill("solid", bgColor=colr), stopIfTrue=True))
    ws.conditional_formatting.add(FRp, FormulaRule(formula=[f"AND({dans})"], fill=PatternFill("solid", bgColor="BFBFBF"), stopIfTrue=True))
    ws.conditional_formatting.add(f"{F0L}{HB_ + 1}:{FLL}{RNp}", FormulaRule(
        formula=[f"AND(INT({DAY})=TODAY(),MOD(NOW(),1)*24>={t_},MOD(NOW(),1)*24<{t_}+0.5)"], fill=PatternFill("solid", bgColor="FCE4D6")))
    for statut, (bg, fg) in (("En retard", RED), ("Prête", GREEN), ("À préparer", ORANGE), ("En cours", ORANGE)):
        ws.conditional_formatting.add(rgp("ST").replace("$", ""), FormulaRule(formula=[f'{K["ST"]}{R1p}="{statut}"'],
                                      font=Font(name=FONT, bold=True, color=fg), fill=PatternFill("solid", bgColor=bg)))
    ws.conditional_formatting.add(rgp("Avancement").replace("$", ""), DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="70AD47"))

    # résumé (ligne 5) et heure par heure (lignes 8 à 14, alignées sur la frise)
    cnt = lambda *c: f'COUNTIFS({rgp("POS")},">0"{"".join("," + a for a in c)})'
    ws.merge_cells(f"B5:{fl(PLAST)}5"); ws.row_dimensions[5].height = 22
    x = ws["B5"]
    x.value = (f'=IF({cnt()}=0,"Aucune livraison pour ces filtres · "&COUNTIFS(L_Date_chargement,INT({DAY}))&" livraisons le "&{jtxt(DAY, False)}&" dans la feuille Livraisons ("&(L_Nb-1)&" lignes en tout)",'
               f'{cnt()}&" livraisons"&IF(ISNUMBER({K["POS"]}{RNp})," ({PD_N} premières affichées)","")'
               f'&" · "&{cnt(rgp("ST"), chr(34) + "Prête" + chr(34))}&" prêtes · "&{cnt(rgp("ST"), chr(34) + "En retard" + chr(34))}&" en retard"'
               f'&" · picking "&FIXED(SUM({rgp("CP")}),0)&" colis ("&FIXED(SUM({rgp("HP")}),1)&" h) · SILO "&FIXED(SUM({rgp("PS")}),0)'
               f'&" pal ("&FIXED(SUM({rgp("HS")}),1)&" h) à faire"&IF(INT({DAY})=INT(pJour)," · fin picking "&IF(ISNUMBER(pFinPick),TEXT(pFinPick,"hh:mm"),pFinPick)'
               f'&" · fin SILO "&IF(ISNUMBER(pFinSilo),TEXT(pFinSilo,"hh:mm"),pFinSilo),""))')
    x.font = Font(name=FONT, size=11, bold=True, color=NAVY); x.alignment = Alignment(vertical="center", indent=1)
    HH = 8
    ws.merge_cells(f"B{HH - 1}:{fl(PLAST)}{HH - 1}")
    section(ws, HH - 1, 2, "Heure par heure  ·  livraisons filtrées, par heure de début du créneau", PLAST - 1)
    metr = [("Livraisons", lambda h: cnt(rgp("HB"), h), num),
            ("dont prêtes", lambda h: cnt(rgp("HB"), h, rgp("ST"), '"Prête"'), num),
            ("dont en retard", lambda h: cnt(rgp("HB"), h, rgp("ST"), '"En retard"'), num),
            ("Colis picking à faire", lambda h: f'SUMIFS({rgp("CP")},{rgp("POS")},">0",{rgp("HB")},{h})', num),
            ("Pal SILO à faire", lambda h: f'SUMIFS({rgp("PS")},{rgp("POS")},">0",{rgp("HB")},{h})', num),
            ("Heures à faire (h)", lambda h: f'SUMIFS({rgp("HP")},{rgp("POS")},">0",{rgp("HB")},{h})+SUMIFS({rgp("HS")},{rgp("POS")},">0",{rgp("HB")},{h})', hrs)]
    ws.merge_cells(f"B{HH}:C{HH}"); ws[f"B{HH}"] = "Heure"
    extra = ((K["Livraison"], "Sans créneau", '""'), (K["Client"], "Total", None))
    for ci in range(2, FCL + 3):
        x = ws.cell(HH, ci); x.font = f_h; x.fill = fill_h; x.border = box; x.alignment = Alignment(horizontal="center", vertical="center")
    for k in range(0, NF, 2):
        h = H0 + k // 2
        ws.merge_cells(start_row=HH, start_column=FC0 + k, end_row=HH, end_column=FC0 + k + 1)
        x = ws.cell(HH, FC0 + k, h); x.number_format = '0"h"'
    for col, lab, _ in extra:
        ws[f"{col}{HH}"] = lab
    ws.row_dimensions[HH].height = 16
    for j, (lab, f, fmt) in enumerate(metr, start=1):
        rr = HH + j; ws.row_dimensions[rr].height = 17
        ws.merge_cells(f"B{rr}:C{rr}"); x = ws[f"B{rr}"]; x.value = lab
        x.font = f_bold if j in (1, 4, 5, 6) else Font(name=FONT, size=9, color=C_MUTED); x.alignment = Alignment(vertical="center", indent=1)
        for ci in (2, 3):
            ws.cell(rr, ci).border = box
        for k in range(0, NF, 2):
            ws.merge_cells(start_row=rr, start_column=FC0 + k, end_row=rr, end_column=FC0 + k + 1)
            x = ws.cell(rr, FC0 + k, "=" + f(f"{fl(FC0 + k)}${HH}")); x.number_format = fmt
            x.font = Font(name=FONT, size=8, bold=j in (1, 4, 5, 6), color=None if j in (1, 4, 5, 6) else C_MUTED)
            x.alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(rr, FC0 + k).border = Border(left=thin, bottom=Side(style="thin", color="EDF1F6"))
            ws.cell(rr, FC0 + k + 1).border = Border(right=thin, bottom=Side(style="thin", color="EDF1F6"))
        for col, _, crit_ in extra:
            if crit_ is None:          # total
                fx = {1: cnt(), 2: cnt(rgp("ST"), '"Prête"'), 3: cnt(rgp("ST"), '"En retard"'), 4: f'SUM({rgp("CP")})',
                      5: f'SUM({rgp("PS")})', 6: f'SUM({rgp("HP")})+SUM({rgp("HS")})'}[j]
            else:
                fx = f(crit_)
            x = ws[f"{col}{rr}"]; x.value = "=" + fx; x.number_format = fmt; x.border = box
            x.font = f_bold if crit_ is None else f_b; x.alignment = Alignment(horizontal="center", vertical="center")
            if crit_ is None:
                x.fill = fill_tot
    HBLK = f"{F0L}{HH}:{FLL}{HH + len(metr)}"
    ws.conditional_formatting.add(HBLK, FormulaRule(formula=[f"AND(INT({DAY})=TODAY(),HOUR(NOW())={F0L}${HH})"], fill=PatternFill("solid", bgColor="FCE4D6")))
    ws.conditional_formatting.add(f"{F0L}{HH + 3}:{FLL}{HH + 3}", FormulaRule(formula=[f"N({F0L}{HH + 3})>0"], font=Font(name=FONT, bold=True, color="C00000")))
    ws.row_dimensions[HH + len(metr) + 1].height = 10
    ws.freeze_panes = f"D{R1p}"
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.print_area = f"A1:{fl(PLAST)}{TRp}"

    # couleurs d'onglets : tableaux de bord / saisie / données / référentiels
    for w_, colr in ((ws_dash, "1F3A5F"), (ws_day, "1F3A5F"), (ws_pd, "1F3A5F"), (ws_det, "2F5D8A"), (ws_par, "FFC000"), (ws_eq, "FFC000"), (ws_aff, "FFC000"),
                     (ws_likp, "FFC000"), (ws_lst, "BFBFBF"), (ws_art, "BFBFBF"), (ws_mlgt, "BFBFBF"), (ws_help, "70AD47")):
        w_.sheet_properties.tabColor = colr
    for w_ in ws_q.values():
        w_.sheet_properties.tabColor = "8A8F98"; w_.sheet_view.zoomScale = 90

    # ---------------- Mode d'emploi
    ws = ws_help
    title(ws, f"Flux Hebdo Dépôt · classeur Power Query · v{VERSION}", "Équivalent Excel de l'app Flux Hebdo (V1 : préparation VL06O, créneaux LIKP, base affrètement).")
    lines = [
        ("Première utilisation", None),
        ("1.", "Ouvrez Flux_Hebdo_PowerQuery.xlsm et cliquez sur « Activer le contenu » (macros et connexions). Si Excel affiche « Microsoft a bloqué l'exécution des macros » : fermez le fichier, clic droit dessus > Propriétés > cochez « Débloquer » > OK, puis rouvrez-le."),
        ("2.", "Feuille Paramètres : les dossiers VL06O et LIKP (SharePoint synchronisé, « Flux_hebdo ») sont déjà renseignés. Vérifiez la « Racine des dossiers synchronisés » (C:\\Users\\votre_nom\\) : elle est calculée automatiquement."),
        ("3.", "Données > Obtenir des données > Options de requête > Classeur actif > Confidentialité : cochez « Ignorer les niveaux de confidentialité ». Sans ce réglage, Excel peut afficher « Formula.Firewall … reconstruisez cette combinaison de données »."),
        ("4.", "Bouton « Tout actualiser » du Tableau de bord (ou Données > Actualiser tout, Ctrl+Alt+F5). La macro lit les dernières extractions VL06O et LIKP des dossiers SharePoint et le collage affrètement, attend la fin, puis affiche le fichier lu pour chaque source."),
        ("5.", "Paramètres > État des sources : fichier lu et date, ou message d'erreur (dossier introuvable, aucun fichier…). Si un dossier est introuvable, collez son chemin complet depuis l'Explorateur Windows (barre d'adresse)."),
        ("Chaque jour", None),
        ("•", "VL06O : déposez la nouvelle extraction dans le dossier VL06O ; la plus récente (date de modification) est lue. Puis bouton « Tout actualiser »."),
        ("•", "LIKP : déposez les extractions dans le dossier LIKP ; elles se complètent, la plus récente l'emporte. La feuille Collage LIKP sert à saisir l'heure d'une livraison sans créneau (prioritaire)."),
        ("•", "Base affrètement : dans Access, tout sélectionner + Ctrl+C, puis bouton « Coller depuis Access et actualiser » de la feuille Collage affrètement."),
        ("•", "Tableau de bord : semaine (liste déroulante en C4) et circuit (liste en G4 : Tous, Entrepot, GMS, Export, Allotie, MDD, Interco). Planning du jour : jour (liste déroulante en C4)."),
        ("•", "Prévision de fin picking / SILO : feuille Équipes, en bas. Départ = heure de l'extraction VL06O du jour ; les heures restantes (aujourd'hui et retards, tous circuits) sont enchaînées sur les postes des équipes, dans l'ordre des horaires."),
        ("Méthode de calcul (identique à l'app et au classeur Analyse_Activité_Préparation)", None),
        ("•", "Postes VL06O à Number of Packages = 0 exclus. UQ/PAL vient du Fichier Article (UQA = PAL, hors ROH et ZNVM), codes comparés sans zéros de tête."),
        ("•", "Pal SILO = arrondi inférieur (colis ÷ UQ/PAL) ; Colis SILO = Pal SILO × UQ/PAL ; Colis picking = colis − Colis SILO. Un poste sans fiche article n'est compté ni en SILO ni en picking."),
        ("•", "Circuit selon la priorité : 1 Entrepot, 2 GMS, 3 Export, 4 Allotie, 6 MDD, 9 Interco. Hr SILO = Pal SILO ÷ 18 ; Hr picking = colis picking ÷ cadence (Export 750, MDD 1300, autres 400)."),
        ("•", "Fait = ligne prélevée (Validat. prélèvement = C, ou statut global C) ; sinon à faire. Statut d’une livraison : Terminée (toutes les lignes faites), Non commencée (aucune), sinon En cours."),
        ("•", "Créneau : créneau fixe client (feuille Listes) prioritaire, sinon heure LIKP = début d'un créneau de 2 h. Échéance de préparation = début du créneau − 30 min ; sans créneau : le jour même à 12h00 (estimée)."),
        ("•", "Jour de chargement d'une livraison : date LIKP, sinon date de chargement VL06O, sinon date d'enlèvement de l'affrètement."),
        ("•", "Une livraison affrétée absente de la VL06O est « Expédiée ». Les codes dépôt et clients « départ direct » (540, COLRUYT → Compans) sont listés mais exclus des totaux."),
        ("•", "Palettes et blocs prévus viennent de la base affrètement : une livraison non affrétée n'en a pas encore (ses Pal SILO restent visibles)."),
        ("Feuilles", None),
        ("Tableau de bord", "En haut : 4 tuiles de la semaine (vert < 85 % de la capacité, orange 85–100 %, rouge > 100 %), le bloc Aujourd'hui (retards, prochaine échéance) et les points d'attention. Dessous : la semaine jour par jour, l'essentiel d'abord et le détail des volumes en bas. Week-end replié : bouton + au-dessus de la colonne J. À droite : graphiques heures faites / à faire vs capacité."),
        ("Planning du jour", "Les créneaux d'une journée : reste à faire, avancement, blocs prévus et n° des livraisons."),
        ("Livraisons", "Détail par livraison (tableau Power Query) : filtrez par date, créneau, statut, transporteur…"),
        ("Planning", "Tous les créneaux de chargement (tableau Power Query)."),
        ("Préparation", "Tous les postes VL06O avec le calcul SILO / picking (tableau Power Query)."),
        ("Paramètres, Équipes, Listes", "Dossiers des extractions et état des sources, cadences, équipes, jours travaillés, capacité du quai, mots-clés interco, départs directs, créneaux fixes, transporteurs."),
        ("Réf Articles, Réf MLGT", f"Référentiels intégrés (Fichier Article du {ref['date']}), utilisés tant qu'aucun fichier n'est indiqué dans Paramètres."),
        ("Si les requêtes n'apparaissent pas", None),
        ("•", "Avec le fichier .xlsm, le bouton « Tout actualiser » recrée tout seul les requêtes et leurs tableaux (code dans la feuille masquée _M). Sinon, recréez-les : Données > Obtenir des données > Autres sources > Requête vide > Éditeur avancé, collez le code du fichier .pq du même nom (dossier excel/powerquery), puis nommez la requête comme le fichier."),
        ("•", "Créez d'abord les fonctions fx…, puis Articles, MLGT, LIKP, Affretement (Fermer et charger dans > Connexion uniquement), puis Preparation, Livraisons et Planning (chargées dans un tableau, en A1 de la feuille du même nom, à la place du tableau vide existant) et Sources (tableau « État des sources » de la feuille Paramètres, à la place du tableau vide)."),
        ("Pas encore dans cette version", None),
        ("•", "Rapatriements, réceptions SST et navettes ; verdict « réel » (la journée passe-t-elle ?) et fin estimée par créneau ; rendement réel entre deux extractions."),
    ]
    r = 4
    ws.column_dimensions["A"].width = 22; ws.column_dimensions["B"].width = 140
    for a_, b_ in lines:
        if b_ is None:
            r += 1
            section(ws, r, 1, a_, 2)
        else:
            ws.cell(row=r, column=1, value=a_).font = f_bold
            c = ws.cell(row=r, column=2, value=b_); c.font = f_b; c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1

    # ---------------- _M : code des requêtes, installé par la macro ToutActualiser (feuille masquée)
    ws = ws_m
    ws.sheet_state = "hidden"
    header_row(ws, 1, 1, ["Requête", "Code M", "Feuille de chargement", "Cellule"], [16, 120, 22, 10])
    target = {"Preparation": ("Préparation", "A1"), "Livraisons": ("Livraisons", "A1"), "Planning": ("Planning", "A1"),
              "Sources": ("Paramètres", f"A{SRC_ROW}")}
    for i, q in enumerate(FUNCTIONS + CONN_ONLY + LOADED, start=2):
        code = read_pq(q)
        assert len(code) < 32000 and not code.startswith("="), q
        ws.cell(row=i, column=1, value=q).font = f_b
        c = ws.cell(row=i, column=2, value=code); c.font = Font(name="Consolas", size=9)
        if q in target:
            ws.cell(row=i, column=3, value=target[q][0]).font = f_b
            ws.cell(row=i, column=4, value=target[q][1]).font = f_b
    ws["F1"] = "Ne pas modifier : la macro « Tout actualiser » crée ou met à jour les requêtes Power Query à partir de ce code (régénéré par build_excel.py)."
    ws["F1"].font = f_sub

    # feuilles retirées : le mode d'emploi (voir excel/README.md) et le collage LIKP (lecture du dossier SharePoint)
    wb.remove(ws_help); wb.remove(ws_likp)

    def sur_circuits(f):
        out, i = "", 0
        while True:
            m = re.search(r"(?<![A-Z_.])(COUNTIFS|SUMIFS)\(", f[i:])
            if not m:
                return out + f[i:]
            a0 = i + m.start(); p = i + m.end(); depth = 1; q = False
            while depth:
                ch = f[p]
                if ch == '"':
                    q = not q
                elif not q:
                    depth += {"(": 1, ")": -1}.get(ch, 0)
                p += 1
            call = f[a0:p]
            out += f[i:a0] + (f"SUMPRODUCT({call})" if ("L_Circuit,fCircuit" in call or "P_Circuit,fCircuit" in call) else call)
            i = p
    for w_ in (ws_dash, ws_det):
        for row_ in w_.iter_rows():
            for c_ in row_:
                if isinstance(c_.value, str) and c_.value.startswith("=") and "_Circuit,fCircuit" in c_.value:
                    c_.value = sur_circuits(c_.value)
    # SILO : le reste à faire se lit dans « Avancement SILO » (statut global de la livraison), pas dans « Avancement » (ligne)
    def silo_av(f):
        out, i = "", 0
        while True:
            m = re.search(r"SUMIFS\((P_Pal_SILO|P_Hr_SILO),", f[i:])
            if not m:
                return out + f[i:]
            a0 = i + m.start(); p_ = i + m.end(); depth = 1; q = False
            while depth:
                ch = f[p_]
                if ch == '"':
                    q = not q
                elif not q:
                    depth += {"(": 1, ")": -1}.get(ch, 0)
                p_ += 1
            out += f[i:a0] + f[a0:p_].replace("P_Avancement,", "P_Avancement_SILO,")
            i = p_
    for w_ in wb.worksheets:
        for row_ in w_.iter_rows():
            for c_ in row_:
                if isinstance(c_.value, str) and c_.value.startswith("=") and "P_Avancement," in c_.value and "SILO" in c_.value:
                    c_.value = silo_av(c_.value)
    wb.code_name = "ThisWorkbook"
    nvba = int(open(os.path.join(HERE, "vba", "vbaProject.sheets")).read())
    assert nvba == len(wb.worksheets), f"vbaProject.bin prévu pour {nvba} feuilles : lancez excel/vba/build_vba.sh {len(wb.worksheets)}"
    for i, w in enumerate(wb.worksheets, start=1):
        w.sheet_properties.codeName = f"Feuil{i}"
    # garde-fou : deux tableaux qui se chevauchent = message « Réparations » à l'ouverture dans Excel
    for w_ in wb.worksheets:
        tb_ = [(x.name, range_boundaries(x.ref)) for x in w_.tables.values()]
        for i_ in range(len(tb_)):
            for j_ in range(i_ + 1, len(tb_)):
                a_, b_ = tb_[i_][1], tb_[j_][1]
                assert a_[2] < b_[0] or b_[2] < a_[0] or a_[3] < b_[1] or b_[3] < a_[1], f"tableaux superposés : {w_.title} {tb_[i_][0]} / {tb_[j_][0]}"
    wb.active = 0; ws_dash.sheet_view.tabSelected = True
    tmp = OUT + ".tmp"
    wb.save(tmp)
    return tmp, qinfo


# ---------------------------------------------------------------- Power Query : DataMashup + connexions
def section_m():
    parts = ["section Section1;", ""]
    for q in FUNCTIONS + CONN_ONLY + LOADED:
        parts.append(f"shared {q} = {read_pq(q)};")
        parts.append("")
    return "\r\n".join(parts)


def zip_bytes(files):
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in files:
            z.writestr(n, data)
    return bio.getvalue()


def xml_attr(s):
    return s.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;").replace(">", "&gt;")


def mashup(qinfo, template_bindings):
    bom = "\ufeff"
    package = zip_bytes([
        ("[Content_Types].xml", (bom + '<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="text/xml" /><Default Extension="m" ContentType="application/x-ms-m" /></Types>').encode("utf-8")),
        ("Config/Package.xml", (bom + '<?xml version="1.0" encoding="utf-8"?><Package xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Version>2.99.202.0</Version><MinVersion>2.21.0.0</MinVersion><Culture>fr-FR</Culture></Package>').encode("utf-8")),
        ("Formulas/Section1.m", section_m().encode("utf-8")),
    ])
    perms = (bom + '<?xml version="1.0" encoding="utf-8"?><PermissionList xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>false</FirewallEnabled></PermissionList>').encode("utf-8")
    items = ['<Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation><StableEntries /></Item>']
    for q in FUNCTIONS + CONN_ONLY + LOADED:
        e = [("IsPrivate", "l0"), ("BufferNextRefresh", "l1"), ("NavigationStepName", "sNavigation"), ("FillErrorCode", "sUnknown"),
             ("FillErrorCount", "l0"), ("FillLastUpdated", "d2026-12-15T08:00:00.0000000Z"), ("AddedToDataModel", "l0"),
             ("FillToDataModelEnabled", "l0")]
        if q in LOADED:
            cols = qinfo[q]["cols"]
            names = json.dumps(cols, ensure_ascii=False)
            rel = json.dumps({"columnCount": len(cols), "keyColumnNames": [], "queryRelationships": [],
                              "columnIdentities": [f"Section1/{q}/AutoRemovedColumns1.{{{c},{i}}}" for i, c in enumerate(cols)],
                              "ColumnCount": len(cols), "KeyColumnNames": [],
                              "ColumnIdentities": [f"Section1/{q}/AutoRemovedColumns1.{{{c},{i}}}" for i, c in enumerate(cols)],
                              "RelationshipInfo": []}, ensure_ascii=False)
            e += [("FillEnabled", "l1"), ("FillObjectType", "sTable"), ("ResultType", "sTable"), ("NameUpdatedAfterFill", "l0"),
                  ("FillTarget", "s" + q), ("FilledCompleteResultToWorksheet", "l1"), ("FillCount", "l0"),
                  ("FillColumnNames", "s" + names), ("FillStatus", "sComplete"), ("RelationshipInfoContainer", "s" + rel)]
        else:
            e += [("FillEnabled", "l0"), ("FillObjectType", "sConnectionOnly"),
                  ("ResultType", "sFunction" if q in FUNCTIONS else "sTable"), ("FillStatus", "sComplete")]
        entries = "".join(f'<Entry Type="{t}" Value="{xml_attr(v)}" />' for t, v in e)
        items.append(f'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{q}</ItemPath></ItemLocation><StableEntries>{entries}</StableEntries></Item>')
    meta_xml = (bom + '<?xml version="1.0" encoding="utf-8"?><LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Items>'
                + "".join(items) + '</Items></LocalPackageMetadataFile>').encode("utf-8")
    meta_content = zip_bytes([])
    metadata = struct.pack("<i", 0) + struct.pack("<i", len(meta_xml)) + meta_xml + struct.pack("<i", len(meta_content)) + meta_content
    blob = (struct.pack("<i", 0) + struct.pack("<i", len(package)) + package + struct.pack("<i", len(perms)) + perms
            + struct.pack("<i", len(metadata)) + metadata + template_bindings)
    b64 = base64.b64encode(blob).decode("ascii")
    xml = '<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">' + b64 + "</DataMashup>"
    return b"\xff\xfe" + xml.encode("utf-16-le")


def template_bindings():
    """Liaisons d'autorisations reprises du modèle Microsoft (connected-workbooks) ; Excel les régénère."""
    p = os.path.join(HERE, "powerquery", "_permission_bindings.bin")
    return open(p, "rb").read()


def inject(tmp, qinfo):
    zin = zipfile.ZipFile(tmp)
    files = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    wbxml = files["xl/workbook.xml"].decode("utf-8")
    rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    ct = files["[Content_Types].xml"].decode("utf-8")

    # feuille -> fichier
    sheet_ids = re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"', wbxml)
    rid_target = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels)) | {b: a for a, b in re.findall(r'Target="([^"]+)"[^>]*Id="(rId\d+)"', rels)}
    sheet_index = {name: i for i, (name, _) in enumerate(sheet_ids)}

    # tables : nom -> fichier
    tables = {}
    for n, data in files.items():
        if n.startswith("xl/tables/table") and n.endswith(".xml"):
            m = re.search(r'displayName="([^"]+)"', data.decode("utf-8"))
            tables[m.group(1)] = n

    conns, defnames = [], []
    for k, q in enumerate(LOADED, start=1):
        tpath = tables[q]
        tx = files[tpath].decode("utf-8")
        cols = qinfo[q]["cols"]
        tx = tx.replace("<table ", '<table tableType="queryTable" ', 1)
        def repl_col(m):
            i = int(m.group(1))
            return f'<tableColumn id="{i}" uniqueName="{i}" name="{m.group(2)}" queryTableFieldId="{i}"'
        tx = re.sub(r'<tableColumn id="(\d+)" name="([^"]*)"', repl_col, tx)
        files[tpath] = tx.encode("utf-8")
        qt_name = f"xl/queryTables/queryTable{k}.xml"
        fields = "".join(f'<queryTableField id="{i}" name="{xml_attr(c)}" tableColumnId="{i}"/>' for i, c in enumerate(cols, start=1))
        files[qt_name] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                          f'<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="ExternalData_{k}" connectionId="{k}" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0">'
                          f'<queryTableRefresh nextId="{len(cols) + 1}"><queryTableFields count="{len(cols)}">{fields}</queryTableFields></queryTableRefresh></queryTable>').encode("utf-8")
        trels = tpath.replace("xl/tables/", "xl/tables/_rels/") + ".rels"
        files[trels] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" Target="../queryTables/queryTable{k}.xml"/></Relationships>').encode("utf-8")
        ct = ct.replace("</Types>", f'<Override PartName="/{qt_name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/></Types>')
        conns.append(f'<connection id="{k}" keepAlive="1" name="Requête - {q}" description="Connexion à la requête « {q} » dans le classeur." type="5" refreshedVersion="8" background="1" saveData="1">'
                     f'<dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={q};Extended Properties=&quot;&quot;" command="SELECT * FROM [{q}]"/></connection>')
        sh = qinfo[q]["sheet"]
        a, b = qinfo[q]["ref"].split(":")
        ma, mb = re.match(r"([A-Z]+)(\d+)", a), re.match(r"([A-Z]+)(\d+)", b)
        absref = f"'{sh}'!${ma.group(1)}${ma.group(2)}:${mb.group(1)}${mb.group(2)}"
        defnames.append(f'<definedName name="ExternalData_{k}" localSheetId="{sheet_index[sh]}" hidden="1">{absref}</definedName>')

    files["xl/connections.xml"] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                                   + "".join(conns) + "</connections>").encode("utf-8")
    ct = ct.replace("</Types>", '<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>'
                    '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>')
    files["customXml/item1.xml"] = mashup(qinfo, template_bindings())
    files["customXml/itemProps1.xml"] = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
                                         f'<ds:datastoreItem ds:itemID="{{{str(uuid.uuid4()).upper()}}}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.microsoft.com/DataMashup"/></ds:schemaRefs></ds:datastoreItem>').encode("utf-8")
    files["customXml/_rels/item1.xml.rels"] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                               '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>').encode("utf-8")
    rels = rels.replace("</Relationships>", '<Relationship Id="rIdConn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/>'
                        '<Relationship Id="rIdMashup1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>')
    if "<definedNames>" in wbxml:
        wbxml = wbxml.replace("<definedNames>", "<definedNames>" + "".join(defnames), 1)
    else:
        wbxml = wbxml.replace("</sheets>", "</sheets><definedNames>" + "".join(defnames) + "</definedNames>", 1)
    files["xl/workbook.xml"] = wbxml.encode("utf-8")
    files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    files["[Content_Types].xml"] = ct.encode("utf-8")

    write_zip(OUT, files)
    write_zip(OUT_XLSM, with_macros(dict(files)))
    os.remove(tmp)


def write_zip(path, files):
    order = ["[Content_Types].xml"] + [n for n in files if n != "[Content_Types].xml"]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n in order:
            z.writestr(n, files[n])


# ---------------------------------------------------------------- macros et boutons (.xlsm)
BUTTONS = {
    # feuille : [(macro, texte, (col0, ligne0, col1, ligne1) en index 0, couleur)]
    "Tableau de bord": [("ToutActualiser", "▶  Tout actualiser", (16, 0, 19, 1), "2F5D8A"),
                        ("FiltreEntrepot", "☐ Entrepot", (5, 2, 7, 3), "DCE6F1", "Filtre Entrepot", "1F3A5F"),
                        ("FiltreMDD", "☐ MDD", (7, 2, 9, 3), "DCE6F1", "Filtre MDD", "1F3A5F"),
                        ("FiltreExport", "☐ Export", (9, 2, 13, 3), "DCE6F1", "Filtre Export", "1F3A5F"),
                        ("FiltreInterco", "☐ Interco", (13, 2, 15, 3), "DCE6F1", "Filtre Interco", "1F3A5F")],
    "Planning du jour": [("ToutActualiser", "▶  Tout actualiser", (41, 0, 43, 1), "2F5D8A")],
    "Planning détaillé": [("EffacerFiltresDetail", "Effacer les filtres", (38, 2, 39, 4), "8A8F98"),
                          ("ToutActualiser", "▶  Tout actualiser", (40, 0, 44, 1), "2F5D8A")],
    "Collage affrètement": [("CollerAffretement", "▶  Coller depuis Access et actualiser", (0, 1, 5, 4), "2F5D8A"),
                            ("EffacerCollageAffretement", "Effacer le collage", (5, 1, 7, 4), "8A8F98")],
}


def sheet_paths(files):
    wbxml = files["xl/workbook.xml"].decode("utf-8")
    rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    targets = {}
    for rel in re.findall(r"<Relationship [^>]*/>", rels):
        rid = re.search(r'Id="([^"]+)"', rel).group(1)
        targets[rid] = re.search(r'Target="([^"]+)"', rel).group(1)
    out = {}
    for tag in re.findall(r"<sheet [^>]*/>", wbxml):
        name = re.search(r'name="([^"]+)"', tag).group(1).replace("&apos;", "'").replace("&amp;", "&")
        t = targets[re.search(r'r:id="([^"]+)"', tag).group(1)]
        out[name] = "xl/" + t.lstrip("/").replace("xl/", "", 1) if not t.startswith("/xl/") else t[1:]
    return out


def shape_xml(idx, macro, text, pos, color, name=None, text_color="FFFFFF"):
    c0, r0, c1, r1 = pos
    return (f'<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:to><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            f'<xdr:sp macro="[0]!{macro}" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{idx}" name="{xml_attr(name or f'Bouton {macro} {idx}')}" descr="{xml_attr(text)}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
            f'<xdr:spPr><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr>'
            f'<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="72000" rIns="72000" rtlCol="0" anchor="ctr"/><a:lstStyle/>'
            f'<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="fr-FR" sz="1100" b="1"><a:solidFill><a:srgbClr val="{text_color}"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr>'
            f'<a:t>{xml_attr(text)}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData fPrintsWithSheet="0"/></xdr:twoCellAnchor>')


def with_macros(files):
    ct = files["[Content_Types].xml"].decode("utf-8")
    ct = ct.replace("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml")
    ct = ct.replace("</Types>", '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>')
    files["xl/vbaProject.bin"] = open(VBA_BIN, "rb").read()
    rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    rels = rels.replace("</Relationships>", '<Relationship Id="rIdVba1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
    files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    paths = sheet_paths(files)
    ndraw = max([int(m) for n in files for m in re.findall(r"xl/drawings/drawing(\d+)\.xml$", n)] or [0])
    for sheet, buttons in BUTTONS.items():
        sp = paths[sheet]
        srels_p = sp.replace("worksheets/", "worksheets/_rels/") + ".rels"
        sxml = files[sp].decode("utf-8")
        shapes = "".join(shape_xml(1000 + i, *b) for i, b in enumerate(buttons))
        m = re.search(r'<drawing [^>]*r:id="([^"]+)"[^>]*/>', sxml)
        if m:      # dessin existant (graphiques) : on y ajoute les boutons
            srels = files[srels_p].decode("utf-8")
            rel = re.search(r'<Relationship [^>]*Id="%s"[^>]*/>' % m.group(1), srels).group(0)
            target = re.search(r'Target="([^"]+)"', rel).group(1)
            dp = "xl/drawings/" + target.split("/")[-1]
            dxml = files[dp].decode("utf-8")
            if "</xdr:wsDr>" in dxml:
                dxml = dxml.replace("</xdr:wsDr>", shapes + "</xdr:wsDr>")
            else:      # dessin openpyxl : espace de noms par défaut, on déclare les préfixes xdr et a
                dxml = dxml.replace("<wsDr ", '<wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ', 1)
                if 'xmlns:a="' not in dxml[:dxml.index(">")]:
                    dxml = dxml.replace("<wsDr ", '<wsDr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ', 1)
                dxml = dxml.replace("</wsDr>", shapes + "</wsDr>")
            files[dp] = dxml.encode("utf-8")
        else:      # nouveau dessin
            ndraw += 1
            dp = f"xl/drawings/drawing{ndraw}.xml"
            files[dp] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                         'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' + shapes + "</xdr:wsDr>").encode("utf-8")
            ct = ct.replace("</Types>", f'<Override PartName="/{dp}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
            rel = f'<Relationship Id="rIdBtn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{ndraw}.xml"/>'
            if srels_p in files:
                files[srels_p] = files[srels_p].decode("utf-8").replace("</Relationships>", rel + "</Relationships>").encode("utf-8")
            else:
                files[srels_p] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                  + rel + "</Relationships>").encode("utf-8")
            if 'xmlns:r=' not in sxml.split(">", 2)[1] and 'xmlns:r=' not in sxml[:500]:
                sxml = sxml.replace("<worksheet ", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ', 1)
            # <drawing> se place après pageMargins / pageSetup / headerFooter et avant legacyDrawing, tableParts, extLst
            for before in ("<legacyDrawing", "<tableParts", "<extLst", "</worksheet>"):
                if before in sxml:
                    sxml = sxml.replace(before, '<drawing r:id="rIdBtn1"/>' + before, 1)
                    break
            files[sp] = sxml.encode("utf-8")
    files["[Content_Types].xml"] = ct.encode("utf-8")
    return files


if __name__ == "__main__":
    tmp, qinfo = build()
    inject(tmp, qinfo)
    print("OK", OUT)
