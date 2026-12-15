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
from openpyxl.utils import get_column_letter, column_index_from_string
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
    ws_par = wb.create_sheet("Paramètres")
    ws_eq = wb.create_sheet("Équipes")
    ws_aff = wb.create_sheet("Collage affrètement")
    ws_likp = wb.create_sheet("Collage LIKP")
    ws_q = {q: wb.create_sheet(LOAD_SHEET[q]) for q in ["Livraisons", "Planning", "Preparation"]}
    ws_lst = wb.create_sheet("Listes")
    ws_art = wb.create_sheet("Réf Articles")
    ws_mlgt = wb.create_sheet("Réf MLGT")
    ws_m = wb.create_sheet("_M")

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
    for col_, w_ in zip("ABCDEF", [36, 12, 12, 12, 12, 14]):
        ws.column_dimensions[col_].width = w_
    r = 5
    section(ws, r - 1, 1, "Équipes de picking (préparateurs)", 4)
    eq_head = ["Équipe", "Début", "Fin", "Personnes", "Durée (h)", "Heures / jour"]
    def teams(r, name, rows):
        header_row(ws, r, 1, eq_head)
        for i, (n, d, f, p) in enumerate(rows, start=1):
            rr = r + i
            ws.cell(row=rr, column=1, value=n).font = f_input
            for col, val in ((2, d), (3, f)):
                c = ws.cell(row=rr, column=col, value=val); c.number_format = "hh:mm"; c.font, c.fill = f_input, fill_in
            c = ws.cell(row=rr, column=4, value=p); c.font, c.fill = f_input, fill_in
            c = ws.cell(row=rr, column=5, value=f"=IF(C{rr}<B{rr},C{rr}+1-B{rr},C{rr}-B{rr})*24"); c.number_format = "0.0"; c.font = f_b
            c = ws.cell(row=rr, column=6, value=f"=D{rr}*E{rr}"); c.number_format = "0.0"; c.font = f_b
        last = r + len(rows)
        add_table(ws, name, f"A{r}:F{last}")
        return r + 1, last
    a, b = teams(r, "tEquipesPick", [("Matin", time(5, 0), time(12, 30), 2), ("Après-midi", time(12, 30), time(20, 0), 2)])
    pick_rows = (a, b)
    rs = b + 2
    ws.cell(row=rs, column=1, value="Capacité picking (h / jour travaillé)").font = f_bold
    c = ws.cell(row=rs, column=2, value=f"=SUM(F{a}:F{b})"); c.number_format = "0.0"; c.font = f_bold
    ws.cell(row=rs + 1, column=1, value="Préparateurs sur la journée").font = f_b
    ws.cell(row=rs + 1, column=2, value=f"=SUM(D{a}:D{b})").font = f_b
    ws.cell(row=rs + 2, column=1, value="Durée moyenne d'un poste (h)").font = f_b
    c = ws.cell(row=rs + 2, column=2, value=f"=IF(B{rs + 1}>0,B{rs}/B{rs + 1},7.5)"); c.number_format = "0.0"; c.font = f_b
    dname(wb, "pCapaPick", f"'Équipes'!$B${rs}")
    dname(wb, "pNbPrep", f"'Équipes'!$B${rs + 1}")
    dname(wb, "pHPoste", f"'Équipes'!$B${rs + 2}")

    r = rs + 5
    section(ws, r - 1, 1, "Équipes SILO (caristes)", 4)
    a, b = teams(r, "tEquipesSilo", [("Matin", time(5, 0), time(12, 30), 1), ("Après-midi", time(12, 30), time(20, 0), 1), ("Nuit", time(20, 0), time(3, 30), 1)])
    silo_rows = (a, b)
    rs2 = b + 2
    ws.cell(row=rs2, column=1, value="Capacité SILO (h / jour travaillé)").font = f_bold
    c = ws.cell(row=rs2, column=2, value=f"=SUM(F{a}:F{b})"); c.number_format = "0.0"; c.font = f_bold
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
    section(ws, F0 - 1, 1, "Prévision de fin (aujourd'hui, tous circuits)", 4)
    vl_at = "INDEX('Paramètres'!$D:$D,MATCH(\"VL06O\",'Paramètres'!$A:$A,0))"
    upto = 'L_Date_chargement,"<="&TODAY(),L_Dans_les_totaux,"Oui"'
    frows = [
        ("Départ du calcul (extraction VL06O)",
         f"=IFERROR(IF(INT({vl_at})=TODAY(),{vl_at},NOW()),NOW())", "dd/mm hh:mm"),
        ("Picking à faire (h) : aujourd'hui et retards", f"=SUMIFS(L_Hr_picking_a_faire,{upto})", "0.0"),
        ("SILO à faire (h) : aujourd'hui et retards", f"=SUMIFS(L_Hr_SILO_a_faire,{upto})", "0.0"),
        ("Fin picking estimée", None, "ddd hh:mm"),
        ("Fin SILO estimée", None, "ddd hh:mm"),
    ]
    for i, (lab, f, fmt) in enumerate(frows):
        ws.cell(row=F0 + i, column=1, value=lab).font = f_bold if f is None else f_b
        c = ws.cell(row=F0 + i, column=2, value=f); c.number_format = fmt; c.font = f_bold
    T0 = f"(MOD($B${F0},1)*24)"
    # colonnes d'aide à droite de chaque tableau d'équipe (H:L)
    def helper(rows_, work, out_row, label):
        a_, b_ = rows_
        hdr = ["Début (h)", "Fin (h)", "Heures dispo après le départ", "Cumul", "Fin si ce poste (h)"]
        for k, h in enumerate(hdr):
            c = ws.cell(row=a_ - 1, column=8 + k, value=h); c.font = Font(name=FONT, size=8, italic=True, color=C_MUTED)
            c.alignment = Alignment(wrap_text=True, horizontal="center")
            ws.column_dimensions[get_column_letter(8 + k)].width = 11
        for rr in range(a_, b_ + 1):
            fx = [f"=B{rr}*24", f"=IF(C{rr}<B{rr},C{rr}+1,C{rr})*24", f"=D{rr}*MAX(0,I{rr}-MAX(H{rr},{T0}))",
                  f"=SUM(J${a_}:J{rr})",
                  f'=IF(AND(D{rr}>0,K{rr}>={work},K{rr}-J{rr}<{work}),MAX(H{rr},{T0})+({work}-(K{rr}-J{rr}))/D{rr},"")']
            for k, f in enumerate(fx):
                c = ws.cell(row=rr, column=8 + k, value=f); c.number_format = "0.00"; c.font = Font(name=FONT, size=8, color="A6A6A6")
        fin = (f'=IF({work}<=0,"Rien à faire",IF(MAX(K{a_}:K{b_})<{work},"Au-delà des équipes (+"&FIXED({work}-MAX(K{a_}:K{b_}),1)&" h)",'
               f'INT($B${F0})+MIN(L{a_}:L{b_})/24))')
        ws.cell(row=out_row, column=2, value=fin)
    helper(pick_rows, f"$B${F0 + 1}", F0 + 3, "picking")
    helper(silo_rows, f"$B${F0 + 2}", F0 + 4, "SILO")
    ws.cell(row=F0 + 5, column=1, value="Les postes doivent être listés dans l'ordre des horaires. Colonnes grises à droite des équipes : détail du calcul.").font = f_sub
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
    N = {}
    for cn in used_L:
        N[cn] = nm("L_", cn); dname(wb, N[cn], L[cn])
    dname(wb, "PL_Date", PL["Date chargement"]); dname(wb, "PL_Cle", PL["Clé"])

    # ---------------- Tableau de bord
    # Haut : 4 tuiles (semaine) colorées selon la charge · Aujourd'hui · Points d'attention.
    # Milieu : semaine jour par jour, l'essentiel d'abord, le détail en bas. Week-end replié (bouton + au-dessus de la colonne).
    # Droite : 3 graphiques (picking, SILO, quai) faites / à faire vs capacité.
    ws = ws_dash
    title(ws, "Flux Hebdo Dépôt · Préparation et chargements",
          "VL06O = avancement · LIKP = créneaux · base affrètement = palettes et blocs prévus. Bouton « Tout actualiser » après chaque nouvelle extraction.")
    sel_font = Font(name=FONT, size=13, bold=True, color="0000FF")
    ws.row_dimensions[4].height = 24
    ws["B4"] = "Lundi de la semaine"; ws["B4"].font = Font(name=FONT, size=11, bold=True); ws["B4"].alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells("C4:D4")
    ws["C4"] = "=TODAY()-WEEKDAY(TODAY(),3)"; ws["C4"].number_format = "dd/mm/yyyy"
    for cc in ("C4", "D4"):
        ws[cc].fill = fill_in; ws[cc].border = box
    ws["C4"].font = sel_font; ws["C4"].alignment = Alignment(horizontal="center", vertical="center")
    ws["C4"].comment = Comment("Par défaut : lundi de la semaine en cours. Choisissez une autre semaine dans la liste, ou tapez une date (un lundi).", "Flux Hebdo")
    for k in range(9):      # lundis de S-4 à S+4 (colonne AZ masquée)
        c = ws.cell(row=1 + k, column=52, value=f"=TODAY()-WEEKDAY(TODAY(),3)+{7 * (k - 4)}"); c.number_format = "dd/mm/yyyy"
    ws.column_dimensions["AZ"].hidden = True
    dvw = DataValidation(type="list", formula1="$AZ$1:$AZ$9", allow_blank=False, showErrorMessage=False)
    ws.add_data_validation(dvw); dvw.add("C4")
    ws["E4"] = '="Sem. "&WEEKNUM(C4,21)'; ws["E4"].font = Font(name=FONT, size=12, bold=True, color=C_TITLE)
    ws["E4"].alignment = Alignment(vertical="center")
    ws["F4"] = "Circuit"; ws["F4"].font = Font(name=FONT, size=11, bold=True); ws["F4"].alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells("G4:J4")
    ws["G4"] = "Tous"
    for cc in ("G4", "H4", "I4", "J4"):
        ws[cc].fill = fill_in; ws[cc].border = box
    ws["G4"].font = sel_font; ws["G4"].alignment = Alignment(horizontal="center", vertical="center")
    dvc = DataValidation(type="list", formula1=f'"{",".join(CIRCUITS)}"', allow_blank=False)
    dvc.error = "Choisissez un circuit dans la liste"; ws.add_data_validation(dvc); dvc.add("G4")
    ws["G4"].comment = Comment("Filtre tout le tableau de bord (tuiles, Aujourd'hui, semaine, graphiques) sur un circuit. "
                               "Les capacités restent celles de toute l'équipe : le taux devient la part de la capacité prise par ce circuit.", "Flux Hebdo")
    ws["AZ12"] = '=IF(G4="Tous","<>(tous)",G4)'      # critère COUNTIFS/SUMIFS du circuit
    dname(wb, "fCircuit", "'Tableau de bord'!$AZ$12")

    D0 = 22                     # ligne des en-têtes de jours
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
    S("Avancement de la préparation (VL06O)")
    R("liv", "Livraisons à charger", cnt())
    R("pretes", "dont prêtes (terminées ou expédiées)", lambda d: f'=COUNTIFS({crit(d)},L_Statut_prepa,"Terminée")+COUNTIFS({crit(d)},L_Statut_prepa,"Expédiée")')
    R("encours", "dont en cours", cnt(',L_Statut_prepa,"En cours"'))
    R("noncom", "dont non commencées", cnt(',L_Statut_prepa,"Non commencée"'))
    R("av", "Avancement (heures faites)", lambda d: f'=IF(({d}{{hs}}+{d}{{hp}})>0,1-({d}{{hsr}}+{d}{{hpr}})/({d}{{hs}}+{d}{{hp}}),"–")', FMT["pct"], "av")
    S("Picking (heures d'un préparateur)")
    R("hpf", "Hr picking faites", lambda d: f"={d}{{hp}}-{d}{{hpr}}", H1)
    R("hpr", "Hr picking à faire", sm("Hr picking à faire"), H1)
    R("capp", "Capacité picking (h)", lambda d: f"=IF({d}${D0 + 2}=1,pCapaPick,0)", H1)
    R("tp", "Taux de charge picking", lambda d: f'=IF({d}{{capp}}>0,{d}{{hp}}/{d}{{capp}},"–")', FMT["pct"], "rate:hp:capp")
    R("need", "Préparateurs nécessaires", lambda d: f"=IF(pHPoste>0,{d}{{hp}}/pHPoste,0)", H1)
    S("SILO (palettes complètes)")
    R("hsf", "Hr SILO faites", lambda d: f"={d}{{hs}}-{d}{{hsr}}", H1)
    R("hsr", "Hr SILO à faire", sm("Hr SILO à faire"), H1)
    R("caps", "Capacité SILO (h)", lambda d: f"=IF({d}${D0 + 2}=1,pCapaSilo,0)", H1)
    R("ts", "Taux de charge SILO", lambda d: f'=IF({d}{{caps}}>0,{d}{{hs}}/{d}{{caps}},"–")', FMT["pct"], "rate:hs:caps")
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
    R("postes", "Postes", sm("Nb postes"))
    R("colis", "Colis", sm("Colis"))
    R("cp", "Colis picking", sm("Colis picking"))
    R("cpr", "Colis picking à faire", sm("Colis picking à faire"))
    R("hp", "Hr picking (total)", sm("Hr picking"), H1)
    R("dur", "Durée picking avec l'équipe (h)", lambda d: f"=IF(pNbPrep>0,{d}{{hp}}/pNbPrep,0)", H1)
    R("pal", "Pal SILO", sm("Pal SILO"))
    R("palr", "Pal SILO à faire", sm("Pal SILO à faire"))
    R("hs", "Hr SILO (total)", sm("Hr SILO"), H1)
    R("aff", "Livraisons affrétées", cnt(',L_Affretee,"Oui"'))
    R("naff", "Livraisons non affrétées (VL06O seule)", cnt(',L_Affretee,"Non"'))
    R("poids", "Poids prévu (t)", lambda d: f"=SUMIFS({N['Poids brut (kg)']},{crit(d)})/1000", "#,##0.0")
    R("interco", "Envois interco (livraisons)", cnt(',L_Interco,"Oui"'))
    R("ext", "Départs directs (hors totaux)", lambda d: f'=COUNTIFS(L_Date_chargement,{d}${D0 + 1},L_Dans_les_totaux,"Non",L_Circuit,fCircuit)')
    # détail par circuit (priorité VL06O : 1 Entrepot, 2 GMS, 3 Export, 4 Allotie, 6 MDD, 9 Interco)
    for col_, titre, unit in (("Hr picking", "Picking par circuit : heures totales", "h"),
                              ("Hr picking à faire", "Picking par circuit : heures à faire", "h à faire"),
                              ("Hr SILO", "SILO par circuit : heures totales", "h"),
                              ("Hr SILO à faire", "SILO par circuit : heures à faire", "h à faire"),
                              ("Colis picking", "Colis picking par circuit", "colis")):
        S(titre)
        for circ in CIRCUITS[1:]:
            R(f"{col_}|{circ}", f"{circ} ({unit})", sm(col_, f',L_Circuit,"{circ}"'), FMT["int"] if unit == "colis" else H1)

    rowof = {}
    r = D0 + 3
    for lab, f, fmt, wk, key in rows:
        if key:
            rowof[key] = r
        r += 1

    # ---- en-tête du tableau semaine
    sec_row = D0 - 1
    ws.cell(row=sec_row, column=2, value="Semaine jour par jour").font = f_sec
    ws.cell(row=sec_row, column=3, value="(week-end : bouton + au-dessus de la colonne J pour l'afficher)").font = f_sub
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

    # ---- tuiles (semaine) : ligne 6 titre, 7 valeur, 8 détail
    TY = 6
    tiles = [
        # (colonnes fusionnées, titre, valeur, format, détail, cellule taux pour la couleur ou None)
        ("B", "B", "Livraisons prêtes (semaine)",
         f'=IF({WK}{rowof["liv"]}>0,{WK}{rowof["pretes"]}/{WK}{rowof["liv"]},"–")', FMT["pct"],
         f'={WK}{rowof["pretes"]}&" prêtes sur "&{WK}{rowof["liv"]}&" · "&{WK}{rowof["noncom"]}&" non commencées"', None),
        ("C", "D", "Picking : heures à faire", f"={WK}{rowof['hpr']}", H1,
         f'=IF(ISNUMBER({WK}{rowof["tp"]}),TEXT({WK}{rowof["tp"]},"0%")&" de la capacité","Pas de capacité")', f"${WK}${rowof['tp']}"),
        ("E", "F", "SILO : heures à faire", f"={WK}{rowof['hsr']}", H1,
         f'=IF(ISNUMBER({WK}{rowof["ts"]}),TEXT({WK}{rowof["ts"]},"0%")&" de la capacité","Pas de capacité")', f"${WK}${rowof['ts']}"),
        ("G", "J", "Blocs prévus", f"={WK}{rowof['blocs']}", FMT["int"],
         f'=IF(ISNUMBER({WK}{rowof["tq"]}),"Quai occupé à "&TEXT({WK}{rowof["tq"]},"0%"),"Pas de capacité quai")', f"${WK}${rowof['tq']}"),
    ]
    tile_fill = PatternFill("solid", fgColor="EEF3F9")
    edge = Side(style="medium", color="FFFFFF")
    for c0, c1, lab, val, fmt, sub, rate in tiles:
        for rr, txt, font, h in ((TY, f'="{lab}"&IF($G$4="Tous",""," · "&$G$4)' if c0 == "B" else lab, Font(name=FONT, size=9, bold=True, color=C_MUTED), 16),
                                 (TY + 1, val, Font(name=FONT, size=22, bold=True, color=C_TITLE), 34),
                                 (TY + 2, sub, Font(name=FONT, size=9, color=C_MUTED), 16)):
            ws.row_dimensions[rr].height = h
            if c0 != c1:
                ws.merge_cells(f"{c0}{rr}:{c1}{rr}")
            cell = ws[f"{c0}{rr}"]; cell.value = txt; cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=(rr != TY + 1))
            if rr == TY + 1:
                cell.number_format = fmt
            for ci in range(column_index_from_string(c0), column_index_from_string(c1) + 1):
                x = ws.cell(row=rr, column=ci); x.fill = tile_fill; x.border = Border(left=edge, right=edge)
        rng = f"{c0}{TY}:{c1}{TY + 2}"
        if rate:
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({rate}),{rate}>1)"], fill=PatternFill("solid", bgColor=RED[0])))
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({rate}),{rate}>=0.85)"], fill=PatternFill("solid", bgColor=ORANGE[0])))
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"ISNUMBER({rate})"], fill=PatternFill("solid", bgColor=GREEN[0])))
    ws.cell(row=TY + 3, column=2, value="Couleurs : vert < 85 % de la capacité · orange 85–100 % · rouge > 100 %").font = Font(name=FONT, size=8, italic=True, color="A6A6A6")

    # ---- Aujourd'hui (gauche) et points d'attention (droite)
    AY = 11
    for cc in range(2, 11):
        ws.cell(row=AY, column=cc).fill = fill_sec
    ws.cell(row=AY, column=2, value="Aujourd'hui").font = f_sec
    c = ws.cell(row=AY, column=3, value="=TODAY()"); c.number_format = "dddd dd/mm"; c.font = f_sec
    ws.merge_cells(start_row=AY, start_column=3, end_row=AY, end_column=4)
    ws.cell(row=AY, column=5, value="Points d'attention (semaine affichée)").font = f_sec
    tday = 'L_Date_chargement,TODAY(),L_Dans_les_totaux,"Oui",L_Circuit,fCircuit'
    pas_pret = f'L_Statut_prepa,"<>Terminée",L_Statut_prepa,"<>Expédiée"'
    today_rows = [
        ("Livraisons à charger", f"=COUNTIFS({tday})", FMT["int"]),
        ("dont pas encore prêtes", f"=COUNTIFS({tday},{pas_pret})", FMT["int"]),
        ("En retard (échéance passée, pas prête)", f'=COUNTIFS({tday},{pas_pret},L_Echeance_prepa,"<"&NOW())', FMT["int"]),
        ("Prochaine échéance à tenir", f'=IFERROR(1/(1/MINIFS(L_Echeance_prepa,{tday},{pas_pret},L_Echeance_prepa,">="&NOW())),"–")', "hh:mm"),
        ("Fin picking estimée (tous circuits)", "=pFinPick", "ddd hh:mm"),
        ("Fin SILO estimée (tous circuits)", "=pFinSilo", "ddd hh:mm"),
        ("Heures à faire : picking | SILO",
         f'=FIXED(SUMIFS(L_Hr_picking_a_faire,{tday}),1)&" h  |  "&FIXED(SUMIFS(L_Hr_SILO_a_faire,{tday}),1)&" h"', "@"),
    ]
    for i, (lab, f, fmt) in enumerate(today_rows):
        rr = AY + 1 + i
        ws.cell(row=rr, column=2, value=lab).font = f_b
        c = ws.cell(row=rr, column=3, value=f); c.number_format = fmt; c.font = f_bold; c.alignment = Alignment(horizontal="center")
        ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
    ws.conditional_formatting.add(f"C{AY + 3}", CellIsRule(operator="greaterThan", formula=["0"], font=Font(bold=True, color=RED[1]), fill=PatternFill("solid", bgColor=RED[0])))
    wk_ = f'L_Date_chargement,">="&$C$4,L_Date_chargement,"<"&$C$4+7,L_Dans_les_totaux,"Oui",L_Circuit,fCircuit'
    att = [
        ("Livraisons sans heure LIKP", f'=COUNTIFS({wk_},L_Source_creneau,"Sans créneau")+COUNTIFS({wk_},L_Source_creneau,"LIKP sans heure")'),
        ("Livraisons non affrétées", f"={WK}{rowof['naff']}"),
        ("Postes sans fiche article", f"=SUMIFS(L_Postes_sans_fiche_article,{wk_})"),
    ]
    for i, (lab, f) in enumerate(att):
        rr = AY + 1 + i
        ws.cell(row=rr, column=5, value=lab).font = f_b
        ws.cell(row=rr, column=5).alignment = Alignment(indent=1)
        c = ws.cell(row=rr, column=10, value=f); c.number_format = FMT["int"]; c.font = f_bold
        ws.conditional_formatting.add(f"J{rr}", CellIsRule(operator="greaterThan", formula=["0"], font=Font(bold=True, color=ORANGE[1]), fill=PatternFill("solid", bgColor=ORANGE[0])))

    # état des sources (tableau Sources de la feuille Paramètres)
    def src(col, name):
        x = f'INDEX(\'Paramètres\'!${col}:${col},MATCH("{name}",\'Paramètres\'!$A:$A,0))'
        return f'IFERROR(IF({x}&""="","",{x}),"")'
    for i, name in enumerate(("VL06O", "LIKP")):
        rr = AY + 4 + i
        ws.cell(row=rr, column=5, value=f"{name} lue").font = f_b
        ws.cell(row=rr, column=5).alignment = Alignment(indent=1)
        c = ws.cell(row=rr, column=6, value=f'=IF({src("C", name)}="","non lue",{src("C", name)})')
        c.font = f_sub; c.alignment = Alignment(horizontal="right")
        ws.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=9)
        c = ws.cell(row=rr, column=10, value=f"={src('D', name)}"); c.number_format = "dd/mm hh:mm"; c.font = f_sub
    ws.cell(row=AY + 4, column=5).comment = Comment("Fichier lu lors du dernier « Tout actualiser ». Détail et erreurs éventuelles : feuille Paramètres, État des sources.", "Flux Hebdo")

    # graphiques
    # séries « capacité » : lignes d'aide, #N/A les jours non travaillés (pas de repère tracé)
    helper = {}
    hr_ = last_row + 3
    ws.cell(hr_ - 1, 2, "Séries des graphiques (capacité les jours travaillés)").font = Font(name=FONT, size=8, italic=True, color="A6A6A6")
    for key in ("capp", "caps", "capq"):
        ws.cell(hr_, 2, f"=B{rowof[key]}")
        for ci in range(3, 10):
            L_ = get_column_letter(ci)
            ws.cell(hr_, ci, f"=IF(N({L_}{rowof[key]})>0,{L_}{rowof[key]},NA())")
        for ci in range(2, 10):
            ws.cell(hr_, ci).font = Font(name=FONT, size=8, color="A6A6A6")
        helper[key] = hr_; hr_ += 1
    ws.conditional_formatting.add(f"C{last_row + 3}:I{hr_ - 1}",
        FormulaRule(formula=[f"ISNA(C{last_row + 3})"], font=Font(color="FFFFFF")))
    cats = Reference(ws, min_col=3, max_col=9, min_row=D0)
    def combo(title_, stack_rows, colors, line_row, ytitle, anchor):
        bar = BarChart(); bar.type = "col"; bar.grouping = "stacked"; bar.overlap = 100; bar.gapWidth = 60
        for rr, colr in zip(stack_rows, colors):
            bar.add_data(Reference(ws, min_col=2, max_col=9, min_row=rr), from_rows=True, titles_from_data=True)
            sp = bar.series[-1].graphicalProperties
            sp.solidFill = colr; sp.line.solidFill = colr
        bar.set_categories(cats)
        ln = LineChart()
        ln.add_data(Reference(ws, min_col=2, max_col=9, min_row=helper[line_row]), from_rows=True, titles_from_data=True)
        ln.set_categories(cats)
        s0 = ln.series[0]
        s0.graphicalProperties.line.noFill = True          # pas de trait : un repère par jour
        s0.marker.symbol = "dash"; s0.marker.size = 20
        s0.marker.graphicalProperties.solidFill = "C00000"
        s0.marker.graphicalProperties.line.solidFill = "C00000"
        s0.smooth = False
        for se in list(bar.series) + list(ln.series):   # jours = texte : strRef (sinon 1, 2, 3… sur l'axe)
            se.cat = AxDataSource(strRef=StrRef(f=f"'Tableau de bord'!$C${D0}:$I${D0}"))
        bar += ln
        bar.title = title_; bar.y_axis.title = ytitle
        bar.height, bar.width = 7.2, 15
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
    combo("Picking : heures faites / à faire vs capacité", [rowof["hpf"], rowof["hpr"]], [FAIT, AFAIRE], "capp", "heures", "L4")
    combo("SILO : heures faites / à faire vs capacité", [rowof["hsf"], rowof["hsr"]], [FAIT, AFAIRE], "caps", "heures", "L20")
    combo("Blocs prévus vs capacité du quai", [rowof["blocs"]], ["4472C4"], "capq", "blocs", "L36")

    # impression : une page en largeur, paysage
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.print_area = f"A1:T{max(hr_, 54)}"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90

    # ---------------- Planning du jour
    ws = ws_day
    title(ws, "Planning de chargement du jour", "Un créneau par ligne, dans l'ordre des chargements. Choisissez le jour dans la liste déroulante en C4 (par défaut : aujourd'hui).")
    ws.row_dimensions[4].height = 24
    ws["B4"] = "Jour"; ws["B4"].font = Font(name=FONT, size=11, bold=True); ws["B4"].alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells("C4:E4")
    ws["C4"] = "=TODAY()"; ws["C4"].number_format = "dddd dd/mm/yyyy"
    for cc in ("C4", "D4", "E4"):
        ws[cc].fill = fill_in; ws[cc].border = box
    ws["C4"].font = Font(name=FONT, size=13, bold=True, color="0000FF"); ws["C4"].alignment = Alignment(horizontal="center", vertical="center")
    # liste déroulante : les 14 jours à partir du lundi de la semaine en cours (colonne Z masquée) ; une autre date peut être tapée
    for k in range(14):
        c = ws.cell(row=1 + k, column=26, value=f"=TODAY()-WEEKDAY(TODAY(),3)+{k}"); c.number_format = "dddd dd/mm/yyyy"
    ws.column_dimensions["Z"].hidden = True
    dvd = DataValidation(type="list", formula1="$Z$1:$Z$14", allow_blank=False, showErrorMessage=False)
    dvd.prompt = "Choisissez un jour dans la liste (flèche à droite) ou tapez une date."; dvd.promptTitle = "Jour"
    ws.add_data_validation(dvd); dvd.add("C4")
    pcols = [("Créneau", "Créneau", None, 14), ("Échéance prépa", "Échéance prépa", "hh:mm", 11), ("Livraisons", "Livraisons", FMT["int"], 10),
             ("Prêtes", "Prêtes", FMT["int"], 8), ("Non commencées", "Non commencées", FMT["int"], 11),
             ("Pal SILO à faire", "Pal SILO à faire", FMT["int"], 10), ("Colis picking à faire", "Colis picking à faire", FMT["int"], 11),
             ("Hr SILO à faire", "Hr SILO à faire", FMT["dec"], 10), ("Hr picking à faire", "Hr picking à faire", FMT["dec"], 10),
             ("Avancement", "Avancement", FMT["pct"], 12), ("Palettes prévues", "Palettes prévues", FMT["int"], 10),
             ("Blocs prévus", "Blocs prévus", FMT["int"], 9), ("Non affrétées", "Non affrétées", FMT["int"], 10),
             ("Statut", "Statut", None, 16), ("Clients", "Clients", None, 55), ("N° livraisons", "N° livraisons", None, 60)]
    HR = 11
    header_row(ws, HR, 2, ["N°"] + [p[0] for p in pcols], [5] + [p[3] for p in pcols])
    NMAX = 24
    for i in range(1, NMAX + 1):
        rr = HR + i
        ws.cell(row=rr, column=2, value=i).font = f_sub
        for k, (lab, qc, fmt, _) in enumerate(pcols):
            col = 3 + k
            cl = PL[qc]
            v = f'=IFERROR(INDEX({cl},MATCH(INT($C$4)&"|"&$B{rr},PL_Cle,0)),"")'
            c = ws.cell(row=rr, column=col, value=v); c.font = f_b; c.border = box
            if fmt:
                c.number_format = fmt
    tr_ = HR + NMAX + 1
    ws.cell(row=tr_, column=2, value="Total").font = f_bold
    for k, (lab, qc, fmt, _) in enumerate(pcols):
        col = 3 + k; L_ = get_column_letter(col)
        if fmt in (FMT["int"], FMT["dec"]):
            c = ws.cell(row=tr_, column=col, value=f"=SUM({L_}{HR + 1}:{L_}{HR + NMAX})"); c.number_format = fmt; c.font = f_bold; c.fill = fill_tot
    av = get_column_letter(3 + 9); st = get_column_letter(3 + 13)
    T_ = lambda k: f"{get_column_letter(3 + k)}{tr_}"         # total d'une colonne de pcols
    rg = lambda k: f"{get_column_letter(3 + k)}{HR + 1}:{get_column_letter(3 + k)}{HR + NMAX}"
    late = f'SUMPRODUCT(ISNUMBER({rg(1)})*({rg(1)}<NOW())*(LEFT({rg(13)},4)<>"Tout"))'
    tile(ws, "C", "D", 6, "Créneaux du jour", "=COUNTIFS(PL_Date,INT($C$4))", FMT["int"],
         f'=IF(C7>{NMAX},"Plus de {NMAX} : voir la feuille Planning","")')
    tile(ws, "E", "G", 6, "Livraisons", f"={T_(2)}", FMT["int"], f'={T_(3)}&" prêtes · "&{T_(4)}&" non commencées"')
    tile(ws, "H", "I", 6, "Prêtes", f'=IF({T_(2)}>0,{T_(3)}/{T_(2)},"–")', FMT["pct"], f'={T_(2)}-{T_(3)}&" restent à préparer"')
    tile(ws, "J", "L", 6, "Heures picking à faire", f"={T_(8)}", "0.0", f'=IF(INT($C$4)=TODAY(),"Fin picking "&IF(ISNUMBER(pFinPick),TEXT(pFinPick,"hh:mm"),pFinPick)&" · fin SILO "&IF(ISNUMBER(pFinSilo),TEXT(pFinSilo,"hh:mm"),pFinSilo),"SILO : "&FIXED({T_(7)},1)&" h à faire")',
         rate=f"IF(pCapaPick>0,{T_(8)}/pCapaPick,\"\")")
    tile(ws, "M", "N", 6, "Blocs prévus", f"={T_(11)}", FMT["int"], f'={T_(10)}&" palettes · "&{T_(12)}&" non affrétées"')
    tile(ws, "O", "P", 6, "En retard", f"={late}", FMT["int"], "échéance passée, pas prêt", alert=f"{late}>0")
    ws.cell(row=9, column=3, value="Lignes en rouge : échéance de préparation passée et créneau pas prêt.").font = Font(name=FONT, size=8, italic=True, color="A6A6A6")
    ws.conditional_formatting.add(f"C{HR + 1}:{get_column_letter(3 + len(pcols) - 1)}{HR + NMAX}",
        FormulaRule(formula=[f'AND(ISNUMBER($D{HR + 1}),$D{HR + 1}<NOW(),LEFT(${st}{HR + 1},4)<>"Tout")'],
                    font=Font(color=RED[1]), fill=PatternFill("solid", bgColor="FDE9EC")))
    ws.conditional_formatting.add(f"{av}{HR + 1}:{av}{HR + NMAX}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="63BE7B"))
    ws.conditional_formatting.add(f"{st}{HR + 1}:{st}{HR + NMAX}", FormulaRule(formula=[f'LEFT({st}{HR + 1},4)="Tout"'], font=Font(name=FONT, color="006100", bold=True)))
    ws.conditional_formatting.add(f"{st}{HR + 1}:{st}{HR + NMAX}", FormulaRule(formula=[f'{st}{HR + 1}="A préparer"'], font=Font(name=FONT, color="9C5700", bold=True)))
    ws.freeze_panes = f"C{HR + 1}"
    ws.column_dimensions["A"].width = 2

    # couleurs d'onglets : tableaux de bord / saisie / données / référentiels
    for w_, colr in ((ws_dash, "1F3A5F"), (ws_day, "1F3A5F"), (ws_par, "FFC000"), (ws_eq, "FFC000"), (ws_aff, "FFC000"),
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
        ("•", "Fait = statut global de prélèvement C ; à faire = A ou B. Statut d'une livraison : Terminée (tout en C), Non commencée (tout en A), sinon En cours."),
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

    wb.code_name = "ThisWorkbook"
    nvba = int(open(os.path.join(HERE, "vba", "vbaProject.sheets")).read())
    assert nvba == len(wb.worksheets), f"vbaProject.bin prévu pour {nvba} feuilles : lancez excel/vba/build_vba.sh {len(wb.worksheets)}"
    for i, w in enumerate(wb.worksheets, start=1):
        w.sheet_properties.codeName = f"Feuil{i}"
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
    "Tableau de bord": [("ToutActualiser", "▶  Tout actualiser", (11, 0, 15, 2), "2F5D8A")],
    "Planning du jour": [("ToutActualiser", "▶  Tout actualiser", (6, 2, 9, 5), "2F5D8A")],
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


def shape_xml(idx, macro, text, pos, color):
    c0, r0, c1, r1 = pos
    return (f'<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:to><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            f'<xdr:sp macro="[0]!{macro}" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{idx}" name="Bouton {xml_attr(macro)} {idx}" descr="{xml_attr(text)}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
            f'<xdr:spPr><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr>'
            f'<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="72000" rIns="72000" rtlCol="0" anchor="ctr"/><a:lstStyle/>'
            f'<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="fr-FR" sz="1100" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr>'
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
