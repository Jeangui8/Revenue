"""Construit le classeur du Kit Hausse de prix encaissée (v0).

Usage : python3 build_classeur.py [sortie.xlsx]
Le jeu de données est FICTIF (générateur aléatoire à graine fixe).
Les données brutes générées sont aussi écrites en CSV (dossier donnees_fictives/)
pour permettre une vérification indépendante des formules (verifier_classeur.py).
"""
import csv
import datetime as dt
import os
import random
import sys

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference, ScatterChart, Series
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "Kit_Hausse_de_prix_encaissee_v0.xlsx")

# ---------- Capacités ----------
NF = int(os.environ.get("KIT_NF", 5000))   # lignes de facture
NA = int(os.environ.get("KIT_NA", 2000))   # articles
NC = int(os.environ.get("KIT_NC", 200))    # clients
ND = 100    # dérogations
F_END, A_END, C_END = NF + 1, NA + 1, NC + 1

S_LM, S_SC, S_PA = "Lisez-moi", "Score", "Paramètres"
S_F, S_A, S_C = "Données_Factures", "Données_Articles", "Données_Clients"
S_HE, S_CA, S_DI = "Hausse_encaissée", "Cascade", "Dispersion"
S_SV, S_SG = "Seuil_volume", "Segmentation"
S_CL, S_DE, S_SU = "Calendrier", "Dérogations", "Suivi"


def q(sheet):
    return "'" + sheet + "'"


def FR(col):
    return f"{q(S_F)}!${col}$2:${col}${F_END}"


def AR(col):
    return f"{q(S_A)}!${col}$2:${col}${A_END}"


def CR(col):
    return f"{q(S_C)}!${col}$2:${col}${C_END}"


def DR(col):
    return f"{q(S_DI)}!${col}$2:${col}${C_END}"


def P(cell):
    col = "".join(ch for ch in cell if ch.isalpha())
    row = "".join(ch for ch in cell if ch.isdigit())
    return f"{q(S_PA)}!${col}${row}"


# ---------- Styles ----------
INK, ORANGE, ORANGE_SOFT = "1D1D1B", "FF914D", "FFC27F"
F_BASE = Font(name="Arial", size=10, color=INK)
F_BOLD = Font(name="Arial", size=10, bold=True, color=INK)
F_TITLE = Font(name="Arial", size=14, bold=True, color=INK)
F_H2 = Font(name="Arial", size=11, bold=True, color=INK)
F_HEAD = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_INPUT = Font(name="Arial", size=10, color="0000FF")
F_NOTE = Font(name="Arial", size=9, italic=True, color="6B6B68")
F_EX = Font(name="Arial", size=10, bold=True, color=INK)
FILL_HEAD = PatternFill("solid", fgColor=INK)
FILL_HEAD_CALC = PatternFill("solid", fgColor="D9D9D6")
FILL_INPUT = PatternFill("solid", fgColor="FFF4E0")
FILL_CALC = PatternFill("solid", fgColor="F2F2F0")
FILL_KEY = PatternFill("solid", fgColor=ORANGE_SOFT)
FILL_EX = PatternFill("solid", fgColor="FBD603")
THIN = Side(style="thin", color="D9D9D6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
EUR = '#,##0 "€";[Red]-#,##0 "€"'
EUR2 = '#,##0.00 "€"'
PCT = "0.0%"
DATE = "DD/MM/YYYY"

wb = Workbook()
wb.remove(wb.active)


def sheet(name, color):
    ws = wb.create_sheet(name)
    ws.sheet_properties.tabColor = color
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.sheet_view.showGridLines = False
    return ws


def put(ws, ref, value, font=F_BASE, fill=None, fmt=None, border=False, align=None):
    c = ws[ref]
    c.value = value
    c.font = font
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if border:
        c.border = BORDER
    if align:
        c.alignment = align
    return c


def title(ws, text, sub=None):
    put(ws, "A1", text, F_TITLE)
    if sub:
        put(ws, "A2", sub, F_NOTE)


def head(ws, row, labels, calc_from=None, start_col=1):
    """Ligne d'en-tête. calc_from : index (1-based, relatif) à partir duquel les colonnes sont calculées."""
    for i, lab in enumerate(labels):
        col = get_column_letter(start_col + i)
        is_calc = calc_from is not None and (i + 1) >= calc_from
        c = put(ws, f"{col}{row}", lab, F_BOLD if is_calc else F_HEAD,
                FILL_HEAD_CALC if is_calc else FILL_HEAD, border=True,
                align=Alignment(wrap_text=True, vertical="center"))
    ws.row_dimensions[row].height = 32


def inp(ws, ref, value, fmt=None):
    return put(ws, ref, value, F_INPUT, FILL_INPUT, fmt, border=True)


def calc(ws, ref, formula, fmt=None, key=False, bold=False):
    return put(ws, ref, formula, F_BOLD if (key or bold) else F_BASE, FILL_KEY if key else None, fmt, border=True)


def widths(ws, ws_widths):
    for col, w in ws_widths.items():
        ws.column_dimensions[col].width = w


def exemple(ws, ref, text="EXEMPLE FICTIF : remplacez ces données par les vôtres"):
    put(ws, ref, text, F_EX, FILL_EX)


# =====================================================================
# 1. Données fictives
# =====================================================================
rnd = random.Random(2026)
HIKE = dt.date(2026, 7, 1)
FAMILLES = [("Fixation", 0.05), ("Outillage", 0.04), ("Électricité", 0.06), ("Plomberie", 0.05), ("EPI", 0.03)]
COMMERCIAUX = ["Commercial A", "Commercial B", "Commercial C", "Commercial D"]
CANAUX = ["Artisans", "Industrie", "Revendeurs"]

articles = []
for fi, (fam, hausse) in enumerate(FAMILLES):
    for k in range(8):
        code = f"A{fi + 1}{k + 1:03d}"
        cat = round(rnd.uniform(2, 150), 2)
        cout = round(cat * rnd.uniform(0.50, 0.62), 2)
        connu = "Oui" if rnd.random() < 0.3 else "Non"
        articles.append(dict(code=code, lib=f"Article fictif {fam} {k + 1}", fam=fam, cout=cout,
                             hausse=hausse, connu=connu, cat=cat))

clients = []
for i in range(50):
    taille = rnd.lognormvariate(0, 1.0)
    rem = min(0.32, max(0.0, 0.04 + 0.07 * taille + rnd.uniform(-0.03, 0.05)))
    if i in (37, 41, 44, 46, 48):          # petits clients très remisés
        taille, rem = rnd.uniform(0.15, 0.35), rnd.uniform(0.24, 0.30)
    passe = rnd.choices([1.0, 0.6, 0.3, 0.0], weights=[35, 25, 20, 20])[0]
    if taille > 2.5:
        passe = rnd.choice([0.3, 0.0, 0.6])
    clients.append(dict(
        code=f"C{i + 1:03d}", nom=f"Client fictif {i + 1:02d}", com=rnd.choice(COMMERCIAUX),
        canal=rnd.choice(CANAUX), taille=taille, rem=round(rem, 3), passe=passe,
        rist=round(rnd.choice([0, 0, 0.01, 0.02, 0.03]) if taille > 0.8 else 0, 3),
        avoirs=round(rnd.choice([0, 0, 0.005, 0.01]), 3),
        franco=round(rnd.choice([0, 0.005, 0.01, 0.02]), 3),
        escompte=round(rnd.choice([0, 0, 0, 0.01, 0.02]), 3),
        delai=rnd.choice([30, 45, 60]), anc=rnd.randint(1, 25),
        panier=rnd.sample(articles, rnd.randint(5, 12)), perdu=(i in (12, 29))))

mois = [(2026, m) for m in (4, 5, 6, 7, 8, 9)]
lignes = []


def ligne(date, cl, art):
    apres = date >= HIKE
    cat = round(art["cat"] * (1 + art["hausse"]), 2) if apres else art["cat"]
    rem = cl["rem"]
    if apres:
        # le client ne supporte que passe x hausse : la remise augmente d'autant
        rem = 1 - (1 - cl["rem"]) * (1 + cl["passe"] * art["hausse"]) / (1 + art["hausse"])
    rem = round(min(0.6, max(0.0, rem + rnd.uniform(-0.004, 0.004))), 3)
    qte = max(1, int(cl["taille"] * rnd.uniform(4, 40) * (20 / (art["cat"] + 10))) + rnd.randint(0, 3))
    net = round(qte * cat * (1 - rem), 2)
    lignes.append([date, None, cl["code"], art["code"], qte, cat, rem, net, cl["com"]])


for cl in clients:
    for (y, m) in mois:
        if cl["perdu"] and m >= 7:
            continue
        for art in cl["panier"]:
            if rnd.random() < 0.62:
                ligne(dt.date(y, m, rnd.randint(1, 28)), cl, art)
    if not cl["perdu"] and rnd.random() < 0.5:      # couple nouveau après la hausse
        art = rnd.choice([a for a in articles if a not in cl["panier"]])
        ligne(dt.date(2026, rnd.choice([7, 8, 9]), rnd.randint(1, 28)), cl, art)
for _ in range(10):                                   # lignes hors périodes
    cl = rnd.choice(clients)
    ligne(dt.date(2026, 3, rnd.randint(1, 28)), cl, rnd.choice(cl["panier"]))
lignes.sort(key=lambda r: (r[0], r[2], r[3]))
for n, r in enumerate(lignes, 1):
    r[1] = f"F2026-{n:05d}"
assert len(lignes) <= NF

os.makedirs(os.path.join(HERE, "donnees_fictives"), exist_ok=True)
with open(os.path.join(HERE, "donnees_fictives", "factures.csv"), "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["date", "facture", "client", "article", "quantite", "prix_catalogue", "remise", "net", "commercial"])
    w.writerows([[r[0].isoformat()] + r[1:] for r in lignes])
with open(os.path.join(HERE, "donnees_fictives", "articles.csv"), "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["code", "libelle", "famille", "prix_achat", "hausse", "connu"])
    w.writerows([[a["code"], a["lib"], a["fam"], a["cout"], a["hausse"], a["connu"]] for a in articles])
with open(os.path.join(HERE, "donnees_fictives", "clients.csv"), "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["code", "nom", "commercial", "canal", "ristourne", "avoirs", "franco", "escompte", "delai", "anciennete"])
    w.writerows([[c["code"], c["nom"], c["com"], c["canal"], c["rist"], c["avoirs"], c["franco"], c["escompte"],
                  c["delai"], c["anc"]] for c in clients])

# =====================================================================
# 2. Lisez-moi
# =====================================================================
ws = sheet(S_LM, INK)
title(ws, "Kit Hausse de prix encaissée : le classeur", "GFL Consulting · version 0 (en test) · décembre 2026")
exemple(ws, "A4", "Ce classeur s'ouvre sur un EXEMPLE FICTIF. Aucun chiffre ne décrit une entreprise réelle.")
r = 6
blocs = [
    ("À quoi sert ce classeur", [
        "Il mesure, sur vos propres factures, la part de votre dernière hausse de prix que vous n'avez pas encaissée.",
        "Il vous aide ensuite à préparer la prochaine hausse : où sont les fuites, quelle perte de volume vous pouvez accepter, quelle hausse par segment, quel calendrier.",
    ]),
    ("Trois niveaux d'usage", [
        "Niveau 1 (environ 15 minutes, sans données) : onglet Score.",
        "Niveau 2 (2 à 3 heures, vos 50 premiers clients) : onglets Paramètres, Données, puis Hausse_encaissée.",
        "Niveau 3 (toutes vos lignes) : tous les onglets, jusqu'au Calendrier et au Suivi.",
        "Ces durées sont des objectifs de conception. Elles n'ont pas encore été mesurées auprès d'utilisateurs.",
    ]),
    ("Code couleur", [
        "Cellules à fond crème et texte bleu : à saisir par vous.",
        "Cellules à fond gris ou blanc : calculées. Ne les modifiez pas.",
        "Cellules à fond orange : les résultats à regarder en premier.",
    ]),
    ("Pour utiliser vos données", [
        "1. Dans les trois onglets Données, effacez les colonnes à en-tête noir (l'exemple), sans toucher aux colonnes à en-tête gris.",
        "2. Collez vos données en valeurs, à partir de la ligne 2, en respectant l'ordre des colonnes.",
        "3. Dans Paramètres, saisissez la date d'effet de votre dernière hausse, vos familles et vos commerciaux.",
        "4. Lisez d'abord le bloc Contrôles de l'onglet Hausse_encaissée : il signale les lignes non prises en compte.",
        "5. Lisez ensuite les résultats, puis passez aux onglets Cascade, Dispersion, Seuil_volume et Segmentation.",
    ]),
    ("Limites à connaître", [
        f"Capacité : {NF:,} lignes de facture, {NA:,} articles, {NC} clients. Au-delà, les lignes ne sont pas calculées.".replace(",", " "),
        "Les codes client et article doivent être écrits de la même façon dans les trois onglets Données (texte ou nombre, pas un mélange).",
        "Le calcul compare les couples client-article vendus avant et après la hausse. Les couples nouveaux ou arrêtés sont exclus ; l'onglet Hausse_encaissée affiche la part du chiffre d'affaires couverte.",
        "Les ristournes, avoirs, franco et escompte ne figurent pas sur la facture : ils sont estimés dans l'onglet Cascade à partir des pourcentages saisis par client.",
        "Le taux de marge est calculé avec le prix d'achat seul. Il ignore les autres coûts variables (transport, commissions).",
        "Les montants annualisés supposent des volumes constants : ce sont des hypothèses, pas des prévisions.",
        "Les points juridiques (préavis, conditions générales de vente) sont à faire valider par votre conseil avant tout envoi.",
    ]),
    ("Sources des méthodes", [
        "Cascade du prix net et dispersion des prix : M. Marn, E. Roegner, C. Zawada, The Price Advantage, Wiley, 2004.",
        "Perte de volume admissible : T. Nagle et G. Müller, The Strategy and Tactics of Pricing, 6e éd., Routledge, 2018.",
        "Rupture brutale d'une relation commerciale établie : Code de commerce, art. L442-1 II (Légifrance).",
    ]),
]
for h, items in blocs:
    put(ws, f"A{r}", h, F_H2)
    r += 1
    for it in items:
        put(ws, f"A{r}", it, F_BASE, align=WRAP)
        ws.row_dimensions[r].height = 15 if len(it) < 115 else 29
        r += 1
    r += 1
widths(ws, {"A": 125})

# =====================================================================
# 3. Score
# =====================================================================
ws = sheet(S_SC, INK)
title(ws, "Score de maturité : 15 questions", "Répondez par Oui, En partie ou Non. C'est une auto-évaluation : il n'existe pas de moyenne sectorielle fiable à laquelle vous comparer.")
exemple(ws, "A3", "EXEMPLE FICTIF : remplacez les réponses par les vôtres")
head(ws, 4, ["Thème", "Question", "Votre réponse", "Points"], calc_from=4)
THEMES = [
    ("Données", ["Connaissez-vous votre marge par client sur les 12 derniers mois ?",
                 "Connaissez-vous votre marge par référence ?",
                 "Pouvez-vous extraire vos lignes de facture de votre ERP en moins d'une heure ?"],
     "Commencez par remplir l'onglet Données_Factures avec vos 50 premiers clients."),
    ("Tarif et remises", ["Vos remises suivent-elles une grille écrite ?",
                          "Savez-vous quelle remise moyenne obtient chaque client ?",
                          "Vos ristournes de fin d'année sont-elles liées à un engagement écrit du client ?"],
     "Regardez les onglets Cascade et Dispersion : ils montrent où part la remise."),
    ("Dernière hausse", ["Avez-vous mesuré sur vos factures ce que votre dernière hausse a réellement rapporté ?",
                         "Cette hausse était-elle différente selon les familles d'articles ou les types de clients ?",
                         "Aviez-vous calculé la perte de volume que vous pouviez accepter ?"],
     "Mesurez votre dernière hausse dans l'onglet Hausse_encaissée, puis utilisez Seuil_volume."),
    ("Commerciaux", ["Vos commerciaux ont-ils un argumentaire écrit, avec des preuves à montrer au client ?",
                     "Chaque dérogation au tarif est-elle validée et enregistrée ?",
                     "La part variable de vos commerciaux dépend-elle de la marge, et pas seulement du chiffre d'affaires ?"],
     "Ouvrez le registre de l'onglet Dérogations et le kit commercial fourni avec ce classeur."),
    ("Calendrier et suivi", ["Vos clients reçoivent-ils un préavis écrit avant chaque hausse ?",
                             "Vos conditions générales de vente prévoient-elles la révision des prix ?",
                             "Suivez-vous le prix net facturé dans les mois qui suivent une hausse ?"],
     "Préparez votre rétroplanning dans l'onglet Calendrier et vos points de contrôle dans Suivi."),
]
ex_rep = ["En partie", "Non", "Oui", "En partie", "Non", "Non", "Non", "Non", "Non", "En partie", "Non", "Non", "Oui", "En partie", "Non"]
dv = DataValidation(type="list", formula1='"Oui,En partie,Non"', allow_blank=True)
ws.add_data_validation(dv)
row = 5
for ti, (th, qs, _) in enumerate(THEMES):
    for qi, qu in enumerate(qs):
        put(ws, f"A{row}", th, F_BASE, border=True)
        put(ws, f"B{row}", qu, F_BASE, border=True, align=WRAP)
        inp(ws, f"C{row}", ex_rep[ti * 3 + qi])
        dv.add(f"C{row}")
        calc(ws, f"D{row}", f'=IF(C{row}="Oui",2,IF(C{row}="En partie",1,IF(C{row}="Non",0,"")))')
        row += 1
put(ws, "A21", "Votre résultat", F_H2)
put(ws, "A22", "Questions répondues", border=True)
calc(ws, "B22", '=COUNTIF(C5:C19,"Oui")+COUNTIF(C5:C19,"En partie")+COUNTIF(C5:C19,"Non")')
put(ws, "A23", "Score sur 100", F_BOLD, border=True)
calc(ws, "B23", '=IF(B22<15,"Répondez aux 15 questions",ROUND(SUM(D5:D19)/30*100,0))', key=True)
put(ws, "C23", "Oui = 2 points, En partie = 1, Non = 0. Total sur 30, ramené sur 100.", F_NOTE)
head(ws, 25, ["Thème", "Score du thème sur 100", "Clé de tri", "Par où commencer"], calc_from=1)
for i, (th, _, action) in enumerate(THEMES):
    rr = 26 + i
    first = 5 + 3 * i
    put(ws, f"A{rr}", th, border=True)
    calc(ws, f"B{rr}", f"=ROUND(SUM(D{first}:D{first + 2})/6*100,0)")
    calc(ws, f"C{rr}", f"=B{rr}+ROW()/1000")
    put(ws, f"D{rr}", action, border=True)
put(ws, "A32", "Vos 3 priorités (les 3 thèmes les plus faibles)", F_H2)
for k in (1, 2, 3):
    rr = 32 + k
    calc(ws, f"A{rr}", f'=IF($B$22<15,"",INDEX($A$26:$A$30,MATCH(SMALL($C$26:$C$30,{k}),$C$26:$C$30,0)))', key=True)
    calc(ws, f"B{rr}", f'=IF($B$22<15,"",INDEX($D$26:$D$30,MATCH(SMALL($C$26:$C$30,{k}),$C$26:$C$30,0)))')
widths(ws, {"A": 26, "B": 92, "C": 16, "D": 10})
ws.column_dimensions["D"].width = 78
ws.freeze_panes = "A5"

# =====================================================================
# 4. Paramètres
# =====================================================================
ws = sheet(S_PA, INK)
title(ws, "Paramètres", "Tous les onglets lisent ces réglages.")
exemple(ws, "D1")
put(ws, "A3", "Périodes comparées", F_H2)
put(ws, "A4", "Date d'effet de la dernière hausse", border=True); inp(ws, "B4", HIKE, DATE)
put(ws, "A5", "Nombre de mois comparés avant la hausse", border=True); inp(ws, "B5", 3)
put(ws, "A6", "Nombre de mois comparés après la hausse", border=True); inp(ws, "B6", 3)
put(ws, "A8", "Début de la période « Avant »", border=True); calc(ws, "B8", "=EDATE(B4,-B5)", DATE)
put(ws, "A9", "Fin de la période « Avant »", border=True); calc(ws, "B9", "=B4-1", DATE)
put(ws, "A10", "Début de la période « Après »", border=True); calc(ws, "B10", "=B4", DATE)
put(ws, "A11", "Fin de la période « Après »", border=True); calc(ws, "B11", "=EDATE(B4,B6)-1", DATE)
put(ws, "A12", "Classement des articles et des clients", F_H2)
put(ws, "A13", "Classe A : jusqu'à cette part cumulée du chiffre d'affaires", border=True); inp(ws, "B13", 0.8, PCT)
put(ws, "A14", "Classe B : jusqu'à cette part cumulée", border=True); inp(ws, "B14", 0.95, PCT)
put(ws, "C13", "Convention courante (80 % / 95 %), modifiable.", F_NOTE)
put(ws, "A16", "Facteur d'annualisation (12 ÷ mois après)", border=True); calc(ws, "B16", "=12/B6", "0.00")
put(ws, "C16", "Hypothèse : volumes constants sur 12 mois.", F_NOTE)
put(ws, "A18", "Vos listes (10 lignes au maximum chacune)", F_H2)
head(ws, 19, ["Familles d'articles"]); head(ws, 19, ["Commerciaux"], start_col=4)
for i in range(10):
    inp(ws, f"A{20 + i}", FAMILLES[i][0] if i < len(FAMILLES) else None)
    inp(ws, f"D{20 + i}", COMMERCIAUX[i] if i < len(COMMERCIAUX) else None)
put(ws, "A31", "Écrivez les noms exactement comme dans les onglets Données.", F_NOTE)
widths(ws, {"A": 58, "B": 16, "C": 4, "D": 28})

# =====================================================================
# 5. Données_Factures
# =====================================================================
ws = sheet(S_F, ORANGE)
head(ws, 1, ["Date de facture", "N° de facture", "Code client", "Code article", "Quantité",
             "Prix catalogue unitaire HT", "Remise (facultatif)", "Montant net HT", "Commercial",
             "Période", "Clé client-article", "Prix net unitaire", "Prix net avant du couple",
             "Hausse annoncée", "Couple comparable", "Hausse attendue €", "Hausse obtenue €",
             "Hausse non encaissée €", "Famille", "Marge brute €", "Montant catalogue €",
             "Hausse cible de l'article", "Coefficient du client", "Gain visé €", "Client connu"], calc_from=10)
fmts_in = [DATE, None, None, None, "#,##0", EUR2, PCT, EUR2, None]
for i, rw in enumerate(lignes):
    r = i + 2
    for j, v in enumerate(rw):
        c = ws.cell(row=r, column=j + 1, value=v)
        c.font = F_INPUT
        if fmts_in[j]:
            c.number_format = fmts_in[j]
A, PA_ = AR, P
for r in range(2, F_END + 1):
    f = {
        "J": f'=IF(A{r}="","",IF(AND(A{r}>={P("B8")},A{r}<={P("B9")}),"Avant",IF(AND(A{r}>={P("B10")},A{r}<={P("B11")}),"Après","Hors")))',
        "K": f'=IF(A{r}="","",C{r}&"|"&D{r})',
        "L": f'=IF(OR(A{r}="",E{r}=0),"",H{r}/E{r})',
        "M": f'=IF(J{r}<>"Après","",IFERROR(SUMIFS($H$2:$H${F_END},$K$2:$K${F_END},K{r},$J$2:$J${F_END},"Avant")/SUMIFS($E$2:$E${F_END},$K$2:$K${F_END},K{r},$J$2:$J${F_END},"Avant"),""))',
        "N": f'=IF(J{r}<>"Après","",IFERROR(INDEX({AR("E")},MATCH(D{r},{AR("A")},0)),""))',
        "O": f'=IF(J{r}<>"Après","",IF(AND(M{r}<>"",N{r}<>""),1,0))',
        "P": f'=IF(O{r}=1,M{r}*N{r}*E{r},"")',
        "Q": f'=IF(O{r}=1,(L{r}-M{r})*E{r},"")',
        "R": f'=IF(O{r}=1,P{r}-Q{r},"")',
        "S": f'=IF(A{r}="","",IFERROR(INDEX({AR("C")},MATCH(D{r},{AR("A")},0)),""))',
        "T": f'=IF(A{r}="","",IFERROR(H{r}-E{r}*INDEX({AR("D")},MATCH(D{r},{AR("A")},0)),""))',
        "U": f'=IF(A{r}="","",E{r}*F{r})',
        "V": f'=IF(J{r}<>"Après","",IFERROR(INDEX({AR("J")},MATCH(D{r},{AR("A")},0)),""))',
        "W": f'=IF(J{r}<>"Après","",IFERROR(INDEX({DR("L")},MATCH(C{r},{DR("A")},0)),""))',
        "X": f'=IF(J{r}="Après",IF(AND(V{r}<>"",W{r}<>""),H{r}*V{r}*W{r},""),"")',
        "Y": f'=IF(A{r}="","",IF(ISNUMBER(MATCH(C{r},{CR("A")},0)),1,0))',
    }
    for col, formula in f.items():
        c = ws[f"{col}{r}"]
        c.value = formula
        c.font = F_BASE
        c.fill = FILL_CALC
    for col in ("L", "M", "P", "Q", "R", "T", "U", "X"):
        ws[f"{col}{r}"].number_format = EUR2
    for col in ("N", "V", "W"):
        ws[f"{col}{r}"].number_format = PCT
widths(ws, {**{get_column_letter(i): 14 for i in range(1, 26)}, "B": 13, "K": 16, "S": 13})
ws.freeze_panes = "A2"

# =====================================================================
# 6. Données_Articles
# =====================================================================
ws = sheet(S_A, ORANGE)
head(ws, 1, ["Code article", "Libellé", "Famille", "Prix d'achat unitaire actuel HT", "Hausse annoncée",
             "Prix connu du client (Oui / Non)", "CA net période après", "Part cumulée du CA", "Classe",
             "Hausse cible"], calc_from=7)
put(ws, "L1", "Total CA net période après", F_BOLD)
calc(ws, "L2", f"=SUM($G$2:$G${A_END})", EUR)
put(ws, "L4", "Hausse annoncée : 0 % si l'article n'était pas concerné.", F_NOTE)
put(ws, "L5", "Prix connu : un article dont le client connaît et compare le prix.", F_NOTE)
dvo = DataValidation(type="list", formula1='"Oui,Non"', allow_blank=True)
ws.add_data_validation(dvo)
dvo.add(f"F2:F{A_END}")
for i, a in enumerate(articles):
    r = i + 2
    for j, (v, fm) in enumerate([(a["code"], None), (a["lib"], None), (a["fam"], None), (a["cout"], EUR2),
                                 (a["hausse"], PCT), (a["connu"], None)]):
        c = ws.cell(row=r, column=j + 1, value=v)
        c.font = F_INPUT
        if fm:
            c.number_format = fm
for r in range(2, A_END + 1):
    prev = f"(H{r}-G{r}/$L$2)"
    f = {
        "G": f'=IF(A{r}="","",ROUND(SUMIFS({FR("H")},{FR("D")},A{r},{FR("J")},"Après"),2))',
        "H": f'=IF(A{r}="","",IF($L$2=0,0,SUMIF($G$2:$G${A_END},">="&G{r})/$L$2))',
        "I": f'=IF(A{r}="","",IF(G{r}=0,"C",IF({prev}<{P("B13")},"A",IF({prev}<{P("B14")},"B","C"))))',
        "J": f'=IF(A{r}="","",INDEX({q(S_SG)}!$B$6:$C$8,MATCH(I{r},{q(S_SG)}!$A$6:$A$8,0),IF(F{r}="Oui",1,2)))',
    }
    for col, formula in f.items():
        c = ws[f"{col}{r}"]
        c.value = formula
        c.font = F_BASE
        c.fill = FILL_CALC
    ws[f"G{r}"].number_format = EUR
    ws[f"H{r}"].number_format = PCT
    ws[f"J{r}"].number_format = PCT
widths(ws, {"A": 13, "B": 34, "C": 14, "D": 16, "E": 12, "F": 16, "G": 15, "H": 13, "I": 8, "J": 10, "K": 3, "L": 30})
ws.freeze_panes = "A2"

# =====================================================================
# 7. Données_Clients
# =====================================================================
ws = sheet(S_C, ORANGE)
head(ws, 1, ["Code client", "Nom", "Commercial", "Canal", "Ristourne de fin d'année (% du CA net)",
             "Avoirs commerciaux (% du CA net)", "Franco et transport offerts (% du CA net)",
             "Escompte (% du CA net)", "Délai de paiement (jours)", "Ancienneté de la relation (années)"])
put(ws, "L1", "Les quatre pourcentages servent à l'onglet Cascade. Laissez vide si vous ne les connaissez pas.", F_NOTE)
for i, c_ in enumerate(clients):
    r = i + 2
    vals = [(c_["code"], None), (c_["nom"], None), (c_["com"], None), (c_["canal"], None), (c_["rist"], PCT),
            (c_["avoirs"], PCT), (c_["franco"], PCT), (c_["escompte"], PCT), (c_["delai"], "0"), (c_["anc"], "0")]
    for j, (v, fm) in enumerate(vals):
        c = ws.cell(row=r, column=j + 1, value=v)
        c.font = F_INPUT
        if fm:
            c.number_format = fm
widths(ws, {"A": 12, "B": 24, "C": 16, "D": 13, "E": 18, "F": 16, "G": 18, "H": 13, "I": 13, "J": 15, "K": 3})
ws.freeze_panes = "A2"

# =====================================================================
# 8. Hausse_encaissée
# =====================================================================
ws = sheet(S_HE, "6B6B68")
title(ws, "Hausse encaissée : ce que votre dernière hausse a réellement rapporté",
      "Calcul sur les couples client-article vendus avant et après la date d'effet (onglet Paramètres).")
exemple(ws, "E1")
put(ws, "A3", "Résultats", F_H2)
tot_apres = f'SUMIFS({FR("H")},{FR("J")},"Après")'
rows = [
    (4, "Hausse attendue sur la période après", f'=SUM({FR("P")})', EUR, False, "Prix net avant × hausse annoncée × quantité vendue après."),
    (5, "Hausse obtenue", f'=SUM({FR("Q")})', EUR, False, "(Prix net après − prix net avant) × quantité vendue après."),
    (6, "Hausse non encaissée", "=B4-B5", EUR, True, "Attendue moins obtenue."),
    (7, "Taux d'encaissement", '=IF(B4=0,"",B5/B4)', PCT, True, "Obtenue ÷ attendue."),
    (8, "Hausse non encaissée sur 12 mois", f'=B6*{P("B16")}', EUR, False, "Hypothèse : volumes constants."),
    (9, "Part du chiffre d'affaires « après » couverte par le calcul", f'=IF({tot_apres}=0,"",SUMIFS({FR("H")},{FR("O")},1)/{tot_apres})', PCT, False, "Le reste : couples nouveaux, ou articles absents de Données_Articles."),
]
for (r, lab, formula, fmt, key, note) in rows:
    put(ws, f"A{r}", lab, F_BOLD if key else F_BASE, border=True)
    calc(ws, f"B{r}", formula, fmt, key=key)
    put(ws, f"C{r}", note, F_NOTE)
put(ws, "A11", "Contrôles : à lire avant les résultats", F_H2)
ctrl = [
    (12, "Lignes de facture collées", f'=COUNTA({FR("A")})', f'=IF(B12>{NF},"Trop de lignes","OK")'),
    (13, "Capacité du classeur (lignes)", NF, None),
    (14, "Lignes hors des deux périodes (ignorées)", f'=COUNTIF({FR("J")},"Hors")', None),
    (15, "Dates non reconnues (texte au lieu de date)", f'=SUMPRODUCT(--ISTEXT({FR("A")}))', '=IF(B15>0,"À corriger","OK")'),
    (16, "Lignes « après » sans prix avant (couples nouveaux)", f'=COUNTIF({FR("J")},"Après")-COUNT({FR("M")})', None),
    (17, "Lignes dont l'article est inconnu ou sans famille", f'=B12-COUNTIF({FR("S")},"?*")', '=IF(B17>0,"À vérifier","OK")'),
    (18, "Lignes dont le client est inconnu", f'=COUNTIF({FR("Y")},0)', '=IF(B18>0,"À vérifier","OK")'),
    (19, "Écart entre le total et la somme par famille (€)", "=B4-B35", '=IF(ABS(B19)>0.5,"Liste des familles incomplète","OK")'),
    (20, "Écart entre le total et la somme par commercial (€)", "=B4-B49", '=IF(ABS(B20)>0.5,"Liste des commerciaux incomplète","OK")'),
]
for (r, lab, formula, statut) in ctrl:
    put(ws, f"A{r}", lab, border=True)
    calc(ws, f"B{r}", formula, EUR if r >= 19 else "#,##0")
    if statut:
        calc(ws, f"C{r}", statut)


def table_groupe(top, titre, src_col, crit_range):
    put(ws, f"A{top - 1}", titre, F_H2)
    head(ws, top, ["Nom", "Hausse attendue €", "Hausse obtenue €", "Hausse non encaissée €", "Taux d'encaissement"], calc_from=1)
    for i in range(10):
        r = top + 1 + i
        calc(ws, f"A{r}", f'=IF({P(src_col + str(20 + i))}="","",{P(src_col + str(20 + i))})')
        calc(ws, f"B{r}", f'=IF(A{r}="","",SUMIFS({FR("P")},{crit_range},A{r}))', EUR)
        calc(ws, f"C{r}", f'=IF(A{r}="","",SUMIFS({FR("Q")},{crit_range},A{r}))', EUR)
        calc(ws, f"D{r}", f'=IF(A{r}="","",B{r}-C{r})', EUR)
        calc(ws, f"E{r}", f'=IF(A{r}="","",IF(B{r}=0,"",C{r}/B{r}))', PCT)
    t = top + 11
    put(ws, f"A{t}", "Total", F_BOLD, border=True)
    calc(ws, f"B{t}", f"=SUM(B{top + 1}:B{top + 10})", EUR, bold=True)
    calc(ws, f"C{t}", f"=SUM(C{top + 1}:C{top + 10})", EUR, bold=True)
    calc(ws, f"D{t}", f"=B{t}-C{t}", EUR, bold=True)
    calc(ws, f"E{t}", f'=IF(B{t}=0,"",C{t}/B{t})', PCT, bold=True)


table_groupe(24, "Par famille", "A", FR("S"))        # lignes 25-34, total 35
table_groupe(38, "Par commercial", "D", FR("I"))     # lignes 39-48, total 49
put(ws, "A51", "Par client", F_H2)
head(ws, 52, ["Code client", "Nom", "CA net avant", "CA net après", "Hausse attendue €", "Hausse obtenue €",
              "Hausse non encaissée €", "Taux d'encaissement", "Statut"], calc_from=1)
HE0 = 53
for i in range(NC):
    r, s = HE0 + i, i + 2
    calc(ws, f"A{r}", f'=IF({q(S_C)}!A{s}="","",{q(S_C)}!A{s})')
    calc(ws, f"B{r}", f'=IF(A{r}="","",{q(S_C)}!B{s})')
    calc(ws, f"C{r}", f'=IF(A{r}="","",SUMIFS({FR("H")},{FR("C")},A{r},{FR("J")},"Avant"))', EUR)
    calc(ws, f"D{r}", f'=IF(A{r}="","",SUMIFS({FR("H")},{FR("C")},A{r},{FR("J")},"Après"))', EUR)
    calc(ws, f"E{r}", f'=IF(A{r}="","",SUMIFS({FR("P")},{FR("C")},A{r}))', EUR)
    calc(ws, f"F{r}", f'=IF(A{r}="","",SUMIFS({FR("Q")},{FR("C")},A{r}))', EUR)
    calc(ws, f"G{r}", f'=IF(A{r}="","",E{r}-F{r})', EUR)
    calc(ws, f"H{r}", f'=IF(A{r}="","",IF(E{r}=0,"",F{r}/E{r}))', PCT)
    calc(ws, f"I{r}", f'=IF(A{r}="","",IF(AND(C{r}>0,D{r}=0),"Perdu",IF(AND(C{r}=0,D{r}>0),"Nouveau","")))')
HE1 = HE0 + NC - 1
widths(ws, {"A": 52, "B": 24, "C": 30, "D": 22, "E": 20, "F": 18, "G": 22, "H": 19, "I": 12})
ch = BarChart()
ch.type = "col"
ch.title = "Hausse attendue et hausse obtenue par famille (€)"
ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=24, max_row=24 + len(FAMILLES)), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=25, max_row=24 + len(FAMILLES)))
ch.series[0].graphicalProperties.solidFill = "BFBFBB"
ch.series[1].graphicalProperties.solidFill = ORANGE
ch.roundedCorners = False
ch.legend.overlay = False
ch.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.height, ch.width = 8.5, 17
ws.add_chart(ch, "G3")

# =====================================================================
# 9. Cascade
# =====================================================================
ws = sheet(S_CA, "6B6B68")
title(ws, "Cascade : du prix catalogue à ce que vous encaissez réellement",
      "Période « après ». Ristournes, avoirs, franco et escompte sont estimés avec les pourcentages de l'onglet Données_Clients.")
exemple(ws, "F1")
head(ws, 3, ["Poste", "Montant €", "En % du prix catalogue", "Sur 12 mois €", "", "Socle (graphique)", "Barre (graphique)"], calc_from=1)
cat_ap = f'SUMIFS({FR("U")},{FR("J")},"Après")'
postes = [
    (4, "Chiffre d'affaires au prix catalogue", f"={cat_ap}"),
    (5, "Remises sur facture", f"={cat_ap}-{tot_apres}"),
    (6, "Ristournes de fin d'année", f'=SUMPRODUCT({DR("C")},{CR("E")})'),
    (7, "Avoirs commerciaux", f'=SUMPRODUCT({DR("C")},{CR("F")})'),
    (8, "Franco et transport offerts", f'=SUMPRODUCT({DR("C")},{CR("G")})'),
    (9, "Escompte", f'=SUMPRODUCT({DR("C")},{CR("H")})'),
    (10, "Chiffre d'affaires réellement encaissé", "=B4-SUM(B5:B9)"),
]
for (r, lab, formula) in postes:
    put(ws, f"A{r}", lab, F_BOLD if r in (4, 10) else F_BASE, border=True)
    calc(ws, f"B{r}", formula, EUR, key=(r == 10))
    calc(ws, f"C{r}", f'=IF($B$4=0,"",B{r}/$B$4)', PCT)
    calc(ws, f"D{r}", f'=B{r}*{P("B16")}', EUR)
    if r in (4, 10):
        calc(ws, f"F{r}", "=0", EUR)
    else:
        calc(ws, f"F{r}", f"=$B$4-SUM($B$5:B{r})", EUR)
    calc(ws, f"G{r}", f"=B{r}", EUR)
put(ws, "A12", "Poste qui retire le plus", F_BOLD, border=True)
calc(ws, "B12", '=IF(MAX(B5:B9)=0,"",INDEX(A5:A9,MATCH(MAX(B5:B9),B5:B9,0)))', key=True)
put(ws, "A13", "Total retiré entre le catalogue et l'encaissement", border=True)
calc(ws, "B13", "=SUM(B5:B9)", EUR)
calc(ws, "C13", '=IF($B$4=0,"",B13/$B$4)', PCT)
put(ws, "A15", "Les postes 6 à 9 sont des estimations : CA net de chaque client × pourcentage saisi dans Données_Clients.", F_NOTE)
put(ws, "A16", "La colonne « Sur 12 mois » suppose des volumes constants (hypothèse).", F_NOTE)
widths(ws, {"A": 46, "B": 18, "C": 22, "D": 18, "E": 3, "F": 18, "G": 18})
ch = BarChart()
ch.type = "col"
ch.grouping = "stacked"
ch.overlap = 100
ch.title = "Du prix catalogue au chiffre d'affaires encaissé (€)"
ch.add_data(Reference(ws, min_col=6, max_col=7, min_row=3, max_row=10), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=4, max_row=10))
ch.series[0].graphicalProperties.noFill = True
ch.series[0].graphicalProperties.line.noFill = True
ch.series[1].graphicalProperties.solidFill = ORANGE
ch.legend = None
ch.roundedCorners = False
ch.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.height, ch.width = 9, 24
ws.add_chart(ch, "A18")

# =====================================================================
# 10. Dispersion
# =====================================================================
ws = sheet(S_DI, "6B6B68")
head(ws, 1, ["Code client", "Nom", "CA net période après", "CA au prix catalogue", "Remise moyenne sur facture",
             "Ristourne de fin d'année", "Remise totale", "Part cumulée du CA", "Taille", "Niveau de remise",
             "Signal", "Coefficient de hausse"], calc_from=1)
SG = q(S_SG)
for i in range(NC):
    r = i + 2
    calc(ws, f"A{r}", f'=IF({q(S_C)}!A{r}="","",{q(S_C)}!A{r})')
    calc(ws, f"B{r}", f'=IF(A{r}="","",{q(S_C)}!B{r})')
    calc(ws, f"C{r}", f'=IF(A{r}="","",ROUND(SUMIFS({FR("H")},{FR("C")},A{r},{FR("J")},"Après"),2))', EUR)
    calc(ws, f"D{r}", f'=IF(A{r}="","",SUMIFS({FR("U")},{FR("C")},A{r},{FR("J")},"Après"))', EUR)
    calc(ws, f"E{r}", f'=IF(A{r}="","",IF(D{r}=0,"",1-C{r}/D{r}))', PCT)
    calc(ws, f"F{r}", f'=IF(A{r}="","",{q(S_C)}!E{r}+0)', PCT)
    calc(ws, f"G{r}", f'=IF(A{r}="","",IF(E{r}="","",1-(1-E{r})*(1-F{r})))', PCT)
    calc(ws, f"H{r}", f'=IF(A{r}="","",IF($O$2=0,0,SUMIF($C$2:$C${C_END},">="&C{r})/$O$2))', PCT)
    prev = f"(H{r}-C{r}/$O$2)"
    calc(ws, f"I{r}", f'=IF(A{r}="","",IF(C{r}=0,"Sans achat",IF({prev}<{P("B13")},"Grand",IF({prev}<{P("B14")},"Moyen","Petit"))))')
    calc(ws, f"J{r}", f'=IF(A{r}="","",IF(E{r}="","",IF(E{r}>$O$3,"Au-dessus","En dessous")))')
    calc(ws, f"K{r}", f'=IF(A{r}="","",IF(AND(I{r}="Petit",J{r}="Au-dessus"),"Petit client très remisé",""))')
    calc(ws, f"L{r}", f'=IF(A{r}="","",IF(J{r}="",1,IFERROR(INDEX({SG}!$B$31:$C$33,MATCH(I{r},{SG}!$A$31:$A$33,0),IF(J{r}="En dessous",1,2)),1)))', PCT)
put(ws, "N1", "Synthèse", F_H2)
exemple(ws, "P1", "EXEMPLE FICTIF")
put(ws, "N2", "CA net total, période après", border=True); calc(ws, "O2", f"=SUM($C$2:$C${C_END})", EUR)
put(ws, "N3", "Remise moyenne sur facture (pondérée)", border=True); calc(ws, "O3", f'=IF(SUM($D$2:$D${C_END})=0,0,1-O2/SUM($D$2:$D${C_END}))', PCT)
put(ws, "N4", "Petits clients très remisés (nombre)", F_BOLD, border=True); calc(ws, "O4", f'=COUNTIF($K$2:$K${C_END},"Petit client très remisé")', "0", key=True)
put(ws, "N5", "Leur CA net, période après", border=True); calc(ws, "O5", f'=SUMIF($K$2:$K${C_END},"Petit client très remisé",$C$2:$C${C_END})', EUR)
put(ws, "N6", "Remise la plus forte", border=True); calc(ws, "O6", f"=MAX($E$2:$E${C_END})", PCT)
put(ws, "N7", "Remise la plus faible", border=True); calc(ws, "O7", f"=MIN($E$2:$E${C_END})", PCT)
put(ws, "N8", "Un petit client très remisé : classe Petit, remise au-dessus de la moyenne pondérée.", F_NOTE)
widths(ws, {"A": 12, "B": 22, "C": 15, "D": 15, "E": 14, "F": 13, "G": 12, "H": 12, "I": 11, "J": 13, "K": 24, "L": 13, "M": 3, "N": 40, "O": 16, "P": 18})
ws.freeze_panes = "A2"
sc = ScatterChart()
sc.title = "Chaque point est un client : chiffre d'affaires et remise moyenne"
sc.style = 13
sc.x_axis.title = "CA net, période après (€)"
sc.y_axis.title = "Remise moyenne sur facture"
nex = len(clients) + 1
s = Series(Reference(ws, min_col=5, min_row=2, max_row=nex), Reference(ws, min_col=3, min_row=2, max_row=nex), title="Clients")
s.marker.symbol = "circle"
s.marker.size = 7
s.marker.graphicalProperties.solidFill = ORANGE
s.marker.graphicalProperties.line.solidFill = ORANGE
s.graphicalProperties.line.noFill = True
sc.series.append(s)
sc.legend = None
sc.roundedCorners = False
sc.title.overlay = False
sc.x_axis.title.overlay = False
sc.y_axis.title.overlay = False
sc.x_axis.delete = False
sc.y_axis.delete = False
sc.y_axis.number_format = "0%"
sc.height, sc.width = 10, 20
ws.add_chart(sc, "N10")

# =====================================================================
# 11. Seuil_volume
# =====================================================================
ws = sheet(S_SV, "A8A8A4")
title(ws, "Seuil de volume : la baisse de volume que votre hausse peut absorber",
      "Perte de volume admissible = hausse ÷ (taux de marge + hausse). Source : Nagle et Müller, 2018.")
exemple(ws, "F1")
put(ws, "A3", "Simulateur libre", F_H2)
put(ws, "A4", "Taux de marge brute actuel", border=True); inp(ws, "B4", 0.25, PCT)
put(ws, "A5", "Hausse de prix envisagée", border=True); inp(ws, "B5", 0.05, PCT)
put(ws, "A6", "Perte de volume admissible", F_BOLD, border=True)
calc(ws, "B6", '=IF(B4+B5<=0,"",B5/(B4+B5))', PCT, key=True)
put(ws, "C6", "En dessous de cette perte, votre marge en euros augmente. Au-dessus, elle baisse.", F_NOTE)
put(ws, "A9", "Par famille", F_H2)
head(ws, 10, ["Famille", "CA net sur 12 mois", "Taux de marge calculé", "Taux de marge à utiliser (facultatif)",
              "Taux de marge retenu", "Hausse envisagée", "Perte de volume admissible", "Perte de volume que vous attendez",
              "Variation de marge sur 12 mois €", "Lecture"], calc_from=1)
for i in range(10):
    r = 11 + i
    calc(ws, f"A{r}", f'=IF({P("A" + str(20 + i))}="","",{P("A" + str(20 + i))})')
    ca = f'SUMIFS({FR("H")},{FR("S")},A{r},{FR("J")},"Après")'
    calc(ws, f"B{r}", f'=IF(A{r}="","",{ca}*{P("B16")})', EUR)
    calc(ws, f"C{r}", f'=IF(A{r}="","",IF({ca}=0,"",SUMIFS({FR("T")},{FR("S")},A{r},{FR("J")},"Après")/{ca}))', PCT)
    inp(ws, f"D{r}", None, PCT)
    calc(ws, f"E{r}", f'=IF(A{r}="","",IF(D{r}<>"",D{r},C{r}))', PCT)
    inp(ws, f"F{r}", FAMILLES[i][1] if i < len(FAMILLES) else None, PCT)
    calc(ws, f"G{r}", f'=IF(OR(A{r}="",E{r}="",F{r}=""),"",IF(E{r}+F{r}<=0,"",F{r}/(E{r}+F{r})))', PCT, key=True)
    inp(ws, f"H{r}", [0.05, 0.03, 0.12, 0.05, 0.02][i] if i < len(FAMILLES) else None, PCT)
    calc(ws, f"I{r}", f'=IF(OR(A{r}="",E{r}="",F{r}="",H{r}=""),"",B{r}*((1-H{r})*(E{r}+F{r})-E{r}))', EUR)
    calc(ws, f"J{r}", f'=IF(I{r}="","",IF(I{r}>0,"La marge augmente",IF(I{r}<0,"La marge baisse","Marge inchangée")))')
put(ws, "A22", "Le taux de marge est calculé sur la période après : (CA net − quantité × prix d'achat) ÷ CA net. Il ignore les autres coûts variables.", F_NOTE)
put(ws, "A23", "Variation de marge = CA sur 12 mois × ((1 − perte de volume) × (marge + hausse) − marge). Hypothèse : coût d'achat unitaire inchangé.", F_NOTE)
put(ws, "A24", "Les hausses et pertes de volume saisies ici sont des exemples. Ce ne sont pas des recommandations.", F_NOTE)
widths(ws, {"A": 30, "B": 18, "C": 15, "D": 18, "E": 14, "F": 13, "G": 16, "H": 18, "I": 20, "J": 20})

# =====================================================================
# 12. Segmentation
# =====================================================================
ws = sheet(S_SG, "A8A8A4")
title(ws, "Segmentation : une hausse différente selon l'article et le client",
      "Saisissez une hausse cible par case, puis un coefficient par type de client. Les valeurs fournies sont des exemples, pas des recommandations.")
exemple(ws, "F1")
put(ws, "A4", "1. Hausse cible par type d'article", F_H2)
head(ws, 5, ["Classe de l'article", "Prix connu du client", "Prix peu connu"], calc_from=1)
ex_h = {"A": (0.02, 0.04), "B": (0.03, 0.05), "C": (0.04, 0.06)}
for i, cl_ in enumerate("ABC"):
    r = 6 + i
    put(ws, f"A{r}", cl_, F_BOLD, border=True)
    inp(ws, f"B{r}", ex_h[cl_][0], PCT)
    inp(ws, f"C{r}", ex_h[cl_][1], PCT)
put(ws, "E6", "Classe A : les articles qui font l'essentiel de vos ventes (seuils dans Paramètres).", F_NOTE)
put(ws, "E7", "Prix connu : colonne F de Données_Articles. Une case vide compte comme « peu connu ».", F_NOTE)
blocks = [(11, "Nombre d'articles", "0"), (17, "CA net sur 12 mois €", EUR), (23, "Gain de marge sur 12 mois, avant coefficient client €", EUR)]
for (top, lab, fmt) in blocks:
    put(ws, f"A{top - 1}", lab, F_H2)
    head(ws, top, ["Classe de l'article", "Prix connu du client", "Prix peu connu", "Total"], calc_from=1)
    for i, cl_ in enumerate("ABC"):
        r = top + 1 + i
        put(ws, f"A{r}", cl_, F_BOLD, border=True)
        if top == 11:
            calc(ws, f"B{r}", f'=COUNTIFS({AR("I")},$A{r},{AR("F")},"Oui")', fmt)
            calc(ws, f"C{r}", f'=COUNTIF({AR("I")},$A{r})-B{r}', fmt)
        elif top == 17:
            calc(ws, f"B{r}", f'=SUMIFS({AR("G")},{AR("I")},$A{r},{AR("F")},"Oui")*{P("B16")}', fmt)
            calc(ws, f"C{r}", f'=SUMIFS({AR("G")},{AR("I")},$A{r})*{P("B16")}-B{r}', fmt)
        else:
            calc(ws, f"B{r}", f"=B{r - 6}*B{r - 18}", fmt)
            calc(ws, f"C{r}", f"=C{r - 6}*C{r - 18}", fmt)
        calc(ws, f"D{r}", f"=B{r}+C{r}", fmt, bold=True)
put(ws, "A29", "2. Coefficient par type de client", F_H2)
head(ws, 30, ["Taille du client", "Remise en dessous de la moyenne", "Remise au-dessus de la moyenne"], calc_from=1)
ex_c = {"Grand": (1.0, 0.8), "Moyen": (1.0, 1.0), "Petit": (1.0, 1.2)}
for i, t in enumerate(["Grand", "Moyen", "Petit"]):
    r = 31 + i
    put(ws, f"A{r}", t, F_BOLD, border=True)
    inp(ws, f"B{r}", ex_c[t][0], "0%")
    inp(ws, f"C{r}", ex_c[t][1], "0%")
put(ws, "E31", "100 % : le client reçoit la hausse cible de l'article. 80 % : il en reçoit les quatre cinquièmes.", F_NOTE)
put(ws, "E32", "La taille et le niveau de remise de chaque client sont calculés dans l'onglet Dispersion.", F_NOTE)
put(ws, "A36", "3. Résultat du plan de hausse", F_H2)
put(ws, "A37", "Gain de marge visé sur 12 mois, à volume constant", F_BOLD, border=True)
calc(ws, "B37", f'=SUM({FR("X")})*{P("B16")}', EUR, key=True)
put(ws, "A38", "Hausse moyenne pondérée", border=True)
calc(ws, "B38", f'=IF({tot_apres}=0,"",SUM({FR("X")})/{tot_apres})', PCT)
put(ws, "A39", "Taux de marge brute actuel, toutes familles", border=True)
calc(ws, "B39", f'=IF({tot_apres}=0,"",SUMIFS({FR("T")},{FR("J")},"Après")/{tot_apres})', PCT)
put(ws, "A40", "Perte de volume admissible pour cette hausse moyenne", border=True)
calc(ws, "B40", '=IF(OR(B38="",B39=""),"",IF(B38+B39<=0,"",B38/(B38+B39)))', PCT)
put(ws, "C37", "Hypothèse : aucun volume perdu. Comparez avec la ligne 40.", F_NOTE)
put(ws, "C38", "Gain visé ÷ CA net de la période après.", F_NOTE)
widths(ws, {"A": 52, "B": 26, "C": 28, "D": 16, "E": 4})

# =====================================================================
# 13. Calendrier
# =====================================================================
ws = sheet(S_CL, ORANGE_SOFT)
title(ws, "Calendrier : le rétroplanning de votre prochaine hausse",
      "Les dates se calculent à rebours depuis la date d'effet.")
exemple(ws, "E1")
put(ws, "A4", "Date d'effet de la prochaine hausse", F_BOLD, border=True); inp(ws, "B4", dt.date(2027, 4, 1), DATE)
put(ws, "A5", "Préavis donné aux clients (jours)", F_BOLD, border=True); inp(ws, "B5", 60)
put(ws, "C5", "Exemple à remplacer. Le préavis dépend de l'ancienneté de la relation et des usages (Code de commerce, art. L442-1 II) : faites-le valider par votre conseil.", F_NOTE)
head(ws, 7, ["Étape", "Jours d'avance sur l'envoi des courriers", "Date", "Responsable", "Fait (Oui / Non)"], calc_from=3)
ws["D7"].fill = FILL_HEAD; ws["D7"].font = F_HEAD; ws["E7"].fill = FILL_HEAD; ws["E7"].font = F_HEAD
ws["A7"].fill = FILL_HEAD_CALC; ws["A7"].font = F_BOLD
etapes = [
    ("Mesure de la dernière hausse et diagnostic terminés (onglets Hausse_encaissée, Cascade, Dispersion)", 45),
    ("Hausse par segment arrêtée (onglets Seuil_volume et Segmentation)", 30),
    ("Préavis et courriers validés par votre conseil", 21),
    ("Réunion de lancement avec les commerciaux", 14),
    ("Rendez-vous avec les clients stratégiques", 7),
    ("Envoi des courriers à tous les clients", 0),
]
dvf = DataValidation(type="list", formula1='"Oui,Non"', allow_blank=True)
ws.add_data_validation(dvf)
r = 8
for lab, av in etapes:
    put(ws, f"A{r}", lab, border=True, align=WRAP)
    inp(ws, f"B{r}", av)
    calc(ws, f"C{r}", f"=$B$4-$B$5-B{r}", DATE)
    inp(ws, f"D{r}", None); inp(ws, f"E{r}", "Non"); dvf.add(f"E{r}")
    r += 1
put(ws, f"A{r}", "Date d'effet de la hausse", F_BOLD, border=True)
put(ws, f"B{r}", None, border=True)
calc(ws, f"C{r}", "=$B$4", DATE, key=True)
inp(ws, f"D{r}", None); inp(ws, f"E{r}", "Non"); dvf.add(f"E{r}")
r += 1
for n in (1, 3, 6):
    put(ws, f"A{r}", f"Point de contrôle à {n} mois (onglet Suivi)", border=True)
    put(ws, f"B{r}", None, border=True)
    calc(ws, f"C{r}", f"=EDATE($B$4,{n})", DATE)
    inp(ws, f"D{r}", None); inp(ws, f"E{r}", "Non"); dvf.add(f"E{r}")
    r += 1
widths(ws, {"A": 86, "B": 22, "C": 14, "D": 22, "E": 16})

# =====================================================================
# 14. Dérogations
# =====================================================================
ws = sheet(S_DE, ORANGE_SOFT)
title(ws, "Dérogations : le registre de chaque exception à la hausse",
      "Une ligne par dérogation accordée. Les colonnes à en-tête gris se calculent.")
exemple(ws, "F1")
heads = ["Date", "Code client", "Nom", "Commercial", "Demandeur", "Hausse prévue", "Hausse accordée",
         "CA annuel concerné €", "Écart (points)", "Coût annuel €", "Contrepartie obtenue", "Valideur", "Date de fin"]
head(ws, 4, heads)
for col in ("C", "D", "I", "J"):
    ws[f"{col}4"].fill = FILL_HEAD_CALC; ws[f"{col}4"].font = F_BOLD
ex_d = [
    (dt.date(2027, 2, 10), "C003", "Commercial B", 0.05, 0.03, 42000, "Engagement de volume sur 12 mois", "Dirigeant", dt.date(2027, 12, 31)),
    (dt.date(2027, 2, 17), "C011", "Commercial A", 0.04, 0.00, 18000, "Aucune", "Dirigeant", dt.date(2027, 6, 30)),
    (dt.date(2027, 3, 2), "C020", "Commercial C", 0.06, 0.04, 9500, "Paiement à 30 jours au lieu de 60", "Dirigeant", dt.date(2027, 12, 31)),
]
for i in range(ND):
    r = 5 + i
    e = ex_d[i] if i < len(ex_d) else None
    inp(ws, f"A{r}", e[0] if e else None, DATE)
    inp(ws, f"B{r}", e[1] if e else None)
    calc(ws, f"C{r}", f'=IF(B{r}="","",IFERROR(INDEX({CR("B")},MATCH(B{r},{CR("A")},0)),"Client inconnu"))')
    calc(ws, f"D{r}", f'=IF(B{r}="","",IFERROR(INDEX({CR("C")},MATCH(B{r},{CR("A")},0)),""))')
    inp(ws, f"E{r}", e[2] if e else None)
    inp(ws, f"F{r}", e[3] if e else None, PCT)
    inp(ws, f"G{r}", e[4] if e else None, PCT)
    inp(ws, f"H{r}", e[5] if e else None, EUR)
    calc(ws, f"I{r}", f'=IF(B{r}="","",(F{r}-G{r})*100)', "0.0")
    calc(ws, f"J{r}", f'=IF(B{r}="","",H{r}*(F{r}-G{r}))', EUR)
    inp(ws, f"K{r}", e[6] if e else None)
    inp(ws, f"L{r}", e[7] if e else None)
    inp(ws, f"M{r}", e[8] if e else None, DATE)
D_END = 4 + ND
put(ws, "O3", "Par commercial", F_H2)
head(ws, 4, ["Commercial", "Nombre de dérogations", "Coût annuel €"], calc_from=1, start_col=15)
for i in range(10):
    r = 5 + i
    calc(ws, f"O{r}", f'=IF({P("D" + str(20 + i))}="","",{P("D" + str(20 + i))})')
    calc(ws, f"P{r}", f'=IF(O{r}="","",COUNTIF($D$5:$D${D_END},O{r}))', "0")
    calc(ws, f"Q{r}", f'=IF(O{r}="","",SUMIF($D$5:$D${D_END},O{r},$J$5:$J${D_END}))', EUR)
put(ws, "O15", "Total", F_BOLD, border=True)
calc(ws, "P15", f'=COUNTIF($B$5:$B${D_END},"?*")', "0", bold=True)
calc(ws, "Q15", f"=SUM($J$5:$J${D_END})", EUR, key=True)
put(ws, "O17", "Coût annuel = CA annuel concerné × (hausse prévue − hausse accordée).", F_NOTE)
put(ws, "O18", "Le commercial est celui du client dans Données_Clients.", F_NOTE)
widths(ws, {"A": 12, "B": 12, "C": 22, "D": 16, "E": 16, "F": 12, "G": 13, "H": 16, "I": 11, "J": 14, "K": 34, "L": 14, "M": 12, "N": 3, "O": 22, "P": 14, "Q": 16})
ws.freeze_panes = "A5"

# =====================================================================
# 15. Suivi
# =====================================================================
ws = sheet(S_SU, ORANGE_SOFT)
title(ws, "Suivi : la hausse est-elle encaissée, mois après mois ?",
      "À chaque point de contrôle : collez les nouvelles factures, réglez la date d'effet et les mois dans Paramètres, puis recopiez la mesure dans le journal.")
exemple(ws, "E1")
HE = q(S_HE)
put(ws, "A4", "Mesure actuelle", F_H2)
ca_av = f'SUMIFS({FR("H")},{FR("J")},"Avant")'
mes = [
    (5, "Mois mesurés après la hausse", f'={P("B6")}', "0", None),
    (6, "Taux d'encaissement", f"={HE}!B7", PCT, None),
    (7, "Hausse non encaissée €", f"={HE}!B6", EUR, None),
    (8, "CA net mensuel avant la hausse", f'={ca_av}/{P("B5")}', EUR, None),
    (9, "CA net mensuel après la hausse", f'={tot_apres}/{P("B6")}', EUR, None),
    (10, "dont effet prix, par mois", f'={HE}!B5/{P("B6")}', EUR, "Hausse obtenue sur les couples comparables."),
    (11, "dont volume, mix et couples non comparables, par mois", "=B9-B8-B10", EUR, "Le reste de l'écart."),
    (12, "Clients actifs avant la hausse", f'=COUNTIF({HE}!$C${HE0}:$C${HE1},">0")', "0", None),
    (13, "Clients perdus (aucun achat après)", f'=COUNTIF({HE}!$I${HE0}:$I${HE1},"Perdu")', "0", None),
    (14, "Part de clients perdus", '=IF(B12=0,"",B13/B12)', PCT, None),
]
for (r, lab, formula, fmt, note) in mes:
    put(ws, f"A{r}", lab, border=True)
    calc(ws, f"B{r}", formula, fmt, key=(r == 6))
    if note:
        put(ws, f"C{r}", note, F_NOTE)
put(ws, "A16", "Vos seuils d'alerte", F_H2)
put(ws, "A17", "Taux d'encaissement minimum", border=True); inp(ws, "B17", 0.7, PCT)
calc(ws, "C17", '=IF(B6="","",IF(B6<B17,"Alerte : hausse insuffisamment encaissée","OK"))')
put(ws, "A18", "Part de clients perdus maximum", border=True); inp(ws, "B18", 0.05, PCT)
calc(ws, "C18", '=IF(B14="","",IF(B14>B18,"Alerte : trop de clients perdus","OK"))')
put(ws, "A19", "Ces deux seuils sont des exemples. Fixez les vôtres : il n'existe pas de norme.", F_NOTE)
put(ws, "A21", "Journal des points de contrôle (à remplir par collage des valeurs)", F_H2)
head(ws, 22, ["Point", "Date du point", "Taux d'encaissement", "Hausse non encaissée €", "Clients perdus", "Décision prise"])
for i, n in enumerate((1, 3, 6)):
    r = 23 + i
    put(ws, f"A{r}", f"À {n} mois", F_BOLD, border=True)
    inp(ws, f"B{r}", None, DATE); inp(ws, f"C{r}", None, PCT); inp(ws, f"D{r}", None, EUR)
    inp(ws, f"E{r}", None, "0"); inp(ws, f"F{r}", None)
widths(ws, {"A": 54, "B": 18, "C": 44, "D": 24, "E": 16, "F": 40})

for _ws in wb.worksheets:                      # impression : paysage, ajusté à la largeur
    _ws.page_setup.orientation = "landscape"
    _ws.page_setup.fitToWidth = 1
    _ws.page_setup.fitToHeight = 0
    _ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.active = 0
wb.save(OUT)
print("écrit :", OUT, "| lignes de facture fictives :", len(lignes))
