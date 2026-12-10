"""Vérification indépendante : recalcule les résultats en Python (pandas) à partir
des CSV fictifs et les compare aux valeurs du classeur recalculé par LibreOffice.
Usage : python3 verifier_classeur.py classeur.xlsx   (après recalcul)
"""
import sys, os
import pandas as pd
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "Kit_Hausse_de_prix_encaissee_v0.xlsx")
f = pd.read_csv(os.path.join(HERE, "donnees_fictives/factures.csv"), parse_dates=["date"])
a = pd.read_csv(os.path.join(HERE, "donnees_fictives/articles.csv"))
c = pd.read_csv(os.path.join(HERE, "donnees_fictives/clients.csv"))
wb = load_workbook(X, data_only=True)
bad, n = [], 0

def chk(label, got, exp, tol=0.01):
    global n
    n += 1
    ok = (got == exp) if isinstance(exp, str) else (got is not None and got != "" and abs(float(got) - float(exp)) <= tol)
    if not ok:
        bad.append((label, got, exp))

H = pd.Timestamp("2026-07-01")
av0, av1, ap0, ap1 = pd.Timestamp("2026-04-01"), pd.Timestamp("2026-06-30"), H, pd.Timestamp("2026-09-30")
f["per"] = "Hors"
f.loc[(f.date >= av0) & (f.date <= av1), "per"] = "Avant"
f.loc[(f.date >= ap0) & (f.date <= ap1), "per"] = "Après"
f = f.merge(a.rename(columns={"code": "article"}), on="article", how="left")
f["cat_amt"] = f.quantite * f.prix_catalogue
f["marge"] = f.net - f.quantite * f.prix_achat
av = f[f.per == "Avant"].groupby(["client", "article"]).agg(n=("net", "sum"), q=("quantite", "sum"))
av["p_av"] = av.n / av.q
ap = f[f.per == "Après"].merge(av[["p_av"]], left_on=["client", "article"], right_index=True, how="left")
comp = ap[ap.p_av.notna()].copy()
comp["att"] = comp.p_av * comp.hausse * comp.quantite
comp["obt"] = comp.net - comp.p_av * comp.quantite
ATT, OBT = comp.att.sum(), comp.obt.sum()
CA_AP, CA_AV = ap.net.sum(), f[f.per == "Avant"].net.sum()

he = wb["Hausse_encaissée"]
chk("HE attendue", he["B4"].value, ATT); chk("HE obtenue", he["B5"].value, OBT)
chk("HE non encaissée", he["B6"].value, ATT - OBT); chk("HE taux", he["B7"].value, OBT / ATT, 1e-9)
chk("HE annualisée", he["B8"].value, (ATT - OBT) * 4); chk("HE couverture", he["B9"].value, comp.net.sum() / CA_AP, 1e-9)
chk("ctrl lignes", he["B12"].value, len(f)); chk("ctrl hors", he["B14"].value, (f.per == "Hors").sum())
chk("ctrl dates texte", he["B15"].value, 0); chk("ctrl nouveaux couples", he["B16"].value, len(ap) - len(comp))
chk("ctrl article inconnu", he["B17"].value, 0); chk("ctrl client inconnu", he["B18"].value, 0)
chk("ctrl écart famille", he["B19"].value, 0, 0.005); chk("ctrl écart commercial", he["B20"].value, 0, 0.005)
for r in range(25, 35):
    nm = he[f"A{r}"].value
    if nm:
        g = comp[comp.famille == nm]
        chk(f"fam {nm} att", he[f"B{r}"].value, g.att.sum()); chk(f"fam {nm} obt", he[f"C{r}"].value, g.obt.sum())
        chk(f"fam {nm} taux", he[f"E{r}"].value, g.obt.sum() / g.att.sum(), 1e-9)
for r in range(39, 49):
    nm = he[f"A{r}"].value
    if nm:
        g = comp[comp.commercial == nm]
        chk(f"com {nm} att", he[f"B{r}"].value, g.att.sum()); chk(f"com {nm} obt", he[f"C{r}"].value, g.obt.sum())
perdus = 0
for i, cl in c.iterrows():
    r = 53 + i
    assert he[f"A{r}"].value == cl.code
    cav = f[(f.client == cl.code) & (f.per == "Avant")].net.sum(); cap = ap[ap.client == cl.code].net.sum()
    g = comp[comp.client == cl.code]
    chk(f"cli {cl.code} CA av", he[f"C{r}"].value, cav); chk(f"cli {cl.code} CA ap", he[f"D{r}"].value, cap)
    chk(f"cli {cl.code} att", he[f"E{r}"].value, g.att.sum()); chk(f"cli {cl.code} obt", he[f"F{r}"].value, g.obt.sum())
    st = "Perdu" if (cav > 0 and cap == 0) else ("Nouveau" if (cav == 0 and cap > 0) else None)
    perdus += st == "Perdu"
    chk(f"cli {cl.code} statut", he[f"I{r}"].value or "", st or "")

# Dispersion + cascade
di = wb["Dispersion"]
cli = ap.groupby("client").agg(ca=("net", "sum"), cat=("cat_amt", "sum")).reindex(c.code).fillna(0)
tot = cli.ca.sum(); moy = 1 - tot / cli.cat.sum()
ca_r = cli.ca.round(2)
tailles = {}
for i, code in enumerate(c.code):
    r = i + 2
    ca, cat = ca_r[code], cli.cat[code]
    chk(f"disp {code} CA", di[f"C{r}"].value, ca)
    cum_prev = ca_r[ca_r >= ca].sum() / ca_r.sum() - ca / ca_r.sum()
    t = "Sans achat" if ca == 0 else ("Grand" if cum_prev < 0.8 else ("Moyen" if cum_prev < 0.95 else "Petit"))
    tailles[code] = t
    chk(f"disp {code} taille", di[f"I{r}"].value, t)
    if cat > 0:
        rem = 1 - ca / cat
        chk(f"disp {code} remise", di[f"E{r}"].value, rem, 1e-9)
        niv = "Au-dessus" if rem > 1 - ca_r.sum() / cli.cat.sum() else "En dessous"
        chk(f"disp {code} niveau", di[f"J{r}"].value, niv)
        sig = "Petit client très remisé" if (t == "Petit" and niv == "Au-dessus") else ""
        chk(f"disp {code} signal", di[f"K{r}"].value or "", sig)
        coef = {"Grand": (1.0, 0.8), "Moyen": (1.0, 1.0), "Petit": (1.0, 1.2)}[t][0 if niv == "En dessous" else 1]
        cli.loc[code, "coef"] = coef
        chk(f"disp {code} coef", di[f"L{r}"].value, coef, 1e-9)
    else:
        cli.loc[code, "coef"] = 1.0
chk("disp remise moyenne", di["O3"].value, 1 - ca_r.sum() / cli.cat.sum(), 1e-9)
ca_ = wb["Cascade"]
cc = c.set_index("code")
CAT = ap.cat_amt.sum()
ded = [CAT - CA_AP] + [(ca_r * cc[k]).sum() for k in ("ristourne", "avoirs", "franco", "escompte")]
chk("casc catalogue", ca_["B4"].value, CAT)
for r, d in zip(range(5, 10), ded):
    chk(f"casc poste {r}", ca_[f"B{r}"].value, d)
chk("casc encaissé", ca_["B10"].value, CAT - sum(d for d in ded)); chk("casc % encaissé", ca_["C10"].value, (CAT - sum(ded)) / CAT, 1e-9)
labels = ["Remises sur facture", "Ristournes de fin d'année", "Avoirs commerciaux", "Franco et transport offerts", "Escompte"]
chk("casc plus gros poste", ca_["B12"].value, labels[ded.index(max(ded))])
chk("casc base F6", ca_["F6"].value, CAT - ded[0] - ded[1])

# Articles : classes ABC et hausse cible
da = wb["Données_Articles"]
art_ca = ap.groupby("article").net.sum().reindex(a.code).fillna(0).round(2)
T = art_ca.sum()
cible = {"A": (0.02, 0.04), "B": (0.03, 0.05), "C": (0.04, 0.06)}
a = a.set_index("code")
for i, code in enumerate(a.index):
    r = i + 2
    g = art_ca[code]
    prev = art_ca[art_ca >= g].sum() / T - g / T
    k = "C" if g == 0 else ("A" if prev < 0.8 else ("B" if prev < 0.95 else "C"))
    a.loc[code, "classe"] = k
    a.loc[code, "cible"] = cible[k][0 if a.connu[code] == "Oui" else 1]
    chk(f"art {code} CA", da[f"G{r}"].value, g); chk(f"art {code} classe", da[f"I{r}"].value, k)
    chk(f"art {code} cible", da[f"J{r}"].value, a.cible[code], 1e-9)

# Seuil volume
sv = wb["Seuil_volume"]
chk("seuil simulateur", sv["B6"].value, 0.05 / 0.30, 1e-9)
exh = {"Fixation": (0.05, 0.05), "Outillage": (0.04, 0.03), "Électricité": (0.06, 0.12), "Plomberie": (0.05, 0.05), "EPI": (0.03, 0.02)}
for r in range(11, 21):
    nm = sv[f"A{r}"].value
    if nm:
        g = ap[ap.famille == nm]; m = g.marge.sum() / g.net.sum(); h, v = exh[nm]
        chk(f"seuil {nm} CA12", sv[f"B{r}"].value, g.net.sum() * 4); chk(f"seuil {nm} marge", sv[f"C{r}"].value, m, 1e-9)
        chk(f"seuil {nm} perte adm", sv[f"G{r}"].value, h / (m + h), 1e-9)
        dv = g.net.sum() * 4 * ((1 - v) * (m + h) - m)
        chk(f"seuil {nm} variation", sv[f"I{r}"].value, dv)
        chk(f"seuil {nm} lecture", sv[f"J{r}"].value, "La marge augmente" if dv > 0 else "La marge baisse")

# Segmentation
sg = wb["Segmentation"]
for i, k in enumerate("ABC"):
    sub = a[a.classe == k]
    oui = sub[sub.connu == "Oui"].index; non = sub[sub.connu != "Oui"].index
    chk(f"seg nb {k} oui", sg[f"B{12+i}"].value, len(oui)); chk(f"seg nb {k} non", sg[f"C{12+i}"].value, len(non))
    chk(f"seg CA {k} oui", sg[f"B{18+i}"].value, art_ca[oui].sum() * 4); chk(f"seg CA {k} non", sg[f"C{18+i}"].value, art_ca[non].sum() * 4)
    chk(f"seg gain {k} oui", sg[f"B{24+i}"].value, art_ca[oui].sum() * 4 * cible[k][0]); chk(f"seg gain {k} non", sg[f"C{24+i}"].value, art_ca[non].sum() * 4 * cible[k][1])
ap2 = ap.copy()
ap2["cible"] = ap2.article.map(a.cible); ap2["coef"] = ap2.client.map(cli.coef)
gain = (ap2.net * ap2.cible * ap2.coef).sum()
M = ap.marge.sum() / CA_AP
chk("seg gain visé", sg["B37"].value, gain * 4); chk("seg hausse moyenne", sg["B38"].value, gain / CA_AP, 1e-9)
chk("seg marge", sg["B39"].value, M, 1e-9); chk("seg perte adm", sg["B40"].value, (gain / CA_AP) / (gain / CA_AP + M), 1e-9)

# Suivi, Dérogations, Calendrier, Score, Paramètres
su = wb["Suivi"]
chk("suivi taux", su["B6"].value, OBT / ATT, 1e-9); chk("suivi CA av/mois", su["B8"].value, CA_AV / 3); chk("suivi CA ap/mois", su["B9"].value, CA_AP / 3)
chk("suivi effet prix", su["B10"].value, OBT / 3); chk("suivi reste", su["B11"].value, CA_AP / 3 - CA_AV / 3 - OBT / 3)
actifs = (f[f.per == "Avant"].groupby("client").net.sum() > 0).sum()
chk("suivi actifs", su["B12"].value, actifs); chk("suivi perdus", su["B13"].value, perdus); chk("suivi part perdus", su["B14"].value, perdus / actifs, 1e-9)
chk("suivi alerte 1", su["C17"].value, "Alerte : hausse insuffisamment encaissée" if OBT / ATT < 0.7 else "OK")
chk("suivi alerte 2", su["C18"].value, "Alerte : trop de clients perdus" if perdus / actifs > 0.05 else "OK")
de = wb["Dérogations"]
chk("dérog coût 1", de["J5"].value, 42000 * 0.02); chk("dérog coût 2", de["J6"].value, 18000 * 0.04); chk("dérog coût 3", de["J7"].value, 9500 * 0.02)
chk("dérog total", de["Q15"].value, 840 + 720 + 190); chk("dérog nb", de["P15"].value, 3)
chk("dérog nom", de["C5"].value, "Client fictif 03"); chk("dérog com", de["D5"].value, cc.commercial["C003"])
ok_com = sum((de[f"Q{r}"].value or 0) for r in range(5, 15)); chk("dérog somme par commercial", ok_com, 1750)
import datetime as dt
cl_ = wb["Calendrier"]
d0 = dt.datetime(2027, 4, 1)
for r, avance in zip(range(8, 14), (45, 30, 21, 14, 7, 0)):
    chk(f"cal ligne {r}", (cl_[f"C{r}"].value - (d0 - dt.timedelta(days=60 + avance))).days, 0, 0)
chk("cal effet", (cl_["C14"].value - d0).days, 0, 0); chk("cal M+1", (cl_["C15"].value - dt.datetime(2027, 5, 1)).days, 0, 0)
chk("cal M+3", (cl_["C16"].value - dt.datetime(2027, 7, 1)).days, 0, 0); chk("cal M+6", (cl_["C17"].value - dt.datetime(2027, 10, 1)).days, 0, 0)
pa = wb["Paramètres"]
for cell, d in (("B8", av0), ("B9", av1), ("B10", ap0), ("B11", ap1)):
    chk(f"param {cell}", (pd.Timestamp(pa[cell].value) - d).days, 0, 0)
sc = wb["Score"]
rep = ["En partie", "Non", "Oui", "En partie", "Non", "Non", "Non", "Non", "Non", "En partie", "Non", "Non", "Oui", "En partie", "Non"]
pts = [{"Oui": 2, "En partie": 1, "Non": 0}[x] for x in rep]
chk("score", sc["B23"].value, round(sum(pts) / 30 * 100)); chk("score nb", sc["B22"].value, 15)
th = ["Données", "Tarif et remises", "Dernière hausse", "Commerciaux", "Calendrier et suivi"]
sth = [round(sum(pts[i*3:i*3+3]) / 6 * 100) for i in range(5)]
for i in range(5):
    chk(f"score thème {th[i]}", sc[f"B{26+i}"].value, sth[i])
ordre = sorted(range(5), key=lambda i: (sth[i], i))
for k in range(3):
    chk(f"priorité {k+1}", sc[f"A{33+k}"].value, th[ordre[k]])

print(f"{n} contrôles, {len(bad)} écart(s)")
for b in bad[:40]:
    print("  ÉCART", b)
print(f"Chiffres clés de l'exemple : attendue {ATT:,.0f} €, obtenue {OBT:,.0f} €, taux {OBT/ATT:.1%}, couverture {comp.net.sum()/CA_AP:.1%}, "
      f"marge {M:.1%}, clients perdus {perdus}/{actifs}, lignes {len(f)}")
