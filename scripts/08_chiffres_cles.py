"""Chiffres clés du projet, relus dans la base nettoyée et dans les tables de résultats du notebook 04.
Écrit data/04_resultats/chiffres_cles.csv, que lisent le support PowerPoint et la note d'une page (script 09).

Lancer depuis la racine du dépôt, après les notebooks 02 à 04 :
    python scripts/08_chiffres_cles.py
"""
import sqlite3
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RES = ROOT / "data" / "04_resultats"
con = sqlite3.connect(ROOT / "data" / "03_propre" / "suivi_pastoral.sqlite")
c = {}

# Taille de la base
c["lignes"] = pd.read_sql("SELECT COUNT(*) AS n FROM reponses", con).n[0]
sites = pd.read_csv(RES / "sites.csv")
c["sites"], c["pays"] = len(sites), sites.pays.nunique()
sm = pd.read_csv(RES / "site_mois.csv")
c["sites_mois"] = len(sm)

# Recoupement avec le fichier mensuel d'ACF
rec = pd.read_csv(RES / "recoupement_acf.csv")
c["variables_sans_ecart"] = int((rec.differents == 0).sum())

# Alertes de novembre 2026
al = pd.read_csv(RES / "alertes_2026_11.csv")
al = al[al.alerte.astype(str) == "True"]
c["alertes_novembre_2026"] = len(al)
for r in al.itertuples():
    cle = f"{r.pays}_{r.indicateur}".lower().replace(" ", "_").replace("é", "e")
    c[f"alerte_{cle}_valeur"] = r.valeur / 100
    c[f"alerte_{cle}_habituel"] = r.valeur_habituelle / 100

# Niger : novembre 2025 et novembre 2026 sur les mêmes sites
ind = pd.read_csv(RES / "indicateurs_pays_mois.csv")
ns = sm[(sm.pays == "Niger") & sm.mois.isin(["2025-11", "2026-11"])].pivot_table(
    index="code_site", columns="mois", values="paturage_insuffisant").dropna()
c["niger_memes_sites"] = len(ns)
c["niger_memes_sites_2025_11"], c["niger_memes_sites_2026_11"] = ns["2025-11"].mean(), ns["2026-11"].mean()

# Niger : novembre le plus haut depuis le début du suivi
nov = ind[(ind.pays == "Niger") & ind.mois.str.endswith("-11")].set_index("mois").part_paturage_insuffisant / 100
c["niger_novembre_max_avant_2026"] = nov.drop("2026-11").max()
c["niger_novembre_max_avant_2026_annee"] = int(nov.drop("2026-11").idxmax()[:4])
c["niger_premier_novembre"] = int(nov.index.min()[:4])

# Niger : 2026 comparé à toutes les années depuis 2019, mois par mois, sur tout le réseau
ind["annee"], ind["m"] = ind.mois.str[:4].astype(int), ind.mois.str[5:].astype(int)
n = ind[(ind.pays == "Niger") & ind.annee.between(2019, 2026)].pivot_table(
    index="m", columns="annee", values="part_paturage_insuffisant") / 100
passe = n.loc[:, 2019:2025]
comp = pd.DataFrame({"mois": n.index, "part_2026": n[2026], "plus_bas_2019_2025": passe.min(axis=1),
                     "plus_haut_2019_2025": passe.max(axis=1)}).loc[1:11]
comp.to_csv(RES / "niger_2026_et_annees_passees.csv", index=False)
for m, nom in ((8, "aout"), (9, "septembre"), (10, "octobre"), (11, "novembre")):
    c[f"niger_{nom}_2026"] = comp.loc[m, "part_2026"]
    c[f"niger_{nom}_plus_haut_2019_2025"] = comp.loc[m, "plus_haut_2019_2025"]
    c[f"niger_{nom}_plus_bas_2019_2025"] = comp.loc[m, "plus_bas_2019_2025"]
sites_niger = ind[(ind.pays == "Niger") & ind.annee.between(2019, 2026) & (ind.m <= 11)].n_paturage
c["niger_sites_min"], c["niger_sites_max"] = sites_niger.min(), sites_niger.max()

# Mêmes sites : octobre et novembre 2026 contre chaque année de 2019 à 2025 (paires de sites présents les deux années)
sm["annee"], sm["m"] = sm.mois.str[:4].astype(int), sm.mois.str[5:].astype(int)
paires = []
for m in (10, 11):
    for an in range(2019, 2026):
        p = sm[(sm.pays == "Niger") & (sm.m == m) & sm.annee.isin([an, 2026])].pivot_table(
            index="code_site", columns="annee", values="paturage_insuffisant").dropna()
        paires.append({"sites": len(p), "avant": p[an].mean(), "en_2026": p[2026].mean()})
paires = pd.DataFrame(paires)
c["memes_sites_oct_nov_paires_sites_min"], c["memes_sites_oct_nov_paires_sites_max"] = paires.sites.min(), paires.sites.max()
c["memes_sites_oct_nov_avant_plus_haut"] = paires.avant.max()
c["memes_sites_oct_nov_2026_min"], c["memes_sites_oct_nov_2026_max"] = paires.en_2026.min(), paires.en_2026.max()

# Novembre 2026 au Niger : nombre de sites et intervalle de confiance (Wilson, 95 %)
r = pd.read_csv(RES / "alertes_2026_11.csv").set_index(["pays", "indicateur"])
k_sites = int(r.loc[("Niger", "part_paturage_insuffisant"), "sites"])
k_oui = round(r.loc[("Niger", "part_paturage_insuffisant"), "valeur"] / 100 * k_sites)
c["niger_novembre_sites"], c["niger_novembre_sites_signalant"] = k_sites, k_oui
z, ph = 1.96, k_oui / k_sites
centre, marge = (ph + z * z / (2 * k_sites)) / (1 + z * z / k_sites), z * ((ph * (1 - ph) / k_sites + z * z / (4 * k_sites ** 2)) ** 0.5) / (1 + z * z / k_sites)
c["niger_novembre_ic_bas"], c["niger_novembre_ic_haut"] = centre - marge, centre + marge
c["niger_mouvement_novembre_2026"] = r.loc[("Niger", "part_mouvement_inhabituel"), "valeur"] / 100
c["niger_mouvement_novembre_habituel"] = r.loc[("Niger", "part_mouvement_inhabituel"), "valeur_habituelle"] / 100
c["mali_annees_de_reference"] = int(r.loc[("Mali", "part_paturage_insuffisant"), "annees_de_reference"])
c["niger_decembre_2026_partiel"] = ind[(ind.pays == "Niger") & (ind.mois == "2026-12")].part_paturage_insuffisant.iloc[0] / 100

# Couverture de la zone sud du réseau (est du Burkina Faso, sud-ouest du Niger) : sites à moins de 300 km du point de référence du notebook 04
c["zone_sud_sites"] = int((sites.km_natitingou <= 300).sum())
zn = pd.read_csv(RES / "zone_natitingou_sites_par_an.csv").set_index("annee").sites_repondants
c["zone_sud_sites_2022"], c["zone_sud_sites_2026"] = zn[2022], zn[2026]

out = RES / "chiffres_cles.csv"
pd.Series(c, name="valeur").to_csv(out, header=True, index_label="chiffre")
print(pd.Series(c).to_string())
