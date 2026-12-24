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

# Niger : le marché tient-il ? Kilos de mil achetés par un bélier, novembre 2026 contre 2023 à 2025
kg = ind[(ind.pays == "Niger") & (ind.m == 11)].set_index("annee").kg_mil_pour_un_belier
c["niger_kg_mil_2026"], c["niger_kg_mil_habituel"] = kg[2026], kg.loc[2023:2025].mean()
prix = sm[(sm.pays == "Niger") & (sm.mois == "2026-11")]
c["niger_kg_mil_sites"] = int((prix.prix_belier / prix.prix_mil_kg).count())
rep = pd.read_sql("SELECT r.*, s.pays, substr(date_reponse, 1, 7) AS mois FROM reponses r JOIN sites s USING (code_site)", con)
nn = rep[(rep.pays == "Niger") & (rep.mois == "2026-11")]
bouc = (nn.groupby("code_site").prix_bouc.median() / nn.groupby("code_site").prix_mil_kg.median()).dropna()
c["niger_bouc_sites"], c["niger_bouc_moins_de_90_kg"] = len(bouc), int((bouc < 90).sum())

# Niger : direction des mouvements signalés en novembre 2026 (un site peut signaler les deux)
mv = nn.dropna(subset=["type_mouvement"])
c["niger_mouvement_sites"] = mv.code_site.nunique()
c["niger_mouvement_sites_repondants"] = int(prix.mouvement_inhabituel.count())
c["niger_mouvement_arrivees"] = mv[mv.type_mouvement.str.startswith("Arrivee")].code_site.nunique()
c["niger_mouvement_departs"] = mv[mv.type_mouvement.str.startswith("Depart")].code_site.nunique()

# L'alerte tient-elle avec une règle plus dure ? Site compté si la majorité de ses jours de réponse sont « insuffisants »
rep["insuffisant"] = rep.paturage.map({"Insuffisante": 1.0, "Tres insuffisante": 1.0, "Moyenne": 0.0, "Suffisante": 0.0, "Tres suffisante": 0.0})
maj = (rep.groupby(["pays", "mois", "code_site"]).insuffisant.mean().dropna() > 0.5).groupby(["pays", "mois"]).mean()
c["niger_majorite_jours_2026"] = maj["Niger", "2026-11"]
c["mali_majorite_jours_ecart"] = maj["Mali", "2026-11"] - maj["Mali"].reindex(["2023-11", "2024-11", "2025-11"]).mean()

# Les cinq alertes avec la règle dure : le problème doit être signalé la majorité des jours de réponse
rep["eau_insuffisante"] = rep.eau.map({"Insuffisante": 1.0, "Tres insuffisante": 1.0, "Moyenne": 0.0, "Suffisante": 0.0, "Tres suffisante": 0.0})
rep["maladie_oui"] = rep.maladie.map({"Oui": 1.0, "Non": 0.0})
colonne_brute = {"part_paturage_insuffisant": "insuffisant", "part_eau_insuffisante": "eau_insuffisante", "part_maladie": "maladie_oui"}
dure = []
for a in al.itertuples():
    parts = (rep[rep.pays == a.pays].groupby(["mois", "code_site"])[colonne_brute[a.indicateur]].mean().dropna() > 0.5).groupby("mois").mean() * 100
    habituel = parts.reindex(["2023-11", "2024-11", "2025-11"]).mean()
    dure.append({"pays": a.pays, "indicateur": a.indicateur, "valeur": parts["2026-11"], "valeur_habituelle": habituel,
                 "ecart_points": parts["2026-11"] - habituel, "alerte": parts["2026-11"] - habituel >= 15})
dure = pd.DataFrame(dure).sort_values("ecart_points", ascending=False)
dure.round(1).to_csv(RES / "alertes_2026_11_regle_dure.csv", index=False)
c["alertes_qui_tiennent_regle_dure"] = int(dure.alerte.sum())

# Seuil de prix : moyenne du même mois sur les 3 années précédentes, car un seuil fixe de 246 kg aurait sonné presque tout le temps
kg_mois = ind[ind.pays == "Niger"].set_index(["annee", "m"]).kg_mil_pour_un_belier
fixe = kg_mois[kg_mois.index.get_level_values(0).isin([2023, 2024, 2025])]
c["niger_kg_mil_mois_sous_seuil_fixe"], c["niger_kg_mil_mois_2023_2025"] = int((fixe < c["niger_kg_mil_habituel"]).sum()), len(fixe)
c["niger_kg_mil_seuil_decembre"] = sum(kg_mois[a, 12] for a in (2023, 2024, 2025)) / 3
nov_bouc = rep[(rep.pays == "Niger") & (rep.mois == "2023-11")].groupby("code_site")[["prix_bouc", "prix_mil_kg"]].median()
nov_bouc = (nov_bouc.prix_bouc / nov_bouc.prix_mil_kg).dropna()
c["niger_bouc_sites_2023"], c["niger_bouc_moins_de_90_kg_2023"] = len(nov_bouc), int((nov_bouc < 90).sum())

# Avec le résumé mensuel d'ACF (la réponse la plus fréquente du mois), que vaut l'alerte du Niger ?
acf = pd.read_excel(ROOT / "data" / "01_brut" / "ACF_Pastoral_Sentinels_Monthly.xlsx", usecols=["adm0_name", "Date_debut_periode", "Paturage_dispo"])
acf = acf[(acf.adm0_name == "Niger") & ((acf.Date_debut_periode == "01/11/2026"))].Paturage_dispo.dropna()
acf = acf[acf != "Je ne sais pas"]
c["niger_novembre_part_fichier_acf"], c["niger_novembre_sites_fichier_acf"] = acf.isin(["Insuffisante", "Tres insuffisante"]).mean(), len(acf)

# Règle d'alerte rejouée sur tout le passé (décembre 2026 exclu, mois incomplet) : combien de fois sonne-t-elle ?
long = pd.read_csv(RES / "indicateurs_long.csv")
long = long[long.indicateur.str.startswith("part_") & (long.mois < "2026-12")]
passe3 = long[["pays", "indicateur", "mois_num", "annee", "valeur"]].dropna()
cas = long[long.sites_dans_le_calcul >= 10].dropna(subset=["valeur"]).merge(
    passe3, on=["pays", "indicateur", "mois_num"], suffixes=("", "_passe"))
cas = cas[(cas.annee - cas.annee_passe).between(1, 3)].groupby(["pays", "indicateur", "mois"]).agg(
    valeur=("valeur", "first"), habituel=("valeur_passe", "mean"), annees=("valeur_passe", "size"))
cas = cas[cas.annees >= 2]
sonne = (cas.valeur - cas.habituel.round(1)).round(1) >= 15
c["regle_cas"], c["regle_alertes"] = len(cas), int(sonne.sum())
par_mois = sonne.groupby("mois").sum()
c["regle_alertes_par_mois"], c["regle_mois_record"] = par_mois.mean(), int(par_mois.max())
print("Mois le plus chargé en alertes :", par_mois.idxmax())

out = RES / "chiffres_cles.csv"
pd.Series(c, name="valeur").to_csv(out, header=True, index_label="chiffre")
print(pd.Series(c).to_string())
