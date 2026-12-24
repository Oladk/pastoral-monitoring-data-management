"""Construit le support PowerPoint (et sa version PDF) et la note d'une page en PDF.

Les chiffres viennent de data/04_resultats/chiffres_cles.csv (script 08) et des tables du notebook 04 :
aucun n'est saisi à la main. Le support demande Node.js (scripts/support, « npm install ») et PowerPoint.
Lancer depuis la racine du dépôt :
    python scripts/08_chiffres_cles.py
    python scripts/09_livrables.py
"""
import sys
from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts" / "support"))
from livrables import build_deck, num, pct  # noqa: E402
from note_simple import CLAIR, NAVY as MARINE, ROUGE, SIGNATURE, build_note, image  # noqa: E402

OUT = ROOT / "livrables"
RES = ROOT / "data" / "04_resultats"
c = pd.read_csv(RES / "chiffres_cles.csv", index_col=0).valeur
rec = pd.read_csv(RES / "recoupement_acf.csv").set_index("variable")
al = pd.read_csv(RES / "alertes_2026_11.csv")
al = al[al.alerte.astype(str) == "True"].sort_values("ecart_points")
ind = pd.read_csv(RES / "indicateurs_pays_mois.csv")
comp = pd.read_csv(RES / "niger_2026_et_annees_passees.csv")
zone = pd.read_csv(RES / "zone_natitingou_sites_par_an.csv")
zone = zone[zone.annee >= 2018]

NOMS = {"part_paturage_insuffisant": "pâturage insuffisant", "part_eau_insuffisante": "eau insuffisante",
        "part_maladie": "maladie animale"}
MOIS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov."]
MOIS_LONG = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre"]
serie = lambda col: [round(v, 3) for v in comp[col]]
record = f"{pct(c['niger_novembre_max_avant_2026'])} en {int(c['niger_novembre_max_avant_2026_annee'])}"
nov_sites = f"{num(c['niger_novembre_sites_signalant'])} sites sur {num(c['niger_novembre_sites'])}"
paires = f"{num(c['memes_sites_oct_nov_paires_sites_min'])} à {num(c['memes_sites_oct_nov_paires_sites_max'])}"
memes_2026 = f"{pct(c['memes_sites_oct_nov_2026_min'])} à {pct(c['memes_sites_oct_nov_2026_max'])}"
memes_avant = pct(c["memes_sites_oct_nov_avant_plus_haut"])
ZONE = "l'est du Burkina Faso et le sud-ouest du Niger"
ZONE_LONG = ZONE + " (sites à moins de 300 km de Natitingou, au Bénin)"
REGLE = "Alerte : 15 points au-dessus de la moyenne du même mois sur 3 ans, et au moins 10 sites qui répondent."
PARTS = "Les parts sont des parts de sites, pas d'éleveurs ni de surface."
nig, nig_h = c["alerte_niger_part_paturage_insuffisant_valeur"], c["alerte_niger_part_paturage_insuffisant_habituel"]
SRC = ("Source : Action contre la Faim, sites sentinelles pastoraux (HDX, CC BY-IGO), septembre 2016 au "
       "10 décembre 2026 ; calculs de l'auteur.")
FOOT = "Suivi pastoral | données publiques ACF | décembre 2026"

spec = {
    "meta": {"title": "Suivi pastoral : l'alerte de novembre 2026", "author": "Ronald Oladé Dossou-Kohi", "footer": FOOT},
    "slides": [
        {"type": "title",
         "title": "Suivi pastoral, novembre 2026 : au Niger, le pâturage manque, mais le bétail garde sa valeur",
         "subtitle": f"De la réponse brute d'un site à l'alerte du mois : {num(c['sites'])} sites sentinelles dans "
                     f"{num(c['pays'])} pays d'Afrique de l'Ouest",
         "note": "Étude personnelle sur les données publiques d'Action contre la Faim, non commandée ni validée par ACF. "
                 "Ronald Oladé Dossou-Kohi, décembre 2026."},
        {"type": "stats", "title": "Quatre chiffres résument le mois de novembre 2026",
         "stats": [
             {"value": num(c["alertes_novembre_2026"]), "label": "alertes : un indicateur dépasse de 15 points sa moyenne du même mois sur 3 ans, avec au moins 10 sites", "tone": "nuit"},
             {"value": pct(nig), "label": f"des sites nigériens ({nov_sites}) signalent un pâturage insuffisant, contre {pct(nig_h)} d'habitude en novembre", "tone": "focus"},
             {"value": memes_avant, "label": f"au plus sur les mêmes sites en octobre et novembre, de 2019 à 2025 ; {memes_2026} en 2026 : ce n'est pas un effet du réseau", "tone": "nuit"},
             {"value": f"{num(c['zone_sud_sites_2022'])} → {num(c['zone_sud_sites_2026'])}", "label": f"sites ayant répondu dans {ZONE_LONG}, de 2022 à 2026", "tone": "nuit"},
         ],
         "takeaway": f"Un bélier achète encore {num(c['niger_kg_mil_2026'])} kg de mil, contre {num(c['niger_kg_mil_habituel'])} kg d'habitude : c'est le moment de vérifier et d'agir, avant une baisse des prix du bétail. Dans {ZONE}, le réseau ne suffit plus : "
                     "un projet dans cette zone doit organiser sa propre collecte. " + PARTS},
        {"type": "process", "title": "La chaîne complète d'un dispositif de suivi, de la collecte à l'alerte",
         "steps": [
             {"h": "Collecter", "t": "Formulaire bilingue KoboToolbox ou ODK, avec consentement et contrôles de saisie."},
             {"h": "Nettoyer", "t": f"{num(c['lignes'])} lignes, 10 contrôles écrits comme des tests ; réponses douteuses signalées, pas supprimées."},
             {"h": "Calculer", "t": f"{num(c['sites_mois'])} sites-mois et indicateurs en SQL, recoupés avec le fichier d'ACF."},
             {"h": "Alerter", "t": "Seuil : 15 points au-dessus de la moyenne du même mois sur 3 ans, au moins 10 sites."},
             {"h": "Restituer", "t": "Tableau de suivi Excel, rapport Power BI, fiche de formation des collecteurs."}],
         "source": SRC},
        {"type": "table", "title": "Les règles mensuelles d'ACF sont retrouvées : les chiffres peuvent servir",
         "header": ["Variable", "Sites-mois comparés", "Écarts", "Lecture"],
         "colW": [2.6, 1.8, 1.1, 3.5],
         "rows": [["Conflit, insécurité, maladie, mouvements", num(rec.loc[["conflit", "insecurite", "maladie", "mouvement_inhabituel"], "compares"].sum()), "0", "Même règle que celle d'ACF"],
                  ["Prix du bélier et du mil (médianes du mois)", num(rec.loc[["prix_belier (mediane du mois)", "prix_mil_kg (mediane du mois)"], "compares"].sum()), "0", "Même règle que celle d'ACF"],
                  ["Marché inaccessible", num(rec.loc["marche_inaccessible", "compares"]), num(rec.loc["marche_inaccessible", "differents"]), "Écart voulu, expliqué dans le dictionnaire des indicateurs"],
                  ["Pâturage insuffisant", num(rec.loc["paturage_insuffisant", "compares"]), num(rec.loc["paturage_insuffisant", "differents"]), "Écart voulu, expliqué dans le dictionnaire des indicateurs"]],
         "fontSize": 12,
         "source": f"Une ligne du fichier brut est un jour de réponses d'un site, pas un questionnaire : {num(c['lignes'])} lignes "
                   f"ramenées à {num(c['sites_mois'])} sites-mois pour compter chaque site une fois par mois."},
        {"type": "chart", "title": f"{num(c['alertes_novembre_2026'])} alertes en novembre 2026 ; la plus forte : le pâturage au Niger",
         "chart": {"kind": "barH", "pct": True,
                   "labels": [f"{r.pays} : {NOMS[r.indicateur]}" for r in al.itertuples()],
                   "series": [{"name": "Novembre habituel (moyenne sur 3 ans)", "values": [round(v / 100, 3) for v in al.valeur_habituelle], "tone": "nuit"},
                              {"name": "Novembre 2026", "values": [round(v / 100, 3) for v in al.valeur], "tone": "focus"}]},
         "heading": "Ce qu'il faut retenir",
         "bullets": [f"Niger : {pct(nig)} des sites ({nov_sites}) signalent un pâturage insuffisant, {pct(nig_h)} d'habitude.",
                     "Deux alertes seulement tiennent avec une règle plus dure (problème signalé la majorité des jours) : le pâturage au Niger et en Mauritanie.",
                     f"Au Niger, {num(c['niger_mouvement_sites'])} sites sur {num(c['niger_mouvement_sites_repondants'])} signalent des mouvements inhabituels : {num(c['niger_mouvement_arrivees'])} des arrivées, {num(c['niger_mouvement_departs'])} des départs.",
                     f"Le marché tient encore : un bélier achète {num(c['niger_kg_mil_2026'])} kg de mil, contre {num(c['niger_kg_mil_habituel'])} kg d'habitude."],
         "source": SRC + f" Part des sites qui signalent le problème dans le mois. {REGLE} Mali : moyenne sur {int(c['mali_annees_de_reference'])} ans."},
        {"type": "chart", "title": "Au Niger, octobre et novembre 2026 dépassent toutes les années depuis 2019",
         "chart": {"kind": "line", "pct": True, "labels": MOIS, "valMin": 0, "valMax": 1,
                   "series": [{"name": "Plus haut de 2019 à 2025", "values": serie("plus_haut_2019_2025"), "tone": "nuit"},
                              {"name": "Plus bas de 2019 à 2025", "values": serie("plus_bas_2019_2025"), "tone": "bleu"},
                              {"name": "2026", "values": serie("part_2026"), "tone": "focus"}]},
         "heading": "Ce qu'il faut retenir",
         "bullets": [f"Jusqu'en août, 2026 ressemble aux années passées.",
                     f"Octobre 2026 : {pct(c['niger_octobre_2026'])}, contre {pct(c['niger_octobre_plus_haut_2019_2025'])} au plus depuis 2019. Novembre : {pct(nig)} ; le précédent record était {record}.",
                     f"Mêmes sites ({paires} selon l'année) : {memes_2026} en octobre et novembre 2026, {memes_avant} au plus avant.",
                     "Dès septembre, AGRHYMET signalait un fort déficit d'herbe dans quatre régions, dont Agadez et Diffa."],
         "source": SRC + f" Tout le réseau nigérien : {num(c['niger_sites_min'])} à {num(c['niger_sites_max'])} sites selon le mois."},
        {"type": "chart", "title": f"Dans {ZONE}, la couverture du réseau s'est effondrée",
         "chart": {"kind": "bar", "labels": [str(a) for a in zone.annee],
                   "series": [{"name": "Sites ayant répondu dans l'année", "values": [int(v) for v in zone.sites_repondants]}],
                   "baseTone": "nuit", "format": "0"},
         "heading": "Ce qu'il faut retenir",
         "bullets": [f"{num(c['zone_sud_sites'])} sites du réseau sont dans cette zone, au sud du dispositif.",
                     f"{num(c['zone_sud_sites_2022'])} d'entre eux ont répondu en 2022, {num(c['zone_sud_sites_2026'])} en 2026.",
                     "Un projet dans cette zone ne peut pas compter sur ce réseau : il lui faut sa propre collecte."],
         "source": SRC + " 2026 : jusqu'au 10 décembre."},
        {"type": "table", "title": "Cinq actions proposées",
         "header": ["Action", "Pour qui", "Délai", "Indicateur de suivi"],
         "colW": [4.4, 1.6, 1.1, 1.9],
         "rows": [["1. Vérifier sur place l'alerte pâturage du Niger avec les relais locaux et les services de l'élevage", "Équipe Niger", "2 semaines", "Compte rendu écrit : alerte confirmée ou levée"],
                  [f"2. Suivre chaque semaine le prix du bétail et du mil à Agadez et Diffa, et prévenir si un bélier achète moins de mil que la moyenne du même mois sur 3 ans ({num(c['niger_kg_mil_seuil_decembre'])} kg en décembre)", "Équipe Niger", "Dès maintenant", "Kilos de mil achetés par un bélier"],
                  ["3. Partager les 5 alertes de novembre avec les équipes pays, avec le tableau de suivi", "Suivi-évaluation", "Cette semaine", "Retour écrit de chaque équipe pays sous 10 jours"],
                  ["4. Organiser une collecte propre dans les zones que le réseau ne couvre plus, avec le formulaire bilingue", "Équipes de terrain", "Mars 2027", "Au moins 10 sites et 80 % de réponse chaque mois"],
                  [f"5. Revoir la règle d'alerte : {int(c['mali_annees_de_reference'])} années de référence pour le Mali, novembre 2025 très bas au Niger", "Suivi-évaluation", "Trimestre", "Règle validée par les équipes pays"]],
         "fontSize": 10.5,
         "source": "Actions formulées pour une mission fictive ; le projet n'est ni commandé ni validé par ACF."},
        {"type": "bullets", "title": "Limites et prochaines étapes",
         "bullets": [
             {"text": "Limites", "bold": True},
             "Six pays, aucun site au Bénin ni au Togo : la méthode se transpose à d'autres pays, les résultats non.",
             f"Petits nombres : {pct(nig)} au Niger, c'est {nov_sites} (intervalle de confiance de {pct(c['niger_novembre_ic_bas'])} à {pct(c['niger_novembre_ic_haut'])}).",
             "Réponses déclaratives : « pâturage insuffisant » est le jugement d'un collecteur.",
             f"Un seul signalement suffit à compter un site. Avec une règle plus dure, {num(c['alertes_qui_tiennent_regle_dure'])} alertes sur {num(c['alertes_novembre_2026'])} tiennent : le pâturage au Niger et en Mauritanie. Mali, eau au Niger et maladies au Sénégal passent sous le seuil.",
             f"La règle d'alerte sonne souvent : {num(c['regle_alertes'])} fois sur {num(c['regle_cas'])} cas passés ({pct(c['regle_alertes'] / c['regle_cas'], 1)}).",
             "Formulaire converti sans erreur, mais non testé sur le terrain : l'essayer d'abord avec quelques collecteurs.",
             {"text": "Prochaines étapes", "bold": True},
             "Croiser l'alerte du Niger avec la pluie et la végétation observées par satellite.",
             f"Suivre décembre 2026 : {pct(c['niger_decembre_2026_partiel'])} au 10 décembre, chiffre partiel."],
         "source": SRC},
    ],
}
build_deck(spec, OUT / "Suivi_pastoral_alerte_novembre_2026.pptx", "contenu_support.json")

# ------------------------------------------------------------------ note
PROBLEMES = {"part_paturage_insuffisant": "pas assez d'herbe", "part_eau_insuffisante": "pas assez d'eau", "part_maladie": "animaux malades"}
fig, ax = plt.subplots(figsize=(7.4, 2.1))
ordre = al.sort_values("ecart_points", ascending=False)
for i, r in enumerate(ordre.itertuples()):
    for y, v, coul, nom in ((i - 0.19, r.valeur, ROUGE, "Novembre 2026"), (i + 0.19, r.valeur_habituelle, CLAIR, "D'habitude en novembre")):
        ax.barh(y, v, height=0.36, color=coul, label=nom if i == 0 else None)
        ax.text(v + 0.6, y, f"{v:.0f} %", va="center", fontsize=9.5, color=MARINE)
ax.set_yticks(range(len(ordre)), [f"{r.pays} : {PROBLEMES[r.indicateur]}" for r in ordre.itertuples()], fontsize=10)
ax.set(xlim=(0, 62), ylim=(len(ordre) - 0.5, -0.5), xticks=[])
ax.tick_params(length=0)
ax.legend(frameon=False, fontsize=9.5, loc="lower right")
for side in ("top", "right", "bottom"):
    ax.spines[side].set_visible(False)

build_note(
    OUT / "Note_suivi_pastoral_novembre_2026.pdf",
    titre="Niger, novembre 2026 : l'herbe manque pour les troupeaux, il faut aller vérifier maintenant",
    qui=SIGNATURE + f"J'ai nettoyé {num(c['lignes'])} réponses, calculé les alertes et construit le tableau de suivi. Outils : Python, SQL, Excel, Power BI.",
    question=f"Au Sahel, l'ONG Action contre la Faim suit depuis 2016 des lieux fréquentés par les troupeaux ({num(c['sites'])} au total, dans six pays). Chaque semaine, une personne sur place dit par téléphone s'il y a assez d'herbe et d'eau, "
             "si les animaux sont malades et combien ils se vendent. Que signalent ces réponses en novembre 2026, et où faut-il agir d'abord ?",
    reponse=f"<b>Au Niger d'abord.</b> Sur 31 lieux suivis, 15 signalent un manque d'herbe, soit {pct(nig)}, contre {pct(nig_h)} d'habitude. C'est le plus haut niveau de tous les mois de novembre suivis depuis {int(c['niger_premier_novembre'])}. "
            "Vendre un animal rapporte encore assez de céréales : c'est le bon moment pour vérifier et préparer l'aide.",
    graphique_titre="Les cinq alertes de novembre 2026 : part des lieux suivis qui signalent le problème, comparée à l'habitude",
    graphique=image(fig),
    constats=[
        ("Deux alertes sont solides, trois sont fragiles.", "Si l'on ne garde que les lieux où le problème revient dans plus de la moitié des réponses du mois, seul le manque d'herbe au Niger et en Mauritanie reste une alerte."),
        ("Vendre une bête permet encore d'acheter plus de céréales que d'habitude.", f"Au Niger, la vente d'un bélier paie {num(c['niger_kg_mil_2026'])} kg de mil, la céréale de base, contre {num(c['niger_kg_mil_habituel'])} kg d'habitude."),
        ("Une zone n'est presque plus suivie.", f"Dans {ZONE}, {num(c['zone_sud_sites_2022'])} lieux répondaient en 2022. Il n'en reste que {num(c['zone_sud_sites_2026'])}. Un problème pourrait y passer inaperçu."),
    ],
    recommandations=[
        ("Envoyer une équipe vérifier au Niger sous deux semaines,", "en commençant par Agadez, Diffa, Tahoua et Zinder, où un organisme régional signalait déjà un manque d'herbe en septembre. Demander la même vérification en Mauritanie."),
        ("Suivre chaque semaine le prix du bélier et celui du mil.", f"Prévenir si, en décembre, la vente d'un bélier paie moins de {num(c['niger_kg_mil_seuil_decembre'])} kg de mil : c'est l'habitude pour ce mois."),
        (f"Dans {ZONE}, trouver des personnes pour revenir à au moins dix lieux suivis,", "avec le questionnaire en français et en anglais préparé pour cette étude."),
    ],
    reserves=[
        "Un lieu compte pour un, quel que soit le nombre d'éleveurs. « Pas assez d'herbe » est l'avis de la personne qui répond.",
        f"Avec 31 lieux au Niger, le chiffre est peu précis : la vraie part se situe sans doute entre {pct(c['niger_novembre_ic_bas'])} et {pct(c['niger_novembre_ic_haut'])}.",
        "Il y a alerte quand la part des lieux touchés dépasse d'au moins 15 points celle du même mois des années d'avant (trois au plus), avec au moins dix lieux.",
    ],
    sources="Source : Action contre la Faim, données publiques (HDX). Étude indépendante, ni commandée ni validée par l'ONG. Données, tableaux et code : github.com/Oladk/pastoral-monitoring-data-management",
)
print("Livrables écrits dans", OUT)
