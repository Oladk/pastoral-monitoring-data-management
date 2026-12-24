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
from livrables import NAVY, ORANGE, GREY, build_deck, build_memo, chart_png, num, pct  # noqa: E402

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
                     "Le pâturage manque aussi au Mali et en Mauritanie.",
                     f"Au Niger, {num(c['niger_mouvement_sites'])} sites sur {num(c['niger_mouvement_sites_repondants'])} signalent des mouvements inhabituels : {num(c['niger_mouvement_arrivees'])} des arrivées, {num(c['niger_mouvement_departs'])} des départs.",
                     f"Le marché tient encore : un bélier achète {num(c['niger_kg_mil_2026'])} kg de mil, contre {num(c['niger_kg_mil_habituel'])} kg d'habitude."],
         "source": SRC + f" Part des sites qui signalent le problème dans le mois. {REGLE} Mali : moyenne sur {int(c['mali_annees_de_reference'])} ans."},
        {"type": "chart", "title": "Au Niger, octobre et novembre 2026 dépassent toutes les années depuis 2019",
         "chart": {"kind": "line", "pct": True, "labels": MOIS, "valMin": 0, "valMax": 1,
                   "series": [{"name": "Plus haut de 2019 à 2025", "values": serie("plus_haut_2019_2025"), "tone": "nuit"},
                              {"name": "Plus bas de 2019 à 2025", "values": serie("plus_bas_2019_2025"), "tone": "bleu"},
                              {"name": "2026", "values": serie("part_2026"), "tone": "focus"}]},
         "heading": "Ce qu'il faut retenir",
         "bullets": [f"Jusqu'en septembre, 2026 ressemble aux années passées.",
                     f"Octobre 2026 : {pct(c['niger_octobre_2026'])}, contre {pct(c['niger_octobre_plus_haut_2019_2025'])} au plus depuis 2019. Novembre : {pct(nig)} ; le précédent record était {record}.",
                     f"Mêmes sites ({paires} selon l'année) : {memes_2026} en octobre et novembre 2026, {memes_avant} au plus avant. Ce n'est pas un effet du réseau.",
                     "Dès septembre, AGRHYMET (centre régional du climat) signalait un fort déficit d'herbe à Agadez et Diffa."],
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
                  [f"2. Suivre chaque semaine le prix du bétail et du mil à Agadez et Diffa, et prévenir si un bélier achète moins de {num(c['niger_kg_mil_habituel'])} kg de mil", "Équipe Niger", "Dès maintenant", "Kilos de mil achetés par un bélier"],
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
             f"Un seul signalement suffit à compter un site. Avec une règle plus dure, le Niger reste en alerte, le Mali non.",
             f"La règle d'alerte sonne souvent : {num(c['regle_alertes'])} fois sur {num(c['regle_cas'])} cas passés ({pct(c['regle_alertes'] / c['regle_cas'], 1)}).",
             "Formulaire converti sans erreur, mais non testé sur le terrain.",
             {"text": "Prochaines étapes", "bold": True},
             "Croiser l'alerte du Niger avec la pluie et la végétation observées par satellite.",
             f"Suivre décembre 2026 : {pct(c['niger_decembre_2026_partiel'])} au 10 décembre, chiffre partiel.",
             "Tester le formulaire avec quelques collecteurs avant tout déploiement."],
         "source": SRC},
    ],
}
build_deck(spec, OUT / "Suivi_pastoral_alerte_novembre_2026.pptx", "contenu_support.json")

# ------------------------------------------------------------------ note
fig, ax = plt.subplots(figsize=(4.2, 2.6))
x = range(1, 12)
ax.fill_between(x, [v * 100 for v in serie("plus_bas_2019_2025")], [v * 100 for v in serie("plus_haut_2019_2025")],
                color=NAVY, alpha=0.15, lw=0)
ax.plot(x, [v * 100 for v in serie("part_2026")], color=ORANGE, lw=2.2)
ax.text(11.2, serie("part_2026")[-1] * 100, "2026", va="center", fontsize=8, color=ORANGE, fontweight="bold")
ax.text(1.2, 88, "de 2019 à 2025 :\ndu plus bas au plus haut", fontsize=7, color=NAVY)
ax.set_xticks(list(x), [m[0].upper() for m in MOIS_LONG])
for side in ("top", "right"):
    ax.spines[side].set_visible(False)
ax.tick_params(labelsize=7.5, length=0)
ax.set_ylabel("Sites (%)", fontsize=7.5)
ax.set_ylim(0, 100)
ax.set_xlim(0.6, 12)
fig.tight_layout()

build_memo(
    OUT / "Note_suivi_pastoral_novembre_2026.pdf",
    title="Note : alerte pâturage au Niger, novembre 2026",
    topic="Suivi pastoral, Afrique de l'Ouest", date="24 décembre 2026",
    to="Équipe régionale de suivi, programme pastoral en Afrique de l'Ouest (mission fictive)",
    sender="Ronald Oladé Dossou-Kohi, analyste suivi-évaluation",
    subject="Les alertes de novembre 2026 et ce qu'elles demandent",
    bottom_line=(f"Cinq alertes en novembre 2026. La plus forte : <b class=\"o\">{pct(nig)} des sites nigériens ({nov_sites}) signalent un "
                 f"pâturage insuffisant, contre {pct(nig_h)} d'habitude</b>. Le bétail garde sa valeur : il faut vérifier et agir maintenant, avant une baisse des prix. "
                 f"Dans {ZONE_LONG}, le réseau ne couvre plus assez la zone : il faut y organiser une collecte propre."),
    findings=[
        ("Le niveau est le plus haut pour un mois de novembre", f"depuis le début du suivi au Niger, en {int(c['niger_premier_novembre'])} "
         f"(précédent : {record}). Il se détache dès octobre : {pct(c['niger_octobre_2026'])}, contre "
         f"{pct(c['niger_octobre_plus_haut_2019_2025'])} au plus depuis 2019."),
        ("Ce n'est pas un effet du réseau.", f"Sur les mêmes sites, octobre et novembre 2026 sont au-dessus de chaque année depuis 2019 "
         f"({memes_2026}, contre {memes_avant} au plus). La cause n'est pas dans ces données. Dès septembre, AGRHYMET signalait un fort déficit d'herbe à Agadez et Diffa."),
        ("Le marché tient encore.", f"Un bélier achète {num(c['niger_kg_mil_2026'])} kg de mil, contre {num(c['niger_kg_mil_habituel'])} kg d'habitude ({num(c['niger_kg_mil_sites'])} sites). "
         f"Mais dans {num(c['niger_bouc_moins_de_90_kg'])} sites sur {num(c['niger_bouc_sites'])}, un bouc en achète moins de 90 kg."),
        ("Des troupeaux bougent, et le sud du réseau est mal couvert.", f"Au Niger, {num(c['niger_mouvement_sites'])} sites sur {num(c['niger_mouvement_sites_repondants'])} signalent un mouvement inhabituel : "
         f"{num(c['niger_mouvement_arrivees'])} parlent d'arrivées, {num(c['niger_mouvement_departs'])} de départs. La direction n'est pas connue. "
         f"Dans {ZONE}, {num(c['zone_sud_sites_2022'])} sites ont répondu en 2022, {num(c['zone_sud_sites_2026'])} en 2026."),
    ],
    chart=chart_png(fig),
    chart_caption="Niger : part des sites qui signalent un pâturage insuffisant, de janvier à novembre.",
    recommendations=[
        ("Vérifier sur place l'alerte du Niger", "avec les relais locaux et les services de l'élevage, sous deux semaines, avec un compte rendu écrit."),
        ("Suivre chaque semaine le prix du bétail et du mil à Agadez et Diffa,", f"et prévenir si un bélier achète moins de {num(c['niger_kg_mil_habituel'])} kg de mil."),
        ("Partager les cinq alertes", "avec les équipes pays et le tableau de suivi Excel ; retour écrit attendu sous 10 jours."),
        ("Organiser une collecte propre dans les zones que le réseau ne couvre plus", "avec le formulaire bilingue : au moins 10 sites et 80 % de réponse mensuelle d'ici mars 2027."),
    ],
    base_and_limits=(f"Sites sentinelles pastoraux d'Action contre la Faim (HDX, CC BY-IGO) : {num(c['lignes'])} lignes, "
                     f"{num(c['sites'])} sites, {num(c['pays'])} pays, septembre 2016 au 10 décembre 2026. Alerte : 15 points "
                     f"au-dessus de la moyenne du même mois sur 3 ans, avec au moins 10 sites. {PARTS} Petits nombres : intervalle de "
                     f"confiance de {pct(c['niger_novembre_ic_bas'])} à {pct(c['niger_novembre_ic_haut'])} pour le Niger. Réponses déclaratives ; six pays, aucun site au Bénin ni au Togo. "
                     "Étude personnelle, non commandée ni validée par ACF. "
                     "Analyse et code : github.com/Oladk/pastoral-monitoring-data-management."),
)
print("Livrables écrits dans", OUT)
