"""Étape 5 : construire le formulaire de collecte (XLSForm, français et anglais) et le tester.

Le formulaire reprend les questions du réseau sentinelle qui servent aux indicateurs,
avec trois améliorations tirées des contrôles du notebook 03 :
- un type de mouvement ne peut être donné que si un mouvement inhabituel est signalé ;
- un prix ne peut pas valoir 0 (le « 0 » servait à la fois de « je ne sais pas » et d'erreur) ;
- le commentaire refuse 8 chiffres ou plus, même séparés par un espace, un point ou un tiret (numéros de
  téléphone). ODK Collect compare la règle au texte entier : elle commence et finit donc par [\\s\\S]* ;
- « Je ne sais pas » est proposé partout, pour ne pas forcer une réponse fausse ;
- le prix est demandé même si le marché est fermé : c'est là que l'information manque le plus.

La liste des pays, régions et sites vient de la table `sites` de la base : il n'existe
qu'une liste de référence. Le formulaire est ensuite converti en XForm par pyxform, l'outil
que KoboToolbox utilise au chargement : la conversion échoue si le formulaire est mal construit.
La vérification complémentaire par ODK Validate demande Java 17 ; elle n'a pas été faite
sur le poste de travail (Java 8). Le test réel se fait en chargeant le formulaire sur KoboToolbox.
"""
import sqlite3
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from pyxform.xls2xform import xls2xform_convert

RACINE = Path(__file__).resolve().parents[1]
BASE = RACINE / "data" / "03_propre" / "suivi_pastoral.sqlite"
SORTIE = RACINE / "formulaire"
XLSX = SORTIE / "suivi_pastoral_hebdomadaire.xlsx"
XML = SORTIE / "suivi_pastoral_hebdomadaire.xml"

FR, EN = "label::Français (fr)", "label::English (en)"
HFR, HEN = "hint::Français (fr)", "hint::English (en)"
CFR, CEN = "constraint_message::Français (fr)", "constraint_message::English (en)"

OK = "${consentement} = 'oui'"

# type, name, libellé fr, libellé en, et options : hint, relevant, constraint, required, calculation...
SURVEY = [
    ("start", "debut", "", "", {}),
    ("end", "fin", "", "", {}),
    ("today", "jour", "", "", {}),
    ("note", "presentation",
     "Ce formulaire recueille chaque semaine l'état des pâturages, de l'eau, des animaux, des marchés et de la sécurité autour de votre site. Les réponses servent à prévenir les équipes du projet en cas de difficulté.",
     "This form collects, every week, the state of pasture, water, animals, markets and security around your site. Answers are used to alert project teams when problems arise.", {}),
    ("select_one oui_non", "consentement",
     "Les réponses sont utilisées pour le suivi du projet, sans votre nom. Vous pouvez arrêter à tout moment. Acceptez-vous de répondre ?",
     "Answers are used for project monitoring, without your name. You may stop at any time. Do you agree to answer?",
     {"required": "yes"}),
    ("note", "fin_sans_accord", "Merci. Le formulaire s'arrête ici.", "Thank you. The form ends here.",
     {"relevant": "${consentement} = 'non'"}),

    ("begin_group", "identification", "Identification", "Identification", {"relevant": OK}),
    ("text", "code_collecteur", "Votre code de collecteur", "Your data collector code",
     {"hint": ("Deux lettres et trois chiffres, par exemple NE012. Pas de nom.", "Two letters and three digits, e.g. NE012. No name."),
      "constraint": "regex(., '^[A-Z]{2}[0-9]{3}$')",
      "constraint_message": ("Format attendu : deux lettres majuscules et trois chiffres.", "Expected format: two capital letters and three digits."),
      "required": "yes"}),
    ("select_one pays", "pays", "Pays", "Country", {"required": "yes"}),
    ("select_one region", "region", "Région", "Region", {"required": "yes", "choice_filter": "pays = ${pays}"}),
    ("select_one site", "site", "Site sentinelle", "Sentinel site", {"required": "yes", "choice_filter": "region = ${region}"}),
    ("date", "date_observation", "Date de l'observation", "Observation date",
     {"constraint": ". <= today() and . >= today() - 14",
      "constraint_message": ("La date doit se situer dans les 14 derniers jours.", "The date must be within the last 14 days."),
      "required": "yes"}),
    ("calculate", "monnaie", "", "", {"calculation": "if(${pays} = 'MR', 'MRU', 'FCFA')"}),
    ("end_group", "", "", "", {}),

    ("begin_group", "ressources", "Pâturage et eau", "Pasture and water", {"relevant": OK}),
    ("select_one niveau", "paturage", "Comment est le pâturage pour les animaux présents ?", "How is the pasture for the animals present?", {"required": "yes"}),
    ("select_one niveau", "eau", "Comment est la disponibilité en eau pour les animaux ?", "How is water availability for the animals?", {"required": "yes"}),
    ("select_one concentration", "concentration_animaux", "Quelle est la concentration d'animaux ?", "How concentrated are the animals?", {"required": "yes"}),
    ("end_group", "", "", "", {}),

    ("begin_group", "sante", "Santé des animaux", "Animal health", {"relevant": OK}),
    ("select_one etat", "etat_gros_ruminants", "État d'embonpoint des bovins et autres gros ruminants", "Body condition of cattle and other large ruminants", {"required": "yes"}),
    ("select_one oui_non_nsp", "maladie", "Des cas suspects de maladie ont-ils été rapportés ?", "Have suspected disease cases been reported?", {"required": "yes"}),
    ("select_multiple maladie_type", "maladie_type", "Quelles maladies sont suspectées ?", "Which diseases are suspected?",
     {"relevant": "${maladie} = 'oui'", "required": "yes",
      "constraint": "not(selected(., 'nsp') and count-selected(.) > 1)",
      "constraint_message": ("« Je ne sais pas » ne peut pas être choisi avec une maladie.", "\"Don't know\" cannot be selected together with a disease.")}),
    ("select_one oui_non_nsp", "mortalite_importante", "Y a-t-il un nombre important d'animaux morts ?", "Is there a large number of dead animals?", {"required": "yes"}),
    ("end_group", "", "", "", {}),

    ("begin_group", "securite", "Sécurité et mouvements", "Security and movements", {"relevant": OK}),
    ("select_one oui_non_nsp", "conflit", "Y a-t-il des conflits liés aux animaux dans votre zone ?", "Are there livestock-related conflicts in your area?", {"required": "yes"}),
    ("select_one cause_conflit", "conflit_cause", "Quelle est la cause principale du conflit ?", "What is the main cause of the conflict?",
     {"relevant": "${conflit} = 'oui'", "required": "yes"}),
    ("select_one oui_non_nsp", "insecurite", "Des problèmes d'insécurité ont-ils été rapportés ?", "Have security problems been reported?", {"required": "yes"}),
    ("select_one oui_non_nsp", "mouvement_inhabituel", "Avez-vous remarqué des mouvements inhabituels de troupeaux ?", "Have you noticed unusual herd movements?", {"required": "yes"}),
    ("select_one type_mouvement", "type_mouvement", "De quel mouvement s'agit-il ?", "What kind of movement?",
     {"relevant": "${mouvement_inhabituel} = 'oui'", "required": "yes"}),
    ("end_group", "", "", "", {}),

    ("begin_group", "marche", "Marché", "Market", {"relevant": OK}),
    ("select_one oui_non_nsp", "marche_accessible", "Le marché principal est-il ouvert et accessible ?", "Is the main market open and accessible?", {"required": "yes"}),
    ("integer", "prix_belier", "Prix d'un bélier de 1 à 2 ans au marché principal (${monnaie})", "Price of a 1 to 2 year old ram at the main market (${monnaie})",
     {"hint": ("Laissez vide si vous ne connaissez pas le prix. N'écrivez jamais 0.", "Leave empty if you do not know the price. Never enter 0."),
      "constraint": "if(${monnaie} = 'FCFA', . >= 10000 and . <= 300000, . >= 1000 and . <= 30000)",
      "constraint_message": ("Prix hors des limites habituelles : vérifiez le montant et la monnaie.", "Price outside usual limits: check the amount and the currency.")}),
    ("integer", "prix_mil_kg", "Prix d'un kilo de mil (${monnaie})", "Price of one kilo of millet (${monnaie})",
     {"hint": ("Prix d'un kilo, pas d'un sac. Laissez vide si vous ne savez pas.", "Price of one kilo, not of a bag. Leave empty if you do not know."),
      "constraint": "if(${monnaie} = 'FCFA', . >= 50 and . <= 1500, . >= 5 and . <= 150)",
      "constraint_message": ("Prix hors des limites habituelles : s'agit-il bien d'un kilo ?", "Price outside usual limits: is it really one kilo?")}),
    ("calculate", "kg_mil_pour_un_belier", "", "",
     {"calculation": "if(${prix_belier} != '' and ${prix_mil_kg} != '', round(${prix_belier} div ${prix_mil_kg}, 0), '')"}),
    ("note", "rappel_termes_echange",
     "Avec ces prix, la vente d'un bélier permet d'acheter ${kg_mil_pour_un_belier} kilos de mil. Si cela vous paraît faux, revenez aux prix.",
     "At these prices, selling one ram buys ${kg_mil_pour_un_belier} kilos of millet. If this looks wrong, go back to the prices.",
     {"relevant": "${kg_mil_pour_un_belier} != ''"}),
    ("end_group", "", "", "", {}),

    ("text", "commentaire", "Autre information utile (facultatif)", "Other useful information (optional)",
     {"relevant": OK,
      "hint": ("N'écrivez ni nom ni numéro de téléphone.", "Do not write any name or phone number."),
      "constraint": r"not(regex(., '[\s\S]*([0-9][ .\-]?){8,}[\s\S]*'))",
      "constraint_message": ("Le commentaire ne doit pas contenir de numéro de téléphone.", "The comment must not contain a phone number.")}),
]

CHOIX = [
    ("oui_non", "oui", "Oui", "Yes"), ("oui_non", "non", "Non", "No"),
    ("oui_non_nsp", "oui", "Oui", "Yes"), ("oui_non_nsp", "non", "Non", "No"), ("oui_non_nsp", "nsp", "Je ne sais pas", "Don't know"),
    *[("niveau", n, fr, en) for n, fr, en in [
        ("tres_insuffisante", "Très insuffisante", "Very insufficient"), ("insuffisante", "Insuffisante", "Insufficient"),
        ("moyenne", "Moyenne", "Average"), ("suffisante", "Suffisante", "Sufficient"),
        ("tres_suffisante", "Très suffisante", "Very sufficient"), ("nsp", "Je ne sais pas", "Don't know")]],
    *[("concentration", n, fr, en) for n, fr, en in [
        ("tres_faible", "Très faible ou absente", "Very low or none"), ("faible", "Faible", "Low"),
        ("moyenne", "Moyenne", "Average"), ("forte", "Forte", "High"), ("tres_forte", "Très forte", "Very high"),
        ("nsp", "Je ne sais pas", "Don't know")]],
    *[("etat", n, fr, en) for n, fr, en in [
        ("critique", "Critique", "Critical"), ("mediocre", "Médiocre", "Poor"),
        ("passable", "Passable", "Fair"), ("bon", "Bon", "Good"), ("nsp", "Je ne sais pas", "Don't know")]],
    *[("maladie_type", n, fr, en) for n, fr, en in [
        ("ppr", "Peste des petits ruminants", "Peste des petits ruminants"),
        ("ppcb", "Péripneumonie contagieuse bovine", "Contagious bovine pleuropneumonia"),
        ("fievre_aphteuse", "Fièvre aphteuse", "Foot-and-mouth disease"), ("pasteurellose", "Pasteurellose", "Pasteurellosis"),
        ("clavelee", "Clavelée", "Sheep pox"), ("autre", "Autre", "Other"), ("nsp", "Je ne sais pas", "Don't know")]],
    *[("cause_conflit", n, fr, en) for n, fr, en in [
        ("champs", "Dégâts dans les champs", "Crop damage"), ("eau", "Accès à l'eau", "Access to water"),
        ("paturage", "Accès au pâturage", "Access to pasture"), ("vol", "Vol d'animaux", "Livestock theft"),
        ("autre", "Autre", "Other")]],
    *[("type_mouvement", n, fr, en) for n, fr, en in [
        ("arrivee_massive", "Arrivée massive", "Mass arrival"), ("arrivee_precoce", "Arrivée précoce", "Early arrival"),
        ("depart_massif", "Départ massif", "Mass departure"), ("depart_precoce", "Départ précoce", "Early departure"),
        ("depart_force", "Départ forcé", "Forced departure")]],
]

ENTETES_SURVEY = ["type", "name", FR, EN, HFR, HEN, "relevant", "constraint", CFR, CEN,
                  "required", "choice_filter", "calculation"]


def construire():
    with sqlite3.connect(BASE) as con:
        sites = con.execute("""SELECT code_site, pays, code_pays, region, code_region, commune
                               FROM sites ORDER BY code_pays, code_region, code_site""").fetchall()

    wb = Workbook()
    survey = wb.active
    survey.title = "survey"
    survey.append(ENTETES_SURVEY)
    for type_, name, fr, en, opt in SURVEY:
        hint = opt.get("hint", ("", ""))
        message = opt.get("constraint_message", ("", ""))
        survey.append([type_, name, fr, en, hint[0], hint[1], opt.get("relevant", ""), opt.get("constraint", ""),
                       message[0], message[1], opt.get("required", ""), opt.get("choice_filter", ""),
                       opt.get("calculation", "")])

    choices = wb.create_sheet("choices")
    choices.append(["list_name", "name", FR, EN, "pays", "region"])
    for liste, name, fr, en in CHOIX:
        choices.append([liste, name, fr, en, "", ""])
    vus_pays, vus_regions = set(), set()
    for code_site, pays, code_pays, region, code_region, commune in sites:
        if code_pays not in vus_pays:
            choices.append(["pays", code_pays, pays, pays, "", ""])
            vus_pays.add(code_pays)
        if code_region not in vus_regions:
            choices.append(["region", code_region, region, region, code_pays, ""])
            vus_regions.add(code_region)
    for code_site, pays, code_pays, region, code_region, commune in sites:
        nom = f"{code_site} ({commune})" if commune else code_site
        choices.append(["site", code_site, nom, nom, code_pays, code_region])

    settings = wb.create_sheet("settings")
    settings.append(["form_title", "form_id", "version", "default_language", "instance_name"])
    settings.append(["Suivi pastoral hebdomadaire / Weekly pastoral monitoring", "suivi_pastoral_hebdo",
                     "2026122401", "Français (fr)", "concat(${site}, '_', ${date_observation})"])

    for feuille in (survey, choices, settings):
        for cellule in feuille[1]:
            cellule.font = Font(bold=True)
            cellule.fill = PatternFill("solid", fgColor="DDDDDD")
        for colonne in feuille.columns:
            feuille.column_dimensions[colonne[0].column_letter].width = 22
        feuille.freeze_panes = "A2"

    SORTIE.mkdir(exist_ok=True)
    wb.save(XLSX)
    n_sites = sum(1 for *_, in sites)
    print(f"{XLSX.name} : {len(SURVEY)} lignes de questions, {len(CHOIX)} choix fixes, {n_sites} sites")


def tester():
    """Conversion par pyxform : lève une erreur si une question, un choix ou une formule est mal écrit."""
    avertissements = xls2xform_convert(xlsform_path=str(XLSX), xform_path=str(XML), validate=False)
    for avertissement in avertissements:
        print("Avertissement :", avertissement)
    print(f"{XML.name} : converti sans erreur ni avertissement par pyxform" if not avertissements
          else f"{XML.name} : converti avec {len(avertissements)} avertissement(s)")


if __name__ == "__main__":
    construire()
    tester()
