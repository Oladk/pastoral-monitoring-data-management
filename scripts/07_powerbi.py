"""Étape 7 : génère le rapport Power BI au format projet (PBIP).

Power Query lit les fichiers CSV du notebook 04 dans le dossier indiqué par le paramètre « DossierDonnees ».
Pour actualiser sur un autre poste : Power BI Desktop > Transformer les données > Modifier les paramètres.
Le fichier powerbi/Suivi_pastoral.pbix, enregistré depuis Power BI Desktop, contient déjà les données
et s'ouvre directement, sans actualisation.

Deux pages :
1. Novembre 2026 : sites qui ont répondu, alertes du mois, couverture autour de Natitingou ;
2. Un indicateur dans le temps : choisir un pays et un indicateur, voir chaque mois et le même mois chaque année.
"""
import json
import shutil
import uuid
from pathlib import Path

RACINE = Path(__file__).resolve().parents[1]
SORTIE = RACINE / "powerbi"
NOM = "Suivi_pastoral"
DONNEES = str(RACINE / "data" / "04_resultats") + "\\"
THEME_SOURCE = RACINE / "scripts" / "support" / "Fluent2-CY26SU11.json"
# Style du projet : bleu marine par défaut, rouge pour ce qui alerte, pas de quadrillage
BLEU, ROUGE, TEXTE, GRIS_TEXTE, FOND = "#1F4E79", "#C0392B", "#262626", "#595959", "#DCE6F0"
BLEU_CLAIR = "#9DB7D5"  # années passées, pour faire ressortir l'année en cours

INDICATEURS = [
    ("part_paturage_insuffisant", "Pâturage insuffisant (% des sites)", 1),
    ("part_eau_insuffisante", "Eau insuffisante (% des sites)", 2),
    ("part_conflit", "Conflit (% des sites)", 3),
    ("part_insecurite", "Insécurité (% des sites)", 4),
    ("part_mouvement_inhabituel", "Mouvements inhabituels (% des sites)", 5),
    ("part_maladie", "Maladie animale suspecte (% des sites)", 6),
    ("part_marche_inaccessible", "Marché inaccessible (% des sites)", 7),
    ("taux_reponse", "Taux de réponse des sites (%)", 8),
    ("kg_mil_pour_un_belier", "Kilos de mil pour un bélier", 9),
]
PAYS = ["Burkina Faso", "Côte d'Ivoire", "Mali", "Mauritanie", "Niger", "Sénégal"]

# ================================================================== modèle sémantique
for dossier in (SORTIE / f"{NOM}.SemanticModel", SORTIE / f"{NOM}.Report"):
    if dossier.exists():
        shutil.rmtree(dossier)
SM = SORTIE / f"{NOM}.SemanticModel"
DEFM = SM / "definition"
for d in ("tables", "cultures"):
    (DEFM / d).mkdir(parents=True)

TYPES_M = {"text": "type text", "date": "type date", "int": "Int64.Type", "bool": "type logical", "num": "type number"}
TYPES_TMDL = {"text": "string", "date": "dateTime", "int": "int64", "bool": "boolean", "num": "double"}


def m_csv(fichier, cols, etapes=""):
    conv = ", ".join(f'{{"{c}", {TYPES_M[t]}}}' for c, t in cols.items())
    return ("let\n"
            f'    Source = Csv.Document(File.Contents(DossierDonnees & "{fichier}"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),\n'
            "    Entetes = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),\n"
            f'    Types = Table.TransformColumnTypes(Entetes, {{{conv}}}, "en-US"){etapes}\n'
            "in\n"
            f"    {'Resultat' if etapes else 'Types'}")


def colonne(nom, t, cache=False, extra=""):
    fmt = {"date": "\n\t\tformatString: mmm yyyy", "num": "\n\t\tformatString: 0.0", "int": "\n\t\tformatString: 0"}.get(t, "")
    return (f"\tcolumn {nom}\n\t\tdataType: {TYPES_TMDL[t]}{fmt}\n\t\tsummarizeBy: none\n\t\tsourceColumn: {nom}"
            + ("\n\t\tisHidden" if cache else "") + extra + "\n\n")


def partition(nom, m):
    corps = "\n".join("\t\t\t\t" + l for l in m.splitlines())
    return f"\tpartition {nom} = m\n\t\tmode: import\n\t\tsource =\n{corps}\n\n"


def mesure(nom, expr, fmt=None):
    nom = nom.replace("'", "''")
    s = f"\tmeasure '{nom}' = {expr}\n"
    if fmt:
        s += f"\t\tformatString: {fmt}\n"
    return s + "\n"


def ecrire_table(nom, contenu):
    (DEFM / "tables" / f"{nom}.tmdl").write_text(f"table {nom}\n\n" + contenu, encoding="utf-8")


# ------------------------------------------------------------------ Indicateurs (pays x mois x indicateur) et mesures
ci = {"pays": "text", "mois": "text", "annee": "int", "mois_num": "int", "sites_repondants": "int",
      "indicateur": "text", "valeur": "num", "sites_dans_le_calcul": "num"}
etapes_i = (',\n    AvecDate = Table.AddColumn(Types, "date_mois", each Date.FromText([mois] & "-01"), type date),\n'
            '    Resultat = Table.AddColumn(AvecDate, "annee_texte", each Text.From([annee]), type text)')
UN_CHOIX = "HASONEVALUE(Pays[pays]) && HASONEVALUE(ListeIndicateurs[libelle])"
M = [
    ("Valeur du mois", f"IF({UN_CHOIX}, AVERAGE(Indicateurs[valeur]))", "0.0"),
    ("Valeur en novembre", "CALCULATE([Valeur du mois], Indicateurs[mois_num] = 11)", "0.0"),
    ("Sites dans le calcul", f"IF({UN_CHOIX}, SUM(Indicateurs[sites_dans_le_calcul]))", "0"),
    ("Sites répondants novembre 2026",
     'CALCULATE(SUM(Indicateurs[sites_repondants]), Indicateurs[mois] = "2026-11", Indicateurs[indicateur] = "taux_reponse")', "0"),
    ("Alertes novembre 2026", "COUNTROWS(Alertes)", "0"),
    ("Sites près de Natitingou", "SUM(ZoneNatitingou[sites_repondants])", "0"),
    ("Sites près de Natitingou 2026", "CALCULATE(SUM(ZoneNatitingou[sites_repondants]), ZoneNatitingou[annee] = 2026)", "0"),
    # 2026 en rouge seulement si novembre 2026 est en alerte pour le pays et l'indicateur choisis
    ("Couleur novembre",
     f'VAR annee = SELECTEDVALUE(Indicateurs[annee_texte]) RETURN '
     f'IF(annee = "2026", IF(COUNTROWS(Alertes) > 0, "{ROUGE}", "{BLEU}"), "{BLEU_CLAIR}")', None),
    ("Titre de l'indicateur",
     f'IF({UN_CHOIX}, SELECTEDVALUE(ListeIndicateurs[libelle]) & " : " & SELECTEDVALUE(Pays[pays]), "Choisir un pays et un indicateur")', None),
]
t = "".join(mesure(*x) for x in M)
t += "".join(colonne(c, ty, cache=c in {"indicateur", "pays"}) for c, ty in ci.items())
t += colonne("date_mois", "date") + colonne("annee_texte", "text", extra="\n\t\tsortByColumn: annee")
t += partition("Indicateurs", m_csv("indicateurs_long.csv", ci, etapes_i))
ecrire_table("Indicateurs", t)

# ------------------------------------------------------------------ alertes de novembre 2026 (sortie du notebook 04)
ca = {"pays": "text", "indicateur": "text", "valeur": "num", "sites": "int", "valeur_habituelle": "num",
      "annees_de_reference": "int", "ecart_points": "num", "alerte": "bool"}
etapes_a = ',\n    Resultat = Table.SelectRows(Types, each [alerte] = true)'
ecrire_table("Alertes", "".join(colonne(c, ty, cache=c in {"indicateur", "alerte", "annees_de_reference"}) for c, ty in ca.items())
             + partition("Alertes", m_csv("alertes_2026_11.csv", ca, etapes_a)))

# ------------------------------------------------------------------ couverture autour de Natitingou
cz = {"annee": "int", "sites_repondants": "int"}
etape_z = ',\n    Resultat = Table.AddColumn(Types, "annee_texte", each Text.From([annee]), type text)'
ecrire_table("ZoneNatitingou", "".join(colonne(c, ty) for c, ty in cz.items())
             + colonne("annee_texte", "text", extra="\n\t\tsortByColumn: annee")
             + partition("ZoneNatitingou", m_csv("zone_natitingou_sites_par_an.csv", cz, etape_z)))

# ------------------------------------------------------------------ listes : pays et indicateurs
lignes = ", ".join(f'{{"{p}"}}' for p in PAYS)
m_pays = f'let\n    Source = #table(type table [pays = text], {{{lignes}}})\nin\n    Source'
ecrire_table("Pays", colonne("pays", "text", extra="\n\t\tisKey") + partition("Pays", m_pays))

lignes = ", ".join(f'{{"{c}", "{l}", {o}}}' for c, l, o in INDICATEURS)
m_ind = (f"let\n    Source = #table(type table [code = text, libelle = text, ordre = Int64.Type],\n"
         f"        {{{lignes}}})\nin\n    Source")
ecrire_table("ListeIndicateurs", colonne("code", "text", cache=True, extra="\n\t\tisKey")
             + colonne("libelle", "text", extra="\n\t\tsortByColumn: ordre")
             + colonne("ordre", "int", cache=True) + partition("ListeIndicateurs", m_ind))

# ------------------------------------------------------------------ relations, paramètre
rel = ""
for frm, to in [("Indicateurs.pays", "Pays.pays"), ("Indicateurs.indicateur", "ListeIndicateurs.code"),
                ("Alertes.pays", "Pays.pays"), ("Alertes.indicateur", "ListeIndicateurs.code")]:
    rel += f"relationship {uuid.uuid5(uuid.NAMESPACE_URL, NOM + frm)}\n\tfromColumn: {frm}\n\ttoColumn: {to}\n\n"
(DEFM / "relationships.tmdl").write_text(rel, encoding="utf-8")

chemin = DONNEES.replace('"', '""')
(DEFM / "expressions.tmdl").write_text(
    f'expression DossierDonnees = "{chemin}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
    f"\tlineageTag: {uuid.uuid5(uuid.NAMESPACE_URL, NOM + 'DossierDonnees')}\n\n"
    "\tannotation PBI_ResultType = Text\n", encoding="utf-8")

TABLES = ["Indicateurs", "Alertes", "ZoneNatitingou", "Pays", "ListeIndicateurs"]
(DEFM / "model.tmdl").write_text(
    "model Model\n\tculture: fr-FR\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tsourceQueryCulture: en-US\n"
    "\tdataAccessOptions\n\t\tlegacyRedirects\n\t\treturnErrorValuesAsNull\n\n"
    "annotation __PBI_TimeIntelligenceEnabled = 0\n\n" + "".join(f"ref table {x}\n" for x in TABLES)
    + "\nref cultureInfo fr-FR\n", encoding="utf-8")
(DEFM / "database.tmdl").write_text("database\n\tcompatibilityLevel: 1606\n\n", encoding="utf-8")
(DEFM / "cultures" / "fr-FR.tmdl").write_text("cultureInfo fr-FR\n", encoding="utf-8")
(SM / "definition.pbism").write_text(json.dumps({"version": "4.2", "settings": {}}, indent=2), encoding="utf-8")


def plateforme(typ):
    return json.dumps({"$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
                       "metadata": {"type": typ, "displayName": NOM},
                       "config": {"version": "2.0", "logicalId": str(uuid.uuid5(uuid.NAMESPACE_URL, NOM + typ))}}, indent=2)


(SM / ".platform").write_text(plateforme("SemanticModel"), encoding="utf-8")

# ================================================================== rapport
RP = SORTIE / f"{NOM}.Report"
DEF = RP / "definition"
(DEF / "pages").mkdir(parents=True)
(RP / "StaticResources" / "SharedResources" / "BaseThemes").mkdir(parents=True)
shutil.copy(THEME_SOURCE, RP / "StaticResources" / "SharedResources" / "BaseThemes" / THEME_SOURCE.name)
(RP / ".platform").write_text(plateforme("Report"), encoding="utf-8")
(RP / "definition.pbir").write_text(json.dumps({"version": "4.0", "datasetReference": {"byPath": {"path": f"../{NOM}.SemanticModel"}}}, indent=2), encoding="utf-8")
(DEF / "version.json").write_text(json.dumps({"$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json", "version": "2.0.0"}, indent=2), encoding="utf-8")
(DEF / "report.json").write_text(json.dumps({
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.4.0/schema.json",
    "themeCollection": {"baseTheme": {"name": "Fluent2-CY26SU11", "reportVersionAtImport": {"visual": "2.15.0", "report": "3.4.0", "page": "2.3.1"}, "type": "SharedResources"}},
    "resourcePackages": [{"name": "SharedResources", "type": "SharedResources",
                          "items": [{"name": "Fluent2-CY26SU11", "path": "BaseThemes/Fluent2-CY26SU11.json", "type": "BaseTheme"}]}],
    "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized", "defaultDrillFilterOtherVisuals": True,
                 "allowChangeFilterTypes": True, "defaultFilterActionIsDataFilter": True, "useEnhancedTooltips": True, "useDefaultAggregateDisplayName": True, "locale": "fr-FR"}}, indent=2), encoding="utf-8")


def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


def couleur(c):
    return {"solid": {"color": lit(f"'{c}'")}}


def champ(table, nom, mesure=False, libelle=None):
    cle = "Measure" if mesure else "Column"
    c = {"field": {cle: {"Expression": {"SourceRef": {"Entity": table}}, "Property": nom}},
         "queryRef": f"{table}.{nom}", "nativeQueryRef": nom}
    if libelle:
        c["displayName"] = libelle
    return c


def tri(table, nom, mesure=False, sens="Descending"):
    cle = "Measure" if mesure else "Column"
    return {"sort": [{"field": {cle: {"Expression": {"SourceRef": {"Entity": table}}, "Property": nom}}, "direction": sens}], "isDefaultSort": True}


def selection(table, col, valeur):
    """Valeur choisie par défaut dans un segment."""
    return {"filter": {"filter": {
        "Version": 2, "From": [{"Name": "s", "Entity": table, "Type": 0}],
        "Where": [{"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "s"}}, "Property": col}}],
                                        "Values": [[{"Literal": {"Value": "'" + valeur.replace("'", "''") + "'"}}]]}}}]}}}


TABLEAU = {"total": [{"properties": {"totals": lit("false")}}],
           "values": [{"properties": {"wordWrap": lit("true"), "fontSize": lit("10D")}}],
           "columnHeaders": [{"properties": {"wordWrap": lit("true"), "fontSize": lit("10D"), "bold": lit("true"),
                                             "fontColor": couleur("#FFFFFF"), "backColor": couleur(BLEU)}}]}
SANS_GRILLE = {"categoryAxis": [{"properties": {"showAxisTitle": lit("false"), "gridlineShow": lit("false")}}],
               "valueAxis": [{"properties": {"showAxisTitle": lit("false"), "gridlineShow": lit("false"), "show": lit("false")}}]}


def titre(texte, sous_titre=None, mesure_titre=None):
    t = lit(f"'{texte}'") if not mesure_titre else {"expr": {"Measure": {"Expression": {"SourceRef": {"Entity": "Indicateurs"}}, "Property": mesure_titre}}}
    o = {"title": [{"properties": {"show": lit("true"), "text": t, "fontSize": lit("12D"), "bold": lit("true"), "fontColor": couleur(TEXTE)}}],
         "visualHeader": [{"properties": {"show": lit("false")}}]}
    if sous_titre:
        o["subTitle"] = [{"properties": {"show": lit("true"), "text": lit(f"'{sous_titre}'"), "fontSize": lit("9D"), "fontColor": couleur(GRIS_TEXTE)}}]
    else:
        o["subTitle"] = [{"properties": {"show": lit("false")}}]
    return o


def visuel(page_dir, nom, x, y, w, h, vtype, query, objects=None, container=None, z=0):
    d = page_dir / "visuals" / nom
    d.mkdir(parents=True)
    v = {"visualType": vtype, "query": query, "drillFilterOtherVisuals": True}
    if objects:
        v["objects"] = objects
    if container:
        v["visualContainerObjects"] = container
    (d / "visual.json").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.4.0/schema.json",
        "name": nom, "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z}, "visual": v},
        indent=2, ensure_ascii=False), encoding="utf-8")


def carte(page_dir, nom, x, y, w, mesure, libelle, ton=BLEU, sous_titre=None):
    visuel(page_dir, nom, x, y, w, 110, "card",
           {"queryState": {"Values": {"projections": [champ("Indicateurs", mesure, True)]}}},
           {"labels": [{"properties": {"fontSize": lit("28D"), "color": couleur(ton), "labelDisplayUnits": lit("1D")}}],
            "categoryLabels": [{"properties": {"show": lit("false")}}]},
           {**titre(libelle, sous_titre), "background": [{"properties": {"color": couleur(FOND)}}]})


def texte(page_dir, nom, x, y, w, h, lignes, taille="20pt", gras=True, ton=BLEU):
    d = page_dir / "visuals" / nom
    d.mkdir(parents=True)
    paras = [{"textRuns": [{"value": l, "textStyle": {"fontSize": taille, "fontWeight": "bold" if gras else "normal", "color": ton}}]} for l in lignes]
    (d / "visual.json").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.4.0/schema.json",
        "name": nom, "position": {"x": x, "y": y, "z": 1, "height": h, "width": w, "tabOrder": 1},
        "visual": {"visualType": "textbox", "objects": {"general": [{"properties": {"paragraphs": paras}}]}}},
        indent=2, ensure_ascii=False), encoding="utf-8")


def page(pid, nom, sans_filtre=()):
    p = DEF / "pages" / pid
    p.mkdir()
    (p / "page.json").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json",
        "name": pid, "displayName": nom, "displayOption": "FitToPage", "height": 720, "width": 1280,
        **({"visualInteractions": [{"source": s, "target": c, "type": "NoFilter"} for s, c in sans_filtre]} if sans_filtre else {})}, indent=2, ensure_ascii=False), encoding="utf-8")
    return p


SOURCE = ("Source : Action contre la Faim, sites sentinelles pastoraux (HDX, licence CC BY-IGO), extraction du 13/12/2026. "
          "Un site compte une fois par mois. Étude personnelle.")

# ---------------------------------------------------------------- page 1 : novembre 2026
# Les trois cartes donnent des totaux fixes : cliquer sur une alerte ou une barre ne doit pas les vider.
CARTES_P1 = ["c1sites0000000002", "c1alertes00000003", "c1natitingou00004"]
p1 = page("p1novembre00000001", "Novembre 2026",
          [(s, c) for s in ["x1alertes00000005", "g1natitingou00007"] for c in CARTES_P1])
texte(p1, "t1titre00000000001", 16, 12, 1248, 70,
      ["Novembre 2026 : cinq alertes, la plus forte sur le pâturage au Niger"])
carte(p1, "c1sites0000000002", 16, 92, 300, "Sites répondants novembre 2026", "Sites qui ont répondu en novembre 2026",
      sous_titre="6 pays")
carte(p1, "c1alertes00000003", 332, 92, 300, "Alertes novembre 2026", "Alertes du mois", ROUGE,
      "Hausse d'au moins 15 points, au moins 10 sites")
carte(p1, "c1natitingou00004", 648, 92, 300, "Sites près de Natitingou 2026", "Sites près de Natitingou en 2026", ROUGE,
      "Moins de 300 km ; 29 en 2022")
visuel(p1, "x1alertes00000005", 16, 218, 760, 300, "tableEx",
       {"queryState": {"Values": {"projections": [champ("Alertes", "pays", libelle="Pays"),
                                                  champ("ListeIndicateurs", "libelle", libelle="Indicateur"),
                                                  champ("Alertes", "valeur", libelle="Novembre 2026"),
                                                  champ("Alertes", "valeur_habituelle", libelle="Valeur habituelle"),
                                                  champ("Alertes", "ecart_points", libelle="Écart (points)"),
                                                  champ("Alertes", "sites", libelle="Sites")]}},
        "sortDefinition": tri("Alertes", "ecart_points")},
       {**TABLEAU, "columnWidth": [{"properties": {"value": lit("250D")}, "selector": {"metadata": "ListeIndicateurs.libelle"}}]},
       titre("Les alertes de novembre 2026", "Valeur habituelle : moyenne des mois de novembre 2023 à 2025 (Mali : 2024 et 2025, aucune réponse en novembre 2023)"))
texte(p1, "t1lecture00000006", 16, 530, 760, 140,
      ["Lecture : au Niger, 48 % des sites signalent un pâturage insuffisant, contre 10 % d'habitude en novembre. "
       "La hausse se détache en octobre 2026 ; elle est la plus nette à Agadez et à Diffa. Les données ne disent pas pourquoi : "
       "c'est un signal à vérifier avec les équipes sur place, pas une conclusion."], "11pt", False, TEXTE)
visuel(p1, "g1natitingou00007", 792, 218, 472, 450, "columnChart",
       {"queryState": {"Category": {"projections": [{**champ("ZoneNatitingou", "annee_texte"), "active": True}]},
                       "Y": {"projections": [champ("Indicateurs", "Sites près de Natitingou", True)]}},
        "sortDefinition": tri("ZoneNatitingou", "annee_texte", sens="Ascending")},
       {**SANS_GRILLE, "dataPoint": [{"properties": {"fill": couleur(BLEU)}}],
        "labels": [{"properties": {"show": lit("true")}}]},
       titre("Sites à moins de 300 km de Natitingou qui ont répondu", "Par année ; 2026 : jusqu'au 10 décembre"))
texte(p1, "t1source000000008", 16, 680, 1248, 30, [SOURCE], "9pt", False, GRIS_TEXTE)

# ---------------------------------------------------------------- page 2 : un indicateur dans le temps
p2 = page("p2indicateur000001", "Un indicateur dans le temps")
texte(p2, "t2titre00000000001", 16, 12, 1248, 70, ["Suivre un indicateur, pays par pays"])
SEGMENT = {"data": [{"properties": {"mode": lit("'Basic'")}}], "selection": [{"properties": {"singleSelect": lit("true")}}],
           "header": [{"properties": {"show": lit("false")}}]}
visuel(p2, "s2pays00000000002", 16, 92, 300, 220, "slicer",
       {"queryState": {"Values": {"projections": [{**champ("Pays", "pays"), "active": True}]}}},
       {**SEGMENT, "general": [{"properties": selection("Pays", "pays", "Niger")}]}, titre("Pays"))
visuel(p2, "s2indicateur00003", 16, 324, 300, 344, "slicer",
       {"queryState": {"Values": {"projections": [{**champ("ListeIndicateurs", "libelle"), "active": True}]}}},
       {**SEGMENT, "general": [{"properties": selection("ListeIndicateurs", "libelle", INDICATEURS[0][1])}]}, titre("Indicateur"))
visuel(p2, "g2mois00000000004", 332, 92, 932, 300, "columnChart",
       {"queryState": {"Category": {"projections": [{**champ("Indicateurs", "date_mois"), "active": True}]},
                       "Y": {"projections": [champ("Indicateurs", "Valeur du mois", True)]}},
        "sortDefinition": tri("Indicateurs", "date_mois", sens="Ascending")},
       {**SANS_GRILLE, "dataPoint": [{"properties": {"fill": couleur(BLEU)}}],
        "valueAxis": [{"properties": {"showAxisTitle": lit("false"), "gridlineShow": lit("false"), "show": lit("true")}}]},
       titre("", "Chaque mois ; pas de barre : aucun site n'a répondu à la question", mesure_titre="Titre de l'indicateur"))
visuel(p2, "g2novembre0000005", 332, 408, 932, 260, "columnChart",
       {"queryState": {"Category": {"projections": [{**champ("Indicateurs", "annee_texte"), "active": True}]},
                       "Y": {"projections": [champ("Indicateurs", "Valeur en novembre", True)]}},
        "sortDefinition": tri("Indicateurs", "annee_texte", sens="Ascending")},
       {**SANS_GRILLE, "dataPoint": [{"properties": {"fill": {"solid": {"color": {"expr": {"Measure": {
            "Expression": {"SourceRef": {"Entity": "Indicateurs"}}, "Property": "Couleur novembre"}}}}}},
            "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}],
        "labels": [{"properties": {"show": lit("true"), "labelPrecision": lit("0L")}}]},
       titre("Novembre de chaque année", "On compare un mois au même mois des années passées ; 2026 en rouge seulement si le mois est en alerte"))
texte(p2, "t2source000000006", 16, 680, 1248, 30, [SOURCE], "9pt", False, GRIS_TEXTE)

(DEF / "pages" / "pages.json").write_text(json.dumps({
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json",
    "pageOrder": ["p1novembre00000001", "p2indicateur000001"], "activePageName": "p1novembre00000001"}, indent=2), encoding="utf-8")
(SORTIE / f"{NOM}.pbip").write_text(json.dumps({"version": "1.0", "artifacts": [{"report": {"path": f"{NOM}.Report"}}],
                                                "settings": {"enableAutoRecovery": True}}, indent=2), encoding="utf-8")
print("Projet Power BI écrit :", SORTIE / f"{NOM}.pbip")
