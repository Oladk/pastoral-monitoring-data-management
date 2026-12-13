"""Étape 6 : tableau de suivi des indicateurs dans Excel.

Le classeur est construit avec openpyxl (données, formules, mises en forme), puis ouvert dans
Excel pour ajouter un tableau croisé dynamique et calculer les formules. Excel doit donc être
installé (Windows, paquet pywin32).

Feuilles :
- Lisez-moi : à quoi sert le classeur et comment l'utiliser ;
- Suivi : choisir un pays et un mois ; valeurs, valeur habituelle, écart et alertes par formules ;
- TCD : tableau croisé dynamique (moyenne annuelle d'un indicateur par pays) ;
- Indicateurs_calcules : les indicateurs par pays et par mois, calculés à partir des données nettoyées (notebook 04) ;
- Donnees_nettoyees : la copie nettoyée, une ligne par site et par mois (notebook 03 et vue SQL site_mois) ;
- Donnees_brutes_extrait : les lignes du fichier ACF d'origine pour novembre 2026, sans aucune modification ;
- Definitions : définition courte de chaque indicateur ;
- Listes : listes déroulantes.

Les données brutes ne sont jamais modifiées : le fichier ACF d'origine reste dans data/01_brut (empreinte SHA-256
contrôlée) et le nettoyage se fait sur une copie, dans le notebook 03.

À la fin, le script vérifie que le classeur donne les mêmes alertes que le notebook 04
pour novembre 2026, pays par pays.
"""
from datetime import date
from pathlib import Path

import pandas as pd
import win32com.client
from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

RACINE = Path(__file__).resolve().parents[1]
RESULTATS = RACINE / "data" / "04_resultats"
BRUT = RACINE / "data" / "01_brut" / "ACF_Pastoral_Sentinels.xlsx"
# colonnes du fichier ACF reprises dans la base de travail (voir notebook 03), dans leur forme d'origine
COLONNES_BRUTES = ["Code", "adm0_name", "adm1_name", "Date_debut_periode", "Concentration", "Paturage_dispo", "Eau_dispo",
                   "Embonpoint_GR", "Maladie_ON", "Mort_ON", "Conflit_ON", "Secu_ON", "Vol_ON", "Feu_ON", "Mouv_ON",
                   "Mouv_type", "Marche_ON", "Penurie_ali_bet", "Marche_OM", "Marche_CM", "Marche_BM", "Marche_mil"]
SORTIE = RACINE / "livrables" / "Tableau_de_suivi_indicateurs.xlsx"

INDICATEURS = [
    # code, libellé, unité, alerte si hausse
    ("part_paturage_insuffisant", "Sites signalant un pâturage insuffisant", "%", True),
    ("part_eau_insuffisante", "Sites signalant de l'eau insuffisante", "%", True),
    ("part_conflit", "Sites signalant un conflit", "%", True),
    ("part_insecurite", "Sites signalant de l'insécurité", "%", True),
    ("part_mouvement_inhabituel", "Sites signalant des mouvements inhabituels", "%", True),
    ("part_maladie", "Sites signalant une maladie animale suspecte", "%", True),
    ("part_marche_inaccessible", "Sites signalant un marché inaccessible", "%", True),
    ("taux_reponse", "Taux de réponse des sites", "%", False),
    ("kg_mil_pour_un_belier", "Kilos de mil achetés par la vente d'un bélier", "kg", False),
]
DEFINITIONS = {
    "part_paturage_insuffisant": "Part des sites ayant répondu « insuffisant » ou « très insuffisant » au moins une fois dans le mois.",
    "part_eau_insuffisante": "Même règle, pour la disponibilité en eau.",
    "part_conflit": "Part des sites ayant répondu « Oui » au moins une fois dans le mois.",
    "part_insecurite": "Part des sites ayant répondu « Oui » au moins une fois dans le mois.",
    "part_mouvement_inhabituel": "Part des sites ayant répondu « Oui » au moins une fois dans le mois.",
    "part_maladie": "Part des sites ayant répondu « Oui » au moins une fois dans le mois.",
    "part_marche_inaccessible": "Part des sites ayant répondu « Non » (marché fermé ou inaccessible) au moins une fois dans le mois.",
    "taux_reponse": "Sites ayant répondu dans le mois / sites ayant répondu au moins une fois dans les 12 derniers mois.",
    "kg_mil_pour_un_belier": "Prix médian d'un bélier / prix médian d'un kilo de mil, pour chaque site ; médiane des sites. Sans unité monétaire.",
}

POLICE = "Arial"
GRAS = Font(name=POLICE, bold=True)
NORMAL = Font(name=POLICE)
TITRE = Font(name=POLICE, bold=True, size=14)
GRIS_CLAIR = PatternFill("solid", fgColor="EEEEEE")
JAUNE = PatternFill("solid", fgColor="FFFF00")
ROUGE_CLAIR = PatternFill("solid", fgColor="F4CCCC")
BLEU = Font(name=POLICE, color="0000FF")


def preparer_donnees():
    d = pd.read_csv(RESULTATS / "indicateurs_long.csv").dropna(subset=["valeur"])
    libelles = {code: lib for code, lib, _, _ in INDICATEURS}
    d = d[d["indicateur"].isin(libelles)].copy()
    d["libelle"] = d["indicateur"].map(libelles)
    d["mois"] = pd.to_datetime(d["mois"] + "-01").dt.date
    d = d.rename(columns={"indicateur": "code_indicateur"}).rename(columns={"libelle": "indicateur"})
    colonnes = ["pays", "mois", "annee", "mois_num", "code_indicateur", "indicateur", "valeur",
                "sites_dans_le_calcul", "sites_repondants"]
    return d[colonnes].sort_values(["pays", "mois", "code_indicateur"]).reset_index(drop=True)


def lire_brut_novembre():
    """Lignes du fichier ACF d'origine dont la période commence en novembre 2026, telles quelles."""
    brut = pd.read_excel(BRUT, dtype=str)
    garder = brut["Date_debut_periode"].str.slice(3, 10) == "11/2026"
    return brut.loc[garder, [c for c in COLONNES_BRUTES if c in brut.columns]].reset_index(drop=True)


def ecrire_table(ws, d, largeur=14):
    ws.append(list(d.columns))
    for ligne in d.itertuples(index=False):
        ws.append([None if pd.isna(v) else v for v in ligne])
    for cellule in ws[1]:
        cellule.font, cellule.fill = GRAS, GRIS_CLAIR
    for i in range(1, len(d.columns) + 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = largeur
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def construire(d, nettoyees, brut):
    wb = Workbook()
    n = len(d) + 1  # dernière ligne de données
    plage = lambda col: f"Indicateurs_calcules!${col}$2:${col}${n}"
    P, M, A, MN, I, V, S = (plage(c) for c in "ABCDEGH")

    # --- Lisez-moi
    lm = wb.active
    lm.title = "Lisez-moi"
    lignes = [
        ("Tableau de suivi des indicateurs pastoraux", TITRE),
        ("", NORMAL),
        ("À quoi sert ce classeur", GRAS),
        ("Suivre chaque mois, pays par pays, les signalements du réseau de sites sentinelles pastoraux, et repérer ce qui sort de l'habituel.", NORMAL),
        ("", NORMAL),
        ("Comment l'utiliser", GRAS),
        ("1. Feuille Suivi : choisir un pays (cellule B3) et un mois (cellule B4) dans les listes. Les cellules jaunes sont les seules à modifier.", NORMAL),
        ("2. Le tableau donne la valeur du mois, la valeur habituelle (moyenne du même mois sur les 3 années précédentes), l'écart et les alertes.", NORMAL),
        ("3. Une alerte s'affiche si l'écart atteint le seuil (B5, 15 points) et si au moins B6 sites (10) ont répondu. Les deux seuils se modifient en B5 et B6.", NORMAL),
        ("4. Le bas de la feuille montre les 12 derniers mois. La feuille TCD contient un tableau croisé dynamique (filtre : indicateur).", NORMAL),
        ("", NORMAL),
        ("D'où viennent les chiffres : données brutes, données nettoyées, indicateurs calculés", GRAS),
        ("1. Données brutes : le fichier ACF d'origine (48 593 lignes, 224 colonnes) n'est jamais modifié. Il est gardé à part, dans data/01_brut, "
         "et son empreinte est vérifiée. La feuille Donnees_brutes_extrait en montre les lignes de novembre 2026, telles quelles (le fichier entier est trop lourd pour ce classeur).", NORMAL),
        ("2. Données nettoyées : le nettoyage se fait sur une copie (notebook 03) : noms de colonnes explicites, régions harmonisées, textes libres retirés, "
         "10 contrôles. Puis une ligne par site et par mois, pour ne compter chaque site qu'une fois. C'est la feuille Donnees_nettoyees.", NORMAL),
        ("3. Indicateurs calculés : parts de sites et médianes, par pays et par mois, calculées à partir des données nettoyées (notebook 04). "
         "C'est la feuille Indicateurs_calcules, celle que lit la feuille Suivi.", NORMAL),
        ("", NORMAL),
        ("Règles à connaître", GRAS),
        ("Chaque site compte une fois par mois, même s'il a répondu plusieurs jours (pas de double comptage).", NORMAL),
        ("Les parts se calculent sur les sites qui ont répondu à la question : toujours regarder le nombre de sites à côté.", NORMAL),
        ("Les prix de la Mauritanie sont en ouguiya ; le rapport bélier / mil est sans unité, donc comparable entre pays.", NORMAL),
        ("", NORMAL),
        ("Source", GRAS),
        ("Action contre la Faim (ACF), « West and Central Africa - Pastoral Sentinels », HDX, licence CC BY-IGO, extraction du 13/12/2026. "
         "Indicateurs calculés par le notebook 04 du projet (fichier indicateurs_long.csv), données jusqu'au 10/12/2026 : décembre 2026 est incomplet.", NORMAL),
    ]
    for i, (texte, police) in enumerate(lignes, start=1):
        lm.cell(i, 1, texte).font = police
    lm.column_dimensions["A"].width = 140

    # --- Indicateurs calculés (lus par la feuille Suivi)
    don = wb.create_sheet("Indicateurs_calcules")
    don.sheet_properties.tabColor = "2E7D32"
    don.append(list(d.columns))
    for ligne in d.itertuples(index=False):
        don.append(list(ligne))
    for cellule in don[1]:
        cellule.font, cellule.fill = GRAS, GRIS_CLAIR
    for ligne in don.iter_rows(min_row=2, min_col=2, max_col=2):
        ligne[0].number_format = "mmm yyyy"
    for col, largeur in zip("ABCDEFGHI", [14, 11, 8, 9, 28, 44, 9, 20, 16]):
        don.column_dimensions[col].width = largeur
    don.freeze_panes = "A2"
    don.auto_filter.ref = f"A1:I{n}"

    # --- Données nettoyées et extrait des données brutes
    net = wb.create_sheet("Donnees_nettoyees")
    net.sheet_properties.tabColor = "1F4E79"
    ecrire_table(net, nettoyees)
    bru = wb.create_sheet("Donnees_brutes_extrait")
    bru.sheet_properties.tabColor = "7F7F7F"
    ecrire_table(bru, brut)

    # --- Définitions des indicateurs
    ind = wb.create_sheet("Definitions")
    ind.append(["code", "indicateur", "unité", "alerte si hausse", "définition"])
    for code, libelle, unite, alerte in INDICATEURS:
        ind.append([code, libelle, unite, "oui" if alerte else "non", DEFINITIONS[code]])
    for cellule in ind[1]:
        cellule.font, cellule.fill = GRAS, GRIS_CLAIR
    for col, largeur in zip("ABCDE", [28, 46, 7, 15, 110]):
        ind.column_dimensions[col].width = largeur

    # --- Listes
    li = wb.create_sheet("Listes")
    li.append(["pays", "mois"])
    pays = sorted(d["pays"].unique())
    mois = sorted(d["mois"].unique(), reverse=True)
    for i in range(max(len(pays), len(mois))):
        li.append([pays[i] if i < len(pays) else None, mois[i] if i < len(mois) else None])
    for ligne in li.iter_rows(min_row=2, min_col=2, max_col=2):
        ligne[0].number_format = "mmm yyyy"

    # --- Suivi
    su = wb.create_sheet("Suivi", 1)
    su["A1"] = "Suivi mensuel des indicateurs"
    su["A1"].font = TITRE
    reglages = [("Pays", "Niger", JAUNE, None), ("Mois", date(2026, 11, 1), JAUNE, "mmm yyyy"),
                ("Seuil d'alerte (points)", 15, None, None), ("Sites minimum", 10, None, None)]
    for r, (etiquette, valeur, fond, fmt) in enumerate(reglages, start=3):
        su.cell(r, 1, etiquette).font = GRAS
        c = su.cell(r, 2, valeur)
        c.font = BLEU
        if fond:
            c.fill = fond
        if fmt:
            c.number_format = fmt
    su["C5"] = "Modifiable. Même valeur que dans le notebook 04."
    su["C6"] = "Modifiable. Même valeur que dans le notebook 04."

    dv_pays = DataValidation(type="list", formula1=f"=Listes!$A$2:$A${len(pays) + 1}", allow_blank=False)
    dv_mois = DataValidation(type="list", formula1=f"=Listes!$B$2:$B${len(mois) + 1}", allow_blank=False)
    su.add_data_validation(dv_pays)
    su.add_data_validation(dv_mois)
    dv_pays.add("B3")
    dv_mois.add("B4")

    entetes = ["code", "Indicateur", "Valeur du mois", "Sites dans le calcul", "Valeur habituelle",
               "Années de référence", "Écart (points)", "Alerte"]
    for col, texte in enumerate(entetes, start=1):
        c = su.cell(8, col, texte)
        c.font, c.fill = GRAS, GRIS_CLAIR
        c.alignment = Alignment(wrap_text=True, vertical="center")

    meme_mois = f'{P},$B$3,{M},$B$4,{I},$A{{r}}'
    historique = (f'{P},$B$3,{I},$A{{r}},{MN},MONTH($B$4),'
                  f'{A},">="&(YEAR($B$4)-3),{A},"<="&(YEAR($B$4)-1)')
    for k, (code, libelle, unite, _) in enumerate(INDICATEURS):
        r = 9 + k
        su.cell(r, 1, code).font = Font(name=POLICE, color="999999", size=8)
        su.cell(r, 2, f"{libelle} ({unite})").font = NORMAL
        cond = meme_mois.format(r=r)
        hist = historique.format(r=r)
        su.cell(r, 3, f'=IF(COUNTIFS({cond})=0,"",SUMIFS({V},{cond}))')
        su.cell(r, 4, f'=IF(COUNTIFS({cond})=0,"",SUMIFS({S},{cond}))')
        su.cell(r, 6, f'=COUNTIFS({hist})')
        su.cell(r, 5, f'=IF(F{r}>=2,AVERAGEIFS({V},{hist}),"")')
        su.cell(r, 7, f'=IF(OR(C{r}="",E{r}=""),"",ROUND(C{r}-E{r},1))')
        su.cell(r, 8, f'=IF(INDEX(Definitions!$D$2:$D$10,MATCH($A{r},Definitions!$A$2:$A$10,0))="non","sans objet",'
                      f'IF(G{r}="","",IF(AND(G{r}>=$B$5,D{r}>=$B$6),"ALERTE","")))')
        for col, fmt in [(3, "0.0"), (4, "0"), (5, "0.0"), (6, "0"), (7, "+0.0;-0.0;0.0")]:
            su.cell(r, col).number_format = fmt
            su.cell(r, col).font = NORMAL
        su.cell(r, 8).font = GRAS
    derniere = 9 + len(INDICATEURS) - 1
    su.conditional_formatting.add(f"A9:H{derniere}",
                                  FormulaRule(formula=['$H9="ALERTE"'], fill=ROUGE_CLAIR))

    # Les 12 derniers mois
    r0 = derniere + 3
    su.cell(r0, 1, "Les 12 derniers mois (valeur du mois)").font = GRAS
    su.cell(r0 + 1, 2, "Indicateur").font = GRAS
    for j in range(12):
        c = su.cell(r0 + 1, 3 + j, f"=EDATE($B$4,{j - 11})")
        c.number_format, c.font, c.fill = "mmm yy", GRAS, GRIS_CLAIR
    for k, (code, libelle, unite, _) in enumerate(INDICATEURS):
        r = r0 + 2 + k
        su.cell(r, 1, code).font = Font(name=POLICE, color="999999", size=8)
        su.cell(r, 2, f"{libelle} ({unite})").font = NORMAL
        for j in range(12):
            col = 3 + j
            lettre = su.cell(r0 + 1, col).column_letter
            cond = f'{P},$B$3,{M},{lettre}${r0 + 1},{I},$A{r}'
            c = su.cell(r, col, f'=IF(COUNTIFS({cond})=0,"",SUMIFS({V},{cond}))')
            c.number_format, c.font = "0", NORMAL
        if code.startswith("part_"):
            su.conditional_formatting.add(
                f"C{r}:N{r}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                             end_type="num", end_value=100, end_color="E06666"))
    su.cell(r0 + 3 + len(INDICATEURS), 2,
            "Case vide : aucun site n'a répondu à la question ce mois-là. Couleur : plus c'est rouge, plus la part de sites qui signalent un problème est forte.").font = Font(name=POLICE, italic=True, size=9)

    su.column_dimensions["A"].width = 24
    su.column_dimensions["B"].width = 50
    for col in "CDEFGHIJKLMN":
        su.column_dimensions[col].width = 12
    su.row_dimensions[8].height = 32

    wb.create_sheet("TCD", 2)
    SORTIE.parent.mkdir(exist_ok=True)
    wb.save(SORTIE)
    return n


def ajouter_tcd_et_calculer(n):
    """Ouvre le classeur dans Excel, ajoute le tableau croisé dynamique, calcule et enregistre."""
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(SORTIE))
        tcd = wb.Worksheets("TCD")
        tcd.Range("A1").Value = "Moyenne annuelle d'un indicateur, par pays (choisir l'indicateur dans le filtre)"
        tcd.Range("A1").Font.Bold = True
        cache = wb.PivotCaches().Create(SourceType=1, SourceData=f"Indicateurs_calcules!R1C1:R{n}C9")
        pt = cache.CreatePivotTable(TableDestination="TCD!R4C1", TableName="TCD_indicateurs")
        pt.PivotFields("indicateur").Orientation = 3       # filtre
        pt.PivotFields("pays").Orientation = 1             # lignes
        pt.PivotFields("annee").Orientation = 2            # colonnes
        champ = pt.AddDataField(pt.PivotFields("valeur"), "Moyenne des mois", -4106)  # moyenne
        champ.NumberFormat = "0.0"
        pt.PivotFields("indicateur").CurrentPage = "Sites signalant un pâturage insuffisant"
        pt.ColumnGrand = False
        pt.CompactLayoutRowHeader = "Pays"
        pt.CompactLayoutColumnHeader = "Année"
        pt.GrandTotalName = "Ensemble des années"
        excel.CalculateFull()
        wb.Save()
        wb.Close()
    finally:
        excel.Quit()


def verifier():
    """Compare, pour chaque pays, les alertes de novembre 2026 du classeur avec celles du notebook 04."""
    attendu = pd.read_csv(RESULTATS / "alertes_2026_11.csv")
    attendu = set(map(tuple, attendu.loc[attendu["alerte"], ["pays", "indicateur"]].values))

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    trouve = set()
    try:
        wb = excel.Workbooks.Open(str(SORTIE))
        su = wb.Worksheets("Suivi")
        for pays in sorted({p for p, _ in attendu} | {"Burkina Faso", "Côte d'Ivoire", "Sénégal", "Mali", "Mauritanie", "Niger"}):
            su.Range("B3").Value = pays
            excel.CalculateFull()
            for r in range(9, 9 + len(INDICATEURS)):
                if su.Cells(r, 8).Value == "ALERTE":
                    trouve.add((pays, su.Cells(r, 1).Value))
        su.Range("B3").Value = "Niger"
        excel.CalculateFull()
        niger = [su.Cells(9, c).Value for c in range(3, 9)]
        erreurs = sum(1 for cell in su.UsedRange if isinstance(cell.Value, int) and cell.Value < -2146826200)
        wb.Save()
        wb.Close()
    finally:
        excel.Quit()

    print("Niger, pâturage, novembre 2026 : valeur, sites, habituelle, années, écart, alerte =", niger)
    print("Alertes du classeur :", sorted(trouve))
    assert trouve == attendu, f"écart avec le notebook 04 : {trouve ^ attendu}"
    assert erreurs == 0, "erreur de formule dans la feuille Suivi"
    print(f"Contrôle : les {len(trouve)} alertes du classeur sont celles du notebook 04.")


if __name__ == "__main__":
    donnees = preparer_donnees()
    nettoyees = pd.read_csv(RESULTATS / "site_mois.csv")
    lignes = construire(donnees, nettoyees, lire_brut_novembre())
    ajouter_tcd_et_calculer(lignes)
    verifier()
    print(f"{SORTIE.name} : {len(donnees)} lignes de données")
