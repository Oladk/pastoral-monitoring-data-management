> **Étude personnelle sur données publiques réelles.** Les données sont celles des sites sentinelles pastoraux d'Action contre la Faim (ACF), publiées sur HDX sous licence CC BY-IGO. Ce projet n'est ni commandé ni validé par ACF.

# Suivi pastoral : de la réponse brute d'un site à l'alerte du mois

**En bref.** Au Niger, en novembre 2026, le pâturage manque dans près d'un site sur deux (48 %, contre 10 % d'habitude). Mais un bélier achète encore 30 % de mil de plus que d'habitude. Il faut vérifier et agir maintenant, avant une baisse des prix du bétail.

**In brief (English).** In November 2026, 48% of monitored sites in Niger reported poor pasture, against a usual 10%. Yet one ram still bought 319 kg of millet, 30% more than usual. Pasture is failing before markets do: check on the ground now, and track livestock and millet prices weekly.

Un réseau de sites sentinelles envoie chaque semaine, par téléphone, l'état du pâturage, de l'eau, de la santé animale, de la sécurité et des marchés autour de chaque site. Le projet reprend toute la chaîne d'un dispositif de suivi : formulaire de collecte bilingue, nettoyage et contrôles, base de données, indicateurs calculés en SQL, alertes, tableau de suivi Excel, rapport Power BI, protection des données et formation des collecteurs.

**Livrables :**
- [présentation des alertes de novembre 2026](livrables/Suivi_pastoral_alerte_novembre_2026.pdf) ([PowerPoint](livrables/Suivi_pastoral_alerte_novembre_2026.pptx)) et [note d'une page](livrables/Note_suivi_pastoral_novembre_2026.pdf), produites par les scripts 08 et 09 ;
- [formulaire de collecte XLSForm](formulaire/suivi_pastoral_hebdomadaire.xlsx), français et anglais, pour KoboToolbox ou ODK ;
- [tableau de suivi Excel](livrables/Tableau_de_suivi_indicateurs.xlsx) (choisir un pays et un mois, alertes par formules, tableau croisé dynamique ; feuilles séparées pour l'extrait des données brutes, les données nettoyées et les indicateurs calculés) ;
- [rapport Power BI](powerbi/Suivi_pastoral.pbix) (2 pages, [page du mois](powerbi/captures/page1_novembre_2026.png), [suivi d'un indicateur](powerbi/captures/page2_indicateur_dans_le_temps.png)) ; le dossier `powerbi/` contient aussi la version projet (.pbip) régénérée par le script 07 ;
- [dictionnaire des indicateurs](docs/dictionnaire_indicateurs.md), [note sur la protection des données et le consentement](docs/protection_donnees_consentement.md), [fiche de formation des collecteurs](docs/formation_enqueteurs.md), [journal de bord](docs/journal_de_bord.md).

![Rapport Power BI, page de novembre 2026 : cinq alertes, la plus forte sur le pâturage au Niger](powerbi/captures/page1_novembre_2026.png)

## Ce que montrent les données

| Constat | Chiffre |
|---|---|
| Une ligne du fichier n'est pas un questionnaire : c'est un jour de réponses d'un site | 48 593 lignes, 438 sites, 6 pays, septembre 2016 au 10 décembre 2026 ; ramenées à 13 194 sites-mois pour ne compter chaque site qu'une fois par mois |
| Les règles mensuelles d'ACF ont été retrouvées et reproduites | 0 écart sur 6 variables (conflit, insécurité, maladie, mouvements, prix du bélier, prix du mil) ; 2 écarts voulus et expliqués (marché, pâturage) |
| Cinq alertes en novembre 2026, la plus forte au Niger | 48 % des sites nigériens signalent un pâturage insuffisant, contre 10 % d'habitude en novembre ; sur les mêmes 16 sites, 0 % en novembre 2025 et 44 % en novembre 2026 |
| La hausse nigérienne n'est pas un effet du réseau | Elle se détache en octobre 2026 (48 %, contre 21 % au plus les années précédentes) et se confirme en novembre ; elle est la plus nette à Agadez et Diffa (6 sites sur 6). La cause n'est pas dans ces données ; dès septembre, [AGRHYMET](https://agrhymet.cilss.int/wp-content/uploads/2026/09/Note_speciale_information_pastorale.pdf) signalait un fort déficit d'herbe à Agadez, Diffa, Tahoua et Zinder (situation au 20 août, page 4) |
| Le marché tient encore au Niger | Un bélier achète 319 kg de mil en novembre 2026, contre 246 kg en moyenne de 2023 à 2025 (26 sites). Dans 7 sites sur 27, un bouc en achète moins de 90 kg ; en novembre 2023, c'était 13 sites sur 22 |
| Des troupeaux bougent, sans direction claire | 11 sites sur 30 au Niger : 7 signalent des arrivées, 5 des départs |
| Avec une règle plus dure, deux alertes sur cinq tiennent | Si le problème doit être signalé la majorité des jours de réponse : pâturage au Niger 29 % (4 % d'habitude) et en Mauritanie 22 % (4 %). Les trois autres passent sous le seuil de 15 points : Mali 14,5, maladies au Sénégal 9,3, eau au Niger 6,9 ([table](data/04_resultats/alertes_2026_11_regle_dure.csv)) |
| Le fichier mensuel d'ACF dit la même chose, un peu moins fort | ACF garde la réponse la plus fréquente du mois : 42 % des sites nigériens en pâturage insuffisant, contre 48 % avec notre règle (au moins un signalement) |
| La règle d'alerte sonne souvent | Rejouée sur tout le passé : 194 alertes sur 2 042 cas (9,5 %), environ 2 par mois. Cinq alertes, c'est plus que la moyenne, pas un record (10 en février 2024) |
| Autour de Natitingou (nord du Bénin), la couverture s'est effondrée | Sites à moins de 300 km ayant répondu : 29 en 2022, 7 en 2026 ; un projet dans cette zone doit organiser sa propre collecte |

Chaque chiffre sort d'un notebook exécuté ou du script 08 ; les tables de résultats sont dans `data/04_resultats/`.

## Les étapes du projet

| Étape | Ce qui est fait | Fichier |
|---|---|---|
| 1. Collecte | Téléchargement des deux fichiers ACF, empreinte SHA-256 comparée à l'extraction du 13/12/2026 | `scripts/01_telecharger.py` |
| 2. Exploration brute | Lecture sans correction ; défauts relevés : jusqu'à 126 versions du libellé d'une même question, prix bruts perdus au décodage (7 à 17 %), monnaies différentes, numéros de téléphone dans les commentaires | `notebooks/02_exploration_brute.ipynb` |
| 3. Nettoyage et contrôles | Base SQLite (sites, réponses, contrôles) ; 10 contrôles écrits comme des tests ; 6 réponses incohérentes signalées, pas supprimées ; aucun texte libre dans la base | `notebooks/03_nettoyage_controles.ipynb` |
| 4. Indicateurs et alertes | Site-mois, parts de sites et médianes des prix en SQL ; recoupement complet avec le fichier mensuel d'ACF ; alerte si un indicateur dépasse de 15 points sa moyenne du même mois sur 3 ans | `sql/`, `notebooks/04_indicateurs.ipynb` |
| 5. Formulaire de collecte | XLSForm bilingue : consentement, code collecteur sans nom, cascade pays, région, site, contrôles de saisie tirés des erreurs réelles | `scripts/05_formulaire.py`, `formulaire/` |
| 6. Tableau de suivi Excel | Données brutes jamais modifiées (extrait à part), données nettoyées, indicateurs calculés ; formules (SOMME.SI.ENS, MOYENNE.SI.ENS), mise en forme des alertes, tableau croisé dynamique ; vérifié contre le notebook pour les 6 pays | `scripts/06_tableau_suivi.py`, `livrables/` |
| 7. Rapport Power BI | Power Query paramétré, mesures DAX, page du mois et page de suivi d'un indicateur | `scripts/07_powerbi.py`, `powerbi/` |
| 8. Protection des données et formation | Principes appliqués, liste de vérification avant déploiement, demi-journée de formation avec exercices et quiz | `docs/` |

## Outils

- **Python** (pandas, matplotlib) pour la collecte, l'exploration, les contrôles et les figures.
- **SQL** (SQLite) pour la base et le calcul des indicateurs.
- **XLSForm** (pyxform) pour le formulaire KoboToolbox ou ODK.
- **Excel** et **Power BI** (Power Query, DAX) pour le suivi.

## Ouvrir et refaire le projet

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python scripts/01_telecharger.py
cd notebooks
jupyter nbconvert --to notebook --execute --inplace 02_exploration_brute.ipynb 03_nettoyage_controles.ipynb 04_indicateurs.ipynb
cd ..
python scripts/05_formulaire.py
python scripts/06_tableau_suivi.py
python scripts/07_powerbi.py
python scripts/08_chiffres_cles.py
python scripts/09_livrables.py
```

Le script 06 ouvre Excel pour ajouter le tableau croisé dynamique et vérifier les formules : il demande Windows et Excel. Pour le rapport Power BI sur un autre poste, changer le paramètre `DossierDonnees` (Transformer les données, Modifier les paramètres).

## Limites

- **Aucun site au Bénin ni au Togo.** Le réseau couvre le Burkina Faso, la Côte d'Ivoire, le Mali, la Mauritanie, le Niger et le Sénégal. La méthode se transpose ; les résultats, non.
- **Réponses déclaratives.** « Pâturage insuffisant » est le jugement d'un collecteur. Sans repères communs écrits, deux collecteurs peuvent répondre différemment à la même situation : la fiche de formation en propose.
- **Décodage d'ACF repris tel quel.** Environ 10 % des prix bruts n'ont pas de valeur décodée et la règle n'est pas publiée. La question est notée dans le journal de bord.
- **Formulaire non testé sur le terrain.** Il passe la conversion pyxform sans erreur ni avertissement ; ODK Validate n'a pas été lancé (il demande Java 17) et le formulaire n'a pas été chargé sur un serveur.

## Source et licence

- **Données :** Action contre la Faim, [West and Central Africa - Pastoral Sentinels](https://data.humdata.org/dataset/pastoral-sentinels), HDX, licence CC BY-IGO (usage humanitaire ou de recherche, pas d'usage commercial). Organismes à citer selon la page HDX : Action contre la Faim, Vétérinaires Sans Frontières Belgique, Banque mondiale, Fondation Albert II de Monaco, Fonds de recherche d'ACF, Union européenne, Azione contro la Fame Italia, ENABEL, Agence Française de Développement, UNITLIFE, IFPRI, FAO et OFDA. Les fichiers bruts ne sont pas dans le dépôt : `scripts/01_telecharger.py` les récupère.
- **Code et documents :** licence MIT.

Ronald Oladé Dossou-Kohi, ingénieur statisticien économiste (ISE), décembre 2026.
