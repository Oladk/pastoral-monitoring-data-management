# Dictionnaire des indicateurs et des données

## Règles communes

- **Unité de calcul : le site-mois.** Un site compte une fois par mois, même s'il a répondu plusieurs jours. Sans cette règle, un site qui répond chaque semaine pèserait quatre fois plus qu'un site qui répond une fois (double comptage). Règle écrite dans `sql/01_site_mois.sql`.
- **Dénominateur : les sites qui ont répondu à la question ce mois-là.** Le nombre de sites est toujours donné à côté de la part. Une part calculée sur moins de 10 sites ne déclenche pas d'alerte.
- **« Je ne sais pas » compte comme une absence de réponse.** Il n'entre ni au numérateur ni au dénominateur.
- **Désagrégation : pays et mois.** La région est disponible dans la base pour creuser un résultat (exemple : le Niger en novembre 2026, notebook 04).
- **Prix : jamais additionnés entre pays.** La Mauritanie utilise l'ouguiya (MRU), les autres pays le franc CFA.

## Les indicateurs

| Code | Indicateur | Calcul | Sens |
|---|---|---|---|
| `taux_reponse` | Taux de réponse des sites | Sites ayant répondu dans le mois / sites ayant répondu au moins une fois au cours des 12 derniers mois (mois inclus) | Plus haut = mieux. À lire avant tout autre indicateur |
| `part_paturage_insuffisant` | Sites signalant un pâturage insuffisant | Sites ayant répondu « insuffisante » ou « très insuffisante » au moins une fois dans le mois / sites ayant donné une réponse utile | Plus haut = plus grave |
| `part_eau_insuffisante` | Sites signalant de l'eau insuffisante | Même règle, question sur l'eau | Plus haut = plus grave |
| `part_conflit` | Sites signalant un conflit | Sites ayant répondu « Oui » au moins une fois / sites ayant répondu | Plus haut = plus grave |
| `part_insecurite` | Sites signalant de l'insécurité | Même règle | Plus haut = plus grave |
| `part_mouvement_inhabituel` | Sites signalant des mouvements inhabituels de troupeaux | Même règle | Plus haut = situation qui change ; à interpréter avec le type de mouvement |
| `part_maladie` | Sites signalant une maladie animale suspecte | Même règle | Plus haut = plus grave |
| `part_marche_inaccessible` | Sites signalant un marché fermé ou inaccessible | Sites ayant répondu « Non » (marché pas accessible) au moins une fois / sites ayant répondu | Plus haut = plus grave |
| `kg_mil_pour_un_belier` | Termes de l'échange bélier / mil | Pour chaque site-mois : prix médian d'un bélier / prix médian d'un kilo de mil ; puis médiane des sites du pays | Plus bas = l'éleveur achète moins de céréales en vendant un animal |

Le prix médian du bélier et celui du mil par site-mois sont aussi dans la vue `site_mois`, chacun dans la monnaie du pays.

## Règle d'alerte

Pour un pays, un mois et un indicateur en part de sites :

- **valeur habituelle** = moyenne du même mois sur les 3 années précédentes (au moins 2 années disponibles) ;
- **alerte** si la valeur du mois dépasse la valeur habituelle d'au moins **15 points**, et si au moins **10 sites** ont répondu.

On compare au même mois parce que les conditions suivent les saisons : 66 % des sites signalent un pâturage insuffisant en juin, contre 11 % en septembre (médiane des pays, 2021 à 2025). Les deux seuils se modifient dans le tableau de suivi Excel (feuille Suivi, cellules B5 et B6). Le taux de réponse et les termes de l'échange ne déclenchent pas d'alerte automatique.

## Écarts connus avec le fichier mensuel d'ACF

Recoupement complet dans `data/04_resultats/recoupement_acf.csv` (notebook 04).

| Variable | Écart | Raison |
|---|---|---|
| Conflit, insécurité, mouvements, maladie, prix | Aucun | Même règle : « Oui » s'il apparaît une fois dans le mois, médiane des prix |
| Marché | 902 sites-mois | Quand un site dit « accessible » un jour et « inaccessible » un autre jour du même mois, ACF garde « accessible » ; nous comptons au moins une fermeture |
| Pâturage | 1 116 sites-mois | ACF résume le mois par une seule réponse (la plus fréquente, d'après nos essais) ; nous comptons au moins un signalement d'insuffisance |

## Correspondance formulaire, base et fichier ACF

| Question du formulaire (`formulaire/`) | Colonne de la base (`reponses`) | Variable ACF |
|---|---|---|
| `site` | `code_site` | `Code` |
| `date_observation` | `date_reponse` | `Date_debut_periode` |
| `paturage` | `paturage` | `Paturage_dispo` |
| `eau` | `eau` | `Eau_dispo` |
| `concentration_animaux` | `concentration_animaux` | `Concentration` |
| `etat_gros_ruminants` | `etat_gros_ruminants` | `Embonpoint_GR` |
| `maladie` | `maladie` | `Maladie_ON` |
| `mortalite_importante` | `mortalite_importante` | `Mort_ON` |
| `conflit` | `conflit` | `Conflit_ON` |
| `insecurite` | `insecurite` | `Secu_ON` |
| `mouvement_inhabituel` | `mouvement_inhabituel` | `Mouv_ON` |
| `type_mouvement` | `type_mouvement` | `Mouv_type` |
| `marche_accessible` | `marche_accessible` | `Marche_ON` |
| `prix_belier` | `prix_belier` | `Marche_OM` |
| `prix_mil_kg` | `prix_mil_kg` | `Marche_mil` |

Différences voulues dans le formulaire : les codes de choix sont en minuscules sans accents (`tres_insuffisante`), alors que la base garde les libellés d'ACF (`Tres insuffisante`). Une table de correspondance serait à ajouter au moment d'importer de vraies réponses du formulaire dans la base. Les champs `code_collecteur`, `maladie_type`, `conflit_cause` et `commentaire` du formulaire n'ont pas d'équivalent dans la base de travail : les causes et commentaires d'ACF sont en texte libre et ont été exclus (voir la note sur la protection des données).
