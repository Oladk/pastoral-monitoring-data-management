# Journal de bord

Les décisions prises en cours de route, avec leur raison. Projet mené du 13 au 14 décembre 2026.

## 13 décembre 2026

**Choix des données.** Recherche de données publiques sur la transhumance au Bénin et au Togo. Sur HDX, la recherche « transhumance » ne renvoie aucun jeu de données ; le suivi de l'OIM au Bénin porte sur les déplacements de personnes, sous une licence qui interdit les œuvres dérivées. Retenu : les sites sentinelles pastoraux d'Action contre la Faim (CC BY-IGO), 6 pays, 2016 à 2026. Limite assumée : aucun site au Bénin ni au Togo.

**Une ligne n'est pas un questionnaire.** L'exploration montre qu'une ligne regroupe les réponses d'un jour. D'où la règle du site-mois pour éviter de compter plusieurs fois le même site.

**Texte libre exclu.** 20 commentaires contiennent ce qui ressemble à un numéro de téléphone. Aucun champ de texte libre n'entre dans la base ; les numéros ne sont jamais affichés.

**Décodage d'ACF gardé tel quel.** Environ 10 % des prix bruts n'ont pas de valeur décodée, dont des montants plausibles. La règle d'ACF n'est pas publiée. Décision : garder les valeurs décodées sans rien récupérer. Question à poser au partenaire : quelle règle écarte un prix ?

**Prix : de la moyenne à la médiane.** Premier calcul des prix du mois avec la moyenne. Le recoupement avec le fichier mensuel d'ACF donne 53 % de prix identiques seulement. Essais : la médiane donne 100 %. Règle changée pour la médiane, plus robuste à une saisie erronée.

**Marché et pâturage : règle différente d'ACF, gardée.** ACF garde « marché accessible » si le site l'a dit une fois dans le mois, et résume le pâturage par la réponse la plus fréquente. Pour un suivi d'alerte, on préfère compter le moindre signalement de problème. Écarts chiffrés et expliqués dans le dictionnaire des indicateurs.

**Réponses incohérentes signalées, pas corrigées.** 6 jours où « pas de mouvement inhabituel » va avec un type de mouvement. On ne peut pas savoir quelle réponse est juste : marquées `a_verifier`, gardées. Le formulaire empêche désormais cette incohérence.

**Alerte au même mois des années précédentes.** Les conditions suivent les saisons (pâturage insuffisant : 66 % des sites en juin, 11 % en septembre). Seuils retenus : 15 points et 10 sites, réglables dans le classeur Excel.

**Niger, novembre 2026.** Alerte la plus forte. Vérifié que ce n'est pas un effet de réseau (mêmes 16 sites : 0 % en novembre 2025, 44 % en novembre 2026). Cause inconnue dans ces données : signal à transmettre et à vérifier, pas une conclusion.

**Formulaire : ODK Validate non lancé.** La conversion par pyxform passe sans erreur ni avertissement. ODK Validate 2.0 demande Java 17, absent du poste (Java 8). Test réel à faire en chargeant le formulaire sur KoboToolbox.

**Tableau Excel vérifié contre le notebook.** Le script ouvre le classeur dans Excel, change le pays pour chacun des 6 pays et compare les alertes de novembre 2026 avec celles du notebook 04 : identiques.

**Données brutes et données nettoyées séparées dans le classeur.** Le fichier ACF d'origine n'est jamais modifié : il reste dans `data/01_brut` et le nettoyage travaille sur une copie. Le classeur le montre en trois feuilles distinctes : `Donnees_brutes_extrait` (les 652 lignes de novembre 2026 du fichier d'origine, telles quelles ; le fichier entier, 48 593 lignes et 224 colonnes, est trop lourd pour le classeur), `Donnees_nettoyees` (13 194 sites-mois) et `Indicateurs_calcules` (la table que lit la feuille Suivi).

**Couleurs du rapport Power BI.** Bleu marine pour les valeurs ordinaires, rouge seulement pour ce qui alerte. Le gris seul rendait le rapport terne et ne guidait pas l'œil. Première version corrigée le même jour : l'année 2026 était toujours en rouge, alors que le rouge veut dire « problème ». Sur le graphique de Natitingou, le message est la baisse depuis 2022, pas l'année 2026 (2025 est plus basse) : toutes les barres sont bleues. Sur la page de suivi d'un indicateur, une mesure DAX (`Couleur novembre`) colore novembre 2026 en rouge seulement s'il est en alerte pour le pays et l'indicateur choisis, en bleu foncé sinon ; les années passées sont en bleu clair. Vérifié : Niger et pâturage en rouge, Niger et conflit en bleu foncé.

## Questions ouvertes

- Quelle règle ACF utilise-t-elle pour écarter un prix brut ?
- Le pâturage du Niger en septembre à novembre 2026 : que disent les données de pluie et de végétation, et les collecteurs d'Agadez et de Diffa ?
- Quels repères communs les collecteurs utilisent-ils pour « insuffisant » ? Sans repères écrits, deux collecteurs peuvent répondre différemment à la même situation.
