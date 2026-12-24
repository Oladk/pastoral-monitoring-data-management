# Protection des données et consentement

Note de travail pour un dispositif de suivi pastoral avec des collecteurs sur le terrain. Elle décrit ce qui a été appliqué dans ce projet et ce qu'il faudrait vérifier avant un déploiement réel. Elle ne remplace pas l'avis du responsable de la protection des données de l'organisation.

## Ce que les données de ce projet ont montré

- Le fichier public d'ACF contient des **commentaires libres**. Dans 20 d'entre eux, une suite de 8 chiffres ou plus ressemble à un numéro de téléphone : des collecteurs y ont laissé leur numéro pour être ajoutés à un groupe de discussion.
- Ces commentaires ne servent à aucun indicateur. La base de travail du projet **ne reprend aucun champ de texte libre** (contrôle 9 du notebook 03). Les numéros n'ont jamais été affichés dans les notebooks : seul leur nombre est donné.
- Les coordonnées publiées sont celles des **sites** (villages, points d'eau), pas de personnes.

## Les principes appliqués

| Principe | Application dans ce projet |
|---|---|
| Ne collecter que ce qui sert | Le formulaire ne demande ni nom, ni téléphone, ni position GPS du collecteur, ni identifiant de l'appareil. Seules les métadonnées de début, de fin et de date de saisie sont gardées, pour contrôler la qualité |
| Pseudonymiser | Le collecteur est identifié par un code (deux lettres et trois chiffres), dont la correspondance avec la personne est gardée à part, par le responsable du suivi |
| Empêcher les fuites par le texte libre | Le commentaire du formulaire refuse 8 chiffres ou plus, même séparés par un espace, un point ou un tiret (règle testée hors téléphone, à confirmer dans KoboCollect), et le libellé rappelle de n'écrire ni nom ni numéro |
| Consentement éclairé | Première question du formulaire : à quoi servent les réponses, sans nom, possibilité d'arrêter. Sans accord, le formulaire s'arrête |
| Publier seulement l'agrégé | Les indicateurs publiés sont des parts de sites par pays et par mois. Une part calculée sur moins de 10 sites ne déclenche pas d'alerte et doit être lue avec prudence |

## Texte de consentement (repris dans le formulaire)

> Les réponses sont utilisées pour le suivi du projet, sans votre nom. Vous pouvez arrêter à tout moment. Acceptez-vous de répondre ?
>
> *Answers are used for project monitoring, without your name. You may stop at any time. Do you agree to answer?*

Le collecteur répond lui-même pour son site : il n'interroge pas un ménage. Si le dispositif interroge un jour des éleveurs ou des ménages, il faudra un texte plus complet, lu à voix haute dans la langue de la personne, qui dise qui collecte, pourquoi, combien de temps les données sont gardées, et à qui s'adresser.

## Avant un déploiement réel : liste de vérification

- [ ] Texte de consentement relu par le responsable de la protection des données et traduit dans les langues des collecteurs.
- [ ] Liste des personnes qui ont accès au serveur (KoboToolbox ou ODK Central) : comptes nominatifs, pas de compte partagé, droits limités au projet.
- [ ] Tableau de correspondance code collecteur / personne gardé hors du serveur de collecte, par une seule personne.
- [ ] Téléphones de collecte protégés par un code ; formulaires envoyés puis effacés du téléphone.
- [ ] Durée de conservation des données brutes décidée et écrite ; suppression des champs inutiles après contrôle.
- [ ] Règles de partage avec les partenaires du consortium : seulement les indicateurs agrégés, sauf accord écrit.
- [ ] Conduite à tenir en cas de perte d'un téléphone ou de fuite de données (qui prévenir, dans quel délai).
- [ ] Vérification du cadre légal du pays avec la personne chargée de la conformité. Au Bénin, la protection des données personnelles relève du Code du numérique et de l'Autorité de protection des données à caractère personnel (APDP).
