-- Une ligne par site et par mois : chaque site compte une fois par mois, quel que soit
-- le nombre de jours où il a répondu. C'est l'unité de calcul de tous les indicateurs.
--
-- Règles :
--   - question Oui / Non : 1 si le site a répondu « Oui » au moins une fois dans le mois,
--     0 s'il n'a répondu que « Non », vide s'il n'a pas répondu à la question ;
--   - pâturage et eau : 1 si « Insuffisante » ou « Tres insuffisante » au moins une fois,
--     0 sinon ; « Je ne sais pas » compte comme une absence de réponse ;
--   - prix : médiane des prix donnés dans le mois (même règle que le fichier mensuel d'ACF).
--     SQLite n'a pas de fonction médiane : on classe les prix du mois et on garde la valeur
--     du milieu (ou la moyenne des deux valeurs du milieu quand leur nombre est pair).

DROP VIEW IF EXISTS site_mois;
CREATE VIEW site_mois AS
WITH prix AS (
    SELECT code_site, substr(date_reponse, 1, 7) AS mois, 'belier' AS produit, prix_belier AS valeur
    FROM reponses WHERE prix_belier IS NOT NULL
    UNION ALL
    SELECT code_site, substr(date_reponse, 1, 7), 'mil', prix_mil_kg
    FROM reponses WHERE prix_mil_kg IS NOT NULL
),
classes AS (
    SELECT *,
           ROW_NUMBER() OVER (PARTITION BY code_site, mois, produit ORDER BY valeur) AS rang,
           COUNT(*)     OVER (PARTITION BY code_site, mois, produit)                 AS nombre
    FROM prix
),
medianes AS (
    SELECT code_site, mois,
           AVG(CASE WHEN produit = 'belier' THEN valeur END) AS prix_belier,
           AVG(CASE WHEN produit = 'mil'    THEN valeur END) AS prix_mil_kg
    FROM classes
    WHERE rang IN ((nombre + 1) / 2, (nombre + 2) / 2)
    GROUP BY code_site, mois
),
reponses_mois AS (
    SELECT
        r.code_site,
        substr(r.date_reponse, 1, 7) AS mois,
        COUNT(*)                     AS jours_de_reponse,
        MAX(CASE WHEN r.paturage IN ('Insuffisante', 'Tres insuffisante') THEN 1
                 WHEN r.paturage IN ('Moyenne', 'Suffisante', 'Tres suffisante') THEN 0 END) AS paturage_insuffisant,
        MAX(CASE WHEN r.eau IN ('Insuffisante', 'Tres insuffisante') THEN 1
                 WHEN r.eau IN ('Moyenne', 'Suffisante', 'Tres suffisante') THEN 0 END)      AS eau_insuffisante,
        MAX(CASE r.conflit              WHEN 'Oui' THEN 1 WHEN 'Non' THEN 0 END) AS conflit,
        MAX(CASE r.insecurite           WHEN 'Oui' THEN 1 WHEN 'Non' THEN 0 END) AS insecurite,
        MAX(CASE r.mouvement_inhabituel WHEN 'Oui' THEN 1 WHEN 'Non' THEN 0 END) AS mouvement_inhabituel,
        MAX(CASE r.maladie              WHEN 'Oui' THEN 1 WHEN 'Non' THEN 0 END) AS maladie,
        MAX(CASE r.marche_accessible    WHEN 'Non' THEN 1 WHEN 'Oui' THEN 0 END) AS marche_inaccessible
    FROM reponses r
    GROUP BY r.code_site, substr(r.date_reponse, 1, 7)
)
SELECT rm.code_site, s.pays, s.monnaie, rm.mois, rm.jours_de_reponse,
       rm.paturage_insuffisant, rm.eau_insuffisante, rm.conflit, rm.insecurite,
       rm.mouvement_inhabituel, rm.maladie, rm.marche_inaccessible,
       m.prix_belier, m.prix_mil_kg
FROM reponses_mois rm
JOIN sites s         ON s.code_site = rm.code_site
LEFT JOIN medianes m ON m.code_site = rm.code_site AND m.mois = rm.mois;
