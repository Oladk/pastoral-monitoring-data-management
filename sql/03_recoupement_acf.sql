-- Recoupement avec le fichier mensuel publié par ACF (table acf_mensuel).
-- Pour chaque variable, sur les sites-mois présents dans les deux fichiers :
--   compares               : les deux valeurs existent ;
--   differents             : les deux valeurs existent et ne sont pas égales ;
--   present_d_un_seul_cote : une valeur existe d'un côté et pas de l'autre.

WITH paires AS (
    SELECT sm.*, a.conflit AS a_conflit, a.insecurite AS a_insecurite,
           a.mouvement_inhabituel AS a_mouvement, a.maladie AS a_maladie,
           a.marche_accessible AS a_marche, a.paturage AS a_paturage,
           a.prix_belier AS a_prix_belier, a.prix_mil_kg AS a_prix_mil
    FROM site_mois sm
    JOIN acf_mensuel a ON a.code_site = sm.code_site AND a.mois = sm.mois
),
long AS (
    SELECT 'conflit' AS variable, conflit AS nous,
           CASE a_conflit WHEN 'Oui' THEN 1 WHEN 'Non' THEN 0 END AS acf FROM paires
    UNION ALL
    SELECT 'insecurite', insecurite,
           CASE a_insecurite WHEN 'Oui' THEN 1 WHEN 'Non' THEN 0 END FROM paires
    UNION ALL
    SELECT 'mouvement_inhabituel', mouvement_inhabituel,
           CASE a_mouvement WHEN 'Oui' THEN 1 WHEN 'Non' THEN 0 END FROM paires
    UNION ALL
    SELECT 'maladie', maladie,
           CASE a_maladie WHEN 'Oui' THEN 1 WHEN 'Non' THEN 0 END FROM paires
    UNION ALL
    SELECT 'marche_inaccessible', marche_inaccessible,
           CASE a_marche WHEN 'Non' THEN 1 WHEN 'Oui' THEN 0 END FROM paires
    UNION ALL
    SELECT 'prix_belier (mediane du mois)', prix_belier, a_prix_belier FROM paires
    UNION ALL
    SELECT 'prix_mil_kg (mediane du mois)', prix_mil_kg, a_prix_mil FROM paires
    UNION ALL
    SELECT 'paturage_insuffisant', paturage_insuffisant,
           CASE WHEN a_paturage IN ('Insuffisante', 'Tres insuffisante') THEN 1
                WHEN a_paturage IN ('Moyenne', 'Suffisante', 'Tres suffisante') THEN 0 END FROM paires
)
SELECT variable,
       SUM(nous IS NOT NULL AND acf IS NOT NULL)                         AS compares,
       SUM(nous IS NOT NULL AND acf IS NOT NULL AND ABS(nous - acf) > 0.5) AS differents,
       SUM((nous IS NULL) <> (acf IS NULL))                              AS present_d_un_seul_cote
FROM long
GROUP BY variable
ORDER BY differents, variable;
