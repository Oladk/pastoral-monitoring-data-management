-- Indicateurs par pays et par mois.
-- Chaque part se calcule sur les sites qui ont répondu à la question ce mois-là
-- (dénominateur donné à côté, colonne « n_... »).
-- Le taux de réponse rapporte les sites qui ont répondu dans le mois aux sites actifs,
-- c'est-à-dire ceux qui ont répondu au moins une fois au cours des 12 derniers mois.

WITH calendrier AS (
    SELECT DISTINCT pays, mois FROM site_mois
),
actifs AS (
    SELECT c.pays, c.mois, COUNT(DISTINCT sm.code_site) AS sites_actifs_12_mois
    FROM calendrier c
    JOIN site_mois sm
      ON sm.pays = c.pays
     AND sm.mois BETWEEN substr(date(c.mois || '-01', '-11 months'), 1, 7) AND c.mois
    GROUP BY c.pays, c.mois
)
SELECT
    sm.pays,
    sm.mois,
    COUNT(*)                                           AS sites_repondants,
    a.sites_actifs_12_mois,
    ROUND(100.0 * COUNT(*) / a.sites_actifs_12_mois, 1) AS taux_reponse,
    COUNT(sm.paturage_insuffisant)                                          AS n_paturage,
    ROUND(100.0 * SUM(sm.paturage_insuffisant) / COUNT(sm.paturage_insuffisant), 1) AS part_paturage_insuffisant,
    COUNT(sm.eau_insuffisante)                                              AS n_eau,
    ROUND(100.0 * SUM(sm.eau_insuffisante) / COUNT(sm.eau_insuffisante), 1)         AS part_eau_insuffisante,
    COUNT(sm.conflit)                                                       AS n_conflit,
    ROUND(100.0 * SUM(sm.conflit) / COUNT(sm.conflit), 1)                           AS part_conflit,
    COUNT(sm.insecurite)                                                    AS n_insecurite,
    ROUND(100.0 * SUM(sm.insecurite) / COUNT(sm.insecurite), 1)                     AS part_insecurite,
    COUNT(sm.mouvement_inhabituel)                                          AS n_mouvement,
    ROUND(100.0 * SUM(sm.mouvement_inhabituel) / COUNT(sm.mouvement_inhabituel), 1) AS part_mouvement_inhabituel,
    COUNT(sm.maladie)                                                       AS n_maladie,
    ROUND(100.0 * SUM(sm.maladie) / COUNT(sm.maladie), 1)                           AS part_maladie,
    COUNT(sm.marche_inaccessible)                                           AS n_marche,
    ROUND(100.0 * SUM(sm.marche_inaccessible) / COUNT(sm.marche_inaccessible), 1)  AS part_marche_inaccessible
FROM site_mois sm
JOIN actifs a ON a.pays = sm.pays AND a.mois = sm.mois
GROUP BY sm.pays, sm.mois, a.sites_actifs_12_mois
ORDER BY sm.pays, sm.mois;
