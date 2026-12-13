"""Étape 1 : télécharger les données des sites sentinelles pastoraux d'ACF.

Source : « West and Central Africa - Pastoral Sentinels », Action contre la Faim (ACF),
bureau régional Afrique de l'Ouest et du Centre, publié sur HDX
(https://data.humdata.org/dataset/pastoral-sentinels), licence CC BY-IGO.

La source est mise à jour chaque jour. Ce projet utilise l'extraction du 13 décembre 2026,
dont l'empreinte SHA-256 est notée ci-dessous, et s'arrête aux rapports de fin novembre 2026.
Si le fichier téléchargé a changé, le script le signale : les chiffres peuvent alors bouger
légèrement, sans changer la méthode.
"""
import hashlib
from pathlib import Path

import requests

DOSSIER = Path(__file__).resolve().parents[1] / "data" / "01_brut"
FICHIERS = {
    "ACF_Pastoral_Sentinels.xlsx":
        "5c9e671dec4440442dfddc5d474d7d61c558c636f57cb28fd7c52f5eb28dca6f",
    "ACF_Pastoral_Sentinels_Monthly.xlsx":
        "dd83720de16bd0a0d5652a151698a718beb1593adf7fff0d23ae1498091a1456",
}
BASE = "https://geosahel.info/MetaDownload/PEWS/Sentinels/"


def empreinte(chemin):
    return hashlib.sha256(chemin.read_bytes()).hexdigest()


DOSSIER.mkdir(parents=True, exist_ok=True)
for nom, attendu in FICHIERS.items():
    chemin = DOSSIER / nom
    if not chemin.exists():
        r = requests.get(BASE + nom, timeout=300, headers={"User-Agent": "Mozilla/5.0"})
        r.raise_for_status()
        chemin.write_bytes(r.content)
    trouve = empreinte(chemin)
    etat = "identique à l'extraction du 13/12/2026" if trouve == attendu else "DIFFÉRENT de l'extraction du 13/12/2026 (source mise à jour)"
    print(f"{nom} : {chemin.stat().st_size / 1e6:.1f} Mo, {etat}")
