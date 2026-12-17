# Observatoire du marché des télécoms – Mali / UEMOA (tarifs, marché, statistiques)

Mis à jour le 16/12/2026.

## Organisation du dossier

| Dossier ou fichier | Contenu |
| --- | --- |
| `1-donnees/` | Les tarifs relevés (`releves.csv`), leurs sources (`sources.csv`) et les opérateurs suivis (`operateurs.csv`). S'ouvrent dans Excel. |
| `2-tableau-de-bord/` | Le tableau de bord (`index.html`, s'ouvre dans un navigateur). Version en ligne : https://claude.ai/artifact/E4nibCmoPHewLVmqzKtbgh |
| `3-documentation/` | La méthode : règle de vérification F-34, calcul des indicateurs, format des données (`methode.md`). Cahier des charges en ligne : https://claude.ai/artifact/TUWrThbnFHyqV92kwmDgQK |
| `4-collecte/` | La collecte automatique : les pages surveillées (`robots.csv`), le script qui les lit (`collecter.ps1`) et son programmateur hebdomadaire. Les sources par pays et l'état de chaque relevé sont dans `sources-a-surveiller.md`. |
| `FEUILLE-DE-ROUTE.md` | Les prochaines étapes et leurs priorités. |

## Où en sont les relevés

6 pays sur 8 relevés au 16/12/2026 : 14 opérateurs, 115 tarifs.

| Pays | Appel national | SMS national | Data |
| --- | --- | --- | --- |
| Mali | 72 à 75 FCFA/min | 10 FCFA | 3 opérateurs |
| Sénégal | 118,8 à 131,4 FCFA/min | 20 à 31 FCFA | non trouvé |
| Côte d'Ivoire | non trouvé | non trouvé | 3 opérateurs |
| Togo | 79 FCFA/min (grille de 2023) | 20 à 30 FCFA | 2 opérateurs |
| Niger | 132 FCFA/min (Airtel) | 10 FCFA | 2 opérateurs |
| Bénin | 60 FCFA/min (Celtiis) | 2 FCFA | non relevé |
| Burkina Faso | à relever | à relever | à relever |
| Guinée-Bissau | à relever | à relever | à relever |

Le détail par offre et par source est dans `1-donnees/releves.csv`. Ce qui manque est listé dans `4-collecte/sources-a-surveiller.md`.

## Ouvrir le tableau de bord

Le tableau de bord lit directement les trois fichiers de `1-donnees/`. Un tarif ajouté ou corrigé dans `releves.csv` (dans Excel, en gardant le format CSV séparateur point-virgule) apparaît dès qu'on recharge la page.

- **Sur cet ordinateur** : clic droit sur `ouvrir-tableau-de-bord.ps1`, puis « Exécuter avec PowerShell ». Le tableau de bord s'ouvre dans le navigateur (adresse http://localhost:8765, visible seulement sur cet ordinateur). Fermez la fenêtre PowerShell pour l'arrêter.
- **Par double-clic sur `index.html`** : le navigateur n'a pas le droit de lire les fichiers voisins. La page propose alors de choisir les trois fichiers CSV à la main.
- **En ligne** : la version publiée contient une copie des trois fichiers. Après une modification de `releves.csv`, il faut la republier.

Le bouton « Relire les fichiers CSV », en bas de page, recharge les données sans perdre le journal. Si une ligne du fichier est mal remplie (opérateur inconnu, prix vide, date mal écrite), la page l'ignore et l'affiche en rouge avec son numéro.

## Validations faites dans le tableau de bord

Un tarif validé dans l'écran Validation reste dans le navigateur, marqué « à reporter dans releves.csv ». Pour le reporter : Catalogue, bouton « Télécharger releves.csv », puis remplacer le fichier de `1-donnees/` par celui téléchargé.
