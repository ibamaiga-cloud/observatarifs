# Feuille de route

Proposition au 16/12/2026, à ajuster. Les priorités vont de 1 (d'abord) à 3.

## Étape 1 : compléter et fiabiliser les données (priorité 1)

- Relever le Burkina Faso et la Guinée-Bissau.
- Compléter le Bénin (MTN, Moov), la Côte d'Ivoire (voix et SMS), le Sénégal (data), le Niger (Moov, Niger Télécoms, Zamani), le SMS de Moov Mali.
- Recouper avec le régulateur les tarifs qui n'ont qu'une source opérateur (Mali, Côte d'Ivoire, Bénin).
- Confirmer les tarifs du Togo, dont la grille date de 2023.
- Tenir `1-donnees/releves.csv` comme base de référence.

## Étape 2 : relier le tableau de bord aux données (faite le 16/12/2026)

- Le tableau de bord lit `operateurs.csv`, `sources.csv` et `releves.csv` ; plus aucun tarif n'est écrit dans son code.
- Un nouveau tarif s'ajoute par une ligne dans `releves.csv` ; un nouvel opérateur par une ligne dans `operateurs.csv`.
- Lanceur local : `ouvrir-tableau-de-bord.ps1`. Export des validations au même format que `releves.csv`.
- Reste : la version en ligne n'est à jour qu'après republication.

## Étape 3 : collecte automatique (première version le 16/12/2026)

- Fait : 39 robots (`4-collecte/robots.csv`) : 6 pages de régulateurs et 33 d’opérateurs, dont 22 ajoutées le 17/12/2026 pour l’internet fixe et le mobile money, et 2 publications Facebook de Moov Mali lues par Agent Reach. Le script `4-collecte/collecter.ps1` lit chaque page et note dans `1-donnees/collecte.csv` les montants ou documents apparus et disparus. Le tableau de bord l'affiche dans l'écran Robots et dans les alertes.
- Fait : les robots ne modifient jamais `releves.csv`. Un changement signalé est vérifié puis saisi et validé (exigence F-34).
- Fait (17/12/2026) : tableau de bord statistique du marché malien, T1 2023 à T2 2026 (chiffre d'affaires, investissements, abonnés fixe, mobile, internet et mobile money, effectifs). `4-collecte/extraire-statistiques.ps1` lit les classeurs trimestriels « Données Opérateur Tn_aa.xlsx » déposés dans `1-donnees/statistiques` et écrit `1-donnees/indicateurs.csv` ; il signale les chiffres révisés ou inchangés d'un trimestre à l'autre. Les formulaires bruts des opérateurs (Word, PDF, autres Excel) ne sont pas encore exploités.
- Fait : collecte programmée chaque lundi à 8 h sur cet ordinateur (tâche Windows « Observatoire tarifaire - collecte hebdomadaire », installée le 16/12/2026, premier lancement le 21/12/2026).
- Fait : Orange Mali. Son serveur répond par intermittence (le robot fait 3 essais) et ses prix sont lus à la source du catalogue (getvariantprices.jsp) : les 11 forfaits data correspondent à releves.csv.
- Fait (17/12/2026) : lecture du contenu des PDF (observatoire de l'ARTP, tableau de bord de l'ARCEP Bénin, robot `abjt`). Chaque ligne chiffrée qui change est signalée.
- Reste : MTN Côte d'Ivoire, Orange Côte d'Ivoire et la page de l'ARCEP Togo n'affichent pas leurs prix en texte (surveillance du texte seulement) ; pages Facebook de Moov Mali (images, relevé manuel) ; prix à la minute introuvables en ligne pour la Côte d'Ivoire, MTN et Moov Bénin et Telecel Guinée-Bissau.

## Étape 4 : analyses et diffusion (priorité 3)

- Forfaits mixtes (appels + data + SMS).
- Comparaison avec les moyennes UEMOA et l'évolution sur un an.
- Note de synthèse trimestrielle exportable pour le régulateur.
- Comptes utilisateurs et rôles (valideur, analyste, lecteur) sur un vrai serveur.
