# Méthode de l'observatoire

## Cahier des charges

Le cahier des charges est un document en ligne, modifiable : https://claude.ai/artifact/TUWrThbnFHyqV92kwmDgQK

## Règle de vérification des tarifs (exigence F-34)

1. Relever chaque tarif sur la page de l'offre elle-même, jamais sur une page d'aide ou une FAQ seule.
2. Le recouper avec au moins une seconde source datée, dans cet ordre :
   - pages officielles des régulateurs (AMRTP et homologues UEMOA : décisions tarifaires, grilles homologuées, observatoires) ;
   - autres sites officiels (ministères, Journal officiel, communiqués des opérateurs) ;
   - presse.
3. En cas de désaccord, la source du régulateur fait foi. Tout écart entre deux pages d'un même opérateur est signalé et bloque la validation.
4. Un tarif introuvable est noté « non trouvé ». Aucune valeur n'est estimée ni inventée.

Exemple : en décembre 2026, la page d'aide d'Orange Mali affichait encore 81 FCFA/min alors que le tarif est de 75 FCFA/min depuis le 05/06/2026.

## Indicateurs du tableau de bord

| Indicateur | Calcul | Unité |
| --- | --- | --- |
| Appel national | prix d'une minute vers tous les réseaux, offre de base sans forfait ; le moins cher des opérateurs d'un pays | FCFA/min |
| SMS national | prix d'un SMS vers les autres réseaux, offre de base ; le moins cher des opérateurs | FCFA |
| Go médian en data | prix ramené au Go (prix × 1024 / volume en Mo) pour chaque forfait data, puis médiane des forfaits de l'opérateur | FCFA/Go |

Un tarif facturé à la seconde est converti en minute (× 60). Quand un opérateur distingue « vers son réseau » et « vers les autres réseaux », on retient les autres réseaux et on note l'autre prix.

## Format des données (dossier 1-donnees)

- `releves.csv` : une ligne par tarif et par période. Un changement de prix ajoute une ligne, l'ancienne est conservée (historique).
- `sources.csv` : chaque source, avec son type (regulateur, operateur, presse) et son adresse.
- `operateurs.csv` : les opérateurs suivis, leur pays et leur régulateur.

Les fichiers sont au format CSV séparé par des points-virgules, encodé en UTF-8, et s'ouvrent dans Excel.

Colonnes de `releves.csv` :

| Colonne | Contenu |
| --- | --- |
| code_pays | ML, BJ, BF, CI, GW, NE, SN, TG |
| operateur | identifiant de `operateurs.csv` |
| service | data, voix ou sms |
| offre | nom de l'offre |
| prix_fcfa | prix TTC en FCFA |
| volume, unite_volume | volume inclus (Mo, min ou SMS) |
| validite_jours | durée de validité, 0 pour un tarif à l'unité |
| date_effet | date à partir de laquelle le prix s'applique |
| periode | précision sur la date quand elle est incertaine |
| source | identifiant de `sources.csv` |
| note | remarque (bonus, prix vers le même réseau, écart repéré) |

Le tableau de bord lit ces trois fichiers à chaque ouverture. Les lignes d'une même offre (même opérateur, service et nom d'offre) forment son historique : une ligne par changement de prix, avec sa date d'effet. Une ligne invalide est ignorée et signalée en haut de la page.
