# Sources à surveiller, par pays

Point de départ de la collecte automatique : pour chaque pays, la page du régulateur passe en premier (règle F-34), puis les pages d'offres des opérateurs. État au 16/12/2026.

| Pays | Régulateur | Page tarifs du régulateur | Pages des opérateurs | État |
| --- | --- | --- | --- | --- |
| Mali | AMRTP | à trouver | orangemali.com (forfaits jour, semaine, mois ; tickets prépayés), telecelmali.com (offres mobiles, solutions prépayées), page Facebook de Moov Africa Malitel | relevé ; SMS Moov manquant ; vérifier sur le site de l'AMRTP |
| Sénégal | ARTP | artp.sn, observatoire trimestriel des tarifs (PDF) et notes IPSM | à ajouter pour la data | voix et SMS relevés ; data manquante |
| Côte d'Ivoire | ARTCI | à trouver | orange.ci/fr/les-pass-internet.html, mtn.ci/deal/packs-internet/, moov-africa.ci/espace-particulier/forfaits-internet-classics/ | data relevée ; voix et SMS non trouvés au 17/12/2026 : ni les sites des opérateurs ni l'ARTCI (rapports trimestriels, décisions) ne publient le prix de base à la minute |
| Togo | ARCEP Togo | arcep.tg/observatoire-2/tarifs-2/ (grille de sept. 2023) | moov-africa.tg/particulier/forfaits-internet-4g/, site de Yas Togo | relevé sur une grille de 2023, à confirmer |
| Niger | ARCEP Niger | arcep.ne/tarifs/, une page par opérateur (tarif-moov, tarif-nt, tarif-zamani) et observatoire trimestriel (PDF, tableaux 11 à 14) | — | Airtel complet ; voix et SMS de Moov et Niger Télécoms relevés le 17/12/2026 (deux sources ARCEP concordantes) ; Zamani bloqué : sa page ARCEP indique 2 F/s (120 F/min) et SMS 6,5 F, l'observatoire T2 2025 indique 60 F/min et SMS 5 F. Écart aussi sur le SMS Airtel : l'observatoire donne 5 F hors réseau et 10 F sur réseau, l'inverse de releves.csv |
| Bénin | ARCEP Bénin | arcep.bj (observatoire trimestriel de la téléphonie mobile, PDF) ; le tableau de bord du T2 2026 ne donne que les forfaits mixtes, pas le prix à la minute | celtiis.bj (Pay as you Go) | Celtiis relevé ; MTN et Moov non trouvés au 17/12/2026 (aucune grille de base en ligne) |
| Burkina Faso | ARCEP Burkina | arcep.bf, à explorer | orange.bf (pages forfaits, une redirige en boucle), sites de Moov Africa et Telecel Faso | à relever |
| Guinée-Bissau | ARN | à trouver | orange-bissau.com, site de Telecel | Orange relevé ; prix à la minute de Telecel non trouvé au 17/12/2026 (le site ne montre que des forfaits) |

## Collecte automatique

- `robots.csv` : les pages surveillées (une ligne par robot). Ajouter une ligne pour surveiller une nouvelle page.
- `collecter.ps1` : lance la collecte (clic droit, « Exécuter avec PowerShell »). Résultat dans `1-donnees/collecte.csv`, visible dans l'écran Robots du tableau de bord (bouton « Relire les fichiers CSV »).
- `etat/` : ce que chaque robot a vu au dernier passage, pour comparer au suivant. Ne pas modifier à la main.
- `installer-collecte-hebdo.ps1` : programme la collecte chaque lundi à 8 h ; `-Retirer` pour l'enlever. Installée le 16/12/2026 sur cet ordinateur ; si l'ordinateur est éteint le lundi matin, la collecte se lance au démarrage suivant.

Chaque robot garde les montants en FCFA de la page quand il en trouve au moins 3, sinon le texte de la page, plus la liste des PDF publiés. Au passage suivant, il signale ce qui est apparu ou a disparu. Premier passage le 16/12/2026 : 14 pages lues. Le serveur d'Orange Mali ne répond pas toujours : le robot fait 3 essais espacés avant de déclarer une page « non lue ». Ses prix ne sont pas écrits dans la page : le robot les demande au catalogue d'Orange (getvariantprices.jsp), comme le fait le navigateur.

Depuis le 17/12/2026, le robot lit aussi le contenu des PDF : ceux publiés sur la page (les 5 premiers) ou le PDF vers lequel il pointe directement (robot `abjt`, tableau de bord de l'ARCEP Bénin). Il garde chaque ligne du PDF qui contient un chiffre et signale celles qui changent, par exemple un tarif à la seconde de l'observatoire de l'ARTP. La lecture utilise `pdftotext`, livré avec Git pour Windows. Le robot `abjt` pointe sur le PDF du T2 2026 : il faudra mettre son adresse à jour quand l'ARCEP Bénin publiera le suivant, car sa page des tarifs mobiles ne le liste pas.

## Internet fixe et mobile money (depuis le 17/12/2026)

Deux indicateurs ajoutés : l'abonnement internet fixe le moins cher de chaque opérateur (FCFA/mois), et le coût pour faire parvenir 10 000 FCFA en espèces par mobile money (frais d'envoi plus frais de retrait). Vingt et un robots surveillent leurs pages, dans les 8 pays :

| Robot | Page | État au 17/12/2026 |
| --- | --- | --- |
| `omci` | Orange Côte d'Ivoire, tarifs Orange Money | relevé : envoi 0 F, retrait 1 % (100 F) |
| `mmci` | Moov Côte d'Ivoire, tarifs Moov Money | relevé : envoi 0 F, retrait 1 % (100 F) |
| `momoci` | MTN Côte d'Ivoire, tarifs MoMo | non relevé : la grille ne s'affiche qu'après un clic |
| `omsn` | Orange Sénégal, Orange Money (calculateur) | relevé sur Microfin Times du 29/11/2026, page d'Orange à confirmer |
| `omml` | Orange Mali, tarifs Orange Money | relevé sur Mali Actu du 11/11/2026 : envoi 0 F, retrait 1 % (100 F), promotion depuis le 02/11/2026 |
| `asfm` | ARCEP Bénin, observatoire des services financiers mobiles (PDF) | à exploiter |
| `fci` | Orange Côte d'Ivoire, offres Fibre | relevé : Starter 50 Mb/s à 15 000 F/mois (source unique) |
| `fmci` | Moov Côte d'Ivoire, offres Fibre | bloqué : la page affiche « à partir de 15 000 F » et une carte à 10 000 F |
| `fml` | Orange Mali, So'Box Fibre | prix absent du texte de la page (15 000 F dans ses métadonnées) |
| `ffml` | Orange Mali, FAQ Fibre optique | relevé : Fibre Access 30 Mb/s à 15 000 F/mois (le robot ne lit que le texte et les PDF de la page, pas les prix) |
| (aucun) | Moov Mali, Moov Money | non relevé : l'ancien site malitel.ml ne répond plus, la gratuité des retraits a pris fin le 30/09/2026 et le tarif actuel n'est publié nulle part |
| `omb` | Orange Burkina, grille Orange Money | bloqué : la grille (retrait 250 F pour 2 001-10 000) contredit la page « retrait 1 % » |
| `fbf` | Orange Burkina, offres Fibre | non relevé : prix affichés par script, absents du texte |
| `mmbj` | Moov Bénin, tarifs Moov Money | non relevé : retrait 225 F (5 001-10 000) vu en extrait, frais d'envoi non trouvés |
| `momobj` | MTN Bénin, MoMo | non relevé : la page des frais renvoie 404 |
| `ccbj` | Celtiis Bénin, tarifs Celtiis Cash | à exploiter (76 montants lus) |
| `fbj` | Celtiis Bénin, Celtiis Home | relevé : 50M à 14 900 F/mois |
| `mxtg` | Yas Togo, grille Mixx by Yas (PDF) | relevé : envoi 0 F, retrait 300 F |
| `fltg` | Moov Togo, retrait Flooz | non relevé : retrait 280 F, frais d'envoi non trouvés |
| `ftg` | Yas Togo, offres Fibre | relevé : Silver 50 Mb/s à 15 000 F/mois (source unique) |
| `amne` | Airtel Niger, tarifs Airtel Money | bloqué : retrait 2,5 % sur une page, 3 % sur une autre ; serveur en erreur 503 au test |
| `fsn` | Orange Sénégal, Internet et Fixe | relevé : Fibre Kheweul 50 Mb/s à 14 900 F/mois (marquée « En promo ») |
| `ttgw` | Telecel Guinée-Bissau, TeleTaku | non relevé : grille non lisible |

Depuis le 2 novembre 2026, la BCEAO rend gratuits les transferts entre opérateurs jusqu'à 8 000 FCFA par jour (au plus 0,8 % au-delà). Aucune page en ligne trouvée pour l'internet fixe au Niger et en Guinée-Bissau, ni pour la fibre Moov Mali : son prix (Fibre Fi Beti 30 Mb/s à 15 000 F/mois) vient d’Ne publication Facebook de Moov, surveillée depuis le 17/12/2026 par le robot fmfb (comme la baisse de la voix, robot mvvfb). Au Mali restent introuvables le SMS à l'unité de Moov (seulement des forfaits) et le tarif actuel de Moov Money. Telecel Mali ne propose ni mobile money ni internet fixe (indication de l'utilisateur, 17/12/2026).

## Points d'attention pour l'automatisation

- Plusieurs sources sont des PDF (ARTP, ARCEP Bénin) : leur contenu est lu depuis le 17/12/2026. Un PDF scanné (moins de 3 lignes chiffrées en texte) est lu par la reconnaissance de caractères de Windows, en français, sur ses 20 premières pages ; elle confond parfois 0 et O, à vérifier avant toute saisie. Les publications Facebook se lisent avec Agent Reach (`agent-reach read`, installé dans ~/.local/bin) : une publication à la fois, sans les commentaires ; le fil d’Ne page n’est pas lisible. Les prix publiés en image (grille internet Moov Mali) restent en relevé manuel.
- Certaines pages se chargent mal ou redirigent en boucle (orange.bf) : le robot doit signaler l'erreur, pas inventer.
- Chaque prix collecté par un robot passe par la file de validation avant d'entrer dans la base de référence.
