# Flux Hebdo Dépôt

Version **1.38.0** · Développé par **Galaad Poivey**

Application HTML 100 % frontend pour suivre chaque semaine l'activité du dépôt : flux entrants, sortants et préparation.
Aucun serveur : on ouvre le fichier de l'app dans Edge ou Chrome, et les données restent stockées dans le navigateur (IndexedDB).

Dans le zip livré, le fichier de l'app porte le nom de l'app et sa version, par exemple `Flux_Hebdo_v1.23.0.html` (dans ce dépôt, il s'appelle `index.html`). Gardez-le avec le dossier `lib/`. Le référentiel articles (Fichier Article, MLGT, magasins) est intégré au fichier. Changer de version ne fait rien perdre : les données sont liées au navigateur, pas au nom du fichier.

## Sources alimentées

| Onglet | Source | Mode |
|---|---|---|
| Préparation | Extraction SAP **VL06O** (`VL06O.XLSX`) | glisser-déposer : l'import remplace la photo précédente |
| Expéditions | **Base affrètement** (Access) + livraisons VL06O non affrétées | copier-coller des lignes (avec ou sans en-têtes) |
| Intercos | VL06O + affrètement (envois) et planning SST (retours) | automatique : priorité 9, ou mots-clés Plateforme 38 / Compans / McCormick |
| Rapatriements | Classeurs `AAAA_Sxx_<Entrepôt>.xlsx` (FM, Mutual, Tempo One…) | glisser-déposer, plusieurs fichiers à la fois |
| Réceptions SST | `Planning_Reception_SST_Monteux3.xlsb` (onglets « PlanningReception AAAA ») | glisser-déposer, ou saisie manuelle d'un RDV |
| Paramètres | Fichier Article, MLGT, magasins, cadences | `FichierArticle.XLSX`, `MLGT.XLSX` ou directement `Analyse_Activité_Préparation.xlsb` |

**Dossier SharePoint de la VL06O :** chemin prévu `MC CORMICK & COMPANY INC\WeDeliver - Documents\101_Sandbox GP\Flux_hebdo\VL06O`, réglable dans Paramètres (« Dossiers SharePoint des sources »). Il est rappelé dans l'onglet Sources ; en reliant le dossier, l'app vérifie qu'il s'appelle bien `VL06O`. Le navigateur ne peut pas ouvrir un chemin tout seul : il faut le sélectionner une fois par poste.

## Méthode de calcul de la préparation

Elle reprend la requête Power Query et les formules du classeur *Analyse_Activité_Préparation* :

- les postes VL06O à `Number of Packages = 0` sont exclus ;
- **UQ/PAL** vient du Fichier Article (filtré sur UQA = PAL, hors ROH et ZNVM). Les codes articles sont comparés sans leurs zéros de tête (`000000000000278710` = `278710`). Un poste sans fiche article n'est compté ni en SILO ni en picking, comme dans le fichier Excel ; l'app le signale ;
- **Pal SILO** = arrondi inférieur de (colis ÷ UQ/PAL), **Colis SILO** = Pal SILO × UQ/PAL, **Colis picking** = colis − Colis SILO ;
- **Circuit** selon la priorité de livraison : 1 Entrepôt, 2 GMS, 3 Export, 4 Allotie, 6 MDD, 9 Interco ;
- **Hr SILO** = Pal SILO ÷ 18 ; **Hr Pick** = colis picking ÷ cadence (Export 750, MDD 1300, autres circuits 400). Les cadences se modifient dans Paramètres ;
- **Nb Pick** = 1 si le poste a du picking ; l'emplacement picking vient de MLGT ;
- **Fait / à faire, poste par poste.** C'est le « Statut activité WM » du poste qui compte : C = fait, B = commencé (partiel), A = à faire. Le « Statut global prélèv » de la VL06O est celui de la **livraison entière** (identique sur tous ses postes) et peut être à C alors que des postes sont encore en B (exemple : livraison 472664431 du 19/10, statut global C, ses 10 postes en WM B, 34 colis picking restants) : il ne sert que si l'activité WM est vide. « Validat. prélèvement » = C ne suffit pas non plus. Une livraison est terminée quand tous ses postes sont faits.

Sur l'extraction VL06O fournie, les totaux ont été vérifiés contre un recalcul indépendant : 1 994 postes, 145 livraisons, 1 060 pal SILO, 58,89 h SILO, 64 419 colis picking et 140,51 h picking.

## Rapatriements

Chaque onglet placé après un séparateur `LUNDI>>`, `MARDI>>`, etc. est lu comme un camion. La date vient de la colonne « A LIVRER LE » ou « Date Détournement ». À défaut, elle est déduite du jour du séparateur et de la semaine indiquée dans le nom du fichier.
Les palettes sont prises dans la colonne « Pal » / « Nb Pal » ; sans cette colonne, chaque ligne compte pour une palette.
Sens des flux :
- **DT** (onglets `F…`, `M…`, `T…` vers le destinataire 2530) : rapatriement, **entrée** au dépôt ;
- **DESTO** (déstockage) et **NAV** (navette détournée) : **sortie** de chez nous vers l'entrepôt externe.

Un clic sur le sens d'un camion l'inverse en cas d'exception.

## Réceptions sous-traitants

Seuls les créneaux qui ont un RDV sous-traitant ou un nombre de palettes sont repris. Les onglets « Cumul » et « Ne pas toucher » sont ignorés.
Pas de pointage manuel : l'état de chaque RDV vient du fichier. « Arrivé » si l'heure d'arrivée est saisie dans le planning, « Créneau passé » une fois l'heure dépassée, sinon « Planifié ». Un camion qui ne vient pas est déplacé (jour, heure) dans le planning : l'actualisation du fichier suffit.
Les totaux sont calculés sur les lignes du planning, pas sur le tableau croisé « Cumul » : si celui-ci n'a pas été actualisé, les deux peuvent différer.

## Intercos : envois et retours

Certaines plateformes sont dans les deux flux : Plateforme 38, par exemple, reçoit nos produits, les retravaille et nous les renvoie.
- Les **envois** sont les livraisons VL06O ou affrètement de priorité 9, ou dont le réceptionnaire contient un mot-clé interco.
- Les **retours** sont les RDV du planning SST dont le sous-traitant contient ce même mot-clé. La comparaison ignore les espaces : « Plateforme38 » = « PLATEFORME 38 ».

Les deux flux sont suivis **séparément**, sans rapprochement : un camion envoyé un jour ne revient pas forcément la même semaine. L'onglet Intercos affiche pour chaque plateforme ce qui est envoyé et ce qui est reçu sur la semaine affichée, jour par jour.

## Indicateurs cliquables

Chaque indicateur (tuiles et chiffres du tableau « Semaine jour par jour ») ouvre un détail en surimpression : répartition par jour, par transporteur, par entrepôt ou par circuit, et la liste des livraisons, camions ou RDV concernés.
Un chiffre de la matrice ouvre le détail du jour ; le bouton « Toute la semaine » élargit à la semaine. Pour fermer : `Échap`, la croix, ou un clic à côté.

## Transporteurs

La correspondance code → nom de la base affrètement est intégrée (3 STEF PARIS ATHIS-MONS … 440 EXPORT DDE). Elle peut être surchargée dans Paramètres.

## Expéditions : base affrètement + VL06O

Le collage accepte l'export complet de la base affrètement, avec ou sans en-têtes :
`affret · Prep · Code Depot · Liv · Date enlevement · code transporteur · Nom transporteur · CodeClient · nom · ville · rue · rue 4 · cp · NbPalettes_Ent · NbCouches_Ent · NbColis_Detail · NbCartons_PK · poids taxable · Pds brut · blocs · Palettes · commentaires`.
L'ancien format (`Date Enl · Livraison · …`) reste accepté. Le nom du transporteur de l'export est retenu, et l'adresse s'affiche au survol de la ville.

Les livraisons de la VL06O **absentes** de la base affrètement sont ajoutées à la liste, sans doublon : une livraison affrétée n'est jamais reprise depuis la VL06O.
- Elles sont datées à leur date de chargement et marquées « VL06O · non affrété ».
- Leurs palettes et leurs blocs ne sont connus qu'une fois l'affrètement collé ; en attendant, l'app affiche leurs Pal SILO.

## Capacité de picking (équipes)

Les heures de picking du fichier Excel (colis ÷ cadence) sont des **heures de travail pour un préparateur**, pas une durée réelle.
L'app les compare à la capacité des équipes, qui se règle dans Paramètres. Par défaut :
- 2 préparateurs de 5h00 à 12h30 et 2 préparateurs de 12h30 à 20h00 ;
- soit 4 × 7,5 h = **30 h de picking par jour travaillé** (du lundi au vendredi).

Pour chaque jour de chargement, l'app affiche :
- le **taux de charge** = heures de picking ÷ capacité ;
- les **préparateurs nécessaires** = heures ÷ 7,5 h de poste ;
- la **durée avec l'équipe** = heures ÷ 4 préparateurs.

Le SILO (palettes complètes, 18 pal/h) est suivi à part.

## Livraisons expédiées et départs hors Monteux3

- Une livraison de la base affrètement **absente de la VL06O** est considérée comme **expédiée** : elle est marquée « Expédiée » et comptée dans « Prêtes ou expédiées ».
- Les livraisons au **code dépôt 540** ou pour **COLRUYT** partent directement de **Compans**, pas de Monteux3. Elles ne sont pas dans la VL06O, et c'est normal. Elles sont listées à part (« Départs directs Compans ») et exclues des totaux du dépôt.
- Le site, les codes dépôt et les clients concernés se règlent dans Paramètres.

## Purger les données

Le bouton **Purger** en haut de l'écran (également dans Paramètres) ouvre une fenêtre de purge. On y choisit :
- **ce qu'on supprime** : VL06O, base affrètement, rapatriements, réceptions SST, et éventuellement le référentiel importé et les paramètres ;
- **la période** : tout, ou seulement les données antérieures à la semaine affichée, pour garder l'historique récent et alléger le navigateur.

Une confirmation est demandée avant de supprimer. En mode « avant la semaine », la VL06O est décochée d'office : c'est une photo unique, qu'on ne supprime qu'en entier.
Pensez à exporter une sauvegarde avant de purger.

## Tableau de bord : poste de pilotage

Une seule lecture, de haut en bas :

1. **État des données** : une pastille par source (VL06O, LIKP, affrètement, navettes) avec son heure, et le bouton « Mettre à jour ». Vert si tout est récent ; les lignes VL06O sans fiche article (non comptées en SILO ni en picking) y sont signalées ; une source ancienne est signalée en orange (navettes : au-delà de 7 jours). Si la VL06O a plus de 4 h, le bandeau passe en rouge et **tous les verdicts deviennent « À confirmer »** (gris hachuré), avec le résultat calculé en petit : on ne décide pas sur un vieux vert. Un badge prévient aussi quand la semaine affichée n'est pas celle de la VL06O.
2. **Cartes jour** : aujourd'hui, le prochain jour de chargement et le suivant. Chaque carte donne **un seul verdict** :
   - « Passe · marge … » avec la fin estimée et la dernière échéance ;
   - « Ne passe pas · manque … » avec le nombre de livraisons en retard prévu ;
   - « Échéance … dépassée » quand l'heure est passée et qu'il reste des livraisons (au lieu d'un simple « ne passe pas ») ;
   - orange « Prépa passe · quai saturé » quand la préparation tient mais pas le quai d'expédition ;
   - « Export WTS seulement » quand il ne reste que de l'export (date souple).
   Puis l'avancement de la préparation du jour, et quatre lignes cliquables : Picking, Sortie SILO, Quai expédition, Réception. Sans donnée, c'est écrit en gris (« aucun camion prévu », « pas de simulation ») plutôt qu'un faux vert. En bas : « N livr. en retard › » ouvre un **panneau latéral** avec échéance, fin estimée et retard (clic sur une ligne = fiche de la livraison).
3. **Semaine** : une colonne par jour (statut, entrées et sorties face à la capacité du quai, % de préparation), cliquable ; jauges entrées / sorties de la semaine ; rendement appris.
4. **Plus de détail**, replié : Répartition (anneaux), Et si ?, Tous les indicateurs, Graphiques de la semaine, Semaine jour par jour.

**Règle de clic, partout pareille :** ce qui porte un › et réagit au survol est cliquable ; le reste ne l'est pas. Les grosses analyses s'ouvrent dans la fenêtre de détail, les petites listes dans le panneau de droite.

**Barre du haut sur une ligne :** titre, semaine, sauvegarde, recherche, et un menu ⋯ (écran atelier, thème, Purger).

## Bibliothèque technique

Onglet **Bibliothèque** (groupe Données) : le but est de prouver chaque chiffre sans lire le code.

- **Fiches** (Données, Préparation, Quais) : pour chaque calcul, ce qu'il fait, les fichiers et colonnes lus, la formule écrite comme dans Excel, les réglages actuels, un **exemple calculé sur vos données** (par exemple : 134 colis ÷ UQ/PAL 112 → 1 palette SILO, 22 colis picking) et l'onglet où le voir.
- **Vérifier une livraison** : saisir un numéro (ou cliquer « Voir le calcul pas à pas » dans la fiche d'une livraison) déroule tout le calcul : postes et statuts, jour de chargement (VL06O / affrètement), échéance et sa règle, place dans la file avec le cumul, heures d'équipe disponibles jusqu'à l'échéance (tableau par équipe), verdict et fin estimée.
- **Excel avec formules** : un classeur où les calculs sont refaits par des formules visibles dans les cellules. Feuille *Postes* : `ARRONDI.INF(colis/UQ_PAL)`, colis picking, cadence du circuit (lue dans la feuille *Paramètres*), heures, fait/pas fait, restes, avec à côté les valeurs de l'app pour comparer. Feuille *Synthèse* : restes par jour en `SOMME.SI.ENS`. Les heures de l'Excel sont théoriques (cadence des Paramètres) ; l'app y applique ensuite le rendement appris.

## Apprentissage (onglet Apprentissage)

Tout est calculé dans le navigateur, sans service externe ; l'historique est gardé dans l'app et dans la sauvegarde partagée (120 jours). Plus les imports de la VL06O sont réguliers (idéalement 3 à 4 par jour), plus l'app apprend vite.

- **Historique des imports** : à chaque import, l'app compare avec le précédent et note le travail fait pendant l'intervalle, **par circuit** (colis Entrepôt, Export, MDD, palettes SILO), et les heures d'équipe. Elle garde aussi une photo des livraisons à préparer (marge, place dans la file, circuit, créneau…) pour apprendre le risque de retard.
- **Relire les sauvegardes précédentes** : chaque sauvegarde JSON contient la VL06O de son moment. Le bouton rejoue toutes les sauvegardes (dossier de sauvegarde partagée ou fichiers choisis) dans l'ordre d'extraction, comme des imports successifs, et reconstruit d'un coup l'historique, le journal des décalages et le rendement appris, avec la règle actuelle du statut WM et les équipes des Paramètres. Les données actuelles ne changent pas ; les doublons (même extraction) sont ignorés.
- **Cadences réelles** : régression des moindres carrés `colis Entrepôt × h_E + colis Export × h_X + colis MDD × h_M ≈ heures préparateurs`, sur les intervalles où l'équipe avait du travail jusqu'au bout. Elle part des cadences des Paramètres (a priori équivalent à 4 h de travail) ; les mesures récentes comptent davantage (poids divisé par deux toutes les 3 semaines). Chaque cadence a une incertitude (±) et une certitude. **Appliquée = Paramètres + (apprise − Paramètres) × certitude**, dès 6 intervalles mesurés ; elle remplace alors le rendement global (pas de double correction). Même calcul pour le SILO. L'efficacité par équipe (matin, après-midi) est affichée, pas encore appliquée. On peut choisir « affiché seulement ».
- **Risque de retard** : régression logistique. Étiquette = encore des postes à faire au premier import après l'échéance. Facteurs : marges picking et SILO, charge ÷ capacité, place dans la file, postes restants, déjà commencée, reliquat, heure connue, créneau avant 8 h, circuit, décalages connus, délai avant l'échéance. Contrôle sur le passé (appris sur les 70 % les plus anciens, mesuré sur les 30 % récents, score de Brier, calibration). Le risque n'est affiché (fiche d'une livraison, liste des plus à risque) que si le modèle fait mieux que le taux moyen et que le verdict actuel. Il démarre à 40 observations dont 6 retards.

## Journal des décalages (onglet Décalages)

À chaque import de la VL06O, de la LIKP ou de l'affrètement, l'app compare avec la fois précédente : **date VL06O changée**, **heure LIKP changée** (même jour), **livraison chargée un autre jour que l'affrètement initial**. Liste datée (livraison, client, transporteur, avant → après, écart), statistiques par client et par transporteur, filtres 7/30/90 jours et par type, export Excel. Rien à saisir.

## Date d'une livraison

La date de référence d'une livraison est sa **date de chargement dans la VL06O**. Beaucoup de livraisons sont décalées après l'affrètement initial : dès qu'une livraison figure dans la VL06O, elle est comptée à cette date partout (sorties par jour, quai d'expédition, vue jour, matrice, intercos, alertes). La date de la base affrètement ne sert que pour les livraisons absentes de la VL06O (déjà parties). Une heure LIKP dont la date ne correspond plus à la VL06O est ignorée (échéance estimée).

## Export WTS : date souple

L'export WTS (McCormick France CPTRAS, circuit Export) n'a pas d'horaire de départ et sa date est souple. Dans le calcul, ses livraisons ont pour échéance la fin de leur jour : elles sont préparées **après les chargements à heure fixe** du jour, ne comptent ni dans la marge ni dans le taux réel, et ne sont **jamais en retard**. La carte du jour indique « N export WTS (souple) » et combien finiront après ce jour. Dans l'onglet Préparation, il forme son propre groupe « Export WTS » (sans échéance ni marge, badge « date souple ») et n'apparaît pas dans les livraisons sans créneau à compléter.

Les créneaux LIKP sont l'heure à laquelle la marchandise doit partir : l'échéance de préparation est calée sur le début du créneau, moins la marge réglée dans Paramètres.

## Grands détails : flux palettes et charge SILO / picking

Sur le tableau de bord, un clic sur les graphiques « Flux palettes par jour » et « Charge SILO / picking » ouvre un détail en quasi plein écran.

- **Flux palettes :**
  - graphique entrées | sorties par jour, avec l'origine de chaque palette (rapatriements, réceptions SST, expéditions affrétées, transferts vers les externes) ;
  - tableau détaillé ligne par ligne (entrepôt, sous-traitant, transporteur) avec le solde entrées − sorties ;
  - pour information : les livraisons VL06O non affrétées et les départs Compans ;
  - un journal des flux jour par jour.
- **Charge SILO / picking :**
  - heures de picking par circuit face à la capacité des préparateurs ;
  - palettes SILO faites / à faire ;
  - tableau par jour : reste à faire, taux de charge, préparateurs nécessaires, durée avec l'équipe ;
  - répartition par circuit, statut des livraisons, et livraisons non terminées triées par heures restantes.

Chaque chiffre ouvre son propre détail, et le bouton « ← Retour » ramène au grand détail.

## Versions

Le numéro de version (`APP_VERSION` dans `index.html`) augmente à chaque modification de l'app. L'historique complet est consultable en cliquant sur le numéro de version, en bas de l'écran ou dans Paramètres.

## Capacités (quai, SILO, picking)

- **Quai :** 2 250 palettes par semaine en entrée et 3 000 en sortie, réparties sur les jours travaillés (450 et 600 palettes par jour).
  - Entrées = rapatriements + réceptions SST.
  - Sorties = expéditions affrétées + transferts vers les externes.
  - L'app affiche le taux par jour et par semaine, sur le graphique « Flux palettes » (lignes pointillées) et dans le tableau de bord.
- **SILO et picking : taux de charge calculés séparément.**
  - SILO : heures SILO ÷ capacité des équipes SILO. Par défaut, 1 cariste de 5h00 à 12h30 et 1 de 12h30 à 20h00, soit 15 h/jour ou 270 palettes à 18 pal/h.
  - Picking : heures de picking ÷ capacité des préparateurs (30 h/jour).
- Toutes ces capacités se règlent dans Paramètres.

## Réel : la journée passe-t-elle ?

À chaque import de la VL06O, l'app fait un point « réel ». L'heure de référence est celle de l'**extraction du fichier** (sa date d'enregistrement).

**Le calcul :**
- **Reste à faire :** les postes pas encore au statut C, convertis en heures SILO et picking avec les cadences. Le reste est cumulé dans l'ordre des chargements, en comptant aussi les chargements en retard.
- **Capacité restante :** les heures d'équipe encore disponibles entre l'heure d'extraction et l'échéance de préparation. Par défaut, l'échéance est la fin de la veille travaillée ; on peut la mettre au jour même dans Paramètres.
- **Verdict :** « passe » si le reste cumulé tient dans la capacité, sinon « ne passe pas » avec les heures manquantes. L'app donne aussi une heure de fin estimée, et calcule tout séparément pour le SILO et le picking.
- **Limite réelle :** sur les graphiques, un trait rouge pointillé par jour = heures déjà faites + capacité encore disponible. Si le haut de la barre dépasse le trait, la journée ne passe pas.
- **Rendement réel appris :** à chaque import de la VL06O, l'app compare avec l'import précédent (postes passés au statut C ou sortis de la VL06O, convertis en heures théoriques) et divise par les heures d'équipe écoulées.
  - Les intervalles de **plus de 14 h** entre deux imports sont ignorés (week-end, oubli d'actualisation) : trop de commandes ont pu être créées et expédiées entre les deux.
  - Les postes **apparus et terminés** entre deux imports sont comptés comme travail fait (la VL06O garde les livraisons préparées jusqu'à la sortie de stock).
  - Une mesure ne compte que si l'équipe **avait encore du travail à l'import suivant**. Sinon, elle a fini plus tôt (une commande finie à 11h vue à l'import de 14h) : l'heure d'import ne compte pas, l'app retient seulement « au moins ce rythme » et en déduit une heure de fin probable.
  - **Certitude** = volume observé × régularité des mesures × précision (écart moyen entre deux imports). Elle monte avec les actualisations, et d'autant plus vite qu'elles sont rapprochées. Une seule mesure donne environ 15–20 % ; 4 imports par jour pendant une semaine, environ 70–80 %.
  - Le rendement est appliqué à la projection **en proportion de la certitude** (et borné entre 70 % et 130 %) : à 20 % de certitude, la projection reste proche des cadences théoriques.
  - Panneau « Ce que l'app a appris » dans le détail Charge SILO / picking, et tuile sur le tableau de bord. L'ajustement peut être désactivé dans Paramètres.
- **Postes commencés (statut B) :** leurs palettes SILO restent comptées à faire, car la VL06O ne dit pas si elles sont déjà descendues. Elles sont signalées à part (« dont N pal sur postes commencés »). Le rendement SILO tend à être sous-estimé pour la même raison : un poste n'est compté fait qu'une fois entièrement au statut C, picking compris.

## Reliquat des jours précédents

Un poste pas terminé dont la date de chargement est passée reste à préparer : il est **reporté sur le jour de l'extraction** de la VL06O.
- Il compte dans la charge de ce jour partout : jauges, planning, détails Picking / Sortie SILO, simulateur, tableau de bord.
- Il a pour échéance celle du jour (par défaut avant 12h00, ou la fin du jour si elle est déjà passée) et il est trié par échéance comme les autres livraisons : il ne retarde pas un chargement plus urgent (Plateforme 38 à 6h, par exemple). À échéance égale, il passe en premier.
- Il apparaît dans le moniteur sur une ligne « Reliquat des jours précédents », en tête du jour, avec sa date d'origine.

## Filtrer le calcul par circuit ou par lieu

Toutes les livraisons sont préparées par la même équipe : par défaut, la projection suit **une seule file commune** (Entrepôt, Export, MDD, Interco), triée par échéance.

Dans l'onglet Préparation, un filtre **Circuit** ou **Lieu** limite aussi le calcul : file, fins estimées, verdicts et temps restants sont recalculés comme si l'équipe ne préparait que les livraisons filtrées. Un bandeau le rappelle, avec les heures restantes des autres circuits ignorées, et un bouton « Tenir compte de toute la file » pour revenir au calcul complet. Le tableau de bord reste toujours calculé sur toute la file.

## Temps restant par livraison

Dans le moniteur de l'onglet Préparation (à tous les niveaux), le volet latéral et le détail d'une livraison :
- **Temps restant** = travail encore à faire sur la livraison, en heures et minutes : heures théoriques des postes pas encore au statut C (palettes SILO ÷ cadence SILO, colis ÷ cadence du circuit), divisées par le rendement appliqué. Sous le total : palettes SILO et colis de picking restants, avec leur temps (ex. « 2 pal SILO (7 min) · 1 646 colis (2 h 12) »).
- **Marge** = échéance de préparation − fin estimée (orange sous 2 h, rouge = retard).
- Un poste au statut B compte encore en entier : la VL06O ne dit pas quelle part est déjà prélevée (voir « quantité prélevée » si elle est ajoutée à l'extraction).

## Créneaux de chargement (table LIKP)

Dans l'onglet Préparation, section « Heures de chargement (table LIKP) », on colle l'extraction LIKP ou on dépose le fichier Excel.
- **Collage sans en-têtes :** l'app repère le n° de livraison, puis la première date suivie d'une heure non nulle (`01.10.2026 · 06:00:00`).
- **Fichier avec en-têtes :** les colonnes `VBELN / Livraison`, `LDDAT / Date de chargement`, `LDUHR / Heure de chargement` sont reconnues ; à défaut, `KODAT / KOUHR`.
- Les imports successifs se complètent.

L'heure LIKP est le **début d'un créneau de chargement de 2 h** (8h → 8h–10h).

**Effet sur la projection « réel » :**
- chaque livraison a pour échéance le début de son créneau moins 30 minutes ;
- le reste à faire est ordonné par échéance, livraison par livraison ;
- l'app donne pour chacune sa fin de préparation estimée et son éventuel retard, dans le tableau « Livraisons en retard prévu ».

La durée du créneau, le calage (début ou fin du créneau) et la marge se règlent dans Paramètres. Sans heure LIKP, l'échéance est **estimée le jour même avant 12h00**. L'heure et la règle se règlent dans Paramètres : jour même avant une heure, veille au soir ou fin de journée.

## Onglet Préparation : le moniteur

Une seule liste dépliable **Jour → Créneau de chargement → Livraison → Postes**, avec **les mêmes colonnes à tous les niveaux** (additionnées en montant) : avancement, livraisons prêtes (postes faits pour une livraison), reste SILO en palettes, reste picking en colis, temps restant, échéance de préparation, fin estimée, marge et statut.

- **Bandeau de synthèse** (fixe en haut) : temps restant, fin estimée et retards pour aujourd'hui et le prochain jour de chargement (un clic amène au jour) ; périmètre du calcul (toute la file ou le filtre) ; heure de la VL06O et de la LIKP.
- **Filtres sur une ligne** : Jour, Circuit, Statut (✗ En retard, ● En cours, ○ À faire, ✓ Prête) et recherche. Les codes SAP (statut global de la livraison, statut WM du poste) sont dans « Filtres avancés ». Les filtres actifs s'affichent en étiquettes avec une croix.
- **Déplier jusqu'à** : Jours, Créneaux (par défaut), Livraisons ou Postes ; chaque ligne se déplie aussi avec ▸.
- **Masquer ce qui est prêt** (coché par défaut) et **Problèmes en tête** (retards et marges courtes remontés). Les jours terminés se replient ; les jours passés terminés disparaissent.
- **Frise** : bouton sur chaque jour pour afficher la frise horaire (équipes, quai d'expédition, créneaux).
- **Volet latéral** : un clic sur une livraison ouvre à droite ses statuts, son temps restant et son reste en palettes et colis, son créneau, son échéance, sa fin estimée et sa marge, le transporteur, le quai et la liste des postes avec leur statut ; « Fiche complète » ouvre le détail habituel.
- **Colonnes** : menu pour choisir les colonnes affichées (Circuit et Transporteur en plus), mémorisé sur le poste.
- **Alerte « sans créneau »** : les livraisons à préparer sans créneau de chargement sont signalées, avec un bouton pour saisir les heures.
- **Statuts** : ✗ En retard (échéance dépassée à la fin estimée), ! Juste (marge sous 2 h), ● En cours, ○ À faire, ✓ Prête (tous les postes terminés).
- La **Synthèse** (analyse par circuit et par jour) reste accessible par le sélecteur « Moniteur / Synthèse ».

## Créneaux fixes par client

Certains clients ont un créneau de chargement fixe. Il **prime sur la LIKP** :
- **Plateforme 38 : 6h–8h.** Prête au début du créneau, soit 5h30 avec la marge de 30 min.
- **Compans : 6h–15h.** Chargement possible sur toute la fenêtre, donc prête pour la fin, soit 14h30.

Les autres livraisons prennent leur créneau dans la LIKP. Liste modifiable dans Paramètres, section « Réel » : client (mot-clé), début, fin et « prêt pour le début / la fin du créneau ».

## Équipes par défaut

- **Picking :** 2 préparateurs de 5h00 à 12h30 et 2 de 12h30 à 20h00, soit 30 h par jour.
- Le SILO est un **magasin automatique** : 1 cariste par poste, en entrée comme en sortie. Dans Paramètres, chaque poste se règle par une case « Poste ouvert (1 cariste) » ; une valeur supérieure à 1 d'une ancienne sauvegarde compte pour 1.
- **Cariste entrée SILO** (rangement des réceptions) : 1 de 5h00 à 12h30 et 1 de 12h30 à 20h00.
- **Cariste sortie SILO** (palettes complètes des commandes) : 1 cariste de 5h00 à 12h30, 1 de 12h30 à 20h00 et **1 de nuit de 20h00 à 3h30**, soit 22,5 h par jour. La nuit est prise en compte dans le calcul « réel ».

## Interface

- **Pilotage visuel (tableau de bord et vue jour) :**
  - **jauges en demi-cercle**, de 0 à 120 % : vert sous 85 %, orange de 85 à 100 %, rouge au-delà. Sur le tableau de bord : entrées et sorties de la semaine. Dans la vue jour : picking, sortie SILO, quais d'expédition et de réception, entrées et sorties, calculés pour ce jour-là ;
  - **anneaux** : avancement des livraisons (terminées / en cours / à faire), heures de picking par circuit, palettes sorties par transporteur (4 premiers + autres) ;
  - un clic sur une jauge ou un anneau ouvre le détail correspondant.
- **Détails dédiés « Picking » et « Sortie SILO »** (clic sur leur jauge, dans le tableau de bord ou la vue jour, ou sur les tuiles « Taux de charge ») : un jour à la fois, avec des boutons pour changer de jour.
  - Chiffres clés : reste à faire, verdict et marge, fin estimée, taux réel, cadence apprise avec sa certitude.
  - **Courbe du reste à faire heure par heure** : elle descend quand l'équipe travaille et reste à plat hors des postes ; chaque point rouge est une échéance sous laquelle le reste doit passer.
  - Tableau par créneau de chargement, puis la liste des livraisons dans l'ordre de préparation. Côté SILO, c'est la **file du cariste**, avec l'heure de sortie prévue et les palettes des postes commencés signalées.
  - Côté picking : reste par circuit et **nombre de préparateurs par poste suffisant** pour tenir toutes les échéances.
- **Détails dédiés « Entrées » et « Sorties »** (clic sur leur jauge ou leur tuile) : boutons Semaine / jour, chiffres clés face à la capacité du quai, graphique par jour avec la ligne de capacité (ou heure par heure pour un jour : arrivées saisies dans le planning, RDV ou réparties ; départs selon le créneau de chargement), anneau par origine ou par transporteur, tableau jour par jour, puis les listes détaillées (camions, RDV, navettes, livraisons affrétées et non affrétées).
- Les quais d'expédition et de réception gardent leur détail dédié (occupation heure par heure, saturation, calcul par livraison ou par camion).
- **Anneaux cliquables** : chaque transporteur ouvre son détail, un circuit ouvre le détail Picking, un statut ouvre la liste des livraisons.
- **Simulateur « Et si ? »** : curseurs pour les préparateurs (matin, après-midi), la cadence de picking entrepôt, et la cadence SILO (magasin automatique : 1 cariste par poste en entrée et en sortie, seule la cadence change). Le verdict, la marge et l'heure de fin se recalculent tout de suite, avec l'écart par rapport aux réglages. Dans la vue jour, le résultat est détaillé par créneau de chargement. Les paramètres ne sont jamais modifiés ; « Revenir aux réglages » annule la simulation.
- **Verre plus lisible :** cartes plus transparentes, mais textes plus grands et plus foncés ; le détail des tuiles est affiché en entier.

- **Style sable (industriel chaud)**, au choix dans Paramètres › À propos (« Style : verre / sable / sobre », mémorisé par poste) : fond crème, cartes ivoire, menu de gauche bleu pétrole, une seule couleur d'action (bleu pétrole). Vert, orange, rouge et gris sont réservés aux états ; les flux ont des teintes douces (entrées bleu acier, sorties violet, picking sarcelle, SILO ardoise). Chiffres alignés, police Segoe UI Variable. Seul un retard réel « respire » en rouge. Avec le thème sombre, l'app repasse sur le verre sombre.
- **Mode sombre** (bouton thème) : verre fumé, textes clairs.
- **Style sobre (industriel)**, au choix dans Paramètres › À propos (« Style : sobre / verre », mémorisé par poste) : fond uni, cartes opaques sans flou, textes à 15 px et gris plus foncés, détail des tuiles affiché en entier, badges avec symbole (✓ normal, ! tendu, ✗ dépassé). La barre du haut tient sur une ligne : titre, semaine, pastille d'état des données (survol = détail des sources, clic = onglet Sources), « Mettre à jour », sauvegarde, recherche, écran atelier, thème. « Purger » reste dans Paramètres.

- **Couleurs sobres :** palette atténuée d'environ 20 %, fond et effet verre plus calmes. Les couleurs de séries sont vérifiées pour la lisibilité, y compris pour les daltoniens, en thème clair comme sombre.
- **État des sources** sous le titre : VL06O, LIKP, affrètement, rapatriements, SST.
  - Pastille verte = mise à jour depuis moins de 12 h, orange = plus ancienne, grise = absente.
  - Un clic ouvre l'onglet correspondant.
- **Pastilles dans le menu :** livraisons en retard prévu pour Préparation.
- **Points d'attention** affichés juste après les indicateurs, seulement s'il y en a.
- **Tableaux zébrés** pour faciliter la lecture.

## Écran d'ouverture

À l'ouverture, une scène 3D animée (en CSS, sans bibliothèque) montre l'entrepôt Monteux3 : camions qui reculent à quai puis repartent, camions sur la route, chariot élévateur qui sort des palettes, palettes préparées qui apparaissent au quai. Sous la scène, les vraies étapes du démarrage s'affichent :

1. **Données locales** : lecture de la base du navigateur.
2. **Calcul des flux de la semaine.**
3. **Sauvegarde partagée** : l'écran propose seulement de **charger la sauvegarde** : « Charger la dernière sauvegarde » (si le navigateur demande de reconfirmer l'accès), ou « Charger la sauvegarde / Garder les données de ce poste » quand une sauvegarde plus récente existe. Les dossiers SharePoint (sources) ne sont pas traités ici : ils sont relus dans l'app une fois connecté. Si un accès est à confirmer, un message renvoie vers Sources › « Tout actualiser ».

**Connexion (temporaire, le temps des tests) :** l'écran ne se ferme pas tout seul. On entre dans l'app en se connectant avec l'identifiant `admin` et le mot de passe de test (communiqué à part). Le nom de l'utilisateur connecté s'affiche en bas du menu, avec un lien « déconnexion ». Il s'agit d'un simple contrôle dans le navigateur, **pas d'une vraie sécurité** : les données restent lisibles par qui ouvre le fichier. Un panneau dans la scène et un badge à côté du nom de l'app indiquent « Coming soon · en développement » : c'est l'app elle-même qui est en cours de développement.

Paramètres → À propos → « Animer l'écran d'ouverture » : décoché, la scène reste figée, mais la connexion reste demandée. L'animation est aussi réduite si le système demande de limiter les animations.

## Pilotage au quotidien

- **Cartes jour et colonnes de la semaine** (voir « Tableau de bord : poste de pilotage ») : la couleur combine préparation, quai d'expédition et quai de réception ; orange au-delà de 85 % de la capacité. Une livraison n'est pas un camion : la VL06O et la LIKP ne disent pas lesquelles partent ensemble. Un clic ouvre la journée.
- **Overlay « Journée »** : état des trois contraintes, entrées et sorties du jour, détail de la préparation, et bouton **Imprimer / PDF** (seul le contenu de la journée est imprimé).
- **Écran atelier** (icône écran, menu ⋯) : plein écran sombre, lisible de loin.
  - En haut : l'équipe en cours, son horaire et le temps restant, et l'horloge.
  - Quatre chiffres : colis picking à faire sur le total du jour, palettes SILO à sortir sur le total du jour (avec temps de travail et fin estimée), blocs occupés sur le quai d'expédition et heure du pic, camions encore attendus en réception. Le soir, quand le jour est fini, ils passent au prochain jour de chargement.
  - Créneaux de chargement : le créneau en cours (fin dans…, livraisons prêtes, colis et palettes restants, clients), le prochain (dans…), et la frise de tous les créneaux du jour. Le soir, on voit déjà ceux du lendemain.
  - **Départs** : les prochains chargements d'aujourd'hui et du jour suivant, une ligne par client et par créneau, avec transporteur, reste (colis, palettes), barre de préparation et état. Ce qui est prêt et déjà parti disparaît ; l'export WTS tient sur une ligne.
  - **Arrivées** : camions attendus (RDV SST, rapatriements, navettes), avec heure, origine, palettes et état.
  - En bas : alertes en une ligne (VL06O trop ancienne, retards prévus, quai saturé, livraisons sans heure), semaine, heure de la VL06O. Rafraîchi chaque minute ; les dossiers SharePoint et la sauvegarde partagée sont relus toutes les 10 minutes. Échap pour quitter.
- **Recherche globale (Ctrl+K)** ou bouton « Rechercher » : n° de livraison, client, transporteur, entrepôt, sous-traitant, navette ou onglet. Entrée ouvre le résultat ; une livraison ouvre sa fiche (chargement, préparation, transporteur, fin estimée, quai, postes).
- **Menu en 3 groupes** : Pilotage, Flux, Données.
- **Planning de préparation replié** : seuls aujourd'hui et le prochain jour travaillé sont dépliés ; ▸ pour déplier les autres.
- **Alertes avec bouton d'action** : « Voir », « Voir la liste », « Compléter les heures » (saisie directe des heures de chargement manquantes), etc.
- **Comparaison avec la semaine précédente** sur les palettes entrantes, les palettes expédiées et les blocs (↑ / ↓ en %, valeur de S-1 au survol).
- **Densité d'affichage** dans Paramètres → À propos : standard, compact (bureau) ou aéré (tablette). Elle est mémorisée sur le poste.

## Onglet Sources

Toutes les mises à jour se font au même endroit : l'onglet **Sources**, juste sous le tableau de bord. Une carte par source, chacune avec son état (date, volume) :

| Source | Mise à jour | Dossier SharePoint possible |
|---|---|---|
| VL06O | dépôt du fichier | oui (VL06O le plus récent) |
| LIKP | collage ou fichier Excel | oui (LIKP le plus récent) |
| Base affrètement | collage depuis Access | – |
| Navettes usines (VL06I) | collage | – |
| Rapatriements | dépôt des fichiers | oui, **un dossier par entrepôt** : FM, Mutual, Tempo One |
| Planning réception SST | dépôt du fichier | oui (planning le plus récent) |

Les dossiers reliés sont relus automatiquement à chaque ouverture (étape « Fichiers SharePoint » de l'écran d'ouverture), et à la demande avec « Tout actualiser depuis SharePoint ». Les autres onglets n'affichent plus qu'une barre d'état avec un bouton « Mettre à jour › ». Les pastilles en haut de page mènent aussi à Sources. Le référentiel articles et la sauvegarde partagée restent dans Paramètres.

## Navettes usines (VL06I)

- On colle la VL06I dans Sources. Comme la VL06O, chaque collage **remplace** le précédent : une navette absente du nouveau collage a été déchargée.
- Seuls les sites usines **2560** (Carpentras) et **2510** (usine épices) sont retenus. La liste est réglable dans Paramètres → Quai de réception.
- **Palettes = nombre de colis.** Si le nombre de colis est vide, la navette n'est pas encore chargée : elle compte **0 palette** et s'affiche « pas encore chargée ». Rien n'est estimé.
- **Date dépassée :** une navette encore présente compte le jour de la VL06I. Par exemple, une navette du 29/09 dans une VL06I du 01/10 compte le 01/10.
- Pas d'horaire : les chauffeurs de parc les ramènent au fil de la journée. Pour le quai de réception, elles sont réparties de 05:00 à 20:00 (réglable).
- Les navettes s'ajoutent aux **entrées** : tableau de bord, overlay flux palettes, matrice jour par jour, quai de réception. L'onglet **Navettes usines** liste simplement les navettes en cours (date, usine, livraison, palettes).

## Affichage épuré

Dans tous les onglets, les longues explications sont repliées derrière une petite icône **ⓘ** à côté du titre (survol = bulle, clic = déplier). Dans les tuiles, seule la première information reste affichée, le détail est derrière ⓘ ; les verdicts « passe / ne passe pas » de la section Réel aussi. Au tableau de bord, la tuile **Quai expédition** est dans le groupe Sorties (le quai réception dans Entrées), et les **points d'attention** sont en bas de page. Les points d'attention tiennent sur une ligne (clic pour voir la liste). Dans l'overlay flux palettes, le solde et les retours interco ont été retirés, et les navettes usines ajoutées.

## Quai de réception

Simulation, jour par jour, de la réception de la semaine affichée :

1. **Arrivée des camions :** heure d'arrivée saisie dans le planning SST, sinon heure du RDV du planning SST, sinon (rapatriements sans heure) répartie régulièrement sur une plage réglable (06:00–14:00 par défaut).
2. **Portes :** chaque camion prend la première porte libre (3 portes par défaut) et décharge pendant 45 min (réglable). Si toutes les portes sont prises, il attend : l'attente est calculée.
3. **Sol :** à la fin du déchargement, les palettes sont posées au sol (1 bloc par palette par défaut). Capacité du sol : 150 blocs par défaut.
4. **Rangement :** dans l'ordre d'arrivée, à 25 palettes/h par **cariste entrée SILO** présent. Ses horaires se règlent dans Paramètres, section « Cariste entrée SILO » (par défaut, 1 cariste 05:00–12:30 et 1 cariste 12:30–20:00).

Verdict rouge pour un jour si le sol dépasse sa capacité ou si un camion attend 30 min ou plus. Une tuile « Quai réception (blocs) » est ajoutée au tableau de bord, dans le groupe Entrées. Son overlay contient :
- la courbe des palettes au sol ;
- le tableau par jour : pic, attente maximale, heure de fin de rangement ;
- le calcul camion par camion : porte, déchargement, attente, heure de rangement.

**Les valeurs par défaut sont à ajuster** dans Paramètres → « Quai de réception » et « Équipes de rangement ».

## Dossiers sources SharePoint

Onglet Sources → « Relier un dossier SharePoint ». On choisit une fois, pour chaque source, le dossier SharePoint synchronisé par OneDrive où les fichiers sont déposés. Ensuite :
- **À chaque ouverture**, l'app relit automatiquement les fichiers nouveaux ou modifiés depuis le dernier import (étape « Fichiers SharePoint » de l'écran d'ouverture).
- **Rapatriements :** un dossier par entrepôt (FM, Mutual, Tempo One) ; fichiers `AAAA_Sxx_<Entrepôt>.xlsx` des semaines proches (± 3 semaines), sous-dossiers compris.
- **VL06O et LIKP :** le fichier le plus récent du dossier.
- **Planning SST :** le fichier « Planning…Réception… » le plus récent.
- Les boutons **Actualiser** (par dossier) et **Tout actualiser depuis SharePoint** de l'onglet Sources relisent sans fermer l'app.
- Si le navigateur demande de reconfirmer l'accès, une seule question à l'ouverture couvre tous les dossiers : sauvegarde et sources.

**Fermeture de l'onglet :** le navigateur demande **toujours** confirmation (« Quitter le site ? ») avant de fermer ou recharger l'onglet, pour éviter une fermeture par erreur. S'il reste des modifications non enregistrées, l'enregistrement dans le dossier partagé démarre pendant cette confirmation. Le texte de la fenêtre est imposé par le navigateur, l'app ne peut pas le personnaliser. Le lien « déconnexion » ne déclenche pas cette confirmation.

## Sauvegarde partagée automatique

Dossier prévu : `MC CORMICK & COMPANY INC\WeDeliver - Documents\101_Sandbox GP\Flux_hebdo\Sauvegarde`. C'est le dossier SharePoint synchronisé en local par OneDrive.

- **Mise en place, une fois par poste :** ouvrez le fichier de l'app dans **Edge ou Chrome**, puis Paramètres → « Choisir le dossier Sauvegarde… » (ou cliquez sur le bouton nuage en haut). Sélectionnez le dossier `Sauvegarde` et indiquez votre nom. Un navigateur ne peut pas ouvrir un chemin tout seul : l'accès au dossier est donné une fois, puis mémorisé.
- **À chaque ouverture :** l'app lit le dossier et charge la sauvegarde **la plus récente** si elle est plus récente que les données du navigateur. Si le navigateur redemande l'autorisation, un clic sur « Sauvegarde : reconnecter » suffit ; Chrome/Edge proposent aussi « Autoriser à chaque visite ».
- **Après chaque modification** (import, collage, réglage), l'app enregistre une copie horodatée au bout de 4 secondes, puis de nouveau quand on ferme ou quitte l'onglet. S'il reste des modifications non enregistrées à la fermeture, le navigateur demande confirmation, le temps d'écrire le fichier.
- **Plusieurs utilisateurs :** chaque copie a son propre nom, `Flux_Hebdo_AAAA-MM-JJ_HHhMMmSS_<nom>.json`, donc OneDrive ne crée pas de conflit. La sauvegarde la plus récente l'emporte : à l'ouverture et au retour sur l'onglet, l'app charge celle d'un collègue si elle est plus récente que la vôtre. Les modifications ne sont pas fusionnées : deux personnes qui modifient en même temps, c'est la dernière enregistrée qui compte.
- Les **30 dernières copies** sont conservées ; les plus anciennes sont supprimées automatiquement.
- Boutons dans Paramètres : Enregistrer maintenant, Recharger la plus récente, Changer de dossier, Déconnecter. Les 5 dernières copies sont listées.
- Non disponible dans Firefox ni dans l'aperçu en ligne (la page intégrée n'a pas accès aux dossiers). L'export / restauration manuel reste disponible partout.

## Saturation du quai d'expédition

Le quai se compte en **blocs** : 1 bloc = 1 place au sol. Les livraisons préparées occupent le quai jusqu'à leur départ, dans leur créneau de chargement ; si le quai est plein, on ne peut plus préparer. L'app simule l'occupation du quai heure par heure, à partir de la dernière VL06O :

1. **Au départ :** les blocs des livraisons déjà préparées et pas encore parties. Une livraison terminée compte en entier, une livraison en cours au prorata des heures faites.
2. **Arrivées :** chaque livraison pose ses blocs restants à sa **fin de préparation estimée** (projection « réel »).
3. **Départs :** elle libère ses blocs au **début, au milieu ou à la fin de son créneau de chargement** (milieu par défaut). Si la préparation finit après le créneau, la livraison part dès qu'elle est prête (signalée « après créneau »).
4. **Blocs d'une livraison :**
   - colonne `blocs` de la base affrètement ;
   - à défaut, palettes (affrètement, ou Pal SILO + ⌈colis picking ÷ 80⌉) × **ratio blocs/palettes observé** dans la base affrètement (0,65 par défaut s'il y a moins de 5 livraisons affrétées).

**Où le voir :**
- **Réglages :** la capacité (**450 blocs** par défaut), le ratio blocs/palettes par défaut, les colis par palette de picking et le moment de départ de la livraison dans son créneau se règlent dans Paramètres, section « Quai d'expédition ».
- **Overlay « Quai d'expédition » :** s'ouvre depuis la tuile « Quai expédition (blocs) » du tableau de bord, ou depuis l'encart du détail SILO / picking. Il regroupe les chiffres clés (blocs au quai à l'extraction, pic prévu, plages saturées, ratio), la courbe d'occupation heure par heure sur tous les jours projetés (week-ends masqués, survol pour le détail de chaque heure), le verdict par jour et le calcul par livraison.
- **Planning :** chaque jour a un verdict « Quai exp. », fluide ou saturé avec les plages horaires. La frise montre la courbe d'occupation, la ligne de capacité et les plages saturées en rouge.
- **Tableau de bord :** une tuile « Quai expédition (blocs) » donne l'occupation actuelle et la prochaine saturation ; un clic ouvre l'overlay du quai.
- **Calcul livraison par livraison** (dans l'overlay du quai) : blocs, origine du nombre, déjà au quai, à poser, heure de pose, heure de départ. Le grand détail Charge SILO / picking n'affiche plus qu'un encart résumé qui renvoie vers cet overlay.
