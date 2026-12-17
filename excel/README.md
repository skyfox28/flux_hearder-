# Flux Hebdo · classeur Excel + Power Query (V1)

`Flux_Hebdo_PowerQuery.xlsm` (avec macros et boutons) est l'équivalent Excel de l'app ; `Flux_Hebdo_PowerQuery.xlsx` est la même chose sans macros. Le classeur est, limité pour l'instant à :

- **VL06O** : avancement de la préparation (calcul SILO / picking identique à l'app) ;
- **LIKP** : créneaux de chargement ;
- **base affrètement** : transporteur, palettes et blocs prévus, détail par livraison.

Rapatriements, réceptions SST, navettes et verdict « réel » ne sont pas dans cette version.

## Démarrage

1. Ouvrir `Flux_Hebdo_PowerQuery.xlsm` et cliquer sur « Activer le contenu ». Si Excel bloque les macros d'un fichier téléchargé : clic droit sur le fichier > Propriétés > « Débloquer ».
2. Feuille **Paramètres** : les dossiers SharePoint synchronisés sont déjà renseignés.
   - `MC CORMICK & COMPANY INC\WeDeliver - Documents\101_Sandbox GP\Flux_hebdo\VL06O` : la dernière extraction est lue (date de modification) ;
   - `…\Flux_hebdo\LIKP` : toutes les extractions sont lues, la plus récente l'emporte.
   Ces chemins sont ajoutés à la « Racine des dossiers synchronisés » (`C:\Users\votre_nom\`), calculée automatiquement. Si un dossier est introuvable, collez son chemin complet depuis la barre d'adresse de l'Explorateur.
3. **Données > Obtenir des données > Options de requête > Classeur actif > Confidentialité** : cocher « Ignorer les niveaux de confidentialité ».
4. Bouton **« Tout actualiser »** du Tableau de bord. Il actualise les requêtes dans l'ordre (Préparation → Livraisons → Planning → Sources), car *Livraisons* et *Planning* relisent les tableaux déjà chargés plutôt que de tout recalculer : c'est ce qui rend l'actualisation rapide. Avec **Données > Actualiser tout**, l'ordre n'est pas garanti : lancez-le deux fois. Le bloc *État des sources* de la feuille Paramètres affiche le fichier lu, sa date, ou l'erreur.

**Base affrètement** : copier-coller depuis Access dans la feuille *Collage affrètement*. Le mode opératoire est en haut de la feuille :
1. effacer l'ancien collage ;
2. coller en A12 avec les en-têtes (ou bouton « Coller depuis Access et actualiser » du fichier .xlsm) (les colonnes sont alors reconnues par leur nom, dans n'importe quel ordre).

## Feuilles

| Feuille | Contenu |
|---|---|
| Tableau de bord | Semaine jour par jour : avancement, SILO et picking face à la capacité, créneaux, blocs prévus face au quai, graphiques |
| Planning du jour | Créneaux d'une journée : reste à faire, avancement, blocs, n° de livraisons |
| Planning détaillé | Une ligne par livraison avec frise, filtres (n° livraison, client, circuit, heure, statut) et tableau heure par heure |
| Livraisons | Détail par livraison (requête Power Query) |
| Planning | Tous les créneaux (requête Power Query) |
| Préparation | Tous les postes VL06O calculés (requête Power Query) |
| Paramètres | Dossiers des extractions, état des sources, cadences, créneaux, quai |
| Équipes | Équipes picking et SILO, jours travaillés |
| Collage affrètement | Copier-coller de la base affrètement (le LIKP est lu dans le dossier SharePoint) |
| Listes | Mots-clés interco, départs directs, créneaux fixes, transporteurs, magasins |
| Réf Articles, Réf MLGT | Référentiels intégrés (ceux de l'app) |

## Requêtes

Le code M est dans `powerquery/*.pq` (un fichier par requête) et intégré au classeur. Les requêtes s'enchaînent ainsi :

- fonctions `fx…` ;
- `Articles`, `MLGT`, `LIKP`, `Affretement` (connexion seule) ;
- `Preparation`, puis `Livraisons`, puis `Planning`, chacune chargée dans le tableau du même nom ;
- `Sources` (état des sources, chargé dans la feuille Paramètres).

Pour régénérer le classeur après une modification d'un `.pq` :

```bash
python3 excel/build_excel.py
```

## Macros (fichier .xlsm)

| Bouton | Macro | Action |
|---|---|---|
| Tout actualiser (Tableau de bord, Planning du jour, Planning détaillé) | `ToutActualiser` | Relit les extractions VL06O et LIKP des dossiers SharePoint et le collage affrètement, attend la fin des requêtes, affiche le fichier lu pour chaque source et la durée de chaque requête |
| Coller depuis Access et actualiser (Collage affrètement) | `CollerAffretement` | Efface l'ancien collage, colle le presse-papiers en haut de la zone, puis lance `ToutActualiser` |
| Effacer le collage (Collage affrètement) | `EffacerCollageAffretement` | Vide la zone de collage et remet les en-têtes de l'export complet |

Le code est dans `vba/FluxHebdo.bas`. Pour l'importer à la main dans un autre classeur : Alt+F11, Fichier > Importer un fichier.

Le projet `vba/vbaProject.bin` est régénéré par `vba/build_vba.sh` (SDK .NET 8, EPPlus 4.5.3.3 sous licence LGPL) après une modification du `.bas`.

## Tableau de bord et planning du jour

- **Tableau de bord** : semaine (liste des lundis en F1), jour suivi (liste en O1 : aujourd'hui par défaut = jour + retards ; autre jour = ce jour seulement, case orangée) et circuit (liste en J1 : Tous, Entrepot, GMS, Export, Allotie, MDD, Interco). Boutons à cocher **Entrepot**, **MDD**, **Export**, **Interco** (plusieurs possibles : les chiffres additionnent les circuits cochés ; sans case cochée, la liste Circuit s'applique). Le filtre s'applique au tableau de bord et au détail semaine ; les capacités restent celles de toute l'équipe. Sous les tuiles, une ligne picking (colis) et une ligne SILO (palettes) restant à faire par circuit, aujourd'hui + retard (sans filtre). En haut, 5 tuiles (vert < 85 % de la capacité, orange 85–100 %, rouge > 100 %) ; à gauche le bloc Aujourd'hui et les points d'attention ; au centre la semaine jour par jour ; à droite les graphiques picking et SILO.
- **Activité picking / SILO** : lue directement dans les lignes VL06O (onglet Préparation), par date de chargement VL06O, comme l'app. Suivi poste par poste : un poste (picking et palettes SILO) est fait quand « Validat. prélèvement » = C et « Statut activité WM » = C (C/C) ; B, C/B et C/A = en cours. Un « Statut global prélèv » = C (livraison terminée) rend tout le poste fait. Le reste à faire (lignes non faites) est mis en avant ; les totaux du jour sont en retrait. Les livraisons et les créneaux restent comptés au jour de chargement LIKP.
- **Détail semaine** : toute la matrice jour par jour (volumes, affrètement, créneaux LIKP, détail par circuit), pour la semaine et le circuit choisis sur le tableau de bord.
- **Prévision de fin picking / SILO** (feuille Équipes, en bas) : départ à l'heure de l'extraction VL06O du jour (sinon maintenant), heures restantes du jour choisi sur le tableau de bord (+ retards si c'est aujourd'hui), pour les circuits filtrés, réparties sur toutes les équipes présentes en même temps (personnes × heures), pauses déduites. Chaque équipe a un début, une fin, une pause facultative (début / fin) et un nombre de personnes ; picking par défaut : Matin 5h–12h30, Après-midi 12h30–20h, Journée 7h–15h16 avec pause 12h–12h40.
- **Planning du jour** : jour au choix (liste en C3), résumé de la journée, une ligne par créneau avec une frise de 5h à 22h (1 colonne = 30 min) : barre du créneau colorée par statut (vert = tout est prêt, orange = à préparer, rouge = en retard), case bleu marine = échéance de préparation, colonne orange pâle = maintenant.
- **Circuits** : d'après la priorité de livraison VL06O : 1 = Entrepot, 2 = GMS, 3 = Export, 4 = Allotie, 6 = MDD, 9 = Interco.
- **Clients sans picking** (feuille Listes, vide par défaut : les interco peuvent avoir du picking) : tout part en SILO, palettes arrondies au-dessus (palette incomplète comprise), aucun colis picking.
- **Planning détaillé** : une ligne par livraison du jour (250 au plus), triée par créneau. Filtres : jour (repris du Planning du jour par défaut), circuit, n° de livraison et client (recherche sur une partie du texte, ex. « 2021 » ou « auch »), heure (livraisons dont le créneau couvre cette heure), statut (À préparer, En retard, Prêtes). Bandeau « heure par heure » aligné sur la frise : livraisons, prêtes, en retard, colis picking, palettes SILO et heures à faire par heure de début de créneau. Bouton « Effacer les filtres ».
