# Flux Hebdo · classeur Excel + Power Query (V1)

`Flux_Hebdo_PowerQuery.xlsx` est l'équivalent Excel de l'app, limité pour l'instant à :

- **VL06O** : avancement de la préparation (calcul SILO / picking identique à l'app) ;
- **LIKP** : créneaux de chargement ;
- **base affrètement** : transporteur, palettes et blocs prévus, détail par livraison.

Rapatriements, réceptions SST, navettes et verdict « réel » ne sont pas dans cette version.

## Démarrage

1. Ouvrir le classeur et activer le contenu si Excel le demande.
2. Feuille **Paramètres** : les dossiers SharePoint synchronisés sont déjà renseignés.
   - `MC CORMICK & COMPANY INC\WeDeliver - Documents\101_Sandbox GP\Flux_hebdo\VL06O` : la dernière extraction est lue (date de modification) ;
   - `…\Flux_hebdo\LIKP` : toutes les extractions sont lues, la plus récente l'emporte.
   Ces chemins sont ajoutés à la « Racine des dossiers synchronisés » (`C:\Users\votre_nom\`), calculée automatiquement. Si un dossier est introuvable, collez son chemin complet depuis la barre d'adresse de l'Explorateur.
3. **Données > Obtenir des données > Options de requête > Classeur actif > Confidentialité** : cocher « Ignorer les niveaux de confidentialité ».
4. **Données > Actualiser tout**. Le bloc *État des sources* de la feuille Paramètres affiche le fichier lu, sa date, ou l'erreur.

**Base affrètement** : copier-coller depuis Access dans la feuille *Collage affrètement*. Le mode opératoire est en haut de la feuille :
1. effacer l'ancien collage ;
2. coller en A8 avec les en-têtes (les colonnes sont alors reconnues par leur nom, dans n'importe quel ordre).

## Feuilles

| Feuille | Contenu |
|---|---|
| Tableau de bord | Semaine jour par jour : avancement, SILO et picking face à la capacité, créneaux, blocs prévus face au quai, graphiques |
| Planning du jour | Créneaux d'une journée : reste à faire, avancement, blocs, n° de livraisons |
| Livraisons | Détail par livraison (requête Power Query) |
| Planning | Tous les créneaux (requête Power Query) |
| Préparation | Tous les postes VL06O calculés (requête Power Query) |
| Paramètres | Dossiers des extractions, état des sources, cadences, créneaux, quai |
| Équipes | Équipes picking et SILO, jours travaillés |
| Collage affrètement, Collage LIKP | Copier-coller de la base affrètement ; heures de chargement saisies à la main |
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
