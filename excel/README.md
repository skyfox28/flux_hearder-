# Flux Hebdo · classeur Excel + Power Query (V1)

`Flux_Hebdo_PowerQuery.xlsx` est l'équivalent Excel de l'app, limité pour l'instant à :

- **VL06O** : avancement de la préparation (calcul SILO / picking identique à l'app) ;
- **LIKP** : créneaux de chargement ;
- **base affrètement** : transporteur, palettes et blocs prévus, détail par livraison.

Rapatriements, réceptions SST, navettes et verdict « réel » ne sont pas dans cette version.

## Démarrage

1. Ouvrir le classeur et activer le contenu si Excel le demande.
2. Feuille **Paramètres** : chemin de l'extraction VL06O (et, si vous les avez : fichier LIKP, Fichier Article, MLGT, base Access).
3. **Données > Obtenir des données > Options de requête > Classeur actif > Confidentialité** : cocher « Ignorer les niveaux de confidentialité ».
4. **Données > Actualiser tout**.

L'affrètement se colle dans la feuille *Collage affrètement*, à moins de renseigner la base Access dans Paramètres. La LIKP se colle dans *Collage LIKP*, ou se lit depuis un fichier.

## Feuilles

| Feuille | Contenu |
|---|---|
| Tableau de bord | Semaine jour par jour : avancement, SILO et picking face à la capacité, créneaux, blocs prévus face au quai, graphiques |
| Planning du jour | Créneaux d'une journée : reste à faire, avancement, blocs, n° de livraisons |
| Livraisons | Détail par livraison (requête Power Query) |
| Planning | Tous les créneaux (requête Power Query) |
| Préparation | Tous les postes VL06O calculés (requête Power Query) |
| Paramètres, Listes | Chemins, cadences, équipes, jours travaillés, quai, mots-clés, créneaux fixes, transporteurs |
| Réf Articles, Réf MLGT | Référentiels intégrés (ceux de l'app) |

## Requêtes

Le code M est dans `powerquery/*.pq` (un fichier par requête) et intégré au classeur. Les requêtes s'enchaînent ainsi :

- fonctions `fx…` ;
- `Articles`, `MLGT`, `LIKP`, `Affretement` (connexion seule) ;
- `Preparation`, puis `Livraisons`, puis `Planning`, chacune chargée dans le tableau du même nom.

Pour régénérer le classeur après une modification d'un `.pq` :

```bash
python3 excel/build_excel.py
```
