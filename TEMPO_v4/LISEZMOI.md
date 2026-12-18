# TEMPO v4 : VBA réécrit

Un seul module, `mTEMPO.bas`, remplace tout le code de TEMPOv3 (ThisWorkbook, Feuil2, Feuil8, Feuil10).
Mêmes boutons, mêmes noms de macros, mêmes feuilles et colonnes. Le Guide d'utilisation reste valable.

## Installation

**Option 1 : fichier prêt (`TEMPOv4.xlsm`)**

1. Ouvrir `TEMPOv4.xlsm`, activer les macros.
2. `Alt+F11` > Débogage > Compiler VBAProject : doit passer sans erreur. Enregistrer.

Déjà fait dans ce fichier : nouveau code dans le module `mTEMPO`, ancien code retiré, 9 boutons rebranchés,
recalcul complet forcé désactivé, 1 392 MFC mortes de Ops annulées supprimées, ligne fantôme 1 046 759 supprimée.
Données, formules et mises en page : inchangées.

**Option 2 : sur ton propre TEMPOv3 (si tu l'as modifié depuis)**

1. Copie de sauvegarde.
2. `Alt+F11` > Fichier > Importer un fichier > `mTEMPO.bas`.
3. `Alt+F8` > `Installer_TEMPO_v4` : rebranche les boutons et vide l'ancien code si Excel l'autorise
   (sinon : vider à la main ThisWorkbook, Feuil2, Feuil8, Feuil10).
4. `Alt+F8` > `Optimiser_Classeur`, puis Enregistrer.
5. Débogage > Compiler VBAProject.

## Ce qui change

### Vitesse

| Macro | v3 | v4 |
|---|---|---|
| Analyser_Evolution_BOST | ~6 accès cellule par ligne d'historique (54 000 lignes), écriture cellule par cellule | 7 lectures de colonnes, 2 écritures |
| Extraire_Evolutions | 7 écritures par évolution + 1 couleur par ligne | 1 écriture + 4 règles de couleur |
| Actualiser_Base_Central | 3 passes sur BOST, clés historiques écrites une par une | 1 passe, 1 écriture par feuille |
| ExtraireOperations (code 2) | relit et réécrit toute la BASE CENTRALE (82 000 x 26) | ne réécrit qu'à partir de la 1re ligne SOURCE |
| CheckMatch (code 3) | réécrit A:Z | réécrit H:I |
| Calcul_Complet_Rapide | réécrit A:N, Dashboard cellule par cellule | réécrit J:N, Dashboard en 1 bloc |
| Actualiser_Tout | 4 messages, 3 bascules calcul auto/manuel | 1 message de synthèse, 1 seul recalcul |

### Le classeur lui-même (`Optimiser_Classeur`)

- **Recalcul complet forcé désactivé.** En v3, chaque saisie recalculait tout le classeur (`forceFullCalc`). C'est la cause principale de la lenteur au quotidien.
- **Ops annulées : ~1 400 mises en forme conditionnelles mortes supprimées.** Elles colorent les lignes où Q, R ou S valent "ok". Aucune cellule ne contient "ok", et 632 règles pointent vers `#REF!`. La macro vérifie l'absence de "ok" avant de supprimer.
- **Lignes fantômes supprimées.** Ops annulées allait jusqu'à la ligne 1 046 759 pour une seule cellule formatée.

### Bugs corrigés

- **Niveau d'industrialisation faux pour 26 POPI sur 1 060.** La v3 comparait les 20 premiers caractères : `LEP_16_720002_INT0507` recevait le niveau de `INT0500` (Orange au lieu de Rouge). La v4 cherche d'abord la correspondance exacte ; les 20 caractères ne servent plus que de secours.
- **Code 2 supprimait les lignes BASE CENTRALE sans statut en colonne Z.** Elles sont maintenant conservées.
- **Message Niveau Indus** : affichait « 64 » à la fin (constante `vbInformation` collée au texte).
- **Erreur en cours d'enchaînement** : l'état Excel (calcul manuel, écran figé) pouvait rester bloqué. Il est maintenant toujours restauré, et le message dit quelle étape a échoué et ce qui a déjà été fait.

### Nouveau

- `Pipeline_Complet` : codes 1-2-3, puis taux, niveau indus et surclassements, en un clic. À affecter à un bouton si utile.

### Retiré

- `Actualiser_Maturite_POPI` (ThisWorkbook) : aucun bouton, et elle écrivait dans F et H du Dashboard, colonnes qui sont aujourd'hui les surclassements. La lancer aurait écrasé les surclassements.

## Comportement conservé à l'identique

- Clés BOST (A|J|N|X) et clés Ops (A|E|G = F|J|M) : mêmes normalisations, donc l'historique HISTORIQUE_BOST existant reste compatible.
- Règles de calcul des taux (J à N), plafonnements, moyenne des taux > 0.
- Règles RETEX (≥ 2 opérations, ≥ 20 utilisations, ≤ 25 % d'annulation) et formule « Support requis ».
- Import BOST par collage valeurs + formats : les codes comme `0010` restent du texte.

## Points à vérifier au premier lancement

Ni le code ni le fichier n'ont pu être ouverts dans Excel ici. Le fichier a été validé par LibreOffice et oletools (lecture des 17 modules, source identique octet par octet), le code par relecture et contrôle statique.

1. Compiler (étape 5 ci-dessus).
2. Sur une copie : `Calcul_Complet_Rapide` puis comparer BASE CENTRALE J:N et DASHBOARD E avec la v3. Les résultats doivent être identiques.
3. `Actualiser_Niveau_Indus_DashBoard` : seule la colonne G doit changer, sur une vingtaine de POPI (correction du bug).
4. Import > Analyser > Extraire > Archiver sur une extraction BOST connue.

## Pistes suivantes (non faites)

- DASHBOARD B : `XLOOKUP` vers un classeur externe sur colonnes entières, et C/D : `COUNTIF` sur colonnes entières, x 1 060 lignes. À remplacer par des valeurs calculées par macro si le Dashboard reste lent.
- Ops annulées AJ : `VLOOKUP` vers un classeur externe à chaque ligne.
- Calcul itératif activé dans les options : à désactiver s'il n'y a pas de référence circulaire voulue.
