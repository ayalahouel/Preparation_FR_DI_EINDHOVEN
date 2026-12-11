# Préparation FR DI Account Reconciliation

Outil web qui prépare chaque mois les comptes de provisions **283xx** (Finance & Control) :
pivots Master × GL, tableaux **Account Reconciliation**, mise à jour des **GL** et contrôle des **credit notes**.

L'outil prépare et contrôle ; il ne paye rien et ne modifie aucun système. C'est un seul fichier HTML qui
tourne dans le navigateur, sans installation ni serveur : aucun fichier n'est envoyé sur internet.

![Écran des fichiers du mois](fichiers.png)

---

## Sommaire

- [Fonctionnalités](#fonctionnalités)
- [Utilisation](#utilisation)
- [Déroulé mensuel](#déroulé-mensuel)
- [Calcul du tableau Account Reconciliation](#calcul-du-tableau-account-reconciliation)
- [Mise à jour des GL](#mise-à-jour-des-gl)
- [Contrôles automatiques](#contrôles-automatiques)
- [Partie 2 : contrôle d'une credit note](#partie-2--contrôle-dune-credit-note)
- [Structure du dépôt](#structure-du-dépôt)
- [Développement](#développement)
- [Documentation](#documentation)

---

## Fonctionnalités

| | |
| --- | --- |
| **Pivots** | Croise le Master du mois avec chaque GL : nombre de châssis et montant par ligne et par année |
| **Nouveaux châssis** | Propose une ligne pour chaque châssis du mois (client final, dealer, débiteur, montant) |
| **Account Reconciliation** | Calcule les colonnes C à O de chaque compte, prêtes à coller dans le fichier du mois |
| **Mise à jour des GL** | Produit le GL du mois suivant sans abîmer le fichier (formules, commentaires, mises en forme gardés) |
| **Contrôles** | Plus de 25 contrôles : périodes, totaux, soldes, doublons, châssis à choisir, suivi BNS OTHER |
| **Credit notes** | Vérifie qu'une demande de paiement correspond aux provisions, sans double paiement |
| **Export** | Classeur Excel de préparation (pivots, tableaux, contrôles) |

---

## Utilisation

1. Ouvrir `Preparation_FR_DI_Account_Reconciliation.html` dans **Chrome** ou **Edge** (double-clic).
2. Glisser chaque fichier du mois dans son emplacement.
3. Cliquer sur **Lancer la préparation**.

| Fichier | Statut | Sert à |
| --- | --- | --- |
| RVX5A (ZIP ou .P0010) | obligatoire | Totaux IMPORTS, mouvements par compte |
| VD5A (Excel ou .TXT brut) | obligatoire | Nouveaux châssis, paiements du mois |
| EXP100 | obligatoire | Camions facturés dans le mois |
| Dossier des GL 283xx | obligatoire | Ligne de chaque châssis |
| Fichier vierge du mois | facultatif | Totaux E/F/G/H et Master |
| Account Reconciliation M-1 | facultatif, conseillé | Contrats (colonne J), montants fixes, commentaires |
| Suivi BNS OTHER (.xlsm) | facultatif | Concession et statut de paiement (28306) |

> Pour le mois M, il faut les GL remplis jusqu'à fin M-1.

---

## Déroulé mensuel

On corrige d'abord le pivot, puis on met à jour le GL, et on valide en dernier.

**1. Vérifier le pivot de chaque compte.** Le total du pivot doit égaler le Master et le H du fichier vierge (contrôle 7).

![Pivot du compte 28305](pivot.png)

**2. Ranger les nouveaux châssis du mois.** L'outil propose une ligne pour chacun ; on la garde ou on la change, puis « Appliquer ».

![Nouveaux châssis à ranger](nouveaux_chassis.png)

**3. Valider le pivot.** Le tableau Account Reconciliation est calculé à ce moment-là, à partir du pivot final avec tous les choix faits.

![Calcul du tableau à la validation](calcul_ar.png)

**4. Recopier le tableau** avec les boutons Copier C, Copier E:G, Copier J:L et Copier commentaires.

**5. Lire les contrôles, exporter et télécharger les GL mis à jour.**

---

## Calcul du tableau Account Reconciliation

![Tableau Account Reconciliation du compte 28321](tableau_ar.png)

| Colonne | Contenu | Calcul |
| --- | --- | --- |
| C | Client / groupement | Nom de la ligne du GL, écrit comme dans le fichier M-1 |
| E, F, G | Avant 2025, 2025, 2026 | Somme des montants Master des châssis de la ligne |
| H | Total | E + F + G |
| J | Engagement | Contrat repris du fichier M-1 |
| **K** | **Nombre de châssis** | **Châssis réels de la ligne, toutes années** |
| L | Par châssis | Moyenne H / K, ou montant fixe du contrat |
| M | Montant | K × L, ou montant du forfait |
| O | Delta | H − M |

Exceptions pour K : groupements du 28305 (K = H ÷ L arrondi), lignes DUMMY (K = 1),
« Commitment on chassis invoiced » des 28330 et 28335 (châssis × taux de transformation).

Les règles propres à chaque compte (28305, 28306, 28308, 28313, 28321, 28324, 28334, 28338…) sont détaillées
dans la [documentation](Documentation_Preparation_FR_DI_Account_Reconciliation.pdf).

---

## Mise à jour des GL

L'outil modifie seulement l'onglet du mois : colonne du mois, nouveaux châssis en bas de la liste,
formules et récapitulatifs étendus. Le reste du fichier reste intact, ce qui évite le message Excel « fichier corrompu ».

![Mise à jour du GL 28305](maj_gl.png)

---

## Contrôles automatiques

Chaque contrôle est classé **KO** (à corriger), **WARNING** (à regarder) ou **INFO**, avec l'écart, l'explication
et l'endroit où regarder.

![Contrôles et alertes](controles.png)

<details>
<summary>Voir les onglets Statistiques et IMPORTS</summary>

![Statistiques](statistiques.png)

![IMPORTS](imports.png)

</details>

---

## Partie 2 : contrôle d'une credit note

Peut-on payer ce qui est demandé, par rapport à ce qui a été provisionné, sans payer deux fois le même support ?
L'outil compare la credit note avec l'export BEMoD, le suivi BNS OTHER, BNS CUST, le Master et le GL.

![Contrôle d'une credit note](paiements.png)

---

## Structure du dépôt

| Fichier | Rôle |
| --- | --- |
| `Preparation_FR_DI_Account_Reconciliation.html` | Outil complet en un seul fichier (à utiliser) |
| `index.html` | Structure de la page (version en fichiers séparés) |
| `styles.css` | Mise en forme |
| `config.js` | Données propres à l'entreprise (correspondances clients / lignes, règles, tarifs) : **exemple fictif** dans ce dépôt |
| `engine.js` | Partie 1 : fichiers, pivots, Account Reconciliation, GL, contrôles, export |
| `paiements.js` | Partie 2 : contrôle des credit notes |
| `ui.js` | Interface : emplacements de fichiers, onglets, boutons |
| `exceljs.min.js`, `jszip.min.js` | Bibliothèques (Excel, ZIP) |
| `build.js` | Reconstruit le fichier unique à partir des fichiers séparés |
| `Documentation_Preparation_FR_DI_Account_Reconciliation.pdf` | Documentation complète |
| `main.tex` | Source LaTeX de la documentation (Overleaf) |
| `*.png` | Captures d'écran |

---

## Développement

1. Modifier `engine.js`, `paiements.js`, `ui.js` ou `styles.css` (par exemple dans VS Code).
2. Tester en ouvrant `index.html` dans le navigateur (F5 après chaque modification).
3. Reconstruire le fichier unique avec Node.js :

```bash
node build.js
```

| À modifier | Où |
| --- | --- |
| Règles de rangement des châssis, correspondances, tarifs | `config.js` |
| Calcul des colonnes K, L, M, O | `applyCommitments`, `realK` dans `engine.js` |
| Contrôles | `runControls` dans `engine.js` |
| Écrans et boutons | `ui.js` |

> **Données :** ce dépôt ne contient aucune donnée réelle. Les noms (ALPHA, BETA, GROUPEMENT A…), les montants et les captures d'écran floutées sont fictifs ou masqués. Pour l'utiliser en entreprise, remplacer `config.js` par la configuration interne, qui ne doit pas être publiée.

**Technologies :** HTML, CSS et JavaScript, sans framework ni serveur.
Bibliothèques incluses : [ExcelJS](https://github.com/exceljs/exceljs) (MIT) et [JSZip](https://github.com/Stuk/jszip) (MIT ou GPLv3).

---

## Documentation

La documentation complète (fichiers, déroulé, règles par compte, contrôles, structure du code) est dans
[`Documentation_Preparation_FR_DI_Account_Reconciliation.pdf`](Documentation_Preparation_FR_DI_Account_Reconciliation.pdf).
Sa source LaTeX est `main.tex` (à ouvrir dans Overleaf avec les captures .png).

---

**Auteur :** Eya Lahouel – EFREI Paris, PACCAR 2026
