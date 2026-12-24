# online-retail-excel-analysis
Analyse de ventes e-commerce avec Excel : nettoyage des données, KPI, analyse par pays et produits, tendances et segmentation clients RFM.

# 🛒 Projet Online Retail — Analyse des ventes d'un e-commerce avec Excel

> Analyse de bout en bout d'une base de transactions e-commerce : compréhension des données, nettoyage, indicateurs clés, analyses par pays et produits, tendances et segmentation clients RFM.

## 📑 Sommaire

1. [Contexte et objectifs](#1-contexte-et-objectifs)
2. [Description de la base de données](#2-description-de-la-base-de-données)
3. [Structure du dépôt](#3-structure-du-dépôt)
4. [Méthodologie](#4-méthodologie)
5. [Étape 1 — Qualité des données et nettoyage](#5-étape-1--qualité-des-données-et-nettoyage)
6. [Cas pratiques Excel](#6-cas-pratiques-excel)
7. [Résultats clés](#7-résultats-clés)
8. [Recommandations business](#8-recommandations-business)
9. [Limites et pistes d'amélioration](#9-limites-et-pistes-damélioration)
10. [Compétences démontrées](#10-compétences-démontrées)
11. [Auteur](#11-auteur)

---

## 1. Contexte et objectifs

**Online Retail** est une base de transactions réelles d'un détaillant en ligne britannique spécialisé dans les cadeaux et articles de décoration. Ses clients sont en grande partie des **grossistes**. Les données couvrent la période du **1er décembre 2010 au 9 décembre 2011**.

### Questions business

| # | Question | Cas pratique |
|---|----------|--------------|
| 1 | Les données sont-elles fiables et exploitables ? | Cas 1 |
| 2 | Quel est le niveau d'activité (CA, factures, panier moyen, retours) ? | Cas 2 |
| 3 | Quels pays génèrent le plus de chiffre d'affaires ? | Cas 3 |
| 4 | Quels sont les produits les plus vendus ? | Cas 4 |
| 5 | Comment évolue l'activité dans le temps (jour, heure) ? | Cas 5 |
| 6 | Comment segmenter les clients pour mieux les cibler ? | Cas 6 |

---

## 2. Description de la base de données

- **Fichier** : `Online_Retail.xlsx` (feuille `Online Retail`)
- **Volume** : 541 909 lignes × 8 colonnes
- **Grain** : une ligne = un produit dans une facture

| Colonne | Type | Description |
|---------|------|-------------|
| `InvoiceNo` | Texte | Numéro de facture (6 chiffres). Le préfixe **C** indique une **annulation** |
| `StockCode` | Texte | Code produit |
| `Description` | Texte | Nom du produit |
| `Quantity` | Entier | Quantité vendue (négative pour les retours) |
| `InvoiceDate` | Date/heure | Date et heure de la facture |
| `UnitPrice` | Décimal | Prix unitaire en livres sterling (£) |
| `CustomerID` | Entier | Identifiant client (5 chiffres) |
| `Country` | Texte | Pays du client (38 pays) |

---

## 3. Structure du dépôt

```
online-retail-excel/
├── README.md
├── data/
│   └── Online_Retail.xlsx                 # base complète d'origine
└── excel/
    └── Online_Retail_Cas_Pratiques.xlsx   # classeur des cas pratiques (décembre 2010)



## 4. Méthodologie

```
Compréhension  →  Audit qualité  →  Nettoyage  →  Indicateurs  →  Analyses  →  Segmentation  →  Recommandations
```

Toutes les valeurs du classeur sont calculées par **formules** (aucun résultat saisi en dur) : si vous modifiez les données ou un paramètre, tout se met à jour.

---

## 5. Étape 1 — Qualité des données et nettoyage

Comment j'ai nettoyé

Textes : suppression des espaces inutiles (SUPPRESPACE, EPURAGE), codes produits en majuscules et noms de pays harmonisés (EIRE devient Ireland, etc.).
Clients manquants : je les ai notés « Inconnu » au lieu de les supprimer, car ce sont de vraies ventes (131 387 lignes dans Ventes).
Doublons : suppression des lignes identiques sur les 8 colonnes, après nettoyage des textes.
Séparation : j'ai sorti de la base les annulations (factures en « C »), les frais (port, commissions, bons cadeaux…) et les lignes anormales (quantité ou prix nul ou négatif, ajustements comptables).
Nouvelles colonnes : Total (quantité × prix), Année, Mois et Annulée ensuite. Elles contiennent des valeurs fixes, pas des formules, pour ne pas alourdir le fichier.

 Pour  analyse : 2 726 ventes ont été annulées par la suite, dont des commandes énormes (74 215 et 80 995 unités). Pour le chiffre d'affaires, filtrez Annulée ensuite = Non : environ 9,86 millions, contre 10,25 millions sans ce filtre. Ce repérage exige le même client, produit, quantité et prix, donc les annulations partielles ou sans client connu restent dans le total.

| Problème | Volume | Traitement |
|----------|--------|------------|
| `CustomerID` manquant | 135 080 lignes (≈ 25 %) | Conservé pour le CA, exclu de l'analyse clients |
| `Description` manquante | 1 454 lignes | Ignoré (souvent des ajustements de stock) |
| Quantités négatives | 10 624 lignes | Exclues du CA brut, analysées à part (retours) |
| Factures annulées (préfixe `C`) | 9 288 lignes | Isolées pour calculer le taux de retour |
| Prix unitaire ≤ 0 | 2 517 lignes | Exclus (ajustements, erreurs) |
| Lignes entièrement dupliquées | 5 268 lignes | À contrôler avant toute analyse approfondie |
| Codes « frais » (`POST`, `D`, `DOT`, `M`, `AMAZONFEE`, `BANK CHARGES`…) | — | Exclus des analyses produits |

### Règle de nettoyage appliquée dans Excel

La colonne `Retenu` (Data!J) vaut **1** si :

```excel
=SI(ET(D2>0; F2>0; GAUCHE(A2;1)<>"C"; NB.SI(Frais; B2)=0); 1; 0)
```

Soit : quantité > 0, prix > 0, facture non annulée, code non « frais ».
Sur décembre 2010, **97,3 % des lignes sont retenues**.

### Colonnes calculées ajoutées

| Colonne | Formule | Utilité |
|---------|---------|---------|
| `CA` | `=D2*F2` | Chiffre d'affaires de la ligne |
| `Retenu` | voir ci-dessus | Filtre de nettoyage |
| `Jour` | `=ENT(E2)` | Date sans l'heure |
| `Nouvelle_facture` | `=SI(ET(A2<>A1; GAUCHE(A2;1)<>"C"); 1; 0)` | Compter les factures distinctes (données triées par `InvoiceNo`) |
| `Heure` | `=HEURE(E2)` | Analyse horaire |

---

## 6. Cas pratiques Excel

### Cas 1 — Audit de la qualité des données

**Objectif** : mesurer les anomalies avant d'analyser.

| Contrôle | Formule |
|----------|---------|
| Lignes totales | `=NBVAL(Data!A2:A42482)` |
| Clients manquants | `=NB.VIDE(Data!G2:G42482)` |
| Quantités négatives | `=NB.SI(Data!D2:D42482; "<0")` |
| Annulations | `=NB.SI(Data!A2:A42482; "C*")` |

**Résultat** : 36,8 % des lignes n'ont pas de `CustomerID`, 1,7 % sont des annulations, 2,7 % sont écartées au nettoyage.

---

### Cas 2 — Indicateurs clés (KPI)

| KPI | Formule | Décembre 2010 |
|-----|---------|---------------|
| Chiffre d'affaires net retenu | `=SOMME.SI.ENS(CA; Retenu; 1)` | **778 008 £** |
| Quantité vendue | `=SOMME.SI.ENS(Quantity; Retenu; 1)` | 358 751 |
| Nombre de factures | `=SOMME(Nouvelle_facture)` | 1 699 |
| Clients identifiés | `=NB.SI(Montant; ">0")` | 884 |
| Panier moyen | `=CA / Factures` | **457,92 £** |
| Taux de retour | `=-Annulations / CA` | **9,6 %** |

---

### Cas 3 — Chiffre d'affaires par pays (Pareto)

**Formules** : `SOMME.SI.ENS` par pays, part du CA, cumul.

```excel
=SOMME.SI.ENS(CA; Pays; A5; Retenu; 1)
=B5 / $B$28                      ' part du CA
=SOMME($E$5:E5)                  ' % cumulé
```

**Résultat** : le Royaume-Uni représente **90,9 %** du CA. Viennent ensuite l'Allemagne, l'Irlande (EIRE), les Pays-Bas et la France. Les Pays-Bas ont peu de factures (3) mais un panier moyen très élevé (≈ 2 918 £).

---

### Cas 4 — Top 15 des produits

**Formules** : `INDEX`/`EQUIV` pour retrouver la description, `SOMME.SI.ENS` pour quantité et CA.

```excel
=INDEX(Data!C:C; EQUIV(A5; Data!B:B; 0))
=SOMME.SI.ENS(CA; StockCode; A5; Retenu; 1)
```

**Résultat** : le produit n° 1 est le **REGENCY CAKESTAND 3 TIER** (≈ 27 870 £, 3,6 % du CA). Les produits de saison (décorations de Noël) figurent en bonne place.

---

### Cas 5 — Tendance quotidienne et saisonnalité horaire

- **CA quotidien** avec `SOMME.SI.ENS` sur la colonne `Jour`
- **Moyenne mobile 3 jours** pour lisser la courbe : `=MOYENNE(B5:B7)`
- **CA par heure** avec la colonne `Heure`

**Lecture** : le CA présente de fortes variations d'un jour à l'autre (clients grossistes, grosses commandes) ; la moyenne mobile aide à voir la tendance. Aucune vente le samedi.

---

### Cas 6 — Segmentation clients RFM

**Principe** : noter chaque client de 1 à 4 sur trois critères.

| Critère | Mesure | Formule |
|---------|--------|---------|
| **R**écence | Jours depuis le dernier achat | `=Date_réf - ENT(MAXIFS(Date; Client; A11; Retenu; 1))` |
| **F**réquence | Nombre de factures | `=SOMME.SI.ENS(Nouvelle_facture; Client; A11)` |
| **M**ontant | Total dépensé (£) | `=SOMME.SI.ENS(CA; Client; A11; Retenu; 1)` |

Les **scores** sont déduits des quartiles :

```excel
=SI(B11<=$B$5;4; SI(B11<=$C$5;3; SI(B11<=$D$5;2;1)))    
=SI(D11>$D$7;4; SI(D11>$C$7;3; SI(D11>$B$7;2;1)))        
```

**Segments** selon le score total (R + F + M) :

| Score total | Segment |
|-------------|---------|
| ≥ 10 | Champions |
| 8–9 | Clients fidèles |
| 6–7 | Clients à potentiel |
| ≤ 5 | À réactiver |

**Résultat** (884 clients, décembre 2010) :

| Segment | Clients | % du CA identifié |
|---------|---------|-------------------|
| Champions | 159 | 52,1 % |
| Clients fidèles | 152 | 19,2 % |
| Clients à potentiel | 249 | 16,8 % |
| À réactiver | 324 | 11,9 % |

> Les pourcentages portent sur le CA des clients identifiés (les achats sans `CustomerID` sont hors RFM).

---

### 🔁 Bonus — Reproduire les analyses avec un Tableau croisé dynamique (TCD)

1. Sélectionner `Data` → **Insertion → Tableau croisé dynamique**
2. Placer `Country` en **Lignes**, `CA` en **Valeurs** (somme)
3. Placer `Retenu` en **Filtres** et choisir **1**
4. Trier par CA décroissant, puis **Insertion → Graphique**
5. Ajouter un **segment** (*Slicer*) sur `Jour` ou `Heure` pour rendre le tableau interactif

---

## 7. Résultats clés

**Sur l'échantillon de décembre 2010 :**

- 💷 **778 008 £** de CA net, **1 699 factures**, **884 clients identifiés**
- 🧺 Panier moyen de **458 £** : une clientèle professionnelle
- 🇬🇧 **91 %** du CA vient du Royaume-Uni
- ↩️ **9,6 %** du CA annulé (retours/annulations) : un taux élevé à surveiller
- ⭐ **159 clients « Champions »** génèrent plus de la moitié du CA identifié

**Sur la base complète (541 909 lignes) :**

- Période : 01/12/2010 → 09/12/2011, 38 pays
- ≈ 530 000 lignes de ventes valides, ≈ 19 960 factures, ≈ 4 338 clients identifiés
- Royaume-Uni : ≈ 85 % du CA ; l'Allemagne, la France et l'Irlande suivent

---

## 8. Recommandations business

1. **Fidéliser les Champions** : programme de remises sur volume, accès anticipé aux nouveautés.
2. **Réactiver** les clients du segment « À réactiver » avec une offre ciblée avant la fin de la saison.
3. **Réduire les retours** (9,6 % du CA) : analyser les produits les plus annulés, améliorer fiches produits et emballages.
4. **Développer l'export** : le Royaume-Uni concentre l'essentiel du CA ; les paniers élevés aux Pays-Bas ou en Allemagne montrent un potentiel auprès des grossistes étrangers.
5. **Anticiper la saisonnalité** : renforcer le stock des produits de Noël dès l'automne.
6. **Améliorer la collecte** de `CustomerID` : plus d'un tiers des lignes ne sont pas rattachées à un client.

---

## 9. Limites et pistes d'amélioration

| Limite | Piste |
|--------|-------|
| Échantillon limité à décembre 2010 | Étendre aux 13 mois avec Power Query ou Python |
| Listes de pays/produits/clients fixes (clés) | Utiliser un TCD ou Power Query pour des listes dynamiques |
| RFM sur un seul mois (fréquence faible) | Calculer la RFM sur l'année complète |
| Doublons non traités dans le classeur | Les supprimer via **Données → Supprimer les doublons** |
| Pas de prévision | Ajouter une prévision (`PREVISION.ETS`) sur les ventes mensuelles |
| Analyse de panier non faite | Étudier les produits souvent achetés ensemble |


## 10. Compétences démontrées

- 🧹 Audit et **nettoyage de données**
- 🧮 Formules : `SOMME.SI.ENS`, `NB.SI.ENS`, `INDEX/EQUIV`, `MAXIFS`, `QUARTILE`, `SI` imbriqués, `SOMMEPROD`
- 📊 Création de **graphiques** (barres, courbes) et de **tableaux croisés dynamiques**
- 🎯 **Segmentation RFM** et analyse de Pareto
- 📝 Traduction des chiffres en **recommandations business**

---

## 11. Auteur

**Abdoul-razak** — Data Analyst / Junior Data Scientist, Niamey (Niger)
📧 *[abramasou@gmail.com]* · 🔗 *[]* · 

---

*Source des données : jeu de données public « Online Retail » (UCI Machine Learning Repository), transactions d'un détaillant en ligne britannique.*
