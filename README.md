# Gestion Des Alertes (GA) V2 — Avec Agent Contrôleur IA (AC)

**Barid Al-Maghrib — Direction Contrôle Générale — Division Contrôle Permanent**  
Porteur & Créateur du projet : **AIT BABA ISMAIL** — Contrôleur Permanent, Région Marrakech

## Présentation
**Gestion Des Alertes (GA) V2** reprend l'intégralité du socle opérationnel de **GA V1** (5 feuilles, 41 comptes nominatifs Firebase, 10 Directions Régionales, 140 centres, synchronisation Firestore et archivage haute capacité Année/Mois) et y intègre le module universel **Agent Contrôleur IA (AC)** ainsi que le **Centre de Rapports & Présentations à la demande** (Word `.doc`, PDF et PowerPoint modifiable `.pptx` avec comparatifs `N vs N-1` et validation humaine obligatoire).

- **Application en ligne (GitHub Pages)** : https://fci-app.github.io/Gestion-des-alertes-V2/
- **Application GA V1 (conservée 100 % intacte)** : https://fci-app.github.io/Gestion-des-alertes/
- **Dépôt privé d'archives V2 dédié** : `FCI-APP/Gestion-des-alertes-V2-archives` (`archives/AAAA/MM/`, auto-partitionnement > 12 Mo)
- **Cahier des Charges officiel** : `Cahier_des_Charges_Agent_Controleur_IA_AC_V1.docx`
- **Avatar officiel validé** : `Agent_Controleur_AC_Barid_Al_Maghrib.jpg`

## Isolation GA V1 / GA V2 (Zéro régression)
- **Authentification partagée** : mêmes **41 comptes Firebase** (`utilisateurs` et `access_licenses` sur le projet `gestion-des-alertes-8f5ef`), mais clés de session navigateur dédiées (`ga_v2_*`).
- **Base de données Firestore dédiée V2** : collections isolées `ga_v2_alertes`, `ga_v2_alertes_partagees`, `ga_v2_alertes_lues`, `ga_v2_actions_historique`, `ga_v2_backups`, `ga_v2_audit_logs`, `ga_v2_user_hidden` et `ga_v2_ia_config`.
- **Stockage local isolé** : base IndexedDB dédiée (`GA_V2_HighCapacity_DB`) et clés `localStorage` préfixées `ga_v2_*`.
- **Règles de sécurité Firebase** : voir le fichier unifié `firestore.rules` (conserve GA V1 100 % intacte et ajoute les collections GA V2).

## Feuille de route GA V2 (5 Étapes)
- [x] **Étape 1** : Infrastructure GA V2, dépôts GitHub (`Gestion-des-alertes-V2` + `Gestion-des-alertes-V2-archives`), isolation Firestore V2 & activation GitHub Pages.
- [x] **Étape 2** : Noyau universel Plug & Play **Agent Contrôleur IA (AC)** (`agent-controleur-ia.js`, `agent-controleur-livrables.js`, `agent-controleur-ui.css`).
- [x] **Étape 3** : Intégration dans Feuille 1 (`FichesAlertes.html`) & Configuration IA Hybride Admin (`GestionAcces.html`).
- [x] **Étape 4** : Centre de Rapports & Présentations (Word/PDF/PPTX, `N vs N-1`, prévisualisation, enrichissement IA Générative & validation obligatoire) + Synthèses décisionnelles multi-niveaux (`BDDAlertes.html`, `AnalysePilotage.html`) + boutons directs **Exporter Excel / Exporter Word / Exporter PDF** (moteur PDF 1.4 natif 100 % hors-ligne) sur les 5 feuilles.
- [x] **Étape 5** : Mise à jour complète du Guide d'utilisation V2 (`GuideUtilisation.html` & `ga-guide-data.js` avec rubrique dédiée **Agent Contrôleur IA (AC)**), recette multi-profils & clôture.
