/**
 * Gestion Des Alertes (GA) V2 — Données structurées du Guide d'utilisation interactif
 * Avec module universel « Agent Contrôleur IA (AC) » & Centre de Rapports (Word / PDF / PPTX)
 * Direction Contrôle Générale — Division Contrôle Permanent — Barid Al-Maghrib
 * Mode consultation seule : zéro modification de la base de données.
 */
(function () {
    'use strict';

    window.GAGuideData = {
        version: 'Guide GA V2.1 — Officiel avec Agent Contrôleur IA (AC)',
        dateMaj: 'Décembre 2026',

        captureLogin: {
            src: 'guide-assets/01_login.png',
            titre: 'Portail de connexion sécurisé GA V2 (login.html)',
            legende: 'Portail épuré avec encart bleu officiel « Agent Contrôleur IA (AC) » complet (mains et pieds, écritures blanches, « Copilote Barid Al-Maghrib · Contrôle Permanent » sur une seule ligne) et bandeau de pied de page © 2027 - 2028 : suivez les repères 1 → 2 → 3 ci-dessous.',
            annotations: [
                { num: 1, label: 'Nom d\'utilisateur', detail: 'Saisissez votre nom d\'utilisateur personnel (« Saisissez votre nom d\'utilisateur », sans exemples affichés).' },
                { num: 2, label: 'Mot de passe', detail: 'Saisissez votre mot de passe confidentiel (le bouton « Voir » permet de vérifier la saisie).' },
                { num: 3, label: 'Se connecter', detail: 'Valide votre session sécurisée Firebase (41 comptes communs, base GA V2 isolée) et ouvre automatiquement la Feuille 1 (Fiche des alertes + Agent Contrôleur IA).' }
            ]
        },

        profiles: [
            {
                id: 'ALL',
                label: 'Tous les profils',
                short: 'Tous',
                summary: 'Affiche l\'intégralité du guide officiel GA V2 (socle illustré & annoté + module Agent Contrôleur IA (AC) sur les 5 feuilles, Centre de rapports et présentation (Word-PDF-PPT) avec graphiques/diagrammes/% et dialogue « Proposer votre amélioration », exports directs Excel/Word/PDF/PPT, Espace Siège, Régions et Administration).'
            },
            {
                id: 'CONTROLEUR',
                label: 'Contrôleur régional',
                short: 'Contrôleur régional',
                summary: '34 comptes répartis sur 10 Directions Régionales (135 centres). Saisie manuelle ou assistée par Agent Contrôleur IA (AC), partage (Siège + région), archivage BDD V2, synthèses décisionnelles, Centre de rapports et présentation (Word-PDF-PPT) avec dialogue IA et analyses Centre & Région.'
            },
            {
                id: 'CHEF_SERVICE',
                label: 'Chef de service (Siège)',
                short: 'Chef de service',
                summary: '5 comptes Siège (chef service-001 à chef service-005). Visibilité nationale, Agent Contrôleur IA (AC), publication au réseau national, analyses Centre/Région/National, Centre de rapports et présentation (Word-PDF-PPT) N vs N-1 (tableaux + graphiques + diagrammes + %) et archivage Année/Mois V2.'
            },
            {
                id: 'DIRECTEUR',
                label: 'Directeur (Siège)',
                short: 'Directeur',
                summary: '1 compte Siège (directeur-001). Supervision globale, publication au réseau national, synthèses multi-niveaux enrichies par IA Générative, Centre de rapports et présentation (Word-PDF-PPT) avec dialogue « Proposer votre amélioration » et exports directs Excel/Word/PDF/PPT.'
            },
            {
                id: 'ADMIN',
                label: 'Administrateur (Siège)',
                short: 'Administrateur',
                summary: '1 compte Siège (admin-siege). Tous les privilèges Siège + accès exclusif à la Feuille 4 (5 onglets : Licences, Sauvegardes Cloud V2, Provisionnement, Mots de passe et Onglet 5 — Configuration Moteur IA Hybride Gemini / OpenAI / Groq).'
            }
        ],

        // =====================================================================
        // RUBRIQUE 1 : INTRODUCTION & PRÉSENTATION GÉNÉRALE
        // =====================================================================
        presentation: {
            introductionStrategique: {
                titre: "Introduction — Pourquoi Gestion Des Alertes (GA) V2 avec Agent Contrôleur IA (AC) transforme le contrôle permanent à Barid Al-Maghrib",
                accroche: "Allier la rigueur institutionnelle du socle GA V1 (conservé 100 % intact) à la puissance du module universel « Agent Contrôleur IA (AC) » et du Centre de rapports et présentation (Word-PDF-PPT) complet avec tableaux, graphiques, diagrammes, analyses chiffrées (%) et dialogue interactif d'amélioration.",
                paragraphes: [
                    "Gestion Des Alertes (GA) V2 conserve l'intégralité du dispositif éprouvé de GA V1 — 5 feuilles, 41 comptes nominatifs Firebase, 10 Directions Régionales (140 centres), workflow sécurisé Partager → Archiver, publication nationale sans doublon et archivage haute capacité Année/Mois — tout en fonctionnant dans un espace strictement isolé (collections Firestore dédiées ga_v2_*, dépôt d'archives privé dédié FCI-APP/Gestion-des-alertes-V2-archives et base locale IndexedDB GA_V2_HighCapacity_DB) garantissant zéro impact sur GA V1 en production.",
                    "La grande innovation de GA V2 est l'intégration du module universel Plug & Play « Agent Contrôleur IA (AC) » (conçu par AIT BABA ISMAIL, Contrôleur Permanent — Région Marrakech) présent dans les 5 feuilles. À partir d'un simple brouillon en tirets (sans limite de lignes), d'une dictée vocale FR / Darija ou d'un audio vocal importé, AC structure automatiquement les 11 champs de la fiche selon 9 processus métiers Barid Al-Maghrib, 3 niveaux rédactionnels et 6 styles d'expression, qualifie le risque, formule une recommandation SMART, contrôle la qualité, détecte les doublons et récurrences multi-années sur toute la BDD et dialogue en direct avec le contrôleur via « 🔄 Reformuler ▾ » et « 💬 Proposer votre amélioration ».",
                    "Pour le pilotage managérial et les Comités de Direction, GA V2 intègre le « Centre de rapports et présentation (Word-PDF-PPT) » accessible sur les 5 feuilles : il produit des livrables ultra-détaillés (Introduction en 3 sous-sections, tous les tableaux chiffrés avec pourcentages N (XX,X %), 6 types de graphiques et diagrammes — 4 jauges %, 2 anneaux État/Risque %, barres empilées territoriales %, combiné chronologique Histogramme + 2 courbes %, Pareto processus % et barres contrôleurs % — 13 analyses chiffrées détaillées, Conclusion en 3 sous-sections + feuille de route J+7/J+30/J+90) en Word (.doc MHTML avec graphiques HD), PDF (.pdf vectoriel 1.4 natif) et PowerPoint modifiable (.pptx jusqu'à 17 slides), enrichi du bouton « 💬 Proposer votre amélioration » pour dialoguer avec l'Agent IA (sur le rapport ou un modèle Direction importé) avant Visa obligatoire."
                ],
                highlights: [
                    { valeur: 'Agent IA (AC)', libelle: 'Mode Hybride : Moteur Expert Barid gratuit (0 clé API) + IA Générative Cloud (Gemini 3.5 / OpenAI / Groq) intégré dans les 5 feuilles' },
                    { valeur: 'Graphiques & %', libelle: 'Tous les tableaux, 6 graphiques/diagrammes (jauges, anneaux, barres, courbes, Pareto) et 13 analyses chiffrées (%) en Word, PDF et PPTX' },
                    { valeur: 'Dialogue IA Rapports', libelle: 'Bouton « 💬 Proposer votre amélioration » dans le Centre de rapports et présentation (Word-PDF-PPT) : rapport direct ou modèle Direction importé' },
                    { valeur: 'Exports Directs', libelle: 'Exporter Excel, Exporter Word, Exporter PDF natif sur les 5 feuilles + Exporter PPT direct sur la Feuille 3 (Analyse)' }
                ],
                conclusion: "En résumé, Gestion Des Alertes (GA) V2 dote la Division Contrôle Permanent d'un véritable copilote IA souverain, modulaire et contrôlé par l'humain : le contrôleur reste toujours seul décideur (saisie manuelle ou assistée, dialogue interactif d'amélioration, validation obligatoire avant export, avis du chef de centre strictement préservé), tout en divisant par cinq le temps de rédaction et de reporting."
            },
            comparatifAvantApres: [
                {
                    axe: 'Rédaction des fiches d\'alertes (11 champs)',
                    avant: 'Rédaction intégralement manuelle de chaque champ (Objet, Alerte, Risque, Recommandation), risque d\'hétérogénéité stylistique ou d\'oublis.',
                    apres: 'Saisie manuelle libre OU génération complète depuis un brouillon en tirets / dictée vocale par Agent Contrôleur IA (AC) avec 9 processus, 3 niveaux rédactionnels, 6 styles et dialogue interactif d\'amélioration.'
                },
                {
                    axe: 'Détection des doublons & récurrences',
                    avant: 'Vérification visuelle longue dans les tableaux pour repérer une anomalie déjà signalée des mois ou années auparavant.',
                    apres: 'Analyse automatique multi-années sur l\'intégralité de la BDD : alerte doublon (% de similarité) et détection des foyers récurrents conseillant une mission d\'inspection / contrôle approfondi.'
                },
                {
                    axe: 'Partage Région ↔ Siège & diffusion réseau',
                    avant: 'Transmissions manuelles lentes, destinataires oubliés ou rediffusions multiples générant confusion et doublons.',
                    apres: 'Partage instantané vers le Siège et la région d\'origine dès le clic sur « Partager », suivi d\'une publication nationale ciblée par le Siège uniquement vers les régions non encore destinataires.'
                },
                {
                    axe: 'Centralisation & pérennité des archives V2',
                    avant: 'Fichiers dispersés sur les postes individuels, vulnérables aux suppressions accidentelles ou aux changements de poste.',
                    apres: 'Collections Firestore dédiées ga_v2_* + IndexedDB GA_V2_HighCapacity_DB + dépôt privé dédié FCI-APP/Gestion-des-alertes-V2-archives (archives/AAAA/MM/, auto-partitionnement > 12 Mo).'
                },
                {
                    axe: 'Traçabilité & gouvernance des droits',
                    avant: 'Impossible de savoir rapidement qui a modifié, suivi ou supprimé une alerte et à quelle date ; aucune séparation des droits d\'édition.',
                    apres: 'Traçabilité nominative horodatée visible dans la BDD et l\'Historique ; édition réservée au Siège, au créateur et à sa région ; avis du chef de centre strictement protégé et jamais altéré par l\'IA.'
                },
                {
                    axe: 'Analyse & pilotage (Centre / Région / National)',
                    avant: 'Consolidation manuelle fastidieuse sur plusieurs fichiers Excel, retards dans la vision globale et comparaisons difficiles.',
                    apres: 'Tableaux de bord 3 niveaux synchronisés avec les Synthèses Décisionnelles Multi-Niveaux AC (comparatifs N vs N-1, récurrences multi-années, enrichissement IA Générative et téléchargement direct Word / PDF).'
                },
                {
                    axe: 'Restitution & Centre de rapports et présentation (Word-PDF-PPT)',
                    avant: 'Mise en forme répétitive des rapports périodiques et présentations PowerPoint pour les Comités de Direction.',
                    apres: 'Centre de rapports et présentation (Word-PDF-PPT) (7 périodicités, 7 modèles, 3 formes, Agenda Date début/fin, trames Direction, prévisualisation + Visa obligatoire) + boutons directs Exporter Excel / Word / PDF sur les 5 feuilles.'
                },
                {
                    axe: 'Sécurité, administration IA & prise en main',
                    avant: 'Absence de pilotage centralisé des paramètres IA et d\'accompagnement interactif.',
                    apres: 'Feuille 4 enrichie d\'un 5e onglet « Agent Contrôleur IA (AC) » (bascule Moteur Expert local / IA Cloud Gemini 3.5 · OpenAI · Groq + partage aux 40 collaborateurs) et Guide V2 complet exportable.'
                }
            ],
            intro: "L'application Gestion Des Alertes (GA) V2 est la plateforme intelligente de la Division Contrôle Permanent (Direction Contrôle Générale — Barid Al-Maghrib) réunissant le socle collaboratif Cloud/Archives V2 et le module universel « Agent Contrôleur IA (AC) » (rédaction assistée, contrôle qualité, doublons multi-années, synthèses N vs N-1 et Centre de rapports et présentation (Word-PDF-PPT)).",
            perimetre: [
                {
                    titre: '1. Fiche des alertes & Agent Contrôleur IA (AC)',
                    badge: 'Feuille 1',
                    description: 'Saisie manuelle ou assistée par Agent Contrôleur IA (brouillon sans limite + dictée vocale → 11 champs, menu Reformuler à 5 options, dialogue « Proposer votre amélioration », qualification risque, recommandation SMART, contrôle qualité, doublons multi-années, Coach Q&R) + workflow Partager → Archiver + exports Excel / Word / PDF.'
                },
                {
                    titre: '2. BDD des alertes, Synthèse IA & Archives V2',
                    badge: 'Feuille 2',
                    description: 'Base Cloud isolée ga_v2_* (12 colonnes + Historique), panneau Synthèse Décisionnelle AC synchronisé avec vos filtres (téléchargement direct Word/PDF + Centre de rapports et présentation (Word-PDF-PPT)), archivage Année/Mois sur FCI-APP/Gestion-des-alertes-V2-archives et exports directs Excel / Word / PDF.'
                },
                {
                    titre: '3. Analyse, Pilotage 3 Niveaux & Centre de rapports et présentation (Word-PDF-PPT)',
                    badge: 'Feuille 3',
                    description: '3 sous-onglets permanents (Centre, Région, National Siège), panneau Synthèse Multi-Niveaux & Centre de rapports et présentation (Word-PDF-PPT) (comparatifs N vs N-1, récurrences multi-années, enrichissement IA Générative), 4 graphiques Chart.js, matrice État × Risque et exports directs Excel / Word / PDF.'
                },
                {
                    titre: '4. Gestion des accès & Configuration IA Hybride (Admin)',
                    badge: 'Feuille 4',
                    description: 'Espace privé Administrateur à 5 onglets : Licences (40 comptes), Sauvegardes & Restauration Cloud V2, Provisionnement Firebase Auth, Mots de passe et Onglet 5 « Agent Contrôleur IA (AC) » (Moteur Expert local vs IA Cloud Gemini / OpenAI / Groq + partage collaborateurs) + exports Excel / Word / PDF.'
                }
            ],
            avantages: {
                siege: {
                    titre: 'Valeur ajoutée — Espace Siège (Admin, Directeur, 5 Chefs de service)',
                    points: [
                        { cle: 'Centre de rapports et présentation (Word-PDF-PPT) — N vs N-1', texte: 'Production en quelques secondes de rapports Word (.doc), PDF (.pdf) natif et présentations PowerPoint modifiables (.pptx) avec comparatifs automatiques N vs N-1, 7 modèles professionnels, trames de la Direction et Visa humain obligatoire.' },
                        { cle: 'Pilotage centralisé du Moteur IA Hybride', texte: 'Depuis Feuille 4 → Onglet 5, l\'Administrateur choisit entre le Moteur Expert Barid intégré (0 clé API) et l\'IA Générative Cloud (Google Gemini 3.5, OpenAI ou Groq) et décide d\'en activer ou non le partage aux 40 collaborateurs.' },
                        { cle: 'Diffusion nationale intelligente & Traçabilité intégrale', texte: 'Publication réseau ciblée sans doublons, journal nominatif complet (y compris exports de rapports et synthèses) et pilotage consolidé des 140 centres sur 3 niveaux.' },
                        { cle: 'Archivage longue durée dédié V2', texte: 'Dépôt privé dédié FCI-APP/Gestion-des-alertes-V2-archives classé automatiquement par archives/AAAA/MM/ avec auto-partitionnement > 12 Mo et restauration sélective.' }
                    ]
                },
                regions: {
                    titre: 'Valeur ajoutée — Directions Régionales (34 Contrôleurs · 10 Régions)',
                    points: [
                        { cle: 'Du brouillon en tirets à la fiche complète en 1 clic', texte: 'Saisissez librement vos notes terrain (sans limite de lignes) ou dictez au micro : Agent Contrôleur IA structure les 11 champs selon le processus métier, le niveau rédactionnel et le style choisis, tout en vous laissant modifier ou dialoguer avec lui.' },
                        { cle: 'Détection multi-années des doublons & récurrences', texte: 'AC compare instantanément votre constat à tout l\'historique BDD (sur plusieurs années) pour signaler les doublons et recommander une mission d\'inspection en cas de récurrence sur un centre.' },
                        { cle: 'Avis du chef de centre strictement protégé', texte: 'Le champ « Avis du responsable » reste 100 % réservé au chef de centre (jamais rempli ni modifié par l\'IA, toujours facultatif).' },
                        { cle: 'Exports directs Excel, Word et PDF partout', texte: 'Chaque feuille dispose des 3 boutons de téléchargement direct (Excel, Word .doc et PDF .pdf natif hors-ligne sans fenêtre d\'impression) + téléchargement direct de la synthèse IA.' }
                    ]
                }
            }
        },

        // =====================================================================
        // RUBRIQUE 2 : PREMIÈRE UTILISATION
        // =====================================================================
        premiereUtilisation: [
            {
                num: '01',
                titre: 'Se connecter avec son compte personnel (mêmes 41 comptes que GA V1)',
                profils: ['ALL'],
                detail: 'Ouvrez la page de connexion GA V2 (login.html), saisissez votre nom d\'utilisateur et votre mot de passe habituels. La session GA V2 est strictement isolée de GA V1.'
            },
            {
                num: '02',
                titre: 'Tester immédiatement Agent Contrôleur IA (AC) sur la Feuille 1',
                profils: ['ALL'],
                detail: 'Dans « 1. Fiches des alertes », cliquez sur « Charger un exemple » (8 scénarios couvrant tous les processus dont Finance, Transport, Traitement, Sécurité...) puis sur « Générer la fiche », ou tapez vos propres notes en tirets. Testez ensuite « 🔄 Reformuler ▾ » et « 💬 Proposer votre amélioration ».'
            },
            {
                num: '03',
                titre: 'Explorer les Synthèses IA, le Centre de rapports et présentation (Word-PDF-PPT) et les 3 exports directs',
                profils: ['ALL'],
                detail: 'Sur les Feuilles 2 et 3, utilisez le panneau « Agent Contrôleur IA (AC) » pour télécharger la synthèse en Word/PDF ou ouvrir le Centre de rapports et présentation (Word-PDF-PPT) (Word, PDF, PowerPoint modifiable avec comparatif N vs N-1). Sur chacune des 5 feuilles, les boutons « Exporter Excel », « Exporter Word » et « Exporter PDF » téléchargent directement vos fichiers.'
            },
            {
                num: '04',
                titre: 'Configurer l\'archivage V2 & le Moteur IA Hybride (Siège / Admin)',
                profils: ['ADMIN', 'DIRECTEUR', 'CHEF_SERVICE'],
                detail: 'Feuille 2 → « Archives Année/Mois » → « Configurer Token GitHub » (limité à FCI-APP/Gestion-des-alertes-V2-archives). Pour l\'Admin : Feuille 4 → Onglet 5 « 5. Agent Contrôleur IA (AC) » pour activer l\'IA Générative Cloud (Gemini clé AQ. / OpenAI / Groq) et la partager aux 40 collaborateurs.'
            }
        ],

        // =====================================================================
        // RUBRIQUE 4 BIS : MODULE UNIVERSEL AGENT CONTRÔLEUR IA (AC) & STUDIO RAPPORTS
        // =====================================================================
        agentControleur: {
            intro: "Conçu comme un module universel Plug & Play (agent-controleur-ia.js, agent-controleur-livrables.js, agent-controleur-ui.css), Agent Contrôleur IA (AC) accompagne le contrôleur de bout en bout sur les Feuilles 1, 2, 3 et 4 tout en maintenant une gouvernance humaine stricte.",
            architecture: [
                {
                    titre: 'Moteur Expert Barid intégré (Gratuit · 0 clé API)',
                    badge: 'Autonome 100 %',
                    description: 'Fonctionne immédiatement hors-ligne et sans aucune clé API grâce aux référentiels métiers Barid Al-Maghrib (9 processus, 6 styles, 3 niveaux rédactionnels, matrices de risques, recommandations SMART et contrôle qualité).'
                },
                {
                    titre: 'IA Générative Cloud (Gemini 3.5 · OpenAI · Groq)',
                    badge: 'Option Hybride Admin',
                    description: 'Configurable par l\'Administrateur dans Feuille 4 → Onglet 5 (support natif des nouvelles clés Google AI Studio « AQ. » sur gemini-3.5-flash-lite). Active une véritable compréhension et reformulation intelligente dans tous les dialogues, générations et synthèses Comité, avec bascule automatique sur le Moteur Expert en cas de coupure.'
                },
                {
                    titre: 'Gouvernance & Garde-fous métiers stricts',
                    badge: 'Contrôle humain',
                    description: '1) L\'utilisateur choisit librement saisie manuelle ou assistée par IA. 2) L\'« Avis du responsable / chef de centre » n\'est JAMAIS rempli ni modifié par l\'IA (toujours facultatif). 3) Tout rapport du Studio exige prévisualisation + case de validation humaine + Visa avant export.'
                }
            ],
            taches: [
                {
                    num: 'Tâche 1',
                    feuille: 'Feuille 1',
                    nom: 'Brouillon en tirets (sans limite), Dictée vocale FR / Darija & Import audio → 11 champs',
                    detail: 'Saisissez autant de lignes que nécessaire, dictez en continu (3 modes : « Audio IA Darija + FR (Recommandé) » avec VU-mètre vert en direct et sélecteur micro PC/Kit, « FR » ou « Darija / Arabe ar-MA »), ou cliquez sur « 📎 Importer un audio vocal » pour transcrire une note vocale WhatsApp / téléphone (.ogg, .m4a, .mp3, .wav — même sur un PC fixe sans micro). Choisissez le processus (9 domaines), le niveau rédactionnel (3 niveaux) et le style (6 styles), puis cliquez sur « ⚡ Générer la Fiche de A à Z ». Les textes numérotés (1., 2., 1), (1)...) s\'affichent automatiquement sur des lignes distinctes.'
                },
                {
                    num: 'Tâche 2',
                    feuille: 'Feuille 1',
                    nom: 'Bouton « 🔄 Reformuler ▾ » (5 options) & Dialogue interactif « 💬 Proposer votre amélioration »',
                    detail: 'Permet de reformuler séparément l\'Alerte, la Recommandation, le Risque ou toute la fiche jusqu\'à satisfaction complète (avec bouton Annuler). L\'option « 💬 Proposer votre amélioration » ouvre un espace de dialogue direct Utilisateur ↔ AC avec bouton « ✓ Valider » : vos consignes validées (ex. intégrer le taux de conformité, renforcer le ton, préciser un délai) sont restructurées intelligemment et mémorisées sur la session.'
                },
                {
                    num: 'Tâche 3',
                    feuille: 'Feuille 1',
                    nom: 'Qualification automatique des risques',
                    detail: 'Évalue le niveau de criticité (Critique, Élevé, Moyen, Faible) à partir des faits saisis (montants, récurrence, impact sécurité/financier/client) et propose une justification structurée du champ Risque.'
                },
                {
                    num: 'Tâche 4',
                    feuille: 'Feuille 1',
                    nom: 'Génération de Recommandations SMART',
                    detail: 'Rédige une recommandation Spécifique, Mesurable, Atteignable, Réaliste et Temporellement définie (responsable, action précise, preuve attendue, échéance) adaptée au processus et au style retenu.'
                },
                {
                    num: 'Tâche 5',
                    feuille: 'Feuille 1',
                    nom: 'Contrôle qualité IA avant partage/archivage',
                    detail: 'Attribue un score qualité /100, vérifie la complétude des champs obligatoires, la cohérence entre gravité du constat et niveau de risque, la présence de délais dans la recommandation, tout en respectant le caractère facultatif et réservé de l\'Avis du chef de centre.'
                },
                {
                    num: 'Tâche 6',
                    feuille: 'Feuille 1 · 2 · 3',
                    nom: 'Détection des Doublons & Récurrences multi-années (toute la BDD)',
                    detail: 'Analyse l\'intégralité de l\'historique enregistré en BDD (sans limitation de jours ni d\'années) : affiche le pourcentage de similarité en cas de doublon potentiel sur le centre et déclenche une alerte récurrence critique conseillant une mission d\'inspection / contrôle approfondi dès 3 anomalies sur le même centre.'
                },
                {
                    num: 'Tâche 7',
                    feuille: 'Feuille 1',
                    nom: 'Aide au suivi (2ᵉ contrôle)',
                    detail: 'Lorsqu\'une alerte existante est chargée pour suivi, AC prépare une note de recontrôle structurée (vérification des preuves, levée ou maintien de l\'écart, recommandation d\'escalade si persistance) sans jamais effacer le constat initial.'
                },
                {
                    num: 'Tâche 8',
                    feuille: 'Feuille 2 · 3',
                    nom: 'Synthèses Multi-Niveaux & Présentations complètes (Tableaux + Graphiques + Diagrammes + %)',
                    detail: 'Panneau synchronisé en direct avec vos filtres, onglets KPI et vues Centre / Région / National : affiche les KPIs, le comparatif N vs N-1, la note exécutive (enrichissable par IA Générative en 1 clic), les points de vigilance, les priorités managériales, les récurrences multi-années et le téléchargement direct en Word (.doc avec graphiques HD), PDF (.pdf vectoriel) et PowerPoint modifiable (.pptx).'
                },
                {
                    num: 'Tâche 9',
                    feuille: 'Toutes les 5 feuilles',
                    nom: 'Centre de rapports et présentation (Word-PDF-PPT) & « 💬 Proposer votre amélioration »',
                    detail: 'Unifié sur les 5 feuilles : génère des rapports ultra-détaillés (Introduction en 3 sous-sections, 4 jauges %, 2 anneaux État/Risque %, barres empilées territoriales %, combiné chronologique Histogramme + 2 courbes %, Pareto processus %, barres contrôleurs %, Matrice État × Risque en N (XX,X %), 13 analyses chiffrées %, Conclusion en 3 sous-sections + feuille de route J+7/J+30/J+90). Intègre le bouton « 💬 Proposer votre amélioration » permettant de dialoguer directement avec l\'Agent IA pour perfectionner le rapport ou l\'aligner sur un modèle officiel importé par la Direction avant Visa obligatoire.'
                }
            ]
        },

        // =====================================================================
        // RUBRIQUE 3 : DÉCOUVERTE DE L'INTERFACE & CODES COULEURS
        // =====================================================================
        interfaceGuide: {
            zones: [
                {
                    nom: 'Barre latérale gauche épurée & Agent IA intégré dans les 5 feuilles',
                    description: 'Toujours accessible sur toutes les pages. Contient les 5 feuilles de l\'application, les 3 sous-onglets permanents sous « 3. Analyse et pilotage », l\'encadré du compte connecté + bouton Déconnexion et la mention © 2027 - 2028. Pour une navigation allégée, le logo de l\'Agent Contrôleur IA (en pied complet : costume noir, chemise blanche, cravate Barid Al-Maghrib) est intégré directement dans les panneaux des 5 feuilles.'
                },
                {
                    nom: 'Bandeau supérieur d\'actions',
                    description: 'Regroupe les actions rapides de la feuille active : Actualiser, Réinitialiser / Mode démo (Feuille 1), Archives Année/Mois / Historique / Vider BDD (Feuille 2), « Exporter PPT » et « Centre de rapports et présentation (Word-PDF-PPT) » (Feuille 3), Vidéo GA V2 & Présentation PPT V2 (Feuille 5), ainsi que les 3 boutons de téléchargement direct « Exporter Excel », « Exporter Word » et « Exporter PDF » présents sur les 5 feuilles.'
                },
                {
                    nom: 'Les 5 compteurs KPI cliquables',
                    description: 'Présents sur les Feuilles 1, 2 et 3 : Total des alertes, Alertes clôturées, Alertes en cours, Alertes non clôturées et Suivi des alertes (2e contrôle). Cliquer sur un compteur filtre instantanément la vue.'
                },
                {
                    nom: 'Espaces de travail & Modales dédiées',
                    description: 'Sur la Feuille 1 : Espace de saisie à gauche dans l\'ordre naturel (1. Partager → 2. Archiver → BDD ✓, Afficher les alertes, Publier Siège) et Espace de modification à droite (filtres croisés, Charger, Modifier, Suivi, Supprimer).'
                }
            ],
            etats: [
                { label: 'Clôturée', couleur: 'tone-green', sens: 'Action corrective vérifiée et soldée — alerte fermée.' },
                { label: 'En cours', couleur: 'tone-yellow', sens: 'Traitement engagé par l\'entité contrôlée — suivi à poursuivre.' },
                { label: 'Non clôturée', couleur: 'tone-red', sens: 'Anomalie ouverte non encore résolue — vigilance prioritaire.' }
            ],
            risques: [
                { label: 'Critique', couleur: 'tone-red', sens: 'Impact financier, sécuritaire ou réglementaire majeur exigeant une action immédiate.' },
                { label: 'Élevé', couleur: 'tone-orange', sens: 'Risque opérationnel ou de conformité important nécessitant un suivi rapproché.' },
                { label: 'Moyen', couleur: 'tone-yellow', sens: 'Écart modéré à corriger dans les délais standards.' },
                { label: 'Faible', couleur: 'tone-green', sens: 'Anomalie mineure d\'ajustement ou d\'amélioration continue.' }
            ],
            badges: [
                { nom: 'Suivi (2ᵉ contrôle)', sens: 'Alerte issue d\'une vérification de suivi (recontrôle) liée à une alerte initiale.' },
                { nom: 'Modifié', sens: 'Alerte ayant fait l\'objet d\'au moins une mise à jour après son archivage initial.' },
                { nom: 'Partagée', sens: 'Alerte partagée dans « Afficher les alertes » (Siège + région concernée).' },
                { nom: 'Publiée au réseau', sens: 'Alerte diffusée nationalement par le Siège aux autres régions (badge réservé à l\'affichage Siège ; les régions voient « Diffusée par le Siège »).' },
                { nom: 'Non archivée', sens: 'Alerte déjà partagée mais pas encore cliquée sur « Archiver » dans la BDD.' }
            ]
        },

        // =====================================================================
        // RUBRIQUE 4 : GUIDE DÉTAILLÉ PAR FEUILLE (AVEC CAPTURES & FLÈCHES NUMÉROTÉES)
        // =====================================================================
        feuilles: [
            {
                id: 'feuille-1',
                code: 'Feuille 1',
                titre: 'Fiche des alertes (FichesAlertes.html)',
                lien: 'FichesAlertes.html',
                profils: ['ALL'],
                resume: 'Point d\'entrée principal pour créer, partager, archiver, consulter les alertes reçues, publier au réseau (Siège) et gérer les modifications/suivis/suppressions.',
                captures: [
                    {
                        src: 'guide-assets/02_fiche_mode_demo.png',
                        titre: 'Feuille 1 — Fiche des alertes remplie via « Mode démo » (Compte Admin)',
                        legende: 'Repères numérotés 1 à 8 indiquant le flux complet : Mode démo, Partager, Archiver, Afficher les alertes, Publier (Siège), Charger/Modifier, Fiche remplie et Synthèse bleue.',
                        annotations: [
                            { num: 1, label: 'Bouton « Mode démo »', detail: 'Pré-remplit automatiquement les 11 champs avec l\'un des 6 scénarios réalistes.' },
                            { num: 2, label: 'Étape 1 : Partager', detail: 'Envoie l\'alerte dans « Afficher les alertes » sans vider la fiche.' },
                            { num: 3, label: 'Étape 2 : Archiver', detail: 'Enregistre l\'alerte dans la BDD Cloud Firestore et vide automatiquement la fiche.' },
                            { num: 4, label: 'Afficher les alertes', detail: 'Ouvre les alertes partagées/publiées reçues (avec bouton « Consulter la fiche »).' },
                            { num: 5, label: 'Publier (Siège)', detail: 'Diffuse les alertes partagées aux autres régions du réseau national.' },
                            { num: 6, label: 'Espace de modification', detail: 'Bouton « Charger » puis « Suivi », « Modifier » ou « Supprimer » (si habilité).' },
                            { num: 7, label: 'Fiche des alertes (11 champs)', detail: 'Exemple concret rempli (Date, Région CASA, Centre PNC, CASA-001, Critique, Non clôturée...).' },
                            { num: 8, label: 'Synthèse bleue automatique', detail: 'Génère instantanément le résumé de l\'état et du niveau de risque du centre.' }
                        ]
                    },
                    {
                        src: 'guide-assets/03_fiche_afficher_alertes.png',
                        titre: 'Fenêtre « Afficher les alertes » — Bouton « Consulter la fiche » & « Publier »',
                        legende: 'Repères 1 à 4 : onglets Non lues / Historique, vidage personnel, consultation directe et publication Siège.',
                        annotations: [
                            { num: 1, label: 'Onglets Non lues / Historique', detail: 'Suivi individuel des alertes non encore consultées et déjà lues.' },
                            { num: 2, label: 'Bouton « Vider »', detail: 'Vide la liste affichée dans « Afficher les alertes ».' },
                            { num: 3, label: 'Consulter la fiche', detail: 'Présent sous chaque alerte pour tous les comptes ; ouvre la fiche et réduit le compteur.' },
                            { num: 4, label: 'Publier (Siège uniquement)', detail: 'Permet au Siège de diffuser l\'alerte aux autres régions.' }
                        ]
                    },
                    {
                        src: 'guide-assets/04_fiche_publier_siege.png',
                        titre: 'Fenêtre « Publier » — Diffusion au réseau national (Siège uniquement)',
                        legende: 'Repères 1 à 4 : file des alertes partagées à publier, bouton Vider, consultation avant diffusion et publication au réseau.',
                        annotations: [
                            { num: 1, label: 'Onglets À publier / Déjà publiées', detail: 'Alimentés automatiquement par toutes les alertes partagées.' },
                            { num: 2, label: 'Bouton « Vider »', detail: 'Vide l\'espace Publier du Siège et remet le compteur à 0.' },
                            { num: 3, label: 'Consulter la fiche', detail: 'Permet de relire l\'alerte complète avant de la publier au réseau.' },
                            { num: 4, label: 'Publier au réseau', detail: 'Diffuse aux autres régions (hors créateur & région d\'origine) et décrémente le compteur.' }
                        ]
                    }
                ],
                exemplesChamps: [
                    { champ: 'Date *', obligatoire: 'Oui', exemple: '09/12/2026', explication: 'Date du constat ou de l\'émission de l\'alerte (sert aussi au classement automatique dans archives/AAAA/MM/).' },
                    { champ: 'Région *', obligatoire: 'Oui', exemple: 'CASA (Casablanca)', explication: 'Direction Régionale concernée par le centre contrôlé ; filtre automatiquement la liste des centres.' },
                    { champ: 'Centre *', obligatoire: 'Oui', exemple: 'PNC (ou CASA COMPLEXE MOHAMMED 5 CD)', explication: 'Site ou agence contrôlée parmi les 140 centres du référentiel Barid Al-Maghrib.' },
                    { champ: 'Nom contrôleur *', obligatoire: 'Oui', exemple: 'CASA-001', explication: 'Identifiant du contrôleur permanent (ou chef de service) ayant réalisé le contrôle.' },
                    { champ: 'État de l\'alerte *', obligatoire: 'Oui', exemple: 'Non clôturée (Rouge) / En cours (Jaune) / Clôturée (Vert)', explication: 'Statut d\'avancement de la résolution ; colore automatiquement la fiche et met à jour les 5 KPI.' },
                    { champ: 'Objet de l\'alerte *', obligatoire: 'Oui', exemple: 'Écart de caisse non justifié lors du contrôle inopiné des encaisses', explication: 'Titre synthétique clair qui apparaît dans « Afficher les alertes », la BDD et les alertes prioritaires.' },
                    { champ: 'Alerte *', obligatoire: 'Oui', exemple: 'Lors de l\'arrêté inopiné de la caisse principale, un déficit de 14 850,00 DH a été constaté...', explication: 'Description factuelle et chiffrée de l\'anomalie constatée sur le terrain.' },
                    { champ: 'Niveau de risque *', obligatoire: 'Oui', exemple: 'Critique (Rouge) / Élevé (Orange) / Moyen (Jaune) / Faible (Vert)', explication: 'Cotation de gravité utilisée dans la matrice État × Risque et les alertes prioritaires de l\'Analyse.' },
                    { champ: 'Risque *', obligatoire: 'Oui', exemple: 'Risque financier direct (détournement ou erreur d\'imputation), atteinte à la fiabilité des arrêtés...', explication: 'Explication des impacts financiers, opérationnels, sécuritaires ou réglementaires encourus.' },
                    { champ: 'Recommandation *', obligatoire: 'Oui', exemple: 'Procéder à la régularisation immédiate avec PV contradictoire, instaurer un double comptage...', explication: 'Mesure corrective concrète et délai de mise en œuvre demandés à l\'entité contrôlée.' },
                    { champ: 'Avis du responsable', obligatoire: 'Facultatif', exemple: 'Procès-verbal établi sur place ; vérification des opérations de la veille engagée.', explication: 'Réponse, observations ou plan d\'action du responsable du centre (alimente le KPI Taux de réponse entité).' }
                ],
                boutons: [
                    { nom: 'Agent Contrôleur IA (AC) — Générer / Reformuler / Dialoguer', profils: ['ALL'], role: 'Panneau IA complet intégré : brouillon en tirets sans limite (9 processus, 8 exemples, 3 niveaux rédactionnels, 6 styles) → « ⚡ Générer la Fiche de A à Z », menu « 🔄 Reformuler ▾ » (Alerte, Recommandation, Risque, Reformuler tout, 💬 Proposer votre amélioration avec bouton ✓ Valider), Qualification risque, Recommandation SMART, Contrôle qualité IA, Doublons & Récurrences multi-années, Aide suivi 2e contrôle, Coach Q&R et Centre de rapports et présentation (Word-PDF-PPT).' },
                    { nom: '🎤 Dictée vocale (FR / Darija ar-MA / Audio IA Gemini) + VU-mètre', profils: ['ALL'], role: '3 modes au choix : « Audio IA Darija + FR (Recommandé) » (enregistrement local 100 % fluide sans ralentissement, fonctionne avec micro intégré PC portable ou kit, VU-mètre vert + sélecteur d\'entrée audio, transcrit par Gemini en tirets français), « FR (Dictée directe) » et « Darija / Arabe (ar-MA) ».' },
                    { nom: '📎 Importer un audio vocal (WhatsApp / Téléphone)', profils: ['ALL'], role: 'Idéal sur un PC fixe sans microphone : importez une note vocale enregistrée sur téléphone ou WhatsApp (.ogg, .opus, .m4a, .mp3, .wav, .webm, .aac, .amr jusqu\'à 18 Mo) — Gemini comprend la Darija, l\'Arabe et le Français et insère directement les tirets propres en français dans votre brouillon.' },
                    { nom: 'Formatage automatique des textes numérotés', profils: ['ALL'], role: 'Dans Objet, Alerte, Risque et Recommandation, tout texte numéroté (1., 2., 1), (1), 1°, •) est automatiquement affiché sur des lignes distinctes (formulaire, synthèse bleue, BDD et exports Word/PDF) sans altérer les dates ni les décimales.' },
                    { nom: 'Exporter Excel / Exporter Word / Exporter PDF', profils: ['ALL'], role: 'Télécharge directement la fiche des alertes (les 11 champs + résumé centre) au format Excel (.xls/.xlsx), Word (.doc) ou PDF (.pdf natif hors-ligne, sans fenêtre d\'impression).' },
                    { nom: '1. Partager → 2. Archiver → BDD ✓ (Direct)', profils: ['ALL'], role: 'Étape 1 : cliquez sur « Partager » (envoie immédiatement l\'alerte au Siège et à votre région sans vider la fiche ; le bouton « Archiver » passe aussitôt en vert « Archiver → BDD ✓ »). Étape 2 : cliquez directement sur « Archiver → BDD ✓ » (sans avoir besoin d\'ouvrir « Afficher les alertes ») pour enregistrer dans la BDD Cloud V2 (ga_v2_alertes) et vider la fiche.' },
                    { nom: 'Afficher les alertes [N]', profils: ['ALL'], role: 'Ouvre la situation des alertes partagées/publiées reçues (onglets Non lues / Historique). Sous chaque alerte figure le bouton « Consulter la fiche » (tous comptes) + « Publier » (Siège uniquement) + bouton « Vider » en haut.' },
                    { nom: 'Publier [N]', profils: ['ADMIN', 'DIRECTEUR', 'CHEF_SERVICE'], role: 'Réservé strictement au Siège. Alimenté par toutes les alertes partagées ; publier une alerte la diffuse aux autres régions (hors créateur et région d\'origine déjà destinataires) et décrémente automatiquement le compteur. Dispose de son propre bouton « Vider ».' },
                    { nom: 'Mode démo / Réinitialiser', profils: ['ALL'], role: 'Mode démo pré-remplit la fiche avec 1 des 6 scénarios Barid Al-Maghrib. Réinitialiser remet à zéro les compteurs et boutons personnels de la feuille sans toucher à la BDD.' },
                    { nom: 'Charger / Modifier / Suivi / Supprimer', profils: ['ALL'], role: 'Dans l\'Espace de modification : charge une alerte archivée. Les actions Modifier, Suivi (2e contrôle) et Supprimer sont autorisées uniquement au Siège, au créateur, au contrôleur et à la région de l\'alerte (verrouillées en lecture seule pour les autres).' }
                ],
                astuce: 'Saisie manuelle, dictée vocale (FR / Darija) ou import de note vocale téléphone : tout est libre ! Dès que vous cliquez sur « Partager », cliquez directement sur le bouton vert « Archiver → BDD ✓ » sans passer par « Afficher les alertes ».'
            },
            {
                id: 'feuille-2',
                code: 'Feuille 2',
                titre: 'BDD des alertes, Synthèse IA & Archives V2 (BDDAlertes.html)',
                lien: 'BDDAlertes.html',
                profils: ['ALL'],
                resume: 'Tableau consolidé temps réel trié par date la plus récente toujours en haut, affichage multi-lignes des textes numérotés, filtres croisés, panneau Synthèse Décisionnelle Agent Contrôleur IA, Centre de Rapports, traçabilité complète et archivage Année/Mois V2.',
                captures: [
                    {
                        src: 'guide-assets/05_bdd_alertes.png',
                        titre: 'Feuille 2 — BDD des alertes peuplée avec les exemples démo multi-régions',
                        legende: 'Repères 1 à 6 : état stockage haute capacité, Archives Année/Mois, Historique nominatif, Vider BDD, filtres croisés et tableau 12 colonnes (date la plus récente en haut).',
                        annotations: [
                            { num: 1, label: 'Statut stockage haute capacité', detail: 'Affiche le moteur local (IndexedDB GA_V2_HighCapacity_DB), le quota Mo, Cloud Firestore ga_v2_* et le dépôt GitHub V2.' },
                            { num: 2, label: 'Archives Année/Mois', detail: 'Ouvre le gestionnaire d\'archivage haute capacité classé dans archives/AAAA/MM/.' },
                            { num: 3, label: 'Historique', detail: 'Affiche le journal complet des actions (y compris suppressions et exports de rapports) avec nom d\'utilisateur.' },
                            { num: 4, label: 'Vider BDD', detail: 'Admin : snapshot automatique avant vidage global ; Collaborateur : masquage personnel sécurisé.' },
                            { num: 5, label: 'Filtres croisés', detail: 'Filtre en direct par Date, Région, Centre, Contrôleur, État, Niveau de risque et Recherche.' },
                            { num: 6, label: 'Tableau consolidé 12 colonnes (Tri récent en haut)', detail: 'Classe automatiquement les alertes de la date la plus récente (en haut) à la plus ancienne, avec affichage multi-lignes des éléments numérotés, badges Suivi / Modifié et Historique.' }
                        ]
                    },
                    {
                        src: 'guide-assets/06_bdd_archives_annee_mois.png',
                        titre: 'Fenêtre « Archives Année/Mois » — Archivage haute capacité V2 (archives/AAAA/MM/)',
                        legende: 'Repères 1 à 5 : configuration IndexedDB/GitHub, archivage complet BDD, configuration du Token, export JSON et classement mensuel.',
                        annotations: [
                            { num: 1, label: 'Moteur local & Dépôt privé V2', detail: 'Confirme le quota IndexedDB V2 et le dépôt cible privé FCI-APP/Gestion-des-alertes-V2-archives.' },
                            { num: 2, label: 'Archiver toute la BDD', detail: 'Envoie toutes les alertes et actions V2 dans archives/AAAA/MM/ (auto-partitionnement > 12 Mo).' },
                            { num: 3, label: 'Configurer Token GitHub', detail: 'Enregistre le Fine-grained Token (Contents : Read and write sur Gestion-des-alertes-V2-archives).' },
                            { num: 4, label: 'Exporter Backup JSON', detail: 'Télécharge une sauvegarde JSON structurée par Année/Mois (accessible à tous les comptes).' },
                            { num: 5, label: 'Classement archives/AAAA/MM/', detail: 'Aperçu immédiat des dossiers mensuels (archives/2026/12/, archives/2026/11/...) et volumes.' }
                        ]
                    }
                ],
                boutons: [
                    { nom: 'Tri automatique par date récente en haut', profils: ['ALL'], role: 'Chaque nouvelle alerte archivée s\'affiche immédiatement tout en haut du tableau (classement anti-chronologique par date d\'alerte puis heure de création) avec mise en ligne claire des textes numérotés.' },
                    { nom: 'Panneau Agent Contrôleur IA — Synthèse & Rapports', profils: ['ALL'], role: 'Synchronisé avec vos filtres et onglets KPI : affiche KPIs, comparatif N vs N-1, récurrences multi-années, enrichissement IA Générative, téléchargement direct « 📥 Télécharger la synthèse (Word / PDF) ▾ » et ouverture du Centre de Rapports (Word / PDF / PPTX).' },
                    { nom: 'Exporter Excel / Exporter Word / Exporter PDF', profils: ['ALL'], role: 'Télécharge directement le registre filtré des alertes au format Excel (.xlsx/.xls), Word (.doc) ou PDF (.pdf natif multi-pages, sans fenêtre d\'impression).' },
                    { nom: 'Archives Année/Mois', profils: ['ALL'], role: 'Ouvre le gestionnaire haute capacité V2 : état IndexedDB + quota, classement local par archives/AAAA/MM/, export Backup JSON (tous comptes), et pour le Siège : configuration dépôt/token GitHub V2, archivage complet BDD, listing et restauration par Année/Mois.' },
                    { nom: 'Historique', profils: ['ALL'], role: 'Affiche le journal chronologique complet de toutes les actions (Archivage, Modification, Suivi, Suppression, Partage, Publication, Exports) avec le nom de l\'utilisateur auteur — y compris les alertes supprimées.' },
                    { nom: 'Vider BDD', profils: ['ALL'], role: 'Pour l\'Administrateur : crée un snapshot Cloud automatique avant vidage global. Pour tout autre compte : masquage strictement personnel sans affecter la BDD des autres utilisateurs.' },
                    { nom: 'Filtres croisés & Vider filtres', profils: ['ALL'], role: 'Filtre en direct par Date début/fin, Région, Centre, Contrôleur, État, Niveau de risque et Recherche texte libre.' }
                ],
                astuce: 'Les nouvelles alertes apparaissent toujours tout en haut du tableau BDD. Le panneau Agent Contrôleur IA recalcule automatiquement la synthèse dès que vous filtrez : cliquez sur « 📥 Télécharger la synthèse (Word / PDF) ▾ » pour obtenir immédiatement une note prête à transmettre.'
            },
            {
                id: 'feuille-3',
                code: 'Feuille 3',
                titre: 'Analyse et pilotage — 3 Niveaux (AnalysePilotage.html)',
                lien: 'AnalysePilotage.html',
                profils: ['ALL'],
                resume: 'Tableau de bord décisionnel structuré en 3 sous-onglets permanents dans la barre latérale (Centre, Région, National) avec benchmarks, graphiques et matrice des risques.',
                captures: [
                    {
                        src: 'guide-assets/07_analyse_national.png',
                        titre: 'Sous-onglet « Analyse nationale » (Espace Siège) — Vue consolidée 140 centres',
                        legende: 'Repères 1 à 6 : sous-onglet National, exports dédiés, Synthèse bleue, Consolidation 140 centres, Graphiques Chart.js et Matrice État × Risque.',
                        annotations: [
                            { num: 1, label: 'Sous-onglet Analyse nationale', detail: 'Réservé à l\'Espace Siège ; verrouille les filtres Région/Centre sur la consolidation nationale.' },
                            { num: 2, label: 'Exports Excel & Note Word', detail: 'Génère un classeur multi-onglets ou une Note Word titrée « Analyse nationale ».' },
                            { num: 3, label: 'Synthèse décisionnelle bleue', detail: 'Lecture automatique consolidée et détection des urgences Critiques / régions prioritaires.' },
                            { num: 4, label: 'Consolidation 140 centres', detail: 'Couverture réseau, Top 3 meilleure clôture, Top 3 plus forte exposition et puces régions cliquables.' },
                            { num: 5, label: 'Graphiques Chart.js adaptatifs', detail: 'État, Risque, Comparatif National par Région et Évolution chronologique.' },
                            { num: 6, label: 'Matrice croisée État × Risque', detail: 'Cliquez sur n\'importe quelle cellule chiffrée pour filtrer instantanément le tableau de bord.' }
                        ]
                    },
                    {
                        src: 'guide-assets/08_analyse_region.png',
                        titre: 'Sous-onglet « Analyse par région » — Focus Région CASA',
                        legende: 'Repères 1 à 4 : sous-onglet Région, filtre Région en focus, couverture du parc régional et synthèse dédiée.',
                        annotations: [
                            { num: 1, label: 'Sous-onglet Analyse par région', detail: 'Verrouille automatiquement le filtre Centre pour isoler l\'analyse d\'une région.' },
                            { num: 2, label: 'Filtre Région en focus', detail: 'Sélection de la région (ex. CASA ; verrouillé sur sa région pour un contrôleur régional).' },
                            { num: 3, label: 'Couverture du parc régional', detail: 'Indique le nombre de centres impactés par rapport au parc total de la région (2 / 26 centres).' },
                            { num: 4, label: 'Synthèse régionale bleue', detail: 'Lecture analytique et points d\'attention propres à la région sélectionnée.' }
                        ]
                    },
                    {
                        src: 'guide-assets/10_analyse_centre.png',
                        titre: 'Sous-onglet « Analyse par centre » — Focus CASA COMPLEXE MOHAMMED 5 CD',
                        legende: 'Repères 1 à 4 : sous-onglet Centre, filtre Centre en focus, KPI risques majeurs et diagnostic ciblé.',
                        annotations: [
                            { num: 1, label: 'Sous-onglet Analyse par centre', detail: 'Active le diagnostic granulaire au niveau d\'un centre / site précis.' },
                            { num: 2, label: 'Filtre Centre en focus', detail: 'Sélection directe du site ciblé (ex. CASA COMPLEXE MOHAMMED 5 CD).' },
                            { num: 3, label: 'Indicateurs du centre', detail: 'Taux de clôture, risques majeurs ouverts, taux d\'avis responsable et contrôleurs intervenants.' },
                            { num: 4, label: 'Diagnostic ciblé du centre', detail: 'Synthèse spécifique et benchmark du centre face aux moyennes régionale et nationale.' }
                        ]
                    }
                ],
                boutons: [
                    { nom: 'Panneau Agent Contrôleur IA — Synthèse Multi-Niveaux & Centre de rapports et présentation (Word-PDF-PPT)', profils: ['ALL'], role: 'Synchronisé avec la vue active (Centre, Région ou National) et tous vos filtres (y compris Type d\'alerte Initiale / Suivi) : génère la Note Comité de Direction, affiche les écarts N vs N-1 et récurrences multi-années, propose « 📥 Télécharger la présentation (Word / PDF / PPT) ▾ », « 📄 Centre de rapports et présentation (Word-PDF-PPT) » (avec bouton « 💬 Proposer votre amélioration ») et « 🎯 Présentation Comité PPTX ».' },
                    { nom: 'Exporter Excel / Exporter Word / Exporter PDF / Exporter PPT', profils: ['ALL'], role: 'Télécharge directement la présentation complète du niveau actif (Centre, Région ou National) intégrant TOUS les tableaux, graphiques, diagrammes (4 jauges %, 2 anneaux État/Risque %, barres empilées, combiné chronologique, Pareto processus, contrôleurs), matrices État × Risque en N (XX,X %) et 13 analyses chiffrées détaillées en Excel (.xlsx), Word (.doc MHTML HD), PDF (.pdf vectoriel natif) ou PowerPoint modifiable (.pptx).' },
                    { nom: 'Analyse par centre', profils: ['ALL'], role: 'Met le focus sur le filtre Centre, compare le centre sélectionné à la Moyenne Régionale et Nationale (taux de clôture, risques majeurs, avis responsable), affiche les contrôleurs intervenants et adapte le graphique 3 par contrôleur.' },
                    { nom: 'Analyse par région', profils: ['ALL'], role: 'Verrouille le filtre Centre et analyse la région (verrouillée sur la région du compte pour un contrôleur) : couverture du parc de centres (X / Y centres avec puces cliquables), benchmark vs National (ou cible 75 %) et graphique par Centre.' },
                    { nom: 'Analyse nationale', profils: ['ADMIN', 'DIRECTEUR', 'CHEF_SERVICE'], role: 'Réservée à l\'Espace Siège (désactivée pour les contrôleurs). Consolidation des 140 centres, Top 3 régions meilleure clôture, Top 3 régions plus forte exposition, cartographie cliquable et comparatif par Région.' },
                    { nom: 'Matrice croisée État × Risque', profils: ['ALL'], role: 'Chaque cellule chiffrée est cliquable pour filtrer instantanément le tableau de bord sur le croisement choisi (ex. Non clôturée × Critique).' }
                ],
                astuce: 'Les 3 sous-onglets (Centre / Région / National) restent toujours visibles dans le menu latéral gauche. Les boutons Exporter Word, Exporter PDF et Exporter PPT génèrent instantanément une présentation complète incluant tous les tableaux, graphiques, diagrammes et analyses chiffrées (%) de votre vue active.'
            },
            {
                id: 'feuille-4',
                code: 'Feuille 4',
                titre: 'Gestion des accès, Administration & Configuration IA (GestionAcces.html)',
                lien: 'GestionAcces.html',
                profils: ['ADMIN'],
                resume: 'Espace privé strictement réservé à l\'Administrateur (admin-siege) pour piloter les 40 licences, sauvegardes Cloud V2, comptes Firebase Auth, mots de passe et le Moteur IA Hybride Agent Contrôleur (5e onglet).',
                captures: [
                    {
                        src: 'guide-assets/09_gestion_acces.png',
                        titre: 'Feuille 4 — Espace privé Administrateur (5 onglets de gouvernance GA V2)',
                        legende: 'Repères 1 à 3 : déverrouillage Firebase Admin, onglets de gouvernance (enrichis de l\'Onglet 5 Agent Contrôleur IA) et pilotage des 40 licences.',
                        annotations: [
                            { num: 1, label: 'Déverrouillage Admin Firebase', detail: 'Authentifie la session Administrateur avant toute modification de licence, snapshot, mot de passe ou configuration IA Cloud.' },
                            { num: 2, label: '5 onglets d\'administration', detail: 'Licences & Accès, Sauvegarde & Restauration Cloud V2, Comptes Firebase Auth, Mots de passe et Onglet 5 — Agent Contrôleur IA (AC).' },
                            { num: 3, label: 'Pilotage des 40 licences', detail: 'Recherche, filtrage par région, activation/suspension instantanée et exports directs Excel / Word / PDF.' }
                        ]
                    }
                ],
                boutons: [
                    { nom: 'Onglet 1 — Licences & Accès', profils: ['ADMIN'], role: 'Active ou suspend instantanément n\'importe lequel des 40 comptes collaborateurs (le compte admin-siege est protégé contre toute désactivation).' },
                    { nom: 'Onglet 2 — Sauvegarde, Restauration & Audit V2', profils: ['ADMIN'], role: 'Crée des snapshots Firestore V2 (ga_v2_backups), restaure un point de sauvegarde ou un fichier JSON par utilisateur, lève les masques « Vider BDD » et consulte le journal d\'audit V2.' },
                    { nom: 'Onglet 3 — Provisionnement Comptes', profils: ['ADMIN'], role: 'Initialise et synchronise les comptes utilisateurs sur Firebase Authentication.' },
                    { nom: 'Onglet 4 — Gestion des mots de passe', profils: ['ADMIN'], role: 'Modifie de manière sécurisée le mot de passe d\'un compte, génère des mots de passe robustes et exporte le récapitulatif de session.' },
                    { nom: 'Onglet 5 — 🧠 Agent Contrôleur IA (AC)', profils: ['ADMIN'], role: 'Configure le Moteur IA Hybride : Moteur Expert Barid intégré (0 clé API) OU IA Générative Cloud (Google Gemini gemini-3.5-flash-lite compatible clés AQ., OpenAI ou Groq), bouton « Tester la connexion IA Cloud », sauvegarde Firestore (ga_v2_ia_config) et case de partage sécurisé aux 40 collaborateurs.' },
                    { nom: 'Exporter Excel / Exporter Word / Exporter PDF', profils: ['ADMIN'], role: 'Télécharge directement la liste des 40 comptes, licences, affectations, KPIs et statut IA au format Excel, Word (.doc) ou PDF (.pdf natif).' }
                ],
                astuce: 'Dans l\'Onglet 5 (Agent Contrôleur IA), saisissez votre clé Google AI Studio (commençant par AQ.), cliquez sur « Tester la connexion IA Cloud » puis sur « Enregistrer & Synchroniser Firestore » en cochant le partage pour activer l\'IA Générative chez les 40 collaborateurs.'
            }
        ],

        // =====================================================================
        // RUBRIQUE 5 : PROCÉDURES DE TRAVAIL PAS À PAS
        // =====================================================================
        procedures: [
            {
                titre: 'Procédure A — Créer, partager et archiver directement une nouvelle alerte (Manuel ou Agent IA)',
                profils: ['ALL'],
                etapes: [
                    'Ouvrez « 1. Fiches des alertes » (FichesAlertes.html) et vérifiez que le badge affiche « Nouvelle saisie ».',
                    'Au choix : remplissez manuellement les 11 champs OU utilisez Agent Contrôleur IA (brouillon en tirets, dictée vocale FR / Darija ou import d\'un audio vocal) puis cliquez sur « ⚡ Générer la Fiche de A à Z ».',
                    'Relisez et ajustez librement les champs (les éléments numérotés 1., 2., 1)... s\'alignent automatiquement sur des lignes distinctes ; utilisez « 🔄 Reformuler ▾ » ou « 💬 Proposer votre amélioration » si besoin). Laissez l\'« Avis du responsable » vide s\'il n\'a pas encore été transmis par le chef de centre.',
                    'Cliquez sur « Partager » (l\'alerte est transmise au Siège et à votre région, et le bouton Archiver passe aussitôt en vert « Archiver → BDD ✓ »), puis cliquez directement sur « Archiver → BDD ✓ » (sans passer par « Afficher les alertes ») pour enregistrer dans la BDD Firestore V2 et vider la fiche.'
                ]
            },
            {
                titre: 'Procédure B — Publier une alerte au réseau national (Siège uniquement)',
                profils: ['ADMIN', 'DIRECTEUR', 'CHEF_SERVICE'],
                etapes: [
                    'Depuis un compte Siège sur « 1. Fiches des alertes », cliquez sur le bouton rouge « Publier [N] » (ou sur « Publier » sous une alerte dans « Afficher les alertes »).',
                    'Dans l\'onglet « À publier », vous pouvez d\'abord cliquer sur « Consulter la fiche » pour relire l\'alerte complète.',
                    'Cliquez sur « Publier au réseau » : l\'alerte est diffusée exclusivement aux autres régions qui ne l\'ont pas encore reçue (sans doublonner le contrôleur créateur ni sa région d\'origine).',
                    'Le compteur « Publier [N] » diminue automatiquement et l\'action « Publiée au réseau » est tracée dans l\'historique BDD avec votre nom d\'utilisateur.'
                ]
            },
            {
                titre: 'Procédure C — Consulter, modifier, suivre (2ᵉ contrôle) ou supprimer une alerte',
                profils: ['ALL'],
                etapes: [
                    'Pour consulter une alerte reçue : ouvrez « Afficher les alertes » et cliquez sur « Consulter la fiche » en dessous de l\'alerte (votre compteur personnel se décrémente).',
                    'Pour travailler sur une alerte déjà archivée en BDD : utilisez les filtres de l\'Espace de modification (à droite) puis cliquez sur « Charger ».',
                    'Avant un 2ᵉ contrôle, vous pouvez cliquer sur « Aide suivi 2ᵉ contrôle » dans Agent Contrôleur IA pour préparer une note de recontrôle structurée sans altérer le constat initial.',
                    'Si vous êtes habilité (Siège, créateur, contrôleur ou région de l\'alerte), cliquez sur « Modifier », « Suivi » ou « Supprimer » : l\'opération est immédiatement tracée avec votre nom d\'utilisateur.'
                ]
            },
            {
                titre: 'Procédure D — Piloter l\'analyse Centre / Région / National & Synthèses IA',
                profils: ['ALL'],
                etapes: [
                    'Cliquez dans la barre latérale gauche sur « Analyse par centre », « Analyse par région » ou « Analyse nationale » (Siège).',
                    'Ajustez la période (Date début / Date fin) ou les filtres déverrouillés (Centre ou Région selon l\'onglet actif).',
                    'Consultez le panneau « Agent Contrôleur IA (AC) — Synthèse Multi-Niveaux » : cliquez si besoin sur « 🧠 Rédiger Note Comité par IA Générative » puis sur « 📥 Télécharger la synthèse (Word / PDF) ▾ » pour obtenir directement le fichier .doc ou .pdf.',
                    'Utilisez aussi les 3 boutons du bandeau supérieur (« Exporter Excel », « Exporter Word », « Exporter PDF ») pour exporter le tableau de bord complet.'
                ]
            },
            {
                titre: 'Procédure E — Archiver ou restaurer par Année / Mois sur GitHub V2 (Siège)',
                profils: ['ADMIN', 'DIRECTEUR', 'CHEF_SERVICE'],
                etapes: [
                    'Ouvrez « 2. BDD des alertes » puis cliquez sur « Archives Année/Mois » en haut à droite.',
                    'Lors de la première utilisation sur un poste, cliquez sur « Configurer Token GitHub » et collez votre Fine-grained Token limité au dépôt privé FCI-APP/Gestion-des-alertes-V2-archives (Contents : Read and write).',
                    'Cliquez sur « Archiver toute la BDD (Année/Mois) » pour envoyer toutes les alertes V2 et l\'historique classés dans archives/AAAA/MM/ (auto-partitionnement automatique au-delà de 12 Mo).',
                    'Pour contrôler ou restaurer : filtrez éventuellement une Année et/ou un Mois, puis cliquez sur « Lister archives GitHub » ou « Restaurer depuis GitHub ».'
                ]
            },
            {
                titre: 'Procédure F — Dialoguer avec Agent Contrôleur IA (AC) via « 🔄 Reformuler ▾ »',
                profils: ['ALL'],
                etapes: [
                    'Sur la Feuille 1, après avoir saisi ou généré votre fiche, cliquez sur « 🔄 Reformuler ▾ » juste à côté de « Générer la fiche ».',
                    'Pour améliorer un champ précis, choisissez « Alerte », « Recommandation », « Risque » ou « Reformuler tout » (chaque clic propose une formulation enrichie avec bouton Annuler).',
                    'Pour donner une consigne personnalisée (ex. « intègre le taux de conformité dans l\'alerte », « adopte un ton plus ferme »), choisissez « 💬 Proposer votre amélioration ».',
                    'Saisissez votre consigne dans le champ de dialogue puis cliquez sur « ✓ Valider » : AC restructure intelligemment le texte concerné et mémorise votre consigne active pour le reste de la session.'
                ]
            },
            {
                titre: 'Procédure G — Générer, dialoguer (« Proposer votre amélioration ») et valider un Rapport ou une Présentation (Word · PDF · PPTX)',
                profils: ['ALL'],
                etapes: [
                    'Depuis n\'importe laquelle des 5 feuilles, cliquez sur « 📄 Centre de rapports et présentation (Word-PDF-PPT) » (ou sur « Exporter Word », « Exporter PDF » ou « Exporter PPT » directement sur la Feuille 3).',
                    'Étape 1 — Choisissez la périodicité (7 types), le Modèle professionnel (7 modèles), la Forme (Synthèse / Détaillé / Suivi) et les dates via l\'Agenda Date début / Date fin (comparatif N vs N-1 calculé automatiquement). Vous pouvez aussi télécharger un modèle vierge ou importer une trame officielle de la Direction (.docx / .doc / .txt).',
                    'Étape 2 & 3 — Cliquez sur « Compiler les données & Prévisualiser » (ou directement sur « 💬 Proposer votre amélioration »). Dans l\'aperçu, vérifiez l\'Introduction (3 sous-sections), les 13 analyses chiffrées (%) associées aux graphiques, diagrammes et tableaux, et la Conclusion (3 sous-sections + feuille de route J+7/J+30/J+90).',
                    'Dialogue interactif IA — Cliquez sur « 💬 Proposer votre amélioration » : sélectionnez la zone ciblée (Tout le rapport, Adapter au modèle Direction importé, Introduction, Synthèse, Analyses %, Plan d\'action ou Conclusion), saisissez librement votre demande (ou cliquez sur une des 6 suggestions rapides) puis cliquez sur « ✅ Valider & Améliorer » (avec bouton « ↩ Annuler » si besoin).',
                    'Étape 4 — Cochez la case obligatoire de validation humaine (Visa Contrôle Permanent) puis cliquez sur « Valider & Générer Word » (.doc avec 6 graphiques HD), « Valider & Générer PDF » (.pdf vectoriel natif) ou « Valider & Générer PowerPoint » (.pptx jusqu\'à 17 slides modifiables).'
                ]
            },
            {
                titre: 'Procédure H — Configurer le Moteur IA Hybride Gemini / OpenAI / Groq (Admin)',
                profils: ['ADMIN'],
                etapes: [
                    'Connectez-vous avec le compte Administrateur (admin-siege) et ouvrez « 4. Gestion des accès ».',
                    'Cliquez sur le 5ᵉ onglet en haut : « 5. 🧠 Agent Contrôleur IA (AC) ».',
                    'Sélectionnez « Mode Hybride Cloud » → Fournisseur « Google Gemini » → Modèle « gemini-3.5-flash-lite » → collez votre clé API Google AI Studio (commençant par AQ. ou AIza).',
                    'Cliquez sur « Tester la connexion IA Cloud » pour vérifier le succès, cochez « Activer l\'option IA Cloud pour les 40 collaborateurs actifs » si souhaité, puis cliquez sur « Enregistrer & Synchroniser Firestore ».'
                ]
            },
            {
                titre: 'Procédure I — Activer et configurer la Dictée vocale (FR / Darija) sur PC portable, PC fixe, Kit ou Téléphone',
                profils: ['ALL'],
                etapes: [
                    '1) Sur PC portable Windows 10/11 (micro intégré ou kit) : vérifiez d\'abord qu\'aucune touche « micro barré » (F4, F7 ou F8) n\'est allumée en orange sur le clavier. Faites ensuite un clic droit sur l\'icône Haut-parleur 🔊 (en bas à droite) → « Ouvrir les paramètres de son » → section « Entrée » → « Propriétés du périphérique » → décochez « Désactiver », mettez le Volume à 100 %, puis cliquez à droite sur « Propriétés des périphériques supplémentaires » → onglet « Niveaux » → vérifiez que le haut-parleur n\'est pas barré en rouge et montez « Ampli microphone » à +10 dB / +20 dB. Revenez et cliquez sur « Démarrer le test » : la valeur doit dépasser 0 % (ex. 25 à 60 %).',
                    '2) Si vous branchez un kit filaire (prise jack Realtek) : dans « Realtek Audio Console » (barre de recherche Windows → taper « Realtek »), choisissez « Casque avec micro (Headset) » et non « Écouteurs simples ». Si le kit reste à 0 %, débranchez-le pour utiliser le micro intégré du PC portable ou branchez un casque USB / Bluetooth.',
                    '3) Confidentialité Windows & Chrome/Edge : dans la recherche Windows, ouvrez « Paramètres de confidentialité du microphone » et vérifiez que l\'accès est sur « Activé » (y compris pour les applications de bureau). Dans Chrome/Edge, cliquez sur l\'icône cadenas/réglages à gauche de l\'URL et vérifiez « Microphone : Autoriser ».',
                    '4) Sur PC fixe : branchez un casque USB, une webcam avec micro ou un kit Bluetooth — ou, si le PC fixe n\'a aucun microphone, suivez la Procédure J ci-dessous (« 📎 Importer un audio vocal » depuis votre téléphone).',
                    '5) Sur Téléphone / Tablette : ouvrez GA V2 directement dans Google Chrome (Android ou iPhone), autorisez le micro, dictez en Français ou en Darija, puis archivez — votre alerte se synchronise instantanément sur votre PC via Firestore Cloud V2.',
                    '6) Utilisation dans GA V2 (Feuille 1) : laissez le sélecteur sur « Audio IA Darija + FR (Recommandé) », cliquez sur « 🎤 Dictée vocale » (vérifiez la barre verte « ✓ Voix détectée ! »), parlez librement sans limite de durée, puis cliquez sur « ⏹ Arrêter & Transcrire » : Gemini insère vos tirets propres en français en 2 à 4 secondes.'
                ]
            },
            {
                titre: 'Procédure J — Importer et transcrire un audio vocal (WhatsApp / Téléphone) sur PC sans microphone',
                profils: ['ALL'],
                etapes: [
                    'Enregistrez votre constat librement sur votre téléphone (note vocale WhatsApp ou application Dictaphone) en Français, en Darija marocaine, en Arabe ou en mélange Darija + Français.',
                    'Transférez le fichier audio sur votre PC (WhatsApp Web, câble USB ou e-mail) — formats acceptés : .ogg, .opus, .m4a, .mp3, .wav, .webm, .aac, .amr (jusqu\'à 18 Mo, soit environ 20 à 30 minutes d\'audio).',
                    'Sur la Feuille 1 de GA V2, cliquez sur le bouton « 📎 Importer un audio vocal » à côté de « 🎤 Dictée vocale » et sélectionnez votre fichier audio.',
                    'Gemini détecte automatiquement la langue, affiche la transcription de contrôle et insère les tirets structurés en français dans le brouillon : cliquez ensuite sur « ⚡ Générer la Fiche de A à Z maintenant ».'
                ]
            }
        ],

        // =====================================================================
        // RUBRIQUE 6 : QUESTIONS FRÉQUENTES (FAQ)
        // =====================================================================
        faq: [
            {
                q: 'Comment fonctionne le bouton « 💬 Proposer votre amélioration » dans le Centre de rapports et présentation (Word-PDF-PPT) ?',
                profils: ['ALL'],
                r: 'Accessible depuis les 5 feuilles (dès l\'Étape 1 ou dans l\'Étape 3 Prévisualisation), ce bouton ouvre un espace de dialogue interactif multi-tours avec Agent Contrôleur IA (AC). Vous pouvez choisir la zone à améliorer (Tout le rapport, Adapter au modèle Direction importé, Introduction, Synthèse, Analyses %, Plan d\'action ou Conclusion), cliquer sur une suggestion rapide ou rédiger librement votre demande. L\'Agent IA met à jour le rapport en direct (avec bouton Annuler) et toutes vos améliorations sont exportées en Word, PDF et PowerPoint.'
            },
            {
                q: 'Les présentations de la Feuille Analyse (Word, PDF et PowerPoint) intègrent-elles tous les graphiques, diagrammes et pourcentages (%) ?',
                profils: ['ALL'],
                r: 'Oui ! Que vous passiez par « Exporter Word », « Exporter PDF », « Exporter PPT » ou le « Centre de rapports et présentation (Word-PDF-PPT) », les 3 formats intègrent l\'ensemble des 6 types de graphiques et diagrammes (4 jauges %, 2 anneaux État % & Risque %, barres empilées territoriales %, combiné chronologique Histogramme + 2 courbes %, Pareto processus % et barres contrôleurs %), tous les tableaux chiffrés en N (XX,X %), 13 analyses chiffrées détaillées, une Introduction en 3 sous-sections et une Conclusion en 3 sous-sections.'
            },
            {
                q: 'La dictée vocale accepte-t-elle la Darija marocaine mélangée au français ?',
                profils: ['ALL'],
                r: 'Oui ! Le mode « Audio IA Darija + FR (Recommandé) » ainsi que le bouton « 📎 Importer un audio vocal » utilisent Gemini Multimodal, qui comprend nativement la Darija marocaine, l\'Arabe, le Français et le mélange Darija + Français métier dans la même phrase, puis rédige directement des tirets propres en français professionnel. Le sélecteur propose aussi les modes navigateur « FR » et « Darija / Arabe (ar-MA) ».'
            },
            {
                q: 'Comment utiliser la dictée vocale sur un PC fixe sans microphone ou sur un PC portable avec/sans kit ?',
                profils: ['ALL'],
                r: 'Sur PC portable, le micro intégré fonctionne directement sans acheter de micro externe (pensez à vérifier que Windows affiche > 0 % dans Paramètres de son → Entrée → Tester votre microphone — voir Procédure I). Sur PC fixe sans microphone, enregistrez une note vocale sur votre téléphone (WhatsApp / Dictaphone) puis cliquez sur « 📎 Importer un audio vocal » (Procédure J), ou ouvrez GA V2 directement sur Chrome sur votre téléphone.'
            },
            {
                q: 'Pourquoi les textes numérotés (1., 2., 1), (1)...) s\'affichent-ils sur des lignes distinctes ?',
                profils: ['ALL'],
                r: 'GA V2 formate automatiquement les listes numérotées dans Objet, Alerte, Risque et Recommandation pour afficher chaque numéro sur sa propre ligne (dans la fiche, le panneau bleu, la BDD et les exports Word/PDF), tout en préservant intactes les dates (11/12/2026) et les valeurs décimales (12.5%).'
            },
            {
                q: 'Dans quel ordre sont classées les dates dans la Feuille 2 (BDD des alertes) ?',
                profils: ['ALL'],
                r: 'Les alertes sont toujours classées de la date la plus récente (tout en haut) vers la plus ancienne (en bas), puis par heure de création la plus récente en cas de même date, afin que vos nouvelles alertes soient visibles immédiatement.'
            },
            {
                q: 'Combien de lignes peut contenir le brouillon dans Agent Contrôleur IA (AC) ?',
                profils: ['ALL'],
                r: 'Il n\'y a aucune limite de nombre de lignes : vous pouvez écrire 2 tirets rapides comme 30 lignes détaillées (ou dicter librement au micro sans limite de durée). Plus vos faits chiffrés (montants, échantillons, dates, constats) sont précis, plus la fiche générée sera complète.'
            },
            {
                q: 'L\'Agent Contrôleur IA remplit-il ou modifie-t-il l\'« Avis du responsable / chef de centre » ?',
                profils: ['ALL'],
                r: 'Non, jamais. Par règle métier stricte de GA V2, le champ « Avis du responsable de l\'entité contrôlée » est exclusivement réservé à la saisie du chef de centre et reste toujours facultatif. Ni la génération, ni la reformulation, ni le dialogue IA ne touchent ce champ.'
            },
            {
                q: 'Suis-je obligé d\'utiliser l\'Agent IA pour remplir une fiche d\'alerte ?',
                profils: ['ALL'],
                r: 'Non. Vous conservez une liberté totale : vous pouvez saisir manuellement les 11 champs comme dans GA V1, générer la fiche par IA puis la retoucher manuellement, ou utiliser l\'IA uniquement pour un contrôle qualité, une reformulation ou une vérification de doublons.'
            },
            {
                q: 'Sur quelle période sont détectés les doublons et les récurrences ?',
                profils: ['ALL'],
                r: 'Sur l\'intégralité de l\'historique enregistré dans la BDD (toutes années confondues, sans aucune limitation à 20 ou 90 jours). Si une anomalie similaire existe déjà depuis 2 ou 3 ans sur le même centre, AC affiche le pourcentage de similarité et alerte sur les récurrences critiques en conseillant une mission d\'inspection / contrôle approfondi.'
            },
            {
                q: 'Comment fonctionne le bouton « Exporter PDF » sur les 5 feuilles et dans la Synthèse ?',
                profils: ['ALL'],
                r: 'GA V2 intègre un moteur PDF 1.4 natif 100 % autonome (sans CDN externe ni fenêtre d\'impression). Un clic sur « Exporter PDF » (ou « 📥 Télécharger en PDF (.pdf) ») télécharge immédiatement un vrai fichier .pdf mis en page A4 dans votre dossier Téléchargements, même derrière un pare-feu d\'entreprise ou hors-ligne.'
            },
            {
                q: 'GA V2 modifie-t-elle ou écrase-t-elle les données de GA V1 en production ?',
                profils: ['ALL'],
                r: 'Non, jamais. GA V2 utilise ses propres collections Firestore dédiées (ga_v2_alertes, ga_v2_alertes_partagees, ga_v2_actions_historique, ga_v2_ia_config...), sa propre base locale IndexedDB (GA_V2_HighCapacity_DB) et son propre dépôt privé d\'archives (FCI-APP/Gestion-des-alertes-V2-archives). Seuls les 41 comptes de connexion Firebase sont partagés. GA V1 reste 100 % intacte.'
            },
            {
                q: 'Puis-je cliquer directement sur « Archiver » juste après « Partager » sans ouvrir « Afficher les alertes » ?',
                profils: ['ALL'],
                r: 'Oui ! Dès que vous cliquez sur « Partager », la fiche reste remplie et le bouton « Archiver » passe aussitôt en vert « Archiver → BDD ✓ ». Cliquez directement dessus pour enregistrer l\'alerte dans la BDD Cloud V2 et vider la fiche. Le bouton « Afficher les alertes » reste disponible à côté pour suivre la situation des alertes reçues.'
            },
            {
                q: 'Qui peut modifier, faire un suivi ou supprimer une alerte existante ?',
                profils: ['ALL'],
                r: 'Uniquement les comptes du Siège (Admin, Directeur, Chefs de service), le créateur de l\'alerte, le contrôleur désigné et les contrôleurs de la région concernée. Pour les autres régions destinataires d\'une publication nationale, l\'alerte est consultable en lecture seule et les boutons Modifier, Suivi et Supprimer sont verrouillés.'
            },
            {
                q: 'Pourquoi le bouton « Publier » n\'apparaît-il pas sur mon compte contrôleur régional ?',
                profils: ['CONTROLEUR', 'ALL'],
                r: 'La diffusion nationale au réseau (toutes régions) est une prérogative exclusive de l\'Espace Siège. Les contrôleurs régionaux utilisent « Partager » (qui transmet au Siège et à leur région) puis directement « Archiver ».'
            },
            {
                q: 'Pourquoi le sous-onglet « Analyse nationale » est-il grisé sur un compte régional ?',
                profils: ['CONTROLEUR', 'ALL'],
                r: 'Par cloisonnement des données, les contrôleurs régionaux accèdent à « Analyse par centre » et « Analyse par région » sur leur périmètre. La vue consolidée nationale des 140 centres est réservée aux comptes du Siège.'
            },
            {
                q: 'Comment ouvrir une alerte reçue dans « Afficher les alertes » ?',
                profils: ['ALL'],
                r: 'Cliquez sur le bouton « Consulter la fiche » situé en dessous de chaque alerte dans « Afficher les alertes » (onglet Non lues ou Historique). La fiche complète se charge immédiatement et votre compteur personnel se décrémente.'
            },
            {
                q: 'Quelle est la différence entre « Réinitialiser » et « Vider » sur la Feuille 1 ?',
                profils: ['ALL'],
                r: '« Vider » efface uniquement le formulaire et les filtres de saisie à l\'écran. « Réinitialiser » (en haut à côté d\'Actualiser) remet à zéro l\'ensemble des compteurs et boutons personnels (Afficher les alertes, Publier, Partager, filtres et fiche) sans détruire la BDD globale des autres comptes.'
            },
            {
                q: 'Comment voir qui a modifié, suivi, supprimé ou exporté une alerte ?',
                profils: ['ALL'],
                r: 'Dans « 2. BDD des alertes », la 12e colonne « Historique des actions » liste les actions avec le nom d\'utilisateur pour chaque alerte active. Le bouton « Historique » en haut de la page affiche en plus le journal global complet, y compris les alertes supprimées et les exports de rapports/synthèses.'
            },
            {
                q: 'Quelle capacité offre le système d\'archivage Année/Mois V2 ?',
                profils: ['ALL'],
                r: 'En local, GA V2 utilise IndexedDB dédié (GA_V2_HighCapacity_DB) avec bascule automatique au-delà de 4 Mo. Sur GitHub, le dépôt privé dédié FCI-APP/Gestion-des-alertes-V2-archives classe les données dans archives/AAAA/MM/ avec auto-partitionnement automatique tous les 12 Mo (_part2.json, _part3.json... jusqu\'à 25 volumes par mois) et lecture Git Blobs API jusqu\'à 100 Mo par volume.'
            },
            {
                q: 'Le Guide d\'utilisation modifie-t-il mes données ?',
                profils: ['ALL'],
                r: 'Non, jamais. Cette feuille fonctionne strictement en consultation seule : aucune écriture locale, Firestore ou GitHub n\'est effectuée depuis le Guide.'
            }
        ],

        // =====================================================================
        // RUBRIQUE 7 : RÉSOLUTION DES PROBLÈMES
        // =====================================================================
        depannage: [
            {
                symptome: 'Le test microphone Windows affiche 0 % ou la barre verte du VU-mètre ne bouge pas (PC portable ou kit)',
                cause: 'Micro coupé par une touche clavier, muet caché dans les niveaux Windows, ampli micro à 0 dB, ou kit filaire reconnu comme « Écouteurs simples » par Realtek.',
                solution: '1) Vérifiez la touche micro barré du clavier (F4/F7/F8). 2) Clic droit sur 🔊 → Paramètres de son → Entrée → Propriétés du périphérique → Propriétés des périphériques supplémentaires → onglet Niveaux → décochez le muet rouge et montez Ampli microphone à +10/+20 dB. 3) Débranchez le kit pour tester le micro interne du PC portable (ou choisissez « Casque avec micro » dans Realtek). 4) En alternative sans micro, utilisez « 📎 Importer un audio vocal ».'
            },
            {
                symptome: 'La dictée navigateur (FR ou ar-MA) ne répond pas ou s\'interrompt sur le réseau d\'entreprise',
                cause: 'Le service vocal interne de Chrome/Edge (Web Speech API) est filtré par le pare-feu réseau.',
                solution: 'GA V2 intègre un coupe-circuit anti-ralentissement et bascule automatiquement vers « Audio IA Darija + FR (Recommandé) » qui enregistre 100 % localement puis transcrit via Gemini. Cliquez sur « 🎤 Dictée vocale », parlez, puis cliquez sur « ⏹ Arrêter & Transcrire ».'
            },
            {
                symptome: 'Mon audio importé (« 📎 Importer un audio vocal ») ou enregistré en Audio IA ne se transcrit pas',
                cause: 'Clé Gemini non encore active dans la session ou fichier supérieur à 18 Mo.',
                solution: 'Vérifiez que l\'Administrateur a bien enregistré et partagé la clé Gemini (AQ.) dans Feuille 4 → Onglet 5, faites Ctrl + F5, et assurez-vous que le fichier audio fait moins de 18 Mo (.ogg, .m4a, .mp3, .wav).'
            },
            {
                symptome: 'Un nouveau bouton (Agent IA, Reformuler, Exporter PDF, Centre de rapports et présentation (Word-PDF-PPT), Importer audio...) n\'apparaît pas après une mise à jour',
                cause: 'Le navigateur affiche une ancienne version enregistrée en cache.',
                solution: 'Appuyez sur Ctrl + F5 (ou videz le cache puis rechargez) pour charger immédiatement la dernière version publiée sur GitHub Pages.'
            },
            {
                symptome: 'L\'IA Générative Cloud (Gemini) affiche un échec de connexion lors du test Admin',
                cause: 'Clé API Google AI Studio incorrecte, modèle obsolète (ex. gemini-2.0) ou quota dépassé.',
                solution: 'Dans Feuille 4 → Onglet 5, vérifiez que le modèle est « gemini-3.5-flash-lite » (compatible avec les nouvelles clés AQ.), cliquez sur « Tester la connexion IA Cloud » puis « Enregistrer & Synchroniser Firestore ». En attendant, le Moteur Expert Barid intégré assure automatiquement la continuité.'
            },
            {
                symptome: 'Une consigne personnalisée dans « 💬 Proposer votre amélioration » semble ignorée sur une nouvelle génération',
                cause: 'La consigne n\'a pas été validée ou la session de l\'onglet a été fermée.',
                solution: 'Cliquez bien sur le bouton « ✓ Valider » après avoir saisi votre proposition : une puce verte apparaît dans la barre des consignes actives et s\'applique automatiquement sur la génération, les exemples et la reformulation.'
            },
            {
                symptome: 'Message « Veuillez d\'abord cliquer sur Partager avant d\'Archiver »',
                cause: 'Tentative d\'archivage direct d\'une nouvelle alerte non encore partagée.',
                solution: 'Cliquez d\'abord sur « Partager » (le bouton Archiver passe aussitôt en vert « Archiver → BDD ✓ »), puis cliquez directement sur « Archiver → BDD ✓ ».'
            },
            {
                symptome: 'Les boutons Modifier, Suivi et Supprimer sont verrouillés (grisés)',
                cause: 'Vous consultez une alerte publiée par une autre région et votre compte n\'est ni Siège, ni créateur, ni de la région de l\'alerte.',
                solution: 'Comportement normal de sécurité (lecture seule). Seuls le Siège, le créateur, le contrôleur concerné et sa région peuvent éditer ou supprimer cette alerte.'
            },
            {
                symptome: 'Erreur HTTP 401 / 403 lors de l\'archivage ou du listing GitHub Année/Mois V2',
                cause: 'Token GitHub absent, expiré ou sans permission Contents : Read and write sur FCI-APP/Gestion-des-alertes-V2-archives.',
                solution: 'Régénérez un Fine-grained Token limité à FCI-APP/Gestion-des-alertes-V2-archives (Contents : Read and write) puis cliquez sur BDD → Archives Année/Mois → Configurer Token GitHub.'
            },
            {
                symptome: 'Une alerte archivée par un collègue n\'apparaît pas encore dans ma BDD',
                cause: 'Délai réseau temporaire ou onglet resté en veille.',
                solution: 'Cliquez sur « Actualiser » (la synchronisation automatique s\'exécute aussi toutes les 10 secondes dès que l\'onglet est actif).'
            },
            {
                symptome: 'Redirection automatique vers la page de connexion',
                cause: 'Session Firebase expirée ou compte suspendu par l\'Administrateur.',
                solution: 'Reconnectez-vous via login.html. Si le message indique une licence désactivée, contactez l\'Administrateur (admin-siege).'
            }
        ],

        // =====================================================================
        // RUBRIQUE 8 : BONNES PRATIQUES & SÉCURITÉ
        // =====================================================================
        bonnesPratiques: [
            {
                titre: 'Sécurité des accès, clés IA & confidentialité',
                points: [
                    'Ne partagez jamais votre mot de passe personnel, votre clé API Gemini/OpenAI ni votre Fine-grained Token GitHub par messagerie ou email.',
                    'Utilisez toujours le bouton « Déconnexion » en bas de la barre latérale sur un poste partagé.',
                    'Limitez toujours le Token GitHub V2 au seul dépôt privé FCI-APP/Gestion-des-alertes-V2-archives avec le droit minimal Contents (Read and write).'
                ]
            },
            {
                titre: 'Qualité des fiches, usage responsable de l\'IA & suivi',
                points: [
                    'Relisez systématiquement les champs générés ou reformulés par Agent Contrôleur IA avant de cliquer sur « Partager » puis « Archiver » : le contrôleur reste toujours responsable du constat.',
                    'Laissez toujours le champ « Avis du responsable de l\'entité contrôlée » à la saisie exclusive du chef de centre (facultatif, jamais rédigé par l\'IA).',
                    'Lors d\'un recontrôle, utilisez le bouton « Aide suivi 2ᵉ contrôle » puis « Suivi » (et non une nouvelle alerte isolée) afin d\'alimenter correctement le compteur Suivi (2ᵉ contrôle) et la traçabilité.'
                ]
            },
            {
                titre: 'Validation des rapports, Sauvegarde & Gouvernance V2',
                points: [
                    'Dans le Centre de rapports et présentation (Word-PDF-PPT), vérifiez toujours l\'aperçu N vs N-1 et apposez votre Visa de validation humaine avant tout export Word, PDF ou PowerPoint.',
                    'Effectuez un archivage complet mensuel (« Archiver toute la BDD (Année/Mois) ») depuis un poste Siège vers FCI-APP/Gestion-des-alertes-V2-archives.',
                    'Avant toute opération administrative sensible dans Feuille 4, créez un point de sauvegarde Cloud dans l\'Onglet 2 (ga_v2_backups).'
                ]
            }
        ]
    };
})();
