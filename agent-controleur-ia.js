/**
 * ============================================================================
 * AGENT CONTRÔLEUR IA (AC) — NOYAU UNIVERSEL D'INTELLIGENCE MÉTIER (PLUG & PLAY)
 * ============================================================================
 * Module autonome et réutilisable pour :
 *   - GA V2 (Contrôle Permanent — Gestion des Alertes)
 *   - FCI (Contrôle Interne — Fiches de Contrôle Interne, sur activation)
 *   - Futures applications d'Audit Interne (FRAP) et Missions d'Inspection
 *
 * Barid Al-Maghrib — Direction Contrôle Générale — Division Contrôle Permanent
 * Créateur & Porteur du projet : AIT BABA ISMAIL (Contrôleur Permanent — Région Marrakech)
 *
 * Architecture Hybride :
 *   - Niveau 1 (actif par défaut, 0 coût, 0 clé API, 100 % hors ligne) :
 *     Moteur Expert Métier Barid Al-Maghrib intégré (8 domaines postaux/financiers,
 *     parseur de brouillons en tirets, extracteur d'entités sur 140 centres,
 *     scoring de risque, recommandations SMART, audit qualité, doublons/récurrences,
 *     suivi 2e contrôle, synthèses multi-niveaux & coach Q&R).
 *   - Niveau 2 (optionnel, configurable par l'Administrateur) :
 *     Connecteur IA Générative Cloud (Google Gemini / OpenAI) avec bascule automatique
 *     et transparente vers le Moteur Expert intégré en cas d'absence de clé ou coupure réseau.
 * ============================================================================
 */
(function (globalScope) {
    'use strict';

    // =========================================================================
    // 1. IDENTITÉ OFFICIELLE & PROFILS MULTI-APPLICATIONS (PLUG & PLAY)
    // =========================================================================

    const IDENTITY = Object.freeze({
        code: 'AC',
        nom: 'Agent Contrôleur (AC)',
        nomComplet: 'Agent Contrôleur IA (AC)',
        sousTitre: 'Copilote Universel IA · Contrôle · Audit · Inspection',
        avatarPath: 'Agent_Controleur_AC_Barid_Al_Maghrib.jpg',
        entite: 'Barid Al-Maghrib — Direction Contrôle Générale — Division Contrôle Permanent',
        porteur: 'AIT BABA ISMAIL — Contrôleur Permanent, Région Marrakech',
        version: '2.0.0'
    });

    const PROFILES = Object.freeze({
        GA_V2: {
            id: 'GA_V2',
            nom: 'Gestion Des Alertes (GA) V2',
            domaine: 'Contrôle Permanent',
            typeDocument: "Fiche d'Alerte",
            champs: [
                'dateAlerte', 'regionConcernee', 'centreConcerne', 'controleur',
                'etatAlerte', 'objet', 'description', 'niveauRisque',
                'risqueIdentifie', 'recommandation', 'avisResponsable'
            ]
        },
        FCI: {
            id: 'FCI',
            nom: 'Fiches de Contrôle Interne (FCI)',
            domaine: 'Contrôle Interne',
            typeDocument: 'Fiche de Contrôle Interne',
            champs: [
                'dateControle', 'region', 'entite', 'controleur', 'statut',
                'objet', 'constat', 'niveauConformite', 'risque', 'recommandation', 'reponseEntite'
            ]
        },
        AUDIT: {
            id: 'AUDIT',
            nom: 'Audit Interne (FRAP)',
            domaine: 'Audit Interne',
            typeDocument: "Feuille de Révélation et d'Analyse de Problème (FRAP)",
            champs: [
                'dateMission', 'region', 'entite', 'auditeur', 'statut',
                'probleme', 'fait', 'cause', 'consequence', 'recommandation', 'commentaireAudite'
            ]
        },
        INSPECTION: {
            id: 'INSPECTION',
            nom: "Missions d'Inspection",
            domaine: 'Inspection Générale',
            typeDocument: "Constat d'Inspection",
            champs: [
                'dateInspection', 'region', 'entite', 'inspecteur', 'statut',
                'objet', 'constatFactuel', 'criticite', 'enjeuFinancier', 'mesureConservatoire', 'pvContradictoire'
            ]
        }
    });

    // =========================================================================
    // 2. RÉFÉRENTIEL COMPLET : 10 DIRECTIONS RÉGIONALES + SIÈGE & 140+ CENTRES
    // =========================================================================

    const CENTRES_PAR_REGION = {
        CASA: [
            'PNC', 'CNA', 'CASA COMPLEXE MOHAMMED 5 CD', 'CASA HAY HASSANI CD', 'CASA HAY MESSALA CD',
            'CASA HAY MOHAMMADI CD', 'CASA BONDANG CTD', 'CASA EL AZZHAR CD', 'CASA SIDI MOUMEN CD',
            'CASA SIDI OUTHMANE CD', 'BOUSSKOURA CD', 'AIN HARROUDA CLD', 'TIT MELLILCLD',
            'AGENCE MESSAGERIE AVENUE DES FAR', 'CPX', 'CASA SOUKRATE AM', 'AIN SEBAA PLAGE AM',
            'MOHAMMADIA CCC', 'MOHAMMADIA AM', 'BEN SLIMANE CLD', 'BOUZNIKA CLD', 'DAR BOUAZZA CLD',
            'AGENCE COURRIER CASA BONDANG', 'CASA BONDANG CM', 'SERVICE OPERATION REGIONAL CASA',
            'SERVICE SUPPORT REGIONAL CASA'
        ],
        RABAT: [
            'RABAT CM', 'RABAT CTD', 'RABAT IRRFANE', 'TEMARA CD', 'TEMARA AM',
            'KENITRA CD', 'KENITRA AM', 'KENITRA CM', 'SALE AM', 'SALE CD',
            'SALE EL JADIDA CD', 'SALE EL JADIDA CM', 'SOUK LARBAA DU GHARB CLD', 'SIDI SLIMANE CLD',
            'OUAZZANE CLD', 'SIDI KACEM CD', 'TIFFELT CLD', 'KHEMISSAT CD',
            'SERVICE OPERATION REGIONAL RABAT', 'SERVICE SUPPORT REGIONAL RABAT'
        ],
        SETTAT: [
            'BENI MELLAL CCC', 'BERRECHID CCC', 'LHOURIBGA CCC', 'SETTAT CCC', 'SETTAT CD',
            'EL JADIDA CM', 'EL JADIDA CD', 'DEROUA OULED ZIANE CLD', 'OUED ZEM CLD',
            'FKIH BEN SALEH CLD', 'SOUK SEBT OULED NEMA CLD', 'KASBAT TADLA CLD',
            'SERVICE OPERATION REGIONAL SETTAT', 'SERVICE SUPPORT REGIONAL SETTAT'
        ],
        MARRAKECH: [
            'MARRAKECH CTD', 'MARRAKECH CM', 'MARRAKECH SYBA CD', 'AGENCE MESSAGERIE GUELIZ MARRAKECH',
            'ESSAOUIRA CCC', 'SAFI CD', 'SAFI CM', 'EL KELAA DES SERAGHNAS CCC',
            'OUARZAZATE CCC', 'TINEGIR CLD', 'BENGUERIR CLD', 'EL YOUSSOUFIA CLD',
            'SERVICE OPERATION REGIONAL MARRAKECH', 'SERVICE SUPPORT REGIONAL MARRAKECH'
        ],
        AGADIR: [
            'AGADIR CTD', 'AGADIR CM', 'AGADIR AM', 'INEZEGANE CD', 'AIT MELLOUL CD',
            'OULED TAIMA CLD', 'TAROUDANT CCC', 'TIZNIT CCC', 'GUELMIM CCC', 'TANTAN CLD',
            'SERVICE OPERATION REGIONAL AGADIR', 'SERVICE SUPPORT REGIONAL AGADIR'
        ],
        TANGER: [
            'TANGER AM', 'TANGER CM', 'TANGER CD', 'TETOUAN CD', 'TETOUAN AM',
            'TETOUAN CCC', 'KSAR LAKBIR CD', 'ARACHE CCC',
            'SERVICE OPERATION REGIONAL TANGER', 'SERVICE SUPPORT REGIONAL TANGER'
        ],
        FES: [
            'FES AM', 'FES CM', 'FES CTD', 'EL HOUCEIMA CLD', 'SEFFROU CLD',
            'TAZA CLD', 'TAZA CM', 'GUERCIF CLD',
            'SERVICE OPERATION REGIONAL FES', 'SERVICE SUPPORT REGIONAL FES'
        ],
        MEKNES: [
            'MEKNES CD', 'MEKNES AM', 'MEKNES CM', 'AZEROU CLD', 'MIDELT CLD',
            'ERRACHIDIA CD', 'SERVICE OPERATION REGIONAL MEKNES', 'SERVICE SUPPORT REGIONAL MEKNES'
        ],
        LAAYOUNE: [
            'DAKHLA AM', 'DAKHLA CLD', 'ESSEMARA CLD', 'LAAYOUNE CCC', 'LAAYOUNE AM',
            'LAAYOUNE AM PORT (En cours de création)', 'BOUJDOUR AM (En cours de création)',
            'GUERGURATE AM (En cours de création)', 'SERVICE OPERATION REGIONAL LAAYOUNE',
            'SERVICE SUPPORT REGIONAL LAAYOUNE'
        ],
        OUEJDA: [
            'OUEJDA CD', 'OUEJDA AM', 'OUEJDA CM', 'BERKANE CD', 'BERKANE AM',
            'NADOR CD', 'NADOR AM', 'NADOR CM', 'TAOURIRTE CLD',
            'SERVICE OPERATION REGIONAL OUJEDA', 'SERVICE SUPPORT REGIONAL OUJEDA'
        ],
        SIEGE: [
            'chef service-001', 'chef service-002', 'chef service-003', 'chef service-004', 'chef service-005'
        ]
    };

    const REGION_LABELS = {
        SIEGE: 'Siège',
        CASA: 'Casablanca',
        SETTAT: 'Settat',
        RABAT: 'Rabat',
        TANGER: 'Tanger',
        MARRAKECH: 'Marrakech',
        AGADIR: 'Agadir',
        FES: 'Fès',
        MEKNES: 'Meknès',
        LAAYOUNE: 'Laâyoune',
        OUEJDA: 'Oujda'
    };

    // Alias courants (orthographes terrain / dictée vocale -> code officiel)
    const REGION_ALIASES = {
        casablanca: 'CASA', casa: 'CASA', mohammadia: 'CASA', mohammedia: 'CASA',
        bouskoura: 'CASA', benslimane: 'CASA', 'ben slimane': 'CASA', bouznika: 'CASA',
        rabat: 'RABAT', temara: 'RABAT', kenitra: 'RABAT', sale: 'RABAT', khemissat: 'RABAT', khemisset: 'RABAT', tiffelt: 'RABAT', tiflet: 'RABAT',
        settat: 'SETTAT', 'beni mellal': 'SETTAT', berrechid: 'SETTAT', khouribga: 'SETTAT', lhouribga: 'SETTAT', 'el jadida': 'SETTAT', 'oued zem': 'SETTAT',
        marrakech: 'MARRAKECH', essaouira: 'MARRAKECH', safi: 'MARRAKECH', ouarzazate: 'MARRAKECH', tinghir: 'MARRAKECH', tinegir: 'MARRAKECH', benguerir: 'MARRAKECH', youssoufia: 'MARRAKECH', kelaa: 'MARRAKECH',
        agadir: 'AGADIR', inezgane: 'AGADIR', inezegane: 'AGADIR', 'ait melloul': 'AGADIR', taroudant: 'AGADIR', tiznit: 'AGADIR', guelmim: 'AGADIR', tantan: 'AGADIR', 'tan-tan': 'AGADIR',
        tanger: 'TANGER', tetouan: 'TANGER', larache: 'TANGER', arache: 'TANGER', 'ksar el kebir': 'TANGER', 'ksar lakbir': 'TANGER',
        fes: 'FES', fezz: 'FES', 'al hoceima': 'FES', 'el houceima': 'FES', hoceima: 'FES', sefrou: 'FES', seffrou: 'FES', taza: 'FES', guercif: 'FES',
        meknes: 'MEKNES', azrou: 'MEKNES', azerou: 'MEKNES', midelt: 'MEKNES', errachidia: 'MEKNES',
        laayoune: 'LAAYOUNE', dakhla: 'LAAYOUNE', smara: 'LAAYOUNE', essemara: 'LAAYOUNE', boujdour: 'LAAYOUNE', guerguerat: 'LAAYOUNE', guergurate: 'LAAYOUNE',
        oujda: 'OUEJDA', ouejda: 'OUEJDA', oujeda: 'OUEJDA', berkane: 'OUEJDA', nador: 'OUEJDA', taourirt: 'OUEJDA', taourirte: 'OUEJDA',
        siege: 'SIEGE'
    };

    const CENTRE_SPELLING_NORMALIZATIONS = [
        [/\bkhouribga\b/g, 'lhouribga'],
        [/\bal\s*hoceima\b/g, 'el houceima'],
        [/\bhoceima\b/g, 'el houceima'],
        [/\blarache\b/g, 'arache'],
        [/\bazrou\b/g, 'azerou'],
        [/\bsmara\b/g, 'essemara'],
        [/\btinghir\b/g, 'tinegir'],
        [/\btaourirt\b/g, 'taourirte'],
        [/\boujda\b/g, 'ouejda'],
        [/\bsefrou\b/g, 'seffrou'],
        [/\btiflet\b/g, 'tiffelt'],
        [/\bkhemisset\b/g, 'khemissat'],
        [/\binezgane\b/g, 'inezegane'],
        [/\bgueliz\b/g, 'gueliz'],
        [/\btit\s+mellil\b/g, 'tit mellilcld'],
        [/\bksar\s+el\s+kebir\b/g, 'ksar lakbir'],
        [/\bmohammedia\b/g, 'mohammadia'],
        [/\bguerguerat\b/g, 'guergurate']
    ];

    // =========================================================================
    // 3. BASE DE CONNAISSANCES MÉTIER BARID AL-MAGHRIB (8 DOMAINES EXPERTS)
    // =========================================================================

    const KNOWLEDGE_DOMAINS = [
        {
            id: 'CAISSE_ENCAISSES',
            label: 'Caisse & Encaisses (Financier)',
            familleRisque: 'Financier / Caisse',
            baseScore: 72,
            keywords: [
                'caisse', 'encaisse', 'deficit', 'manquant', 'ecart', 'excedent', 'coffre',
                'solde comptable', 'especes', 'numeraires', 'versement', 'fonds de caisse',
                'arrete comptable', 'arrete de caisse', 'detournement', 'billetage', 'tresorerie',
                'inopine', 'inventaire caisse', 'reliquat', 'decaissement'
            ],
            objetTemplate: (ctx) => {
                const amt = ctx.montantFormate ? ` (${ctx.montantFormate})` : '';
                if (/deficit|manquant|detournement/i.test(ctx.norm)) {
                    const extra = /double signature|signature/i.test(ctx.norm) ? ' et défaut de double signature au guichet' : '';
                    return `Déficit de caisse non justifié${amt}${extra}`;
                }
                if (/excedent/i.test(ctx.norm)) {
                    return `Excédent de caisse non justifié${amt} lors du contrôle des encaisses`;
                }
                return `Écart d'encaisse et irrégularité de gestion de caisse${amt}`;
            },
            risqueText: (ctx) => {
                const extras = [];
                if (/double signature|separation/i.test(ctx.norm)) {
                    extras.push('non-conformité majeure aux procédures de contrôle interne et de séparation des tâches');
                }
                if (/justificatif|bordereau|piece/i.test(ctx.norm)) {
                    extras.push("rupture de la piste d'audit et défaut de justification des écritures comptables");
                }
                const tail = extras.length ? `, ${extras.join(' et ')}` : '';
                return `Risque financier direct (détournement ou erreur d'imputation non détectée), atteinte à la fiabilité des arrêtés comptables${tail}.`;
            },
            recommandationText: (ctx, delai) => {
                const steps = [];
                if (/pv|proces[- ]verbal/i.test(ctx.norm)) {
                    steps.push('Procéder immédiatement à la régularisation comptable sur la base du PV contradictoire');
                } else {
                    steps.push("Établir immédiatement un procès-verbal contradictoire d'inventaire et engager la régularisation comptable");
                }
                steps.push('instaurer un double comptage journalier visé par le chef de centre');
                if (/double signature|signature/i.test(ctx.norm)) {
                    steps.push('rétablir strictement la double signature guichet');
                } else {
                    steps.push('renforcer le rapprochement quotidien entre solde comptable et encaisse physique');
                }
                steps.push(`et programmer un contrôle de suivi (2e contrôle) sous ${delai}.`);
                return steps.join(', ').replace(', et ', ' et ');
            }
        },
        {
            id: 'GUICHET_CONFORMITE',
            label: 'Guichet & Conformité Procédurale',
            familleRisque: 'Conformité / Contrôle Interne',
            baseScore: 58,
            keywords: [
                'double signature', 'signature', 'guichet', 'bordereau', 'justificatif', 'piece justificative',
                'mandat', 'paiement', 'delegation', 'habilitation', 'separation des taches', 'visa',
                'procedure', 'conformite', 'non-conformite', 'quittance', 'recu', 'operation guichet',
                'identite', 'cin', 'kyc', 'lcb', 'blanchiment'
            ],
            objetTemplate: (ctx) => {
                if (/double signature/i.test(ctx.norm)) {
                    return 'Défaut de double signature réglementaire sur les opérations de guichet';
                }
                if (/justificatif|bordereau|piece/i.test(ctx.norm)) {
                    return 'Absence de pièces justificatives et bordereaux sur les opérations de guichet';
                }
                return 'Non-conformité aux procédures de contrôle interne et de validation au guichet';
            },
            risqueText: () => "Risque de non-conformité réglementaire, de validation unilatérale d'opérations sensibles (atteinte à la séparation des tâches) et d'exposition financière ou contentieuse en cas de contestation.",
            recommandationText: (ctx, delai) => `Rappeler formellement les règles de double signature et de contrôle hiérarchique à l'ensemble des agents guichet, procéder à la mise en conformité des pièces manquantes sous la responsabilité du chef de centre et réaliser une vérification par sondage (2e contrôle) sous ${delai}.`
        },
        {
            id: 'AMANA_COLIS_COURRIER',
            label: 'Amana, Colis, Recommandés & Distribution',
            familleRisque: 'Opérationnel / Postal',
            baseScore: 54,
            keywords: [
                'amana', 'colis', 'recommande', 'courrier', 'instance', 'distribution', 'facteur',
                'livraison', 'retard', 'perte', 'avarie', 'crbt', 'contre-remboursement', 'contre remboursement',
                'sac postal', 'depeche', 'tri', 'flashage', 'scan', 'suivi postal', 'envois', 'envoi',
                'messagerie', 'expedition', 'stockage colis', 'retour expediteur'
            ],
            objetTemplate: (ctx) => {
                if (/crbt|contre[- ]remboursement/i.test(ctx.norm)) {
                    return 'Irrégularité sur le traitement et le reversement des envois CRBT (Amana / Colis)';
                }
                if (/perte|manquant|disparition/i.test(ctx.norm)) {
                    return 'Perte ou défaut de traçabilité sur des envois Amana / Recommandés';
                }
                if (/retard|instance|souffrance/i.test(ctx.norm)) {
                    return 'Retard de distribution et cumul d\'envois en instance (Amana / Courrier recommandé)';
                }
                return 'Anomalie opérationnelle de traitement et de traçabilité postale (Amana / Courrier)';
            },
            risqueText: (ctx) => {
                if (/crbt|contre[- ]remboursement/i.test(ctx.norm)) {
                    return "Risque financier direct lié aux fonds CRBT non reversés, risque d'indemnisation client et atteinte à la qualité de service Amana.";
                }
                return "Risque opérationnel de perte ou d'avarie d'envois, dégradation des délais réglementaires de distribution, réclamations clients, pénalités contractuelles et atteinte à l'image de Barid Al-Maghrib.";
            },
            recommandationText: (ctx, delai) => `Effectuer un inventaire exhaustif des envois en instance et fiabiliser immédiatement le flashage systématique à chaque étape de prise en charge, apurer les retards sous la supervision du chef de centre et effectuer un contrôle de suivi (2e contrôle) sous ${delai}.`
        },
        {
            id: 'VALEURS_FIDUCIAIRES',
            label: 'Valeurs Fiduciaires & Stocks',
            familleRisque: 'Financier / Valeurs',
            baseScore: 62,
            keywords: [
                'timbre', 'timbres', 'valeur fiduciaire', 'valeurs fiduciaires', 'carnet', 'vignette',
                'stock', 'inventaire stock', 'emballage', 'enveloppe pretimbree', 'cachet', 'griffe'
            ],
            objetTemplate: (ctx) => {
                const amt = ctx.montantFormate ? ` (${ctx.montantFormate})` : '';
                return `Écart d'inventaire ou défaut de maîtrise des valeurs fiduciaires et stocks${amt}`;
            },
            risqueText: () => "Risque financier de perte ou de détournement de valeurs fiduciaires, défaut de fiabilité de la comptabilité matières et absence de suivi des approvisionnements.",
            recommandationText: (ctx, delai) => `Réaliser un inventaire physique contradictoire complet des valeurs fiduciaires, mettre à jour le registre des entrées/sorties visé hebdomadairement par le chef de centre et programmer un contrôle de conformité sous ${delai}.`
        },
        {
            id: 'SECURITE_PHYSIQUE',
            label: 'Sécurité Physique, Vidéosurveillance & Coffre',
            familleRisque: 'Sécurité / Sûreté',
            baseScore: 68,
            keywords: [
                'camera', 'videosurveillance', 'video', 'alarme', 'securite', 'cle', 'cles',
                'combinaison', 'serrure', 'porte blindee', 'sas', 'transport de fonds', 'extincteur',
                'incendie', 'acces local', 'acces coffre', 'intrusion', 'gardiennage', 'enregistreur', 'dvr'
            ],
            objetTemplate: (ctx) => {
                if (/camera|video|enregistreur|dvr/i.test(ctx.norm)) {
                    return 'Défaillance du dispositif de vidéosurveillance au niveau du centre';
                }
                if (/cle|combinaison|coffre/i.test(ctx.norm)) {
                    return "Non-respect des règles de sécurité d'accès au coffre et de gestion des clés";
                }
                return 'Défaillance du dispositif de sécurité physique et de sûreté du centre';
            },
            risqueText: () => "Risque majeur de sûreté des personnes, des fonds et des valeurs, vulnérabilité face aux actes de malveillance et impossibilité d'exploitation probante en cas d'incident.",
            recommandationText: (ctx, delai) => `Déclarer immédiatement l'incident auprès des services techniques et de sûreté compétents, appliquer des mesures compensatoires immédiates (restriction d'accès, renforcement de la garde / double détention des clés) et vérifier la remise en état opérationnelle sous ${delai}.`
        },
        {
            id: 'SI_TRACABILITE',
            label: "Systèmes d'Information, Accès & Traçabilité",
            familleRisque: 'SI / Fraude & Traçabilité',
            baseScore: 64,
            keywords: [
                'mot de passe', 'identifiant', 'compte partage', 'partage de compte', 'profil si',
                'logiciel', 'application', 'systeme', 'reseau', 'informatique', 'poste', 'session ouverte',
                'acces non revoque', 'journal', 'log', 'saisie tardive', 'sauvegarde', 'habilitation si'
            ],
            objetTemplate: (ctx) => {
                if (/mot de passe|identifiant|compte partage|session/i.test(ctx.norm)) {
                    return "Partage d'identifiants SI et défaut de traçabilité individuelle des opérations";
                }
                return "Anomalie de sécurité d'accès au Système d'Information et de traçabilité";
            },
            risqueText: () => "Risque de fraude interne non imputable, perte de non-répudiation des opérations enregistrées dans le SI et violation de la politique de sécurité des systèmes d'information (PSSI).",
            recommandationText: (ctx, delai) => `Imposer immédiatement le renouvellement des mots de passe, révoquer tout accès inactif ou partagé auprès de la DSI, rappeler la stricte individualisation des sessions au chef de centre et contrôler les journaux d'accès sous ${delai}.`
        },
        {
            id: 'QUALITE_RELATION_CLIENT',
            label: 'Qualité de Service & Relation Client',
            familleRisque: 'Image / Qualité de Service',
            baseScore: 38,
            keywords: [
                'reclamation', 'client', 'accueil', 'file d attente', 'affichage', 'tarif',
                'horaire', 'fermeture anticipee', 'proprete', 'signaletique', 'qualite de service', 'satisfaction'
            ],
            objetTemplate: () => 'Manquement aux standards de qualité de service et de prise en charge client',
            risqueText: () => "Risque d'insatisfaction client, hausse des réclamations formelles et atteinte à l'image de marque de Barid Al-Maghrib.",
            recommandationText: (ctx, delai) => `Mettre en conformité immédiatement l'affichage et l'organisation de l'accueil guichet, traiter les réclamations en souffrance sous la responsabilité du chef de centre et vérifier l'amélioration lors d'un suivi sous ${delai}.`
        },
        {
            id: 'GOUVERNANCE_ARCHIVAGE',
            label: 'Gouvernance, Registres & Archivage',
            familleRisque: 'Gouvernance / Conformité',
            baseScore: 44,
            keywords: [
                'registre', 'archivage', 'archive', 'classement', 'suivi', 'recommandation non appliquee',
                'recidive', 'absence de controle', 'chef de centre', 'pilotage', 'reporting', 'cahier'
            ],
            objetTemplate: () => 'Insuffisance de tenue des registres réglementaires et de supervision hiérarchique',
            risqueText: () => "Risque de perte de traçabilité documentaire, affaiblissement du dispositif de contrôle de 1er niveau et persistance d'anomalies non corrigées.",
            recommandationText: (ctx, delai) => `Mettre à jour et viser l'ensemble des registres et classeurs réglementaires, formaliser un calendrier de contrôle de 1er niveau par le chef de centre et vérifier la mise en œuvre effective sous ${delai}.`
        }
    ];

    // =========================================================================
    // 4. CONFIGURATION HYBRIDE (LOCAL + FIRESTORE ga_v2_ia_config)
    // =========================================================================

    const HYBRID_STORAGE_KEY = 'ga_v2_ac_hybrid_config_v1';
    const IA_CONFIG_COLLECTION = 'ga_v2_ia_config';

    const DEFAULT_HYBRID_CONFIG = {
        mode: 'EXPERT_LOCAL', // 'EXPERT_LOCAL' | 'HYBRID_CLOUD'
        provider: 'GEMINI',   // 'GEMINI' | 'OPENAI'
        model: 'gemini-2.0-flash',
        apiKey: '',
        shareWithCollaborators: false,
        temperature: 0.2,
        updatedAt: '',
        updatedBy: ''
    };

    const runtimeState = {
        activeProfile: 'GA_V2',
        hybridConfig: Object.assign({}, DEFAULT_HYBRID_CONFIG),
        cloudConfigLoaded: false,
        lastEngineUsed: 'MOTEUR_EXPERT_BARID'
    };

    function loadLocalHybridConfig() {
        try {
            if (typeof localStorage === 'undefined') return Object.assign({}, DEFAULT_HYBRID_CONFIG);
            const raw = localStorage.getItem(HYBRID_STORAGE_KEY);
            if (!raw) return Object.assign({}, DEFAULT_HYBRID_CONFIG);
            const parsed = JSON.parse(raw);
            return Object.assign({}, DEFAULT_HYBRID_CONFIG, parsed || {});
        } catch (e) {
            return Object.assign({}, DEFAULT_HYBRID_CONFIG);
        }
    }

    function saveLocalHybridConfig(cfg) {
        const merged = Object.assign({}, DEFAULT_HYBRID_CONFIG, cfg || {});
        runtimeState.hybridConfig = merged;
        try {
            if (typeof localStorage !== 'undefined') {
                localStorage.setItem(HYBRID_STORAGE_KEY, JSON.stringify(merged));
            }
        } catch (e) {}
        return merged;
    }

    runtimeState.hybridConfig = loadLocalHybridConfig();

    // Helpers Firestore REST autonomes (compatibles avec window.GAAuth)
    function fsValToJs(val) {
        if (!val || typeof val !== 'object') return null;
        if ('stringValue' in val) return val.stringValue;
        if ('booleanValue' in val) return Boolean(val.booleanValue);
        if ('integerValue' in val) return Number(val.integerValue);
        if ('doubleValue' in val) return Number(val.doubleValue);
        if ('nullValue' in val) return null;
        if ('mapValue' in val) {
            const out = {};
            const fields = (val.mapValue && val.mapValue.fields) || {};
            Object.keys(fields).forEach((k) => { out[k] = fsValToJs(fields[k]); });
            return out;
        }
        return null;
    }

    function jsToFsVal(v) {
        if (v === null || v === undefined) return { nullValue: null };
        if (typeof v === 'boolean') return { booleanValue: v };
        if (typeof v === 'number') return Number.isInteger(v) ? { integerValue: String(v) } : { doubleValue: v };
        return { stringValue: String(v) };
    }

    async function getAuthTokenSafe() {
        try {
            if (globalScope.GAAuth && typeof globalScope.GAAuth.getValidIdToken === 'function') {
                return await globalScope.GAAuth.getValidIdToken();
            }
            if (globalScope.GAAuth && typeof globalScope.GAAuth.getCurrentUser === 'function') {
                const u = globalScope.GAAuth.getCurrentUser();
                if (u && u.idToken) return u.idToken;
            }
        } catch (e) {}
        return '';
    }

    function getFirestoreBaseUrl() {
        return (globalScope.GAAuth && globalScope.GAAuth.FIRESTORE_BASE_URL)
            || 'https://firestore.googleapis.com/v1/projects/gestion-des-alertes-8f5ef/databases/(default)/documents';
    }

    async function loadHybridConfigFromCloud() {
        const token = await getAuthTokenSafe();
        if (!token) return getHybridConfig();
        const isAdmin = Boolean(
            globalScope.GAAuth &&
            typeof globalScope.GAAuth.isAdmin === 'function' &&
            globalScope.GAAuth.isAdmin()
        );
        const docId = isAdmin ? 'admin' : 'runtime';
        try {
            const url = `${getFirestoreBaseUrl()}/${IA_CONFIG_COLLECTION}/${docId}`;
            const res = await fetch(url, {
                method: 'GET',
                headers: { Authorization: `Bearer ${token}` }
            });
            if (res.ok) {
                const data = await res.json();
                const fields = data && data.fields ? data.fields : null;
                if (fields) {
                    const cloudCfg = {};
                    Object.keys(fields).forEach((k) => { cloudCfg[k] = fsValToJs(fields[k]); });
                    saveLocalHybridConfig(cloudCfg);
                    runtimeState.cloudConfigLoaded = true;
                }
            }
        } catch (e) {
            // Silencieux : bascule transparente sur configuration locale / Moteur Expert
        }
        return getHybridConfig();
    }

    async function saveHybridConfigToCloud(cfg) {
        const currentUser = (globalScope.GAAuth && globalScope.GAAuth.getCurrentUser && globalScope.GAAuth.getCurrentUser()) || {};
        const merged = saveLocalHybridConfig(Object.assign({}, cfg, {
            updatedAt: new Date().toISOString(),
            updatedBy: currentUser.username || 'admin-siege'
        }));

        const token = await getAuthTokenSafe();
        if (!token) {
            return { savedLocal: true, savedCloud: false, message: 'Enregistré en local (session Firebase requise pour la synchronisation Cloud).' };
        }

        const buildFields = (obj) => {
            const f = {};
            Object.keys(obj).forEach((k) => { f[k] = jsToFsVal(obj[k]); });
            return { fields: f };
        };

        // 1. Document 'admin' (strictement Admin)
        const adminPayload = buildFields(merged);
        // 2. Document 'runtime' (lisible par collaborateurs actifs si partage activé, sinon mode EXPERT_LOCAL sans clé)
        const runtimePayload = buildFields(
            merged.mode === 'HYBRID_CLOUD' && merged.shareWithCollaborators && merged.apiKey
                ? merged
                : Object.assign({}, DEFAULT_HYBRID_CONFIG, {
                    mode: 'EXPERT_LOCAL',
                    provider: merged.provider,
                    model: merged.model,
                    apiKey: '',
                    shareWithCollaborators: false,
                    updatedAt: merged.updatedAt,
                    updatedBy: merged.updatedBy
                })
        );

        try {
            const base = getFirestoreBaseUrl();
            const [resAdmin, resRuntime] = await Promise.all([
                fetch(`${base}/${IA_CONFIG_COLLECTION}/admin`, {
                    method: 'PATCH',
                    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${token}` },
                    body: JSON.stringify(adminPayload)
                }),
                fetch(`${base}/${IA_CONFIG_COLLECTION}/runtime`, {
                    method: 'PATCH',
                    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${token}` },
                    body: JSON.stringify(runtimePayload)
                })
            ]);

            if (resAdmin.ok && resRuntime.ok) {
                runtimeState.cloudConfigLoaded = true;
                return { savedLocal: true, savedCloud: true, message: 'Configuration IA Hybride enregistrée et synchronisée sur Firestore (ga_v2_ia_config).' };
            }
            return {
                savedLocal: true,
                savedCloud: false,
                message: `Enregistré en local, mais erreur Firestore (${resAdmin.status}/${resRuntime.status}). Vérifiez que firestore.rules V2 est publié.`
            };
        } catch (err) {
            return { savedLocal: true, savedCloud: false, message: `Enregistré en local (réseau indisponible : ${err.message}).` };
        }
    }

    function getHybridConfig() {
        return Object.assign({}, runtimeState.hybridConfig);
    }

    function isCloudModeReady() {
        const c = runtimeState.hybridConfig;
        return Boolean(c && c.mode === 'HYBRID_CLOUD' && c.apiKey && String(c.apiKey).trim().length >= 10);
    }

    // =========================================================================
    // 5. UTILITAIRES TEXTE, NORMALISATION, EXTRACTION DATES / MONTANTS / CENTRES
    // =========================================================================

    function normalizeText(str) {
        return String(str || '')
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .toLowerCase()
            .replace(/[’'`]/g, ' ')
            .replace(/[^a-z0-9\s/-]/g, ' ')
            .replace(/\s+/g, ' ')
            .trim();
    }

    function tokenize(str) {
        const stopWords = new Set([
            'de', 'du', 'des', 'la', 'le', 'les', 'un', 'une', 'et', 'ou', 'en', 'au', 'aux',
            'pour', 'par', 'sur', 'avec', 'sans', 'dans', 'est', 'sont', 'a', 'ont', 'ce',
            'cette', 'ces', 'qui', 'que', 'plus', 'tres', 'lors', 'fait', 'suite', 'niveau'
        ]);
        return normalizeText(str)
            .split(/[\s/-]+/)
            .filter((t) => t.length >= 2 && !stopWords.has(t));
    }

    function formatMontantDH(num) {
        if (!Number.isFinite(num) || num <= 0) return '';
        const parts = num.toFixed(2).split('.');
        const intPart = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
        return `${intPart},${parts[1]} DH`;
    }

    function formatMontantCompactDH(num) {
        if (!Number.isFinite(num) || num <= 0) return '';
        const rounded = Math.round(num);
        const isInt = Math.abs(num - rounded) < 0.005;
        if (isInt) {
            return `${String(rounded).replace(/\B(?=(\d{3})+(?!\d))/g, ' ')} DH`;
        }
        return formatMontantDH(num);
    }

    function formatDateFR(iso) {
        if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '';
        const [y, m, d] = iso.split('-');
        return `${d}/${m}/${y}`;
    }

    function todayISO() {
        const d = new Date();
        const pad = (n) => String(n).padStart(2, '0');
        return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
    }

    function shiftDaysISO(daysOffset) {
        const d = new Date();
        d.setDate(d.getDate() + daysOffset);
        const pad = (n) => String(n).padStart(2, '0');
        return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
    }

    function extractDateISO(text) {
        const raw = String(text || '');
        const norm = normalizeText(raw);

        // 1. Format JJ/MM/AAAA ou JJ-MM-AAAA ou JJ.MM.AAAA
        const frMatch = raw.match(/\b(0?[1-9]|[12]\d|3[01])[\/.-](0?[1-9]|1[0-2])[\/.-](20\d{2})\b/);
        if (frMatch) {
            const d = frMatch[1].padStart(2, '0');
            const m = frMatch[2].padStart(2, '0');
            return `${frMatch[3]}-${m}-${d}`;
        }

        // 2. Format ISO AAAA-MM-JJ
        const isoMatch = raw.match(/\b(20\d{2})[-/](0?[1-9]|1[0-2])[-/](0?[1-9]|[12]\d|3[01])\b/);
        if (isoMatch) {
            return `${isoMatch[1]}-${isoMatch[2].padStart(2, '0')}-${isoMatch[3].padStart(2, '0')}`;
        }

        // 3. Date textuelle en français ("le 9 décembre 2026")
        const months = {
            janvier: '01', fevrier: '02', mars: '03', avril: '04', mai: '05', juin: '06',
            juillet: '07', aout: '08', septembre: '09', octobre: '10', novembre: '11', decembre: '12'
        };
        const textDate = norm.match(/\b(\d{1,2})\s+(janvier|fevrier|mars|avril|mai|juin|juillet|aout|septembre|octobre|novembre|decembre)\s+(20\d{2})\b/);
        if (textDate) {
            return `${textDate[3]}-${months[textDate[2]]}-${textDate[1].padStart(2, '0')}`;
        }

        // 4. Relatif
        if (/\bavant[- ]hier\b/.test(norm)) return shiftDaysISO(-2);
        if (/\bhier\b/.test(norm)) return shiftDaysISO(-1);
        return todayISO();
    }

    function extractMontants(text) {
        const raw = String(text || '');
        const found = [];
        // Montants avec devise DH / MAD / Dirhams
        const regex = /(\d{1,3}(?:[\s\u00A0.]\d{3})+|\d+)(?:[.,](\d{1,2}))?\s*(k\s*)?(?:dh|dhs|mad|dirhams?)\b/gi;
        let m;
        while ((m = regex.exec(raw)) !== null) {
            const intClean = m[1].replace(/[\s\u00A0.]/g, '');
            const dec = m[2] ? `.${m[2]}` : '';
            let val = parseFloat(`${intClean}${dec}`);
            if (m[3]) val *= 1000;
            if (Number.isFinite(val) && val > 0) found.push(val);
        }
        found.sort((a, b) => b - a);
        return found;
    }

    function extractRegionAndCentre(text, fallbackRegion) {
        let norm = normalizeText(text);
        CENTRE_SPELLING_NORMALIZATIONS.forEach(([rx, rep]) => {
            norm = norm.replace(rx, rep);
        });

        let bestMatch = null;
        const textTokens = new Set(norm.split(/\s+/).filter(Boolean));

        Object.keys(CENTRES_PAR_REGION).forEach((reg) => {
            CENTRES_PAR_REGION[reg].forEach((centreName) => {
                const cNorm = normalizeText(centreName);
                // Correspondance exacte de sous-chaîne
                if (cNorm.length >= 3 && new RegExp(`\\b${cNorm.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`).test(norm)) {
                    const score = 100 + cNorm.length;
                    if (!bestMatch || score > bestMatch.score) {
                        bestMatch = { region: reg, centre: centreName, score };
                    }
                    return;
                }

                // Correspondance par tokens pondérés
                const cTokens = cNorm.split(/\s+/).filter((t) => t.length >= 2 && t !== 'de' && t !== 'des' && t !== 'du');
                if (cTokens.length === 0) return;

                let matched = 0;
                let weighted = 0;
                const sigles = new Set(['ctd', 'cd', 'cm', 'am', 'ccc', 'cld', 'pnc', 'cna', 'cpx', 'syba', 'gueliz']);
                cTokens.forEach((tok) => {
                    if (textTokens.has(tok)) {
                        matched++;
                        weighted += sigles.has(tok) ? 18 : (tok.length >= 4 ? 15 : 8);
                    }
                });

                const ratio = matched / cTokens.length;
                if (matched >= 2 && ratio >= 0.55) {
                    const bonus = fallbackRegion && fallbackRegion === reg ? 5 : 0;
                    const score = Math.round(ratio * 60 + weighted + bonus);
                    if (!bestMatch || score > bestMatch.score) {
                        bestMatch = { region: reg, centre: centreName, score };
                    }
                }
            });
        });

        if (bestMatch) {
            return { regionConcernee: bestMatch.region, centreConcerne: bestMatch.centre, confianceCentre: bestMatch.score >= 100 ? 'EXACTE' : 'PROCHE' };
        }

        // Recherche de la région par alias si aucun centre précis n'est nommé
        let detectedRegion = '';
        const aliasKeys = Object.keys(REGION_ALIASES).sort((a, b) => b.length - a.length);
        for (let i = 0; i < aliasKeys.length; i++) {
            const alias = aliasKeys[i];
            if (new RegExp(`\\b${alias.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`).test(norm)) {
                detectedRegion = REGION_ALIASES[alias];
                break;
            }
        }

        if (!detectedRegion && fallbackRegion && CENTRES_PAR_REGION[fallbackRegion]) {
            detectedRegion = fallbackRegion;
        }

        // Si un sigle précis (CTD, CM, AM, CD, CCC, CLD) + région détectée, chercher le meilleur centre de cette région
        let detectedCentre = '';
        if (detectedRegion && CENTRES_PAR_REGION[detectedRegion]) {
            const candidates = CENTRES_PAR_REGION[detectedRegion];
            const sigleMatch = norm.match(/\b(ctd|cm|cd|am|ccc|cld)\b/);
            if (sigleMatch) {
                const s = sigleMatch[1].toUpperCase();
                const found = candidates.find((c) => new RegExp(`\\b${s}\\b`).test(c));
                if (found) detectedCentre = found;
            }
        }

        return {
            regionConcernee: detectedRegion,
            centreConcerne: detectedCentre,
            confianceCentre: detectedCentre ? 'DEDUITE' : 'AUCUNE'
        };
    }

    function parseBrouillonBullets(text) {
        const raw = String(text || '').trim();
        if (!raw) return [];
        const lines = raw
            .split(/\r?\n+/)
            .map((l) => l.replace(/^\s*(?:[-–—•*▪▸]+|\d+[.)])\s*/, '').trim())
            .filter(Boolean);

        if (lines.length === 1 && lines[0].includes(' - ')) {
            return lines[0].split(/\s+-\s+/).map((s) => s.trim()).filter(Boolean);
        }
        return lines;
    }

    function detectDomains(text) {
        const norm = normalizeText(text);
        const montants = extractMontants(text);
        const scored = KNOWLEDGE_DOMAINS.map((dom) => {
            let hits = 0;
            const matchedKeywords = [];
            // Trier du plus long au plus court pour éviter le double comptage (ex: 'double signature' + 'signature')
            const sortedKw = dom.keywords.slice().sort((a, b) => b.length - a.length);
            sortedKw.forEach((kw) => {
                const kNorm = normalizeText(kw);
                if (!kNorm || !norm.includes(kNorm)) return;
                if (matchedKeywords.some((prev) => normalizeText(prev).includes(kNorm))) return;
                hits += kNorm.includes(' ') ? 2.2 : 1.2;
                matchedKeywords.push(kw);
            });

            // Priorité métier Barid Al-Maghrib : tout déficit/manquant/écart de caisse ou détournement financier prime
            if (dom.id === 'CAISSE_ENCAISSES' && /\b(deficit|manquant|detournement|ecart.*caisse|ecart.*encaisse|excedent.*caisse)\b/.test(norm)) {
                hits += montants.length > 0 ? 5.0 : 3.5;
            }
            if (dom.id === 'SECURITE_PHYSIQUE' && /\b(videosurveillance|camera.*hs|coffre.*ouvert|intrusion)\b/.test(norm)) {
                hits += 3.0;
            }
            return { domain: dom, hits, matchedKeywords };
        }).filter((x) => x.hits > 0);

        scored.sort((a, b) => b.hits - a.hits || b.domain.baseScore - a.domain.baseScore);
        if (scored.length === 0) {
            return [{ domain: KNOWLEDGE_DOMAINS[7], hits: 1, matchedKeywords: [] }];
        }
        return scored;
    }

    function capitalizeFirst(s) {
        const str = String(s || '').trim();
        if (!str) return '';
        return str.charAt(0).toUpperCase() + str.slice(1);
    }

    function ensureSentenceEnd(s) {
        const str = String(s || '').trim().replace(/[,;:\s]+$/, '');
        if (!str) return '';
        return /[.!?]$/.test(str) ? str : `${str}.`;
    }

    // =========================================================================
    // 6. TÂCHE 2 — QUALIFICATION DES RISQUES & CRITICITÉ
    // =========================================================================

    function qualifierRisque(input) {
        const text = typeof input === 'string'
            ? input
            : [input && input.objet, input && input.description, input && input.brouillon, input && input.risqueIdentifie].filter(Boolean).join(' ');

        const norm = normalizeText(text);
        const domains = detectDomains(text);
        const primary = domains[0].domain;
        const montants = extractMontants(text);
        const maxMontant = montants.length ? montants[0] : 0;

        let score = primary.baseScore;
        const facteurs = [];

        // Pondération financière (en DH)
        if (maxMontant >= 10000) {
            score += 24;
            facteurs.push(`Enjeu financier majeur (${formatMontantCompactDH(maxMontant)})`);
        } else if (maxMontant >= 3000) {
            score += 14;
            facteurs.push(`Enjeu financier significatif (${formatMontantCompactDH(maxMontant)})`);
        } else if (maxMontant > 0) {
            score += 6;
            facteurs.push(`Enjeu financier identifié (${formatMontantCompactDH(maxMontant)})`);
        }

        // Facteurs aggravants métier
        if (/detournement|fraude|falsification|vol|soupcon|malveillance/.test(norm)) {
            score += 28;
            facteurs.push('Suspicion de fraude / malveillance');
        }
        if (/deficit|manquant/.test(norm) && /sans justificatif|non justifie|sans bordereau|inexplique/.test(norm)) {
            score += 18;
            facteurs.push('Écart non justifié sans pièce comptable');
        }
        if (/absence de double signature|defaut de double signature|sans double signature|sans visa/.test(norm)) {
            score += 12;
            facteurs.push('Rupture de la double signature / séparation des tâches');
        }
        if (/recidive|recurrent|plusieurs fois|repeter|repete|persistent|persistant/.test(norm)) {
            score += 12;
            facteurs.push('Caractère récurrent ou persistant');
        }
        if (/camera.*hs|videosurveillance.*panne|hors service|coffre ouvert|cle.*sans/.test(norm)) {
            score += 15;
            facteurs.push('Vulnérabilité de sûreté / sécurité physique');
        }
        if (/inopine/.test(norm)) {
            score += 5;
        }

        // Facteurs atténuants
        if (/regularise|regularisee|cloture|cloturee|resolu|corrige sur place|mineur|faible/.test(norm) && maxMontant < 1000) {
            score -= 18;
            facteurs.push('Anomalie mineure ou régularisée sur place');
        }

        score = Math.max(10, Math.min(100, Math.round(score)));

        let niveauRisque = 'MOYEN';
        if (score >= 80) niveauRisque = 'CRITIQUE';
        else if (score >= 60) niveauRisque = 'ELEVE';
        else if (score >= 38) niveauRisque = 'MOYEN';
        else niveauRisque = 'FAIBLE';

        const familles = domains.slice(0, 2).map((d) => d.domain.familleRisque);
        const ctx = { norm, maxMontant, montantFormate: formatMontantCompactDH(maxMontant) };
        const risqueIdentifie = primary.risqueText(ctx);

        const delaiRecommande = niveauRisque === 'CRITIQUE'
            ? '72 heures'
            : niveauRisque === 'ELEVE'
                ? '7 jours'
                : niveauRisque === 'MOYEN'
                    ? '15 jours'
                    : '30 jours';

        return {
            niveauRisque,
            score,
            domainePrincipal: primary.id,
            domaineLabel: primary.label,
            familles,
            facteurs,
            maxMontant,
            delaiRecommande,
            risqueIdentifie
        };
    }

    // =========================================================================
    // 7. TÂCHE 3 — RECOMMANDATIONS & PLANS D'ACTION SMART
    // =========================================================================

    function genererRecommandationSMART(input) {
        const text = typeof input === 'string'
            ? input
            : [input && input.objet, input && input.description, input && input.brouillon].filter(Boolean).join(' ');

        const qualif = qualifierRisque(text);
        const norm = normalizeText(text);
        const domains = detectDomains(text);
        const primary = domains[0].domain;
        const niveauForce = (input && input.niveauRisque) || qualif.niveauRisque;

        const delai = niveauForce === 'CRITIQUE'
            ? '72 heures'
            : niveauForce === 'ELEVE'
                ? '7 jours'
                : niveauForce === 'MOYEN'
                    ? '15 jours'
                    : '30 jours';

        const ctx = { norm, maxMontant: qualif.maxMontant, montantFormate: formatMontantCompactDH(qualif.maxMontant) };
        const recommandation = primary.recommandationText(ctx, delai);

        return {
            recommandation,
            delaiSuivi: delai,
            responsableCible: 'Chef de centre (sous supervision du Service Opérations Régional)',
            niveauRisque: niveauForce,
            domaineLabel: primary.label
        };
    }

    // =========================================================================
    // 8. TÂCHE 1 — BROUILLON EN TIRETS -> FICHE COMPLÈTE DE A À Z (11 CHAMPS)
    // =========================================================================

    function redigerFicheLocaleDepuisBrouillon(brouillonText, options) {
        const opts = options || {};
        const bullets = parseBrouillonBullets(brouillonText);
        const fullText = bullets.join('\n');
        const norm = normalizeText(fullText);

        // 1. Date, Région, Centre, Montants
        const dateAlerte = extractDateISO(fullText);
        const loc = extractRegionAndCentre(fullText, opts.regionUtilisateur || '');
        const montants = extractMontants(fullText);
        const maxMontant = montants.length ? montants[0] : 0;
        const montantFormate = formatMontantCompactDH(maxMontant);
        const montantDetaille = formatMontantDH(maxMontant);

        // 2. Domaines, Risque & Recommandation SMART
        const domains = detectDomains(fullText);
        const primary = domains[0].domain;
        const qualif = qualifierRisque(fullText);
        const recoObj = genererRecommandationSMART({
            brouillon: fullText,
            niveauRisque: qualif.niveauRisque
        });

        // 3. Séparer les tirets "Avis / PV / Réponse entité" vs "Faits / Constats"
        const avisBullets = [];
        const faitBullets = [];
        let contexteMission = '';

        bullets.forEach((b, idx) => {
            const bn = normalizeText(b);
            if (/\b(pv|proces[- ]verbal|avis responsable|reponse|chef de centre|verification en cours|engage|promet|regularisation en cours|justificatif transmis)\b/.test(bn)) {
                avisBullets.push(b);
            } else if (idx === 0 && /\b(controle|mission|visite|verification|inspection|inopine)\b/.test(bn) && bn.length < 110) {
                contexteMission = b;
            } else {
                faitBullets.push(b);
            }
        });

        // 4. État de l'alerte
        let etatAlerte = 'NON_CLOTUREE';
        if (/\b(cloture|cloturee|regularise integralement|levee de reserve|resolu definitivement)\b/.test(norm) && !/\bnon cloture/.test(norm)) {
            etatAlerte = 'CLOTUREE';
        } else if (/\b(en cours de regularisation|suivi en cours|partiellement regularise|action engagee)\b/.test(norm) && qualif.niveauRisque !== 'CRITIQUE') {
            etatAlerte = 'EN_COURS';
        }

        // 5. Rédaction de l'Objet normé
        const ctx = { norm, maxMontant, montantFormate, montantDetaille };
        const objet = primary.objetTemplate(ctx);

        // 6. Rédaction de la Description factuelle structurée (Alerte — Constat détaillé)
        const centreLabel = loc.centreConcerne || (loc.regionConcernee ? `un centre de la région ${REGION_LABELS[loc.regionConcernee] || loc.regionConcernee}` : 'le centre contrôlé');
        const dateFr = formatDateFR(dateAlerte);
        const typeControle = /inopine/.test(norm)
            ? 'contrôle inopiné'
            : /2e controle|deuxieme controle|suivi/.test(norm)
                ? 'contrôle de suivi (2e contrôle)'
                : 'contrôle permanent';

        const phrases = [];
        if (primary.id === 'CAISSE_ENCAISSES' && maxMontant > 0 && /deficit|manquant/.test(norm)) {
            const sansJustif = /justificatif|bordereau/.test(norm)
                ? ', sans pièce justificative ni bordereau correspondant'
                : ' sans justification comptable probante';
            phrases.push(`Lors du ${typeControle} de la caisse principale du centre ${centreLabel} réalisé le ${dateFr}, un déficit de ${montantDetaille} a été relevé entre le solde comptable et l'encaisse physique inventoriée${sansJustif}.`);

            const faitsRestants = faitBullets.filter((b) => {
                const bn = normalizeText(b);
                return !(/deficit|manquant/.test(bn) && /\d/.test(bn));
            });
            faitsRestants.forEach((b) => {
                const bn = normalizeText(b);
                if (/double signature/.test(bn)) {
                    const body = b.charAt(0).toLowerCase() + b.slice(1).replace(/\.$/, '');
                    const phrased = /^absence\b/.test(body) ? `l'${body}` : body;
                    phrases.push(`L'examen des opérations a également mis en évidence ${phrased}.`);
                } else {
                    phrases.push(ensureSentenceEnd(capitalizeFirst(b)));
                }
            });
        } else {
            const intro = contexteMission
                ? `Lors du ${typeControle} effectué au centre ${centreLabel} le ${dateFr} (${contexteMission.replace(/\.$/, '')}), les constats factuels suivants ont été relevés :`
                : `Lors du ${typeControle} réalisé au centre ${centreLabel} le ${dateFr}, les constats factuels suivants ont été établis :`;

            if (faitBullets.length === 1) {
                phrases.push(`Lors du ${typeControle} réalisé au centre ${centreLabel} le ${dateFr}, il a été constaté : ${ensureSentenceEnd(faitBullets[0].charAt(0).toLowerCase() + faitBullets[0].slice(1))}`);
            } else if (faitBullets.length > 1) {
                phrases.push(intro);
                faitBullets.forEach((b) => {
                    phrases.push(`• ${ensureSentenceEnd(capitalizeFirst(b))}`);
                });
            } else if (bullets.length > 0) {
                phrases.push(`Lors du ${typeControle} réalisé au centre ${centreLabel} le ${dateFr}, les faits suivants ont été constatés : ${ensureSentenceEnd(bullets.join(' ; '))}`);
            }
        }

        const description = phrases.join(' ').replace(/\s+•\s+/g, '\n• ').trim();

        // 7. Avis responsable (si mentionné dans le brouillon)
        let avisResponsable = '';
        if (avisBullets.length > 0) {
            avisResponsable = avisBullets
                .map((b) => {
                    let s = capitalizeFirst(b);
                    s = s.replace(/^PV\b/i, 'Procès-verbal');
                    return ensureSentenceEnd(s);
                })
                .join(' ');
        }

        // 8. Contrôleur par défaut
        const controleur = opts.controleur || '';

        return {
            dateAlerte,
            regionConcernee: loc.regionConcernee,
            centreConcerne: loc.centreConcerne,
            controleur,
            etatAlerte,
            objet,
            description,
            niveauRisque: qualif.niveauRisque,
            risqueIdentifie: qualif.risqueIdentifie,
            recommandation: recoObj.recommandation,
            avisResponsable,
            _meta: {
                moteur: 'MOTEUR_EXPERT_BARID',
                moteurLabel: 'Moteur Expert Barid Al-Maghrib (Intégré)',
                domaine: primary.label,
                scoreRisque: qualif.score,
                delaiSuivi: recoObj.delaiSuivi,
                confianceCentre: loc.confianceCentre,
                montantDetecte: maxMontant,
                nbTirets: bullets.length
            }
        };
    }

    // =========================================================================
    // 9. CONNECTEUR IA CLOUD HYBRIDE (GEMINI / OPENAI) + BASCULE AUTOMATIQUE
    // =========================================================================

    async function callCloudLLM(promptSystem, promptUser, overrideConfig) {
        const cfg = Object.assign({}, runtimeState.hybridConfig, overrideConfig || {});
        const apiKey = String(cfg.apiKey || '').trim();
        if (!apiKey) throw new Error('Clé API Cloud non renseignée');

        const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
        const timer = controller ? setTimeout(() => controller.abort(), 18000) : null;

        try {
            if (cfg.provider === 'OPENAI') {
                const model = cfg.model || 'gpt-4o-mini';
                const res = await fetch('https://api.openai.com/v1/chat/completions', {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                        Authorization: `Bearer ${apiKey}`
                    },
                    body: JSON.stringify({
                        model,
                        temperature: Number(cfg.temperature ?? 0.2),
                        response_format: { type: 'json_object' },
                        messages: [
                            { role: 'system', content: promptSystem },
                            { role: 'user', content: promptUser }
                        ]
                    }),
                    signal: controller ? controller.signal : undefined
                });
                if (!res.ok) throw new Error(`OpenAI HTTP ${res.status}`);
                const data = await res.json();
                const content = data && data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content;
                if (!content) throw new Error('Réponse OpenAI vide');
                return { provider: 'OPENAI', model, text: content };
            }

            // Par défaut : Google Gemini
            const model = cfg.model || 'gemini-2.0-flash';
            const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
            const res = await fetch(url, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    systemInstruction: { parts: [{ text: promptSystem }] },
                    contents: [{ role: 'user', parts: [{ text: promptUser }] }],
                    generationConfig: {
                        temperature: Number(cfg.temperature ?? 0.2),
                        responseMimeType: 'application/json'
                    }
                }),
                signal: controller ? controller.signal : undefined
            });
            if (!res.ok) throw new Error(`Gemini HTTP ${res.status}`);
            const data = await res.json();
            const content = data && data.candidates && data.candidates[0] && data.candidates[0].content &&
                data.candidates[0].content.parts && data.candidates[0].content.parts[0] && data.candidates[0].content.parts[0].text;
            if (!content) throw new Error('Réponse Gemini vide');
            return { provider: 'GEMINI', model, text: content };
        } finally {
            if (timer) clearTimeout(timer);
        }
    }

    async function genererFicheDepuisBrouillon(brouillonText, options) {
        const opts = options || {};
        // Base experte garantie (toujours calculée pour fiabiliser les métadonnées exactes 140 centres / dates / règles)
        const baseExpert = redigerFicheLocaleDepuisBrouillon(brouillonText, opts);
        runtimeState.lastEngineUsed = 'MOTEUR_EXPERT_BARID';

        if (!isCloudModeReady() || opts.forceLocal) {
            return baseExpert;
        }

        // Tentative Mode Hybride Cloud avec bascule transparente vers le Moteur Expert
        try {
            const systemPrompt = [
                'Tu es Agent Contrôleur IA (AC), expert Contrôle Permanent à Barid Al-Maghrib (Direction Contrôle Générale).',
                'À partir du brouillon en tirets fourni par le contrôleur, produis UNIQUEMENT un objet JSON valide contenant les clés :',
                'objet (concis, normé, <= 140 car.), description (constat factuel, chiffré, français institutionnel),',
                'niveauRisque (STRICTEMENT parmi: FAIBLE, MOYEN, ELEVE, CRITIQUE),',
                'risqueIdentifie (analyse claire des risques financiers/opérationnels/conformité),',
                'recommandation (action corrective immédiate + mesure préventive + délai de suivi précis),',
                'avisResponsable (chaîne vide si aucun avis/PV mentionné dans le brouillon),',
                'etatAlerte (STRICTEMENT parmi: NON_CLOTUREE, EN_COURS, CLOTUREE).'
            ].join(' ');

            const userPrompt = [
                `Contexte détecté — Date: ${baseExpert.dateAlerte}, Région: ${baseExpert.regionConcernee || 'Non précisée'}, Centre: ${baseExpert.centreConcerne || 'Non précisé'}.`,
                'Brouillon brut du contrôleur :',
                brouillonText
            ].join('\n');

            const cloudRes = await callCloudLLM(systemPrompt, userPrompt);
            const cleanedJson = String(cloudRes.text || '').replace(/^```json\s*/i, '').replace(/```$/i, '').trim();
            const parsed = JSON.parse(cleanedJson);

            const validEtats = new Set(['NON_CLOTUREE', 'EN_COURS', 'CLOTUREE']);
            const validRisques = new Set(['FAIBLE', 'MOYEN', 'ELEVE', 'CRITIQUE']);

            const merged = Object.assign({}, baseExpert, {
                objet: parsed.objet ? String(parsed.objet).trim() : baseExpert.objet,
                description: parsed.description ? String(parsed.description).trim() : baseExpert.description,
                niveauRisque: validRisques.has(parsed.niveauRisque) ? parsed.niveauRisque : baseExpert.niveauRisque,
                risqueIdentifie: parsed.risqueIdentifie ? String(parsed.risqueIdentifie).trim() : baseExpert.risqueIdentifie,
                recommandation: parsed.recommandation ? String(parsed.recommandation).trim() : baseExpert.recommandation,
                avisResponsable: typeof parsed.avisResponsable === 'string' && parsed.avisResponsable.trim()
                    ? parsed.avisResponsable.trim()
                    : baseExpert.avisResponsable,
                etatAlerte: validEtats.has(parsed.etatAlerte) ? parsed.etatAlerte : baseExpert.etatAlerte,
                _meta: Object.assign({}, baseExpert._meta, {
                    moteur: `HYBRIDE_${cloudRes.provider}`,
                    moteurLabel: `Mode Hybride Cloud (${cloudRes.provider} · ${cloudRes.model}) + Référentiel Barid`
                })
            });
            runtimeState.lastEngineUsed = merged._meta.moteur;
            return merged;
        } catch (err) {
            baseExpert._meta.fallbackReason = err && err.message ? err.message : 'Service Cloud indisponible';
            baseExpert._meta.moteurLabel = 'Moteur Expert Barid Al-Maghrib (Bascule auto)';
            return baseExpert;
        }
    }

    async function testCloudConnection(testCfg) {
        try {
            const res = await callCloudLLM(
                'Réponds uniquement en JSON: {"ok": true, "message": "Connexion Agent Contrôleur IA validée"}',
                'Test de connectivité Barid Al-Maghrib GA V2.',
                testCfg
            );
            return {
                success: true,
                provider: res.provider,
                model: res.model,
                message: `Connexion validée avec succès (${res.provider} · ${res.model}).`
            };
        } catch (err) {
            return {
                success: false,
                message: `Échec du test Cloud (${err && err.message ? err.message : 'Erreur réseau'}). Le Moteur Expert Barid intégré reste opérationnel.`
            };
        }
    }

    // =========================================================================
    // 10. TÂCHE 4 — CONTRÔLE QUALITÉ & RELECTEUR IA (AVEC AUTO-FIX 1 CLIC)
    // =========================================================================

    function controlerQualiteFiche(fiche, historiqueBdd) {
        const f = fiche || {};
        const anomalies = [];
        let penalite = 0;

        const addIssue = (gravite, champ, titre, detail, autoFix) => {
            anomalies.push({ gravite, champ, titre, detail, autoFix: autoFix || null });
            penalite += gravite === 'CRITIQUE' ? 22 : gravite === 'AVERTISSEMENT' ? 12 : 5;
        };

        // 1. Complétude des champs obligatoires
        if (!f.dateAlerte) {
            addIssue('CRITIQUE', 'dateAlerte', 'Date manquante', "La date de l'alerte n'est pas renseignée.", { dateAlerte: todayISO() });
        }
        if (!f.regionConcernee) {
            addIssue('CRITIQUE', 'regionConcernee', 'Région non sélectionnée', 'Sélectionnez la Direction Régionale concernée.', null);
        }
        if (!f.centreConcerne) {
            addIssue('CRITIQUE', 'centreConcerne', 'Centre non renseigné', "Précisez le centre concerné parmi le référentiel des 140 entités.", null);
        }
        if (f.regionConcernee && f.centreConcerne && CENTRES_PAR_REGION[f.regionConcernee]) {
            if (!CENTRES_PAR_REGION[f.regionConcernee].includes(f.centreConcerne)) {
                addIssue('AVERTISSEMENT', 'centreConcerne', 'Incohérence Région / Centre', `Le centre « ${f.centreConcerne} » ne figure pas dans le référentiel de la région ${f.regionConcernee}.`, null);
            }
        }
        if (!f.etatAlerte) {
            addIssue('CRITIQUE', 'etatAlerte', "État de l'alerte manquant", "Indiquez l'état (Non clôturée, En cours ou Clôturée).", { etatAlerte: 'NON_CLOTUREE' });
        }

        // 2. Qualité rédactionnelle Objet & Constat
        const objetLen = String(f.objet || '').trim().length;
        const descLen = String(f.description || '').trim().length;
        if (objetLen < 12) {
            addIssue('CRITIQUE', 'objet', 'Objet trop court ou absent', "L'objet doit synthétiser clairement la nature de l'anomalie (au moins 12 caractères).", null);
        }
        if (descLen < 35) {
            addIssue('AVERTISSEMENT', 'description', 'Constat trop succinct', 'Enrichissez la description avec les faits précis (lieu, date, montants ou volumes constatés).', null);
        }

        // 3. Cohérence Niveau de Risque vs Gravité des faits
        const qualif = qualifierRisque(f);
        const order = { FAIBLE: 1, MOYEN: 2, ELEVE: 3, CRITIQUE: 4 };
        if (!f.niveauRisque) {
            addIssue('CRITIQUE', 'niveauRisque', 'Niveau de risque non renseigné', `AC recommande le niveau « ${qualif.niveauRisque} » au vu du constat.`, {
                niveauRisque: qualif.niveauRisque,
                risqueIdentifie: f.risqueIdentifie || qualif.risqueIdentifie
            });
        } else if (order[qualif.niveauRisque] - (order[f.niveauRisque] || 0) >= 2) {
            addIssue(
                'CRITIQUE',
                'niveauRisque',
                `Risque potentiellement sous-évalué (${f.niveauRisque} vs ${qualif.niveauRisque} conseillé)`,
                `Les éléments factuels détectés (${qualif.facteurs.join(' ; ') || qualif.domaineLabel}) correspondent à un risque ${qualif.niveauRisque}.`,
                { niveauRisque: qualif.niveauRisque, risqueIdentifie: f.risqueIdentifie || qualif.risqueIdentifie }
            );
        }

        if (String(f.risqueIdentifie || '').trim().length < 20) {
            addIssue('AVERTISSEMENT', 'risqueIdentifie', 'Paragraphe Risque identifié incomplet', "Précisez l'impact (financier, opérationnel, conformité ou sécurité).", {
                risqueIdentifie: qualif.risqueIdentifie
            });
        }

        // 4. Recommandation SMART (présence d'action + délai)
        const recoTxt = String(f.recommandation || '').trim();
        if (recoTxt.length < 25) {
            const smart = genererRecommandationSMART(f);
            addIssue('CRITIQUE', 'recommandation', 'Recommandation manquante ou trop vague', 'Une recommandation SMART (action + responsable + délai) est attendue.', {
                recommandation: smart.recommandation
            });
        } else if (!/\b(\d+\s*(h|heure|heures|j|jour|jours|semaine|semaines|mois)|immediat|immediatement|sous\s+\d+|24h|48h|72h)\b/i.test(normalizeText(recoTxt))) {
            const delai = qualif.delaiRecommande;
            addIssue('AVERTISSEMENT', 'recommandation', 'Délai de suivi non précisé dans la recommandation', `Ajoutez une échéance explicite de suivi (ex. 2e contrôle sous ${delai}).`, {
                recommandation: `${ensureSentenceEnd(recoTxt)} Programmer un contrôle de suivi (2e contrôle) sous ${delai}.`
            });
        }

        // 5. Contradictions État / Avis responsable
        const avisNorm = normalizeText(f.avisResponsable || '');
        if (f.etatAlerte === 'CLOTUREE' && avisNorm.length < 10) {
            addIssue('AVERTISSEMENT', 'avisResponsable', 'Alerte clôturée sans justificatif dans « Avis responsable »', "Renseignez les éléments de régularisation ou le visa du responsable avant de clôturer.", null);
        }
        if (f.etatAlerte === 'CLOTUREE' && /\b(en cours|non regularise|en attente|non traite)\b/.test(avisNorm)) {
            addIssue('CRITIQUE', 'etatAlerte', 'Contradiction entre État « Clôturée » et Avis responsable', "L'avis mentionne une action encore en cours : le statut « En cours » ou « Non clôturée » est plus cohérent.", {
                etatAlerte: 'EN_COURS'
            });
        }

        // 6. Contrôle doublons/récurrences intégré si historique fourni
        const dupInfo = Array.isArray(historiqueBdd) && historiqueBdd.length > 0
            ? detecterDoublonsEtRecurrences(f, historiqueBdd)
            : { doublons: [], recurrences: null };

        if (dupInfo.doublons.length > 0) {
            addIssue('AVERTISSEMENT', 'objet', `Doublon potentiel détecté (${dupInfo.doublons.length})`, `Une alerte très proche existe déjà sur ce centre (${dupInfo.doublons[0].reference || dupInfo.doublons[0].dateAlerte}). Vérifiez avant d'archiver.`, null);
        }

        const score = Math.max(0, Math.min(100, 100 - penalite));
        const hasCritical = anomalies.some((a) => a.gravite === 'CRITIQUE');
        const niveau = hasCritical ? 'BLOQUANT' : score >= 85 ? 'EXCELLENT' : score >= 65 ? 'BON' : 'A_AMELIORER';

        return {
            score,
            niveau,
            pretPourDiffusion: !hasCritical && score >= 70,
            anomalies,
            recommandationRisque: qualif,
            doublonsEtRecurrences: dupInfo
        };
    }

    // =========================================================================
    // 11. TÂCHE 5 — DÉTECTION DOUBLONS & RÉCURRENCES SUR L'HISTORIQUE RÉEL
    // =========================================================================

    function jaccardSimilarity(textA, textB) {
        const setA = new Set(tokenize(textA));
        const setB = new Set(tokenize(textB));
        if (setA.size === 0 || setB.size === 0) return 0;
        let inter = 0;
        setA.forEach((t) => { if (setB.has(t)) inter++; });
        const union = setA.size + setB.size - inter;
        const jaccard = union > 0 ? inter / union : 0;
        const minSize = Math.min(setA.size, setB.size);
        const overlap = minSize >= 4 ? (inter / minSize) : 0;
        return Math.max(jaccard, overlap * 0.85);
    }

    function daysBetweenISO(d1, d2) {
        if (!d1 || !d2) return 9999;
        const t1 = Date.parse(d1);
        const t2 = Date.parse(d2);
        if (Number.isNaN(t1) || Number.isNaN(t2)) return 9999;
        return Math.abs(Math.round((t1 - t2) / 86400000));
    }

    function detecterDoublonsEtRecurrences(fiche, historiqueBdd) {
        const list = Array.isArray(historiqueBdd) ? historiqueBdd : [];
        const f = fiche || {};
        const targetCentre = normalizeText(f.centreConcerne || f.centre || '');
        const targetText = `${f.objet || ''} ${f.description || ''}`;
        const targetDomain = detectDomains(targetText)[0].domain;
        const targetDate = f.dateAlerte || todayISO();

        const doublons = [];
        const memeCentre90j = [];
        const memeCentreMemeDomaine90j = [];
        const memeCentreTotal = [];

        list.forEach((item) => {
            if (!item || (f.id && item.id === f.id)) return;
            const itemCentre = normalizeText(item.centreConcerne || item.centre || '');
            if (!targetCentre || itemCentre !== targetCentre) return;

            memeCentreTotal.push(item);
            const deltaJours = daysBetweenISO(targetDate, item.dateAlerte);
            const itemText = `${item.objet || ''} ${item.description || ''}`;
            const sim = jaccardSimilarity(targetText, itemText);
            const itemDomain = detectDomains(itemText)[0].domain;

            if (deltaJours <= 20 && sim >= 0.42) {
                doublons.push({
                    id: item.id,
                    reference: item.reference || item.id,
                    dateAlerte: item.dateAlerte,
                    objet: item.objet,
                    etatAlerte: item.etatAlerte,
                    similarite: Math.round(sim * 100),
                    ecartJours: deltaJours
                });
            }

            if (deltaJours <= 90) {
                memeCentre90j.push(item);
                if (itemDomain.id === targetDomain.id) {
                    memeCentreMemeDomaine90j.push(item);
                }
            }
        });

        doublons.sort((a, b) => b.similarite - a.similarite);

        let alerteRecurrence = null;
        if (memeCentreMemeDomaine90j.length >= 2) {
            const totalOccurrences = memeCentreMemeDomaine90j.length + 1;
            alerteRecurrence = {
                niveau: 'CRITIQUE',
                nbOccurrences: totalOccurrences,
                fenetreJours: 90,
                domaine: targetDomain.label,
                centre: f.centreConcerne || '',
                message: `${totalOccurrences}e anomalie de type « ${targetDomain.label} » sur ${f.centreConcerne || 'ce centre'} en 90 jours → mission d'inspection / contrôle approfondi conseillée.`,
                historique: memeCentreMemeDomaine90j.slice(0, 5)
            };
        } else if (memeCentre90j.length >= 3) {
            const totalOccurrences = memeCentre90j.length + 1;
            alerteRecurrence = {
                niveau: 'ELEVE',
                nbOccurrences: totalOccurrences,
                fenetreJours: 90,
                domaine: 'Multi-domaines',
                centre: f.centreConcerne || '',
                message: `${totalOccurrences} alertes cumulées sur ${f.centreConcerne || 'ce centre'} sur les 90 derniers jours → surveillance rapprochée recommandée.`,
                historique: memeCentre90j.slice(0, 5)
            };
        }

        return {
            doublons,
            recurrences: alerteRecurrence,
            statsCentre: {
                centre: f.centreConcerne || '',
                totalHistorique: memeCentreTotal.length,
                sur90Jours: memeCentre90j.length,
                memeDomaine90Jours: memeCentreMemeDomaine90j.length
            }
        };
    }

    // =========================================================================
    // 12. TÂCHE 6 — AIDE AU SUIVI (2e CONTRÔLE) & ÉVALUATION AVIS ENTITÉ
    // =========================================================================

    function evaluerSuiviDeuxiemeControle(fiche, avisEntite) {
        const f = fiche || {};
        const avis = String(avisEntite !== undefined ? avisEntite : (f.avisResponsable || '')).trim();
        const avisNorm = normalizeText(avis);
        const recoNorm = normalizeText(f.recommandation || '');

        if (!avis) {
            return {
                statutConseille: 'NON_CLOTUREE',
                tauxCouverture: 0,
                decisionLabel: 'Absence de réponse — Relance formelle requise',
                pointsCouverts: [],
                pointsManquants: ['Aucune réponse ni justificatif fourni par le responsable du centre'],
                noteSuivi: `Relance formelle (2e contrôle) — Centre ${f.centreConcerne || 'concerné'} : À ce jour, aucun avis ni pièce justificative n'a été communiqué suite à l'alerte « ${f.objet || ''} » du ${formatDateFR(f.dateAlerte)}. Merci de transmettre sous 48 heures le plan de régularisation et les justificatifs correspondants.`
            };
        }

        const criteres = [
            { label: 'Preuve / Pièce justificative ou PV', rx: /\b(pv|proces[- ]verbal|justificatif|bordereau|piece|recu|attestation|copie|photo|capture)\b/ },
            { label: 'Action corrective réalisée', rx: /\b(regularise|regularisee|corrige|corrigee|retabli|retablie|applique|appliquee|mis en place|rembourse|apure|repare|repares)\b/ },
            { label: 'Mesure préventive / Contrôle interne', rx: /\b(double signature|double comptage|note de service|rappel|sensibilisation|procedure|controle journalier|suivi|formation)\b/ },
            { label: 'Engagement / Échéance datée', rx: /\b(\d{2}\/\d{2}\/\d{4}|sous \d+|d ici|prevu|planifie|engage)\b/ }
        ];

        const pointsCouverts = [];
        const pointsManquants = [];
        criteres.forEach((c) => {
            if (c.rx.test(avisNorm)) pointsCouverts.push(c.label);
            else pointsManquants.push(c.label);
        });

        const enCoursOnly = /\b(en cours|en attente|verification en cours|pas encore|non encore|prochainement)\b/.test(avisNorm);
        const refusOuBlocage = /\b(impossible|refus|conteste|aucune action|non traite)\b/.test(avisNorm);

        // Vérifier le recouvrement lexical entre recommandation et avis
        const simRecoAvis = recoNorm ? jaccardSimilarity(recoNorm, avisNorm) : 0.2;
        let tauxCouverture = Math.round((pointsCouverts.length / criteres.length) * 75 + Math.min(25, simRecoAvis * 80));
        if (enCoursOnly) tauxCouverture = Math.min(tauxCouverture, 60);
        if (refusOuBlocage) tauxCouverture = Math.min(tauxCouverture, 25);
        tauxCouverture = Math.max(5, Math.min(100, tauxCouverture));

        let statutConseille = 'EN_COURS';
        let decisionLabel = 'Traitement partiel — Maintien « En cours » avec suivi';
        let noteSuivi = '';

        if (tauxCouverture >= 72 && !enCoursOnly && !refusOuBlocage) {
            statutConseille = 'CLOTUREE';
            decisionLabel = 'Réponse satisfaisante — Clôture envisageable après vérification des pièces';
            noteSuivi = `Suivi 2e contrôle (Avis AC) : Les éléments communiqués par le responsable du centre ${f.centreConcerne || ''} couvrent les axes essentiels de la recommandation (${pointsCouverts.join(', ')}). Sous réserve de vérification matérielle des pièces justificatives, l'alerte peut être passée au statut « Clôturée ».`;
        } else if (refusOuBlocage || tauxCouverture < 35) {
            statutConseille = 'NON_CLOTUREE';
            decisionLabel = 'Réponse insuffisante — Maintien « Non clôturée » et escalade conseillée';
            noteSuivi = `Suivi 2e contrôle — Escalade / Relance : La réponse reçue du centre ${f.centreConcerne || ''} ne permet pas de lever l'anomalie « ${f.objet || ''} » (éléments manquants : ${pointsManquants.slice(0, 2).join(', ')}). Maintien à l'état « Non clôturée » et programmation d'une vérification sur place sous 72 heures.`;
        } else {
            statutConseille = 'EN_COURS';
            decisionLabel = 'Actions engagées — Maintien « En cours » jusqu\'à justificatifs complets';
            noteSuivi = `Suivi 2e contrôle : Des actions ont été engagées par le centre ${f.centreConcerne || ''}, mais la clôture reste subordonnée à la transmission des éléments complémentaires (${pointsManquants.slice(0, 2).join(', ')}). Maintien à l'état « En cours » avec nouveau point de contrôle sous 7 jours.`;
        }

        return {
            statutConseille,
            tauxCouverture,
            decisionLabel,
            pointsCouverts,
            pointsManquants,
            noteSuivi
        };
    }

    // =========================================================================
    // 13. TÂCHE 7 — SYNTHÈSES DÉCISIONNELLES MULTI-NIVEAUX (CENTRE / RÉGION / NATIONAL)
    // =========================================================================

    function computeKpis(alertes) {
        const list = Array.isArray(alertes) ? alertes : [];
        const total = list.length;
        const parRisque = { CRITIQUE: 0, ELEVE: 0, MOYEN: 0, FAIBLE: 0 };
        const parEtat = { NON_CLOTUREE: 0, EN_COURS: 0, CLOTUREE: 0 };
        const matrice = {
            NON_CLOTUREE: { CRITIQUE: 0, ELEVE: 0, MOYEN: 0, FAIBLE: 0 },
            EN_COURS: { CRITIQUE: 0, ELEVE: 0, MOYEN: 0, FAIBLE: 0 },
            CLOTUREE: { CRITIQUE: 0, ELEVE: 0, MOYEN: 0, FAIBLE: 0 }
        };
        const parRegion = {};
        const parCentre = {};
        const parDomaine = {};
        let sansAvis = 0;
        let critiquesOuvertes = 0;
        let suivisCount = 0;

        list.forEach((a) => {
            const r = parRisque[a.niveauRisque] !== undefined ? a.niveauRisque : 'MOYEN';
            const e = parEtat[a.etatAlerte] !== undefined ? a.etatAlerte : 'NON_CLOTUREE';
            parRisque[r]++;
            parEtat[e]++;
            matrice[e][r]++;

            if (r === 'CRITIQUE' && e !== 'CLOTUREE') critiquesOuvertes++;
            if (!String(a.avisResponsable || '').trim() && e !== 'CLOTUREE') sansAvis++;
            if (a.estSuivi) suivisCount++;

            const reg = a.regionConcernee || 'NON_RENSEIGNEE';
            parRegion[reg] = (parRegion[reg] || 0) + 1;

            const ctr = a.centreConcerne || 'Non précisé';
            if (!parCentre[ctr]) parCentre[ctr] = { centre: ctr, region: reg, total: 0, critiques: 0, ouvertes: 0 };
            parCentre[ctr].total++;
            if (r === 'CRITIQUE') parCentre[ctr].critiques++;
            if (e !== 'CLOTUREE') parCentre[ctr].ouvertes++;

            const dom = detectDomains(`${a.objet || ''} ${a.description || ''}`)[0].domain;
            parDomaine[dom.label] = (parDomaine[dom.label] || 0) + 1;
        });

        const tauxCloture = total > 0 ? Math.round((parEtat.CLOTUREE / total) * 1000) / 10 : 0;
        const centresUniques = Object.keys(parCentre).filter((c) => c !== 'Non précisé').length;
        const couvertureParc = Math.min(100, Math.round((centresUniques / 140) * 1000) / 10);

        const topCentres = Object.values(parCentre)
            .sort((a, b) => b.critiques - a.critiques || b.ouvertes - a.ouvertes || b.total - a.total)
            .slice(0, 8);

        const topRegions = Object.keys(parRegion)
            .map((k) => ({ region: k, label: REGION_LABELS[k] || k, total: parRegion[k] }))
            .sort((a, b) => b.total - a.total)
            .slice(0, 10);

        const topDomaines = Object.keys(parDomaine)
            .map((label) => ({ domaine: label, total: parDomaine[label], part: total ? Math.round((parDomaine[label] / total) * 100) : 0 }))
            .sort((a, b) => b.total - a.total);

        return {
            total,
            parRisque,
            parEtat,
            matrice,
            tauxCloture,
            sansAvis,
            critiquesOuvertes,
            suivisCount,
            centresUniques,
            couvertureParc,
            topCentres,
            topRegions,
            topDomaines
        };
    }

    function computeDelta(curr, prev, isRate) {
        const diff = Math.round((curr - prev) * 10) / 10;
        const arrow = diff > 0 ? '▲' : diff < 0 ? '▼' : '=';
        if (isRate) {
            return { diff, formatted: `${arrow} ${diff > 0 ? '+' : ''}${diff} pts`, pct: diff };
        }
        if (prev === 0) {
            return { diff, formatted: curr > 0 ? `▲ +${curr} (nouveau)` : '= 0', pct: curr > 0 ? 100 : 0 };
        }
        const pct = Math.round(((curr - prev) / prev) * 100);
        return { diff, formatted: `${arrow} ${diff > 0 ? '+' : ''}${diff} (${pct > 0 ? '+' : ''}${pct} %)`, pct };
    }

    function genererSyntheseMultiNiveaux(alertesCourantes, options) {
        const opts = options || {};
        const niveau = opts.niveau || 'NATIONAL'; // 'CENTRE' | 'REGION' | 'NATIONAL'
        const perimetreLabel = opts.perimetreLabel || (niveau === 'NATIONAL' ? 'National (Siège & 10 Directions Régionales)' : niveau);
        const periodeLabel = opts.periodeLabel || 'Période sélectionnée';
        const kpi = computeKpis(alertesCourantes);
        const prevKpi = Array.isArray(opts.alertesPrecedentes) ? computeKpis(opts.alertesPrecedentes) : null;

        const comparatif = prevKpi ? {
            volume: computeDelta(kpi.total, prevKpi.total, false),
            critiques: computeDelta(kpi.parRisque.CRITIQUE, prevKpi.parRisque.CRITIQUE, false),
            cloturees: computeDelta(kpi.parEtat.CLOTUREE, prevKpi.parEtat.CLOTUREE, false),
            tauxCloture: computeDelta(kpi.tauxCloture, prevKpi.tauxCloture, true),
            sansAvis: computeDelta(kpi.sansAvis, prevKpi.sansAvis, false),
            precedent: prevKpi
        } : null;

        // Synthèse exécutive narrative
        const syntheseParts = [];
        if (kpi.total === 0) {
            syntheseParts.push(`Sur le périmètre « ${perimetreLabel} » (${periodeLabel}), aucune alerte n'est enregistrée sur la période analysée.`);
        } else {
            syntheseParts.push(
                `Sur le périmètre « ${perimetreLabel} » (${periodeLabel}), ${kpi.total} alerte${kpi.total > 1 ? 's ont été recensées' : ' a été recensée'}, dont ${kpi.parRisque.CRITIQUE} de niveau Critique (${kpi.critiquesOuvertes} encore ouverte${kpi.critiquesOuvertes > 1 ? 's' : ''}) et ${kpi.parRisque.ELEVE} de niveau Élevé.`
            );
            syntheseParts.push(
                `Le taux global de clôture s'établit à ${kpi.tauxCloture} % (${kpi.parEtat.CLOTUREE} clôturée${kpi.parEtat.CLOTUREE > 1 ? 's' : ''}, ${kpi.parEtat.EN_COURS} en cours et ${kpi.parEtat.NON_CLOTUREE} non clôturée${kpi.parEtat.NON_CLOTUREE > 1 ? 's' : ''}).`
            );
            if (comparatif) {
                syntheseParts.push(
                    `Par rapport à la période précédente (${opts.periodePrecedenteLabel || 'N-1'}), le volume d'alertes évolue de ${comparatif.volume.formatted} et le taux de clôture de ${comparatif.tauxCloture.formatted}.`
                );
            }
            if (kpi.topDomaines.length > 0) {
                const top = kpi.topDomaines[0];
                syntheseParts.push(`La cause racine dominante porte sur le domaine « ${top.domaine} » (${top.total} alerte${top.total > 1 ? 's' : ''}, soit ${top.part} % du portefeuille).`);
            }
        }

        // Points de vigilance
        const pointsVigilance = [];
        if (kpi.critiquesOuvertes > 0) {
            pointsVigilance.push(`${kpi.critiquesOuvertes} alerte(s) de criticité « Critique » demeure(nt) ouverte(s) et exige(nt) une action prioritaire immédiate.`);
        }
        if (kpi.sansAvis > 0) {
            pointsVigilance.push(`${kpi.sansAvis} alerte(s) ouverte(s) n'ont pas encore reçu d'avis du responsable d'entité : relance ciblée nécessaire.`);
        }
        if (kpi.topCentres.length > 0 && kpi.topCentres[0].total >= 2) {
            const c0 = kpi.topCentres[0];
            pointsVigilance.push(`Foyer d'exposition prioritaire : le centre ${c0.centre} (${c0.region}) concentre ${c0.total} alerte(s) dont ${c0.critiques} critique(s).`);
        }
        if (kpi.tauxCloture < 50 && kpi.total >= 3) {
            pointsVigilance.push(`Taux de clôture inférieur à 50 % (${kpi.tauxCloture} %) : renforcer la cadence des contrôles de suivi (2e contrôle).`);
        }
        if (pointsVigilance.length === 0 && kpi.total > 0) {
            pointsVigilance.push('Situation globalement maîtrisée ; maintenir la vigilance sur le respect des délais de clôture.');
        }

        // Priorités managériales & recommandations consolidées
        const priorites = [];
        if (kpi.critiquesOuvertes > 0) {
            priorites.push('Traiter en priorité absolue les alertes Critiques ouvertes avec PV contradictoires et contrôles de suivi sous 72 heures.');
        }
        if (kpi.sansAvis > 0) {
            priorites.push(`Relancer formellement les chefs de centre concernés pour recueillir les avis responsables manquants (${kpi.sansAvis} dossiers).`);
        }
        if (kpi.topDomaines.length > 0) {
            priorites.push(`Déployer une action préventive ciblée sur la thématique principale « ${kpi.topDomaines[0].domaine} » et partager les bonnes pratiques au niveau régional.`);
        }
        priorites.push('Assurer la revue périodique des plans d\'action lors du prochain comité de pilotage Contrôle Permanent.');

        return {
            niveau,
            perimetreLabel,
            periodeLabel,
            kpi,
            comparatif,
            syntheseExecutive: syntheseParts.join(' '),
            pointsVigilance,
            prioritesManageriales: priorites,
            genereLe: new Date().toISOString(),
            moteur: runtimeState.lastEngineUsed
        };
    }

    // =========================================================================
    // 14. TÂCHE 8 — COACH MÉTIER Q&R & DICTÉE VOCALE (WEB SPEECH API)
    // =========================================================================

    function repondreCoachQuestion(question, contexte) {
        const q = normalizeText(question);
        if (!q) {
            return "Posez-moi une question sur la qualification d'un risque, la rédaction d'une recommandation SMART, le suivi 2e contrôle, la dictée vocale ou la génération de rapports Word / PDF / PowerPoint.";
        }

        if (/critique|eleve|moyen|faible|cotation|qualifier|risque/.test(q)) {
            return "Grille de cotation des risques Barid Al-Maghrib (AC) :\n• CRITIQUE (suivi ≤ 72h) : déficit/écart financier majeur (≥ 10 000 DH ou non justifié), suspicion de fraude, rupture grave de sécurité coffre/caméras, récidive critique.\n• ÉLEVÉ (suivi ≤ 7j) : déficit intermédiaire, défaut de double signature, perte d'envois sensibles ou partage d'identifiants SI.\n• MOYEN (suivi ≤ 15j) : retard opérationnel/instances, tenue incomplète de registres, défaut ponctuel de classement.\n• FAIBLE (suivi ≤ 30j) : écart mineur d'affichage ou d'organisation sans impact financier.";
        }
        if (/brouillon|tiret|dictee|micro|vocal/.test(q)) {
            return "Mode « Brouillon en tirets → Fiche de A à Z » :\n1. Saisissez 3 à 5 tirets simples (ou cliquez sur le bouton Micro pour dicter en français).\n2. Indiquez idéalement le centre, la date, le montant/fait constaté et un éventuel PV ou avis.\n3. Cliquez sur « Générer la Fiche de A à Z » : AC remplit automatiquement les 11 champs, évalue le risque, rédige la recommandation SMART et détecte les doublons/récurrences. Vous restez toujours libre de tout relire et modifier avant validation.";
        }
        if (/smart|recommandation|delai/.test(q)) {
            return "Une recommandation S.M.A.R.T. validée par la Direction Contrôle Générale comporte 4 éléments :\n1. Action corrective immédiate (PV contradictoire, régularisation, sécurisation).\n2. Mesure préventive durable (double comptage, rétablissement double signature, contrôle 1er niveau).\n3. Responsable cible (ex. Chef de centre sous supervision du SOR).\n4. Échéance précise de 2e contrôle (24h/72h pour Critique, 7j pour Élevé, 15j pour Moyen, 30j pour Faible).";
        }
        if (/rapport|word|pdf|ppt|powerpoint|comparaison|n-1|validation/.test(q)) {
            return "Centre de Rapports & Présentations AC :\n• Types disponibles : Journalier (J vs J-1), Hebdomadaire (S vs S-1), Mensuel (M vs M-1), Trimestriel/Semestriel/Annuel (N vs N-1), Période personnalisée, Dossier individuel et Présentation Comité (.pptx modifiable).\n• Validation humaine obligatoire : avant chaque export Word, PDF ou PowerPoint, AC ouvre l'Atelier de Prévisualisation où vous pouvez éditer le titre, ajuster les paragraphes, cocher/décocher les tableaux puis apposer votre visa officiel.";
        }
        if (/2e controle|suivi|cloture|avis/.test(q)) {
            return "Aide au suivi (2e contrôle) :\n• Ne passez une alerte à « Clôturée » que lorsque l'avis du responsable et les pièces justificatives (PV, bordereau de régularisation, preuve de remise en conformité) couvrent l'intégralité de la recommandation.\n• Si des actions sont démarrées mais incomplètes, utilisez « En cours » ; en l'absence de réponse ou de justificatif probant, maintenez « Non clôturée » et générez une note de relance AC.";
        }
        if (/hybride|gemini|openai|cle api|hors ligne/.test(q)) {
            return "Moteur IA Hybride d'Agent Contrôleur (AC) :\n• Par défaut, AC fonctionne 100 % gratuitement et hors ligne grâce au Moteur Expert Métier Barid Al-Maghrib intégré (aucune clé API requise).\n• L'Administrateur peut activer en option une clé API Google Gemini ou OpenAI dans Feuille 4 (Gestion des accès) : en cas d'indisponibilité réseau ou de quota, AC bascule automatiquement et sans coupure sur le Moteur Expert intégré.";
        }

        // Si la question ressemble à un cas métier concret, proposer un diagnostic instantané !
        const qualif = qualifierRisque(question);
        const smart = genererRecommandationSMART(question);
        return `Analyse rapide Agent Contrôleur IA (${qualif.domaineLabel}) :\n• Criticité conseillée : ${qualif.niveauRisque} (score ${qualif.score}/100, suivi sous ${qualif.delaiRecommande}).\n• Risque : ${qualif.risqueIdentifie}\n• Piste de recommandation SMART : ${smart.recommandation}`;
    }

    function creerDicteeVocale(callbacks) {
        const cb = callbacks || {};
        const SpeechRecognition = globalScope.SpeechRecognition || globalScope.webkitSpeechRecognition;
        if (!SpeechRecognition) {
            return {
                supported: false,
                start: () => {
                    if (cb.onError) cb.onError('La dictée vocale Web Speech API nécessite un navigateur compatible (Google Chrome ou Microsoft Edge).');
                },
                stop: () => {}
            };
        }

        const recognition = new SpeechRecognition();
        recognition.lang = cb.lang || 'fr-FR';
        recognition.continuous = true;
        recognition.interimResults = true;
        let isRunning = false;

        recognition.onstart = () => {
            isRunning = true;
            if (cb.onStart) cb.onStart();
        };

        recognition.onresult = (event) => {
            let finalChunk = '';
            let interimChunk = '';
            for (let i = event.resultIndex; i < event.results.length; i++) {
                const transcript = event.results[i][0].transcript;
                if (event.results[i].isFinal) finalChunk += transcript;
                else interimChunk += transcript;
            }
            if (cb.onResult) cb.onResult({ finalText: finalChunk.trim(), interimText: interimChunk.trim() });
        };

        recognition.onerror = (event) => {
            isRunning = false;
            const map = {
                'not-allowed': "Accès au microphone refusé. Autorisez le microphone dans les paramètres du navigateur.",
                'no-speech': 'Aucune voix détectée. Parlez près du microphone puis réessayez.',
                'audio-capture': 'Aucun microphone détecté sur ce poste.',
                network: 'Erreur réseau du service de reconnaissance vocale.'
            };
            if (cb.onError) cb.onError(map[event.error] || `Erreur dictée vocale (${event.error}).`);
        };

        recognition.onend = () => {
            isRunning = false;
            if (cb.onEnd) cb.onEnd();
        };

        return {
            supported: true,
            isRunning: () => isRunning,
            start: () => {
                if (isRunning) return;
                try { recognition.start(); } catch (e) { if (cb.onError) cb.onError(e.message); }
            },
            stop: () => {
                if (!isRunning) return;
                try { recognition.stop(); } catch (e) {}
            }
        };
    }

    // =========================================================================
    // 15. API PUBLIQUE UNIVERSELLE (PLUG & PLAY)
    // =========================================================================

    function configure(options) {
        const opts = options || {};
        if (opts.profile && PROFILES[opts.profile]) {
            runtimeState.activeProfile = opts.profile;
        }
        if (opts.hybridConfig) {
            saveLocalHybridConfig(opts.hybridConfig);
        }
        return getActiveProfile();
    }

    function getActiveProfile() {
        return PROFILES[runtimeState.activeProfile] || PROFILES.GA_V2;
    }

    const api = {
        IDENTITY,
        PROFILES,
        CENTRES_PAR_REGION,
        REGION_LABELS,
        KNOWLEDGE_DOMAINS,

        // Configuration & Mode Hybride
        configure,
        getActiveProfile,
        getHybridConfig,
        saveLocalHybridConfig,
        loadHybridConfigFromCloud,
        saveHybridConfigToCloud,
        isCloudModeReady,
        testCloudConnection,
        getLastEngineUsed: () => runtimeState.lastEngineUsed,

        // Les 9 tâches métier (Tâches 1 à 8 ici, Tâche 9 dans agent-controleur-livrables.js)
        genererFicheDepuisBrouillon,
        redigerFicheLocaleDepuisBrouillon,
        qualifierRisque,
        genererRecommandationSMART,
        controlerQualiteFiche,
        detecterDoublonsEtRecurrences,
        evaluerSuiviDeuxiemeControle,
        genererSyntheseMultiNiveaux,
        repondreCoachQuestion,
        creerDicteeVocale,

        // Utilitaires exposés pour agent-controleur-livrables.js et intégrations futures (FCI, Audit, Inspection)
        utils: {
            normalizeText,
            tokenize,
            formatDateFR,
            formatMontantDH,
            formatMontantCompactDH,
            todayISO,
            extractDateISO,
            extractMontants,
            extractRegionAndCentre,
            parseBrouillonBullets,
            detectDomains,
            computeKpis,
            computeDelta
        }
    };

    if (typeof module !== 'undefined' && module.exports) {
        module.exports = api;
    }
    if (globalScope) {
        globalScope.AgentControleurIA = api;
    }
})(typeof window !== 'undefined' ? window : (typeof global !== 'undefined' ? global : this));
