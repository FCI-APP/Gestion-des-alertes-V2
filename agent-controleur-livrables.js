/**
 * ============================================================================
 * AGENT CONTRÔLEUR IA (AC) — MOTEUR UNIVERSEL DE RAPPORTS & PRÉSENTATIONS V2.1
 * ============================================================================
 * Module autonome (Tâche 9 & Section 4 du Cahier des Charges + Types_de_Rapports_Professionnels) :
 *   - 7 périodicités / types de livrables (Journalier, Hebdomadaire, Mensuel,
 *     Trimestriel/Semestriel/Annuel, Personnalisé, Dossier Individuel, Présentation Comité)
 *   - 7 Modèles de Rapports Professionnels selon l'objectif (Descriptif, Analytique,
 *     Comparatif, De contrôle/d'audit, D'incident/d'enquête, De recommandation, Prévisionnel)
 *   - 3 Formes Destinataires (Synthèse / Exécutif, Détaillé / Technique, Suivi / Avancement)
 *   - Téléchargement de Modèles Types vierges (Word .doc / PDF / PowerPoint .pptx)
 *   - Import d'un Modèle officiel de la Direction (.docx, .doc, .html, .txt, .json)
 *     avec extraction native .docx côté navigateur et application dans Word / PDF / PPTX
 *   - Circuit obligatoire de Prévisualisation, Édition libre & Visa de Validation Humaine
 * ============================================================================
 */
(function (globalScope) {
    'use strict';

    const PPTXGEN_CDN_URL = 'https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js';
    const DIRECTION_TEMPLATE_STORAGE_KEY = 'ga_v2_ac_direction_template_v1';

    const REPORT_TYPES = Object.freeze({
        JOURNALIER: {
            id: 'JOURNALIER',
            label: '1. Rapport Journalier (Quotidien)',
            shortLabel: 'Rapport Journalier',
            comparaisonDesc: 'Jour J vs Jour J-1',
            usage: 'Point quotidien rapide pour le Chef de service, Directeur ou Contrôleur régional.'
        },
        HEBDOMADAIRE: {
            id: 'HEBDOMADAIRE',
            label: '2. Rapport Hebdomadaire (7 jours)',
            shortLabel: 'Rapport Hebdomadaire',
            comparaisonDesc: 'Semaine S vs Semaine S-1',
            usage: "Suivi hebdomadaire d'activité des centres et relance des entités sans avis."
        },
        MENSUEL: {
            id: 'MENSUEL',
            label: '3. Rapport Mensuel (AAAA-MM)',
            shortLabel: 'Rapport Mensuel',
            comparaisonDesc: 'Mois M vs Mois M-1',
            usage: "Comité mensuel régional ou national : classements, causes racines, plan d'action."
        },
        TRIMESTRIEL: {
            id: 'TRIMESTRIEL',
            label: '4A. Rapport Trimestriel (T1–T4)',
            shortLabel: 'Rapport Trimestriel',
            comparaisonDesc: 'Trimestre N vs Trimestre N-1',
            usage: 'Revue trimestrielle des tendances structurelles & benchmark inter-régions.'
        },
        SEMESTRIEL: {
            id: 'SEMESTRIEL',
            label: '4B. Rapport Semestriel (S1–S2)',
            shortLabel: 'Rapport Semestriel',
            comparaisonDesc: 'Semestre N vs Semestre N-1',
            usage: 'Bilan semestriel consolidé pour la Direction Contrôle Générale.'
        },
        ANNUEL: {
            id: 'ANNUEL',
            label: '4C. Rapport Annuel (Année A)',
            shortLabel: 'Rapport Annuel',
            comparaisonDesc: 'Année N vs Année N-1',
            usage: 'Bilan annuel de gouvernance consolidé à destination de la Direction Générale.'
        },
        PERSONNALISE: {
            id: 'PERSONNALISE',
            label: '5. Rapport Période Personnalisée',
            shortLabel: 'Rapport Période Personnalisée',
            comparaisonDesc: 'Période choisie vs période précédente équivalente',
            usage: 'Analyses ponctuelles sur une campagne de contrôle ou un périmètre ciblé.'
        },
        DOSSIER_INDIVIDUEL: {
            id: 'DOSSIER_INDIVIDUEL',
            label: "6. Dossier d'Alerte Individuel",
            shortLabel: "Dossier d'Alerte Individuel",
            comparaisonDesc: 'Comparatif vs historique multi-années du même centre (récurrences)',
            usage: "Dossier complet d'instruction d'une anomalie critique ou d'un recontrôle."
        },
        PRESENTATION_COMITE: {
            id: 'PRESENTATION_COMITE',
            label: '7. Présentation Comité / Direction (.pptx)',
            shortLabel: 'Présentation Comité / Direction',
            comparaisonDesc: 'KPI clés, comparaisons N vs N-1, Matrice État × Risque, Top zones',
            usage: 'Support de présentation prêt à projeter et librement modifiable sous PowerPoint.'
        }
    });

    // 7 Modèles de Rapports Professionnels (Guide Types_de_Rapports_Professionnels.docx)
    const REPORT_MODELS = Object.freeze({
        CONTROLE_AUDIT: {
            id: 'CONTROLE_AUDIT',
            label: "De contrôle / d'audit (Conformité & Risques)",
            shortLabel: 'Contrôle / Audit',
            objectif: 'Vérifie le respect des procédures et réglementations, relève les écarts (anomalies) et évalue le niveau de risque.',
            defaultSections: { kpiComparatif: true, matrice: true, domaines: true, topZones: true, tableauAlertes: true, recommandations: true },
            trameSections: ['1. Synthèse Exécutive de Conformité', '2. Indicateurs & Comparatif N vs N-1', '3. Matrice État × Niveau de Risque', '4. Non-conformités par Processus', '5. Plan de Remédiation & Délais de 2e Contrôle']
        },
        DESCRIPTIF: {
            id: 'DESCRIPTIF',
            label: 'Descriptif (Informatif / Déclaratif)',
            shortLabel: 'Descriptif',
            objectif: 'Présente les faits, les chiffres et la situation tels quels, de manière objective et neutre, sans interprétation ni jugement.',
            defaultSections: { kpiComparatif: true, matrice: true, domaines: false, topZones: true, tableauAlertes: true, recommandations: false },
            trameSections: ['1. Situation Factuelle & Volumétrie', '2. État Descriptif des Alertes par Statut', '3. Répartition Géographique & Centres', '4. Registre Déclaratif des Alertes de la Période']
        },
        ANALYTIQUE: {
            id: 'ANALYTIQUE',
            label: 'Analytique (Causes racines & Tendances)',
            shortLabel: 'Analytique',
            objectif: 'Explique les causes profondes de la situation, interprète les données chiffrées et dégage les tendances majeures.',
            defaultSections: { kpiComparatif: true, matrice: true, domaines: true, topZones: true, tableauAlertes: false, recommandations: true },
            trameSections: ['1. Synthèse Analytique & Interprétation', '2. Évolution des Indicateurs (N vs N-1)', '3. Analyse des Causes Racines par Processus', '4. Foyers d\'Exposition & Facteurs Explicatifs', '5. Pistes d\'Amélioration Structurelles']
        },
        COMPARATIF: {
            id: 'COMPARATIF',
            label: 'Comparatif (N vs N-1 & Benchmark Entités)',
            shortLabel: 'Comparatif',
            objectif: 'Met en parallèle plusieurs périodes, régions ou centres à partir de critères identiques pour mesurer les écarts.',
            defaultSections: { kpiComparatif: true, matrice: true, domaines: true, topZones: true, tableauAlertes: false, recommandations: true },
            trameSections: ['1. Synthèse Comparative N vs N-1', '2. Tableau Comparatif des KPIs Clés', '3. Benchmark Inter-Centres / Inter-Régions', '4. Écarts de Performance & Taux de Clôture', '5. Recommandations d\'Harmonisation']
        },
        INCIDENT_ENQUETE: {
            id: 'INCIDENT_ENQUETE',
            label: "D'incident (ou d'Enquête)",
            shortLabel: 'Incident / Enquête',
            objectif: "Retrace chronologiquement un événement anormal précis, détermine sa cause racine, mesure son impact et établit les responsabilités.",
            defaultSections: { kpiComparatif: true, matrice: false, domaines: true, topZones: true, tableauAlertes: true, recommandations: true },
            trameSections: ['1. Chronologie & Faits Établis', '2. Cause Racine & Failles de Contrôle', '3. Évaluation des Impacts (Financier, Opérationnel, Sûreté)', '4. Historique Multi-Années & Responsabilités', '5. Mesures Conservatoires & Actions Correctives']
        },
        RECOMMANDATION: {
            id: 'RECOMMANDATION',
            label: 'De recommandation (Décisionnel & Arbitrage)',
            shortLabel: 'Recommandation / Décisionnel',
            objectif: "Évalue les priorités d'action et formule un plan d'action chiffré et arbitré pour aider la Direction à trancher.",
            defaultSections: { kpiComparatif: true, matrice: true, domaines: true, topZones: true, tableauAlertes: false, recommandations: true },
            trameSections: ['1. Note d\'Arbitrage Exécutive', '2. Diagnostic Chiffré des Enjeux Prioritaires', '3. Scénarios & Options de Remédiation', '4. Plan d\'Action S.M.A.R.T. Priorisé (Court / Moyen Terme)', '5. Décisions Attendues de la Direction']
        },
        PREVISIONNEL: {
            id: 'PREVISIONNEL',
            label: 'Prévisionnel (ou Prospectif — Cartographie Risques)',
            shortLabel: 'Prévisionnel / Prospectif',
            objectif: "Projette l'évolution des volumes d'anomalies et des risques futurs à partir de l'historique multi-années.",
            defaultSections: { kpiComparatif: true, matrice: true, domaines: true, topZones: true, tableauAlertes: false, recommandations: true },
            trameSections: ['1. Tendances Historiques & Projection', '2. Cartographie Prospective des Zones à Risque', '3. Processus sous Surveillance Renforcée', '4. Programme Prévisionnel de Missions & 2e Contrôles', '5. Mesures Préventives Anticipées']
        }
    });

    // 3 Formes selon le destinataire (Section 03 de Types_de_Rapports_Professionnels.docx)
    const REPORT_FORMS = Object.freeze({
        SYNTHESE: {
            id: 'SYNTHESE',
            label: 'Rapport de synthèse / Exécutif (1–2 pages · Direction Générale / Comité)',
            shortLabel: 'Synthèse Exécutive',
            defaultPpt: 'FLASH',
            maxAlertsInTable: 10
        },
        DETAILLE: {
            id: 'DETAILLE',
            label: 'Rapport détaillé / Technique (Complet + tableaux & annexes · Chefs de service)',
            shortLabel: 'Détaillé Technique',
            defaultPpt: 'COMPLET',
            maxAlertsInTable: 100
        },
        SUIVI: {
            id: 'SUIVI',
            label: "Rapport de suivi / d'Avancement (Clôtures, En cours, En retard & Échéances)",
            shortLabel: 'Suivi & Avancement',
            defaultPpt: 'STANDARD',
            maxAlertsInTable: 40
        }
    });

    const ETAT_LABELS = { NON_CLOTUREE: 'Non clôturée', EN_COURS: 'En cours', CLOTUREE: 'Clôturée' };
    const RISQUE_LABELS = { CRITIQUE: 'Critique', ELEVE: 'Élevé', MOYEN: 'Moyen', FAIBLE: 'Faible' };

    // =========================================================================
    // 1. GESTION DES MODÈLES DE LA DIRECTION (IMPORT .docx/.html/.txt + STOCKAGE)
    // =========================================================================

    function getSavedDirectionTemplate() {
        try {
            if (typeof localStorage === 'undefined') return null;
            const raw = localStorage.getItem(DIRECTION_TEMPLATE_STORAGE_KEY);
            return raw ? JSON.parse(raw) : null;
        } catch (e) {
            return null;
        }
    }

    function saveDirectionTemplate(tpl) {
        try {
            if (typeof localStorage === 'undefined') return;
            if (tpl) localStorage.setItem(DIRECTION_TEMPLATE_STORAGE_KEY, JSON.stringify(tpl));
            else localStorage.removeItem(DIRECTION_TEMPLATE_STORAGE_KEY);
        } catch (e) {}
    }

    // Extracteur ZIP/DOCX natif 100 % navigateur (zéro dépendance externe) via DecompressionStream
    async function extractDocxTextAndHeadings(arrayBuffer) {
        const bytes = new Uint8Array(arrayBuffer);
        const view = new DataView(arrayBuffer);
        // Recherche du End of Central Directory (0x06054b50)
        let eocdOffset = -1;
        for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
            if (view.getUint32(i, true) === 0x06054b50) { eocdOffset = i; break; }
        }
        if (eocdOffset < 0) throw new Error('Fichier .docx invalide (signature ZIP absente).');

        const cdSize = view.getUint32(eocdOffset + 12, true);
        const cdOffset = view.getUint32(eocdOffset + 16, true);
        const dec = new TextDecoder('utf-8');
        let ptr = cdOffset;
        let docEntry = null;

        while (ptr < cdOffset + cdSize) {
            if (view.getUint32(ptr, true) !== 0x02014b50) break;
            const compMethod = view.getUint16(ptr + 10, true);
            const compSize = view.getUint32(ptr + 20, true);
            const nameLen = view.getUint16(ptr + 28, true);
            const extraLen = view.getUint16(ptr + 30, true);
            const commentLen = view.getUint16(ptr + 32, true);
            const localHeaderOffset = view.getUint32(ptr + 42, true);
            const fileName = dec.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
            if (fileName === 'word/document.xml') {
                docEntry = { compMethod, compSize, localHeaderOffset };
                break;
            }
            ptr += 46 + nameLen + extraLen + commentLen;
        }
        if (!docEntry) throw new Error('Contenu word/document.xml introuvable dans le fichier .docx.');

        const lh = docEntry.localHeaderOffset;
        const lhNameLen = view.getUint16(lh + 26, true);
        const lhExtraLen = view.getUint16(lh + 28, true);
        const dataStart = lh + 30 + lhNameLen + lhExtraLen;
        const compressed = bytes.subarray(dataStart, dataStart + docEntry.compSize);

        let xmlText = '';
        if (docEntry.compMethod === 0) {
            xmlText = dec.decode(compressed);
        } else if (docEntry.compMethod === 8 && typeof DecompressionStream !== 'undefined') {
            const ds = new DecompressionStream('deflate-raw');
            const writer = ds.writable.getWriter();
            writer.write(compressed);
            writer.close();
            const outBuf = await new Response(ds.readable).arrayBuffer();
            xmlText = dec.decode(new Uint8Array(outBuf));
        } else {
            throw new Error('Navigateur non compatible avec la décompression .docx native (utilisez Chrome ou Edge).');
        }

        // Extraire paragraphes et rubriques du XML Word
        const paras = [];
        const pMatches = xmlText.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) || [];
        pMatches.forEach((pXml) => {
            const texts = (pXml.match(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g) || [])
                .map((t) => t.replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>'))
                .join('')
                .trim();
            if (texts) paras.push(texts);
        });
        return paras;
    }

    async function importerModeleDirection(file) {
        if (!file) throw new Error('Aucun fichier sélectionné.');
        const name = file.name || 'Modele_Direction';
        const lower = name.toLowerCase();
        let lignes = [];

        if (lower.endsWith('.docx')) {
            const buf = await file.arrayBuffer();
            lignes = await extractDocxTextAndHeadings(buf);
        } else if (lower.endsWith('.json')) {
            const txt = await file.text();
            const parsed = JSON.parse(txt);
            const tpl = {
                nom: parsed.nom || name,
                entete: parsed.entete || '',
                sections: Array.isArray(parsed.sections) ? parsed.sections : [],
                notesPied: parsed.notesPied || '',
                importedAt: new Date().toISOString()
            };
            saveDirectionTemplate(tpl);
            return tpl;
        } else {
            const rawText = await file.text();
            const stripped = rawText.replace(/<style[\s\S]*?<\/style>/gi, '').replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<[^>]+>/g, '\n');
            lignes = stripped.split(/\r?\n+/).map((l) => l.trim()).filter((l) => l.length >= 3);
        }

        // Détecter automatiquement l'en-tête institutionnel et les rubriques / sections numérotées
        const entete = lignes.slice(0, 2).join(' — ').slice(0, 180);
        const sections = lignes
            .filter((l) => l.length >= 4 && l.length <= 120 && (/^(?:[0-9]{1,2}[.)\-\s]|[IVX]+\.|SECTION|CHAPITRE|PARTIE|ANNEXE)/i.test(l) || l === l.toUpperCase()))
            .slice(0, 12);

        const finalSections = sections.length >= 2
            ? sections
            : lignes.slice(0, 8).map((l, i) => `${i + 1}. ${l.slice(0, 90)}`);

        const tpl = {
            nom: name,
            entete: entete || 'Modèle Officiel Direction Contrôle Générale — Barid Al-Maghrib',
            sections: finalSections,
            extraitBrut: lignes.slice(0, 15).join('\n'),
            importedAt: new Date().toISOString()
        };
        saveDirectionTemplate(tpl);
        return tpl;
    }

    // =========================================================================
    // 2. UTILITAIRES DATES & PÉRIODES N vs N-1
    // =========================================================================

    function pad2(n) { return String(n).padStart(2, '0'); }
    function toISO(d) { return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`; }
    function parseISO(iso) {
        if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return new Date();
        const [y, m, d] = iso.split('-').map(Number);
        return new Date(y, m - 1, d);
    }
    function addDays(d, days) {
        const out = new Date(d.getFullYear(), d.getMonth(), d.getDate());
        out.setDate(out.getDate() + days);
        return out;
    }
    function formatDateFR(iso) {
        if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '';
        const [y, m, d] = iso.split('-');
        return `${d}/${m}/${y}`;
    }
    function formatDateTimeFR(dObj) {
        const d = dObj instanceof Date ? dObj : new Date();
        return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()} à ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
    }
    function escapeHtml(str) {
        return String(str || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
    }

    function getDefaultDateRangeForType(type) {
        const now = new Date();
        const y = now.getFullYear();
        const m = now.getMonth(); // 0..11
        if (type === 'JOURNALIER') {
            const d = toISO(now);
            return { dateDebut: d, dateFin: d };
        }
        if (type === 'HEBDOMADAIRE') {
            return { dateDebut: toISO(addDays(now, -6)), dateFin: toISO(now) };
        }
        if (type === 'MENSUEL') {
            return { dateDebut: toISO(new Date(y, m, 1)), dateFin: toISO(new Date(y, m + 1, 0)) };
        }
        if (type === 'TRIMESTRIEL') {
            const sm = Math.floor(m / 3) * 3;
            return { dateDebut: toISO(new Date(y, sm, 1)), dateFin: toISO(new Date(y, sm + 3, 0)) };
        }
        if (type === 'SEMESTRIEL') {
            const sm = m < 6 ? 0 : 6;
            return { dateDebut: toISO(new Date(y, sm, 1)), dateFin: toISO(new Date(y, sm + 6, 0)) };
        }
        if (type === 'ANNUEL') {
            return { dateDebut: `${y}-01-01`, dateFin: `${y}-12-31` };
        }
        return { dateDebut: toISO(addDays(now, -29)), dateFin: toISO(now) };
    }

    function calculerPeriodes(type, params) {
        const p = params || {};

        // Mode unifié Agenda : dès que dateDebut et dateFin sont fournis, on calcule N et N-1 intelligemment
        if (p.dateDebut && p.dateFin) {
            const d1 = parseISO(p.dateDebut);
            const d2 = parseISO(p.dateFin);
            const s = d1 <= d2 ? d1 : d2;
            const e = d1 <= d2 ? d2 : d1;
            const startN = toISO(s);
            const endN = toISO(e);
            const dur = Math.max(1, Math.round((e - s) / 86400000) + 1);

            let startN1, endN1, labelN, labelN1;
            const lastDayOfEndMonth = new Date(e.getFullYear(), e.getMonth() + 1, 0).getDate();
            const isFullSingleMonth = s.getDate() === 1 && s.getFullYear() === e.getFullYear() && s.getMonth() === e.getMonth() && e.getDate() === lastDayOfEndMonth;
            const isFullYear = s.getDate() === 1 && s.getMonth() === 0 && e.getDate() === 31 && e.getMonth() === 11 && s.getFullYear() === e.getFullYear();

            if (startN === endN) {
                const prev = addDays(s, -1);
                startN1 = endN1 = toISO(prev);
                labelN = `Journée du ${formatDateFR(startN)}`;
                labelN1 = `Jour J-1 (${formatDateFR(startN1)})`;
            } else if (isFullYear) {
                const py = s.getFullYear() - 1;
                startN1 = `${py}-01-01`;
                endN1 = `${py}-12-31`;
                labelN = `Du ${formatDateFR(startN)} au ${formatDateFR(endN)}`;
                labelN1 = `Année N-1 (${formatDateFR(startN1)} au ${formatDateFR(endN1)})`;
            } else if (isFullSingleMonth) {
                const pf = new Date(s.getFullYear(), s.getMonth() - 1, 1);
                const pl = new Date(s.getFullYear(), s.getMonth(), 0);
                startN1 = toISO(pf);
                endN1 = toISO(pl);
                labelN = `Du ${formatDateFR(startN)} au ${formatDateFR(endN)}`;
                labelN1 = `Mois M-1 (${formatDateFR(startN1)} au ${formatDateFR(endN1)})`;
            } else {
                const pe = addDays(s, -1);
                const ps = addDays(pe, -(dur - 1));
                startN1 = toISO(ps);
                endN1 = toISO(pe);
                labelN = `Du ${formatDateFR(startN)} au ${formatDateFR(endN)}`;
                labelN1 = `Période N-1 (${formatDateFR(startN1)} au ${formatDateFR(endN1)})`;
            }
            return { startN, endN, startN1, endN1, labelN, labelN1 };
        }

        // Compatibilité ascendante si appelé par programmation avec annee/mois/trimestre/dateRef
        const refDate = parseISO(p.dateRef || toISO(new Date()));
        const y = Number(p.annee || refDate.getFullYear());
        const m = Number(p.mois || (refDate.getMonth() + 1));
        let startN, endN, startN1, endN1, labelN, labelN1;

        if (type === 'JOURNALIER') {
            startN = endN = toISO(refDate);
            startN1 = endN1 = toISO(addDays(refDate, -1));
            labelN = `Journée du ${formatDateFR(startN)}`;
            labelN1 = `Jour J-1 (${formatDateFR(startN1)})`;
        } else if (type === 'HEBDOMADAIRE') {
            endN = toISO(refDate);
            const sN = addDays(refDate, -6);
            startN = toISO(sN);
            const eN1 = addDays(sN, -1);
            startN1 = toISO(addDays(eN1, -6));
            endN1 = toISO(eN1);
            labelN = `Semaine du ${formatDateFR(startN)} au ${formatDateFR(endN)}`;
            labelN1 = `Semaine S-1 (${formatDateFR(startN1)} au ${formatDateFR(endN1)})`;
        } else if (type === 'MENSUEL') {
            const first = new Date(y, m - 1, 1);
            const last = new Date(y, m, 0);
            const prevFirst = new Date(y, m - 2, 1);
            const prevLast = new Date(y, m - 1, 0);
            startN = toISO(first); endN = toISO(last);
            startN1 = toISO(prevFirst); endN1 = toISO(prevLast);
            labelN = `Mois ${pad2(m)}/${y}`;
            labelN1 = `Mois M-1 (${pad2(prevFirst.getMonth() + 1)}/${prevFirst.getFullYear()})`;
        } else if (type === 'TRIMESTRIEL') {
            const trim = Number(p.trimestre || Math.ceil(m / 3));
            const sm = (trim - 1) * 3;
            startN = toISO(new Date(y, sm, 1));
            endN = toISO(new Date(y, sm + 3, 0));
            const py = trim === 1 ? y - 1 : y;
            const pt = trim === 1 ? 4 : trim - 1;
            const psm = (pt - 1) * 3;
            startN1 = toISO(new Date(py, psm, 1));
            endN1 = toISO(new Date(py, psm + 3, 0));
            labelN = `T${trim} ${y}`;
            labelN1 = `T${pt} ${py}`;
        } else if (type === 'SEMESTRIEL') {
            const sem = Number(p.semestre || (m <= 6 ? 1 : 2));
            const sm = sem === 1 ? 0 : 6;
            startN = toISO(new Date(y, sm, 1));
            endN = toISO(new Date(y, sm + 6, 0));
            const py = sem === 1 ? y - 1 : y;
            const ps = sem === 1 ? 2 : 1;
            const psm = ps === 1 ? 0 : 6;
            startN1 = toISO(new Date(py, psm, 1));
            endN1 = toISO(new Date(py, psm + 6, 0));
            labelN = `S${sem} ${y}`;
            labelN1 = `S${ps} ${py}`;
        } else {
            startN = `${y}-01-01`; endN = `${y}-12-31`;
            startN1 = `${y - 1}-01-01`; endN1 = `${y - 1}-12-31`;
            labelN = `Année ${y}`;
            labelN1 = `Année ${y - 1}`;
        }
        return { startN, endN, startN1, endN1, labelN, labelN1 };
    }

    // =========================================================================
    // 3. AGRÉGATION MULTI-FEUILLES & CONTRÔLE STRICT DES PÉRIMÈTRES
    // =========================================================================

    function getCurrentUserSafe() {
        try { return globalScope.GAAuth && globalScope.GAAuth.getCurrentUser ? globalScope.GAAuth.getCurrentUser() : null; }
        catch (e) { return null; }
    }

    function isSiegeUserSafe(user) {
        try { if (globalScope.GAAuth && globalScope.GAAuth.isSiegeUser) return globalScope.GAAuth.isSiegeUser(user); }
        catch (e) {}
        return Boolean(user && (user.region === 'SIEGE' || ['ADMIN', 'DIRECTEUR', 'CHEF_SERVICE'].includes(user.role)));
    }

    function chargerAlertesDisponibles(sourceAlertes) {
        if (Array.isArray(sourceAlertes)) return sourceAlertes.slice();
        try {
            if (globalScope.GADatabase && typeof globalScope.GADatabase.readLocalAlerts === 'function') {
                return globalScope.GADatabase.readLocalAlerts() || [];
            }
            if (typeof localStorage !== 'undefined') {
                const raw = localStorage.getItem('ga_v2_bdd_alertes_store_v1');
                if (raw) return JSON.parse(raw) || [];
            }
        } catch (e) {}
        return [];
    }

    function filtrerParPerimetre(alertes, user, scopeOpts) {
        const opts = scopeOpts || {};
        const isSiege = isSiegeUserSafe(user);
        const userRegion = (user && user.region) || '';
        let niveau = opts.niveau || (isSiege ? 'NATIONAL' : 'REGION');
        let region = opts.region || (!isSiege ? userRegion : '');
        let centre = opts.centre || '';

        if (!isSiege && userRegion) {
            if (niveau === 'NATIONAL') niveau = 'REGION';
            region = userRegion;
        }

        const filtered = (alertes || []).filter((a) => {
            if (!a) return false;
            if (niveau === 'CENTRE' && centre) return String(a.centreConcerne || '').toUpperCase() === String(centre).toUpperCase();
            if (niveau === 'REGION' && region) return String(a.regionConcernee || '').toUpperCase() === String(region).toUpperCase();
            return true;
        });

        const IA = globalScope.AgentControleurIA;
        const regLabel = (IA && IA.REGION_LABELS && IA.REGION_LABELS[region]) || region;
        let perimetreLabel = 'National — Siège & 10 Directions Régionales';
        if (niveau === 'CENTRE' && centre) perimetreLabel = `Centre ${centre}${region ? ` (Région ${regLabel})` : ''}`;
        else if (niveau === 'REGION' && region) perimetreLabel = `Direction Régionale ${regLabel}`;

        return { alertes: filtered, niveau, region, centre, perimetreLabel };
    }

    function filterByDateRange(alertes, startISO, endISO) {
        return (alertes || []).filter((a) => {
            const d = String((a && a.dateAlerte) || '').slice(0, 10);
            return Boolean(d && d >= startISO && d <= endISO);
        });
    }

    // Adaptation du discours rédactionnel selon le Modèle Professionnel & la Forme choisis
    function adapterSyntheseAuModele(baseSynthese, modelInfo, formInfo, perimetreLabel, periodeLabel, periodePrevLabel) {
        const k = baseSynthese.kpi;
        const c = baseSynthese.comparatif;
        const prefixes = {
            DESCRIPTIF: `[Rapport Descriptif — ${formInfo.shortLabel}] État factuel et objectif sur le périmètre « ${perimetreLabel} » (${periodeLabel}) : ${k.total} alerte(s) enregistrée(s) (${k.parEtat.CLOTUREE} clôturée(s), ${k.parEtat.EN_COURS} en cours, ${k.parEtat.NON_CLOTUREE} non clôturée(s)) réparties sur ${k.centresUniques} centre(s).`,
            ANALYTIQUE: `[Rapport Analytique — ${formInfo.shortLabel}] Analyse des causes racines et tendances sur « ${perimetreLabel} » (${periodeLabel}) : ${baseSynthese.syntheseExecutive}`,
            COMPARATIF: `[Rapport Comparatif — ${formInfo.shortLabel}] Mise en parallèle ${periodeLabel} vs ${periodePrevLabel} sur « ${perimetreLabel} » : Volume ${c ? c.volume.formatted : k.total}, Alertes critiques ${c ? c.critiques.formatted : k.parRisque.CRITIQUE}, Taux de clôture ${k.tauxCloture} % (${c ? c.tauxCloture.formatted : 'base initiale'}).`,
            CONTROLE_AUDIT: `[Rapport de Contrôle / Audit — ${formInfo.shortLabel}] ${baseSynthese.syntheseExecutive}`,
            INCIDENT_ENQUETE: `[Rapport d'Incident / d'Enquête — ${formInfo.shortLabel}] Instruction factuelle des anomalies majeures sur « ${perimetreLabel} » (${periodeLabel}) : ${k.parRisque.CRITIQUE} événement(s) Critique(s) dont ${k.critiquesOuvertes} encore ouvert(s), nécessitant analyse de cause racine et mesures conservatoires.`,
            RECOMMANDATION: `[Note Décisionnelle & Recommandations — ${formInfo.shortLabel}] En vue d'arbitrage par la Direction sur « ${perimetreLabel} » (${periodeLabel}) : ${baseSynthese.syntheseExecutive}`,
            PREVISIONNEL: `[Rapport Prévisionnel / Prospectif — ${formInfo.shortLabel}] Projection des tendances de risque à partir des données observées sur « ${perimetreLabel} » (${periodeLabel}) : ${k.topDomaines.length ? `le processus « ${k.topDomaines[0].domaine} » (${k.topDomaines[0].part} %) constitue le principal axe de vigilance prospective` : 'surveillance préventive recommandée sur les zones sensibles'}, avec ${k.critiquesOuvertes} dossier(s) critique(s) à solder prioritairement.`
        };
        return prefixes[modelInfo.id] || baseSynthese.syntheseExecutive;
    }

    // =========================================================================
    // 3 BIS. GÉNÉRATEUR DE STRUCTURE DÉTAILLÉE (INTRO · COMMENTAIRES TABLEAUX · CONCLUSION)
    // =========================================================================

    function construireStructureDetailleeRapport(model) {
        const s = model.synthese || {};
        const k = s.kpi || { total: 0, parRisque: { CRITIQUE: 0, ELEVE: 0, MOYEN: 0, FAIBLE: 0 }, parEtat: { CLOTUREE: 0, EN_COURS: 0, NON_CLOTUREE: 0 }, matrice: { NON_CLOTUREE: { CRITIQUE: 0, ELEVE: 0, MOYEN: 0, FAIBLE: 0 }, EN_COURS: { CRITIQUE: 0, ELEVE: 0, MOYEN: 0, FAIBLE: 0 }, CLOTUREE: { CRITIQUE: 0, ELEVE: 0, MOYEN: 0, FAIBLE: 0 } }, tauxCloture: 0, sansAvis: 0, critiquesOuvertes: 0, suivisCount: 0, centresUniques: 0, couvertureParc: 0, topCentres: [], topRegions: [], topDomaines: [] };
        const c = s.comparatif || null;
        const prev = c ? c.precedent : null;
        const mInfo = model.modelInfo || REPORT_MODELS.CONTROLE_AUDIT;
        const fInfo = model.formInfo || REPORT_FORMS.DETAILLE;
        const tInfo = model.typeInfo || REPORT_TYPES.MENSUEL;
        const perim = model.perimetreLabel || 'Réseau Barid Al-Maghrib';
        const perN = model.periodeLabel || 'Période en cours';
        const perN1 = model.periodePrecedenteLabel || 'Période de référence N-1';
        const isIndiv = model.type === 'DOSSIER_INDIVIDUEL';

        const pct = (part, total) => (total > 0 ? Math.round((part / total) * 1000) / 10 : 0);
        const totalOuvertes = (k.parEtat.NON_CLOTUREE || 0) + (k.parEtat.EN_COURS || 0);
        const hautRisque = (k.parRisque.CRITIQUE || 0) + (k.parRisque.ELEVE || 0);
        const partHautRisque = pct(hautRisque, k.total);
        const partCritique = pct(k.parRisque.CRITIQUE || 0, k.total);
        const topDom1 = (k.topDomaines && k.topDomaines[0]) || null;
        const topDom2 = (k.topDomaines && k.topDomaines[1]) || null;
        const topC1 = (k.topCentres && k.topCentres[0]) || null;
        const topC2 = (k.topCentres && k.topCentres[1]) || null;
        const topC3 = (k.topCentres && k.topCentres[2]) || null;

        const objectifsParModele = {
            DESCRIPTIF: "Ce rapport descriptif vise à restituer, de manière rigoureuse, factuelle et exhaustive, l'état consolidé des alertes de contrôle permanent enregistrées sur le périmètre retenu, sans biais d'interprétation, afin d'offrir aux responsables une photographie fiable de la situation opérationnelle.",
            ANALYTIQUE: "Ce rapport analytique a pour vocation d'approfondir la compréhension des mécanismes générateurs d'anomalies, d'identifier les causes racines par processus métier Barid Al-Maghrib, de mesurer la concentration des risques et d'éclairer les arbitrages techniques et organisationnels.",
            COMPARATIF: "Ce rapport comparatif met en perspective les performances et les niveaux d'exposition au risque entre la période analysée (N) et la période de référence (N-1), afin de détecter objectivement les améliorations durables, les dérives naissantes et les écarts nécessitant un redressement immédiat.",
            CONTROLE_AUDIT: "Ce rapport de contrôle permanent et d'audit évalue la conformité des opérations par rapport au référentiel interne de Barid Al-Maghrib, qualifie les écarts constatés selon leur niveau de criticité, mesure l'efficacité du dispositif de maîtrise des risques et formalise des recommandations SMART vérifiables lors du 2ᵉ contrôle.",
            INCIDENT_ENQUETE: "Ce rapport d'incident et d'enquête instruit de manière chronologique et documentée les anomalies majeures ou critiques détectées, précise leur exposition financière, sécuritaire ou réglementaire, et établit les mesures conservatoires et correctives urgentes à engager.",
            RECOMMANDATION: "Cette note décisionnelle et de recommandations est élaborée à l'attention du management et du Comité de Direction afin de hiérarchiser les options d'arbitrage, concentrer les moyens de contrôle sur les entités les plus exposées et sécuriser le calendrier d'exécution des plans d'action.",
            PREVISIONNEL: "Ce rapport prévisionnel exploite les tendances observées, les récurrences multi-années et la dynamique de clôture afin d'anticiper les zones de vulnérabilité futures et d'orienter de manière proactive la programmation des prochaines missions de contrôle permanent et d'inspection."
        };

        // 1. INTRODUCTION DÉTAILLÉE (3 sous-paragraphes)
        const introCtx = isIndiv && model.fiche
            ? `${objectifsParModele[mInfo.id] || objectifsParModele.CONTROLE_AUDIT} Il porte spécifiquement sur le dossier individuel d'alerte référencé « ${model.fiche.reference || 'Fiche en cours'} » concernant le centre ${model.fiche.centreConcerne || 'N/A'} (Région ${model.fiche.regionConcernee || 'N/A'}), instruit au format « ${fInfo.shortLabel} » sous la gouvernance de la Division Contrôle Permanent (Direction Contrôle Générale — Barid Al-Maghrib).`
            : `${objectifsParModele[mInfo.id] || objectifsParModele.CONTROLE_AUDIT} Élaboré au format « ${fInfo.label} » (${tInfo.shortLabel}) par le module Agent Contrôleur IA (AC) de Gestion Des Alertes (GA) V2, il s'inscrit dans la démarche d'excellence, de rigueur et de maîtrise des risques de la Direction Contrôle Générale — Division Contrôle Permanent de Barid Al-Maghrib.`;

        const introPerim = isIndiv && model.fiche
            ? `Le présent dossier couvre l'anomalie relevée le ${formatDateFR(model.fiche.dateAlerte)} sur l'entité ${model.fiche.centreConcerne || 'N/A'} (Région ${model.fiche.regionConcernee || 'N/A'}), complétée par l'analyse de son historique multi-années en base de données (${(model.historiqueCentre || []).length} autre(s) alerte(s) archivée(s) sur le même centre). Les données proviennent directement de la base Cloud Firestore GA V2 et du référentiel d'archives officielles, garantissant intégrité et traçabilité.`
            : `Le périmètre étudié couvre « ${perim} » sur la période ${perN}, mis en comparaison automatique avec ${perN1}. Sur la période active, ${k.total} alerte(s) ont été recensées sur ${k.centresUniques} centre(s) distinct(s) (soit ${k.couvertureParc} % du parc de référence de 140 centres)${prev ? `, contre ${prev.total} alerte(s) sur ${prev.centresUniques} centre(s) durant la période de référence N-1` : ''}. L'ensemble des données est extrait en temps réel de la base consolidée GA V2.`;

        const introMethodo = isIndiv
            ? `La démarche d'instruction repose sur quatre axes complémentaires : (1) la vérification factuelle des constats et pièces justificatives, (2) la qualification objective du risque selon la grille à 4 niveaux (Critique, Élevé, Moyen, Faible), (3) le contrôle qualité rédactionnel et la détection de récurrences multi-années, et (4) l'évaluation de la recommandation SMART et du suivi de 2ᵉ contrôle. Chaque tableau ci-dessous est accompagné d'une analyse commentée détaillée.`
            : `L'évaluation s'appuie sur la méthodologie standardisée de la Division Contrôle Permanent : croisement de la gravité des risques (Critique, Élevé, Moyen, Faible) avec l'état d'avancement du traitement (Non clôturée, En cours, Clôturée), ventilation par processus métier Barid Al-Maghrib, mesure de la concentration territoriale et suivi des avis des chefs de centre. Chaque tableau présenté dans ce rapport est systématiquement accompagné d'un paragraphe analytique détaillé qui en explicite les chiffres clés et les enseignements opérationnels.`;

        const introduction = {
            titre: 'Introduction Générale & Cadrage de la Mission',
            sousParagraphes: [
                { titre: 'Contexte institutionnel et finalité du rapport', texte: introCtx },
                { titre: 'Périmètre analysé, période de référence et sources de données', texte: introPerim },
                { titre: 'Méthodologie de contrôle, grille de criticité et structuration', texte: introMethodo }
            ]
        };

        // 2. COMMENTAIRES ANALYTIQUES DÉTAILLÉS POUR CHAQUE TABLEAU
        const tableCommentaries = {};

        // 2a. Dossier Individuel
        if (isIndiv && model.fiche) {
            const f = model.fiche;
            const qScore = model.qualite ? model.qualite.score : 85;
            const histNb = (model.historiqueCentre || []).length;
            tableCommentaries.ficheDetail = `Lecture analytique de la fiche : le tableau récapitulatif ci-dessus consolide l'ensemble des 11 rubriques réglementaires de l'alerte « ${f.objet || 'Non précisé'} » détectée au centre ${f.centreConcerne || 'N/A'} le ${formatDateFR(f.dateAlerte)}. Le niveau de criticité retenu est « ${RISQUE_LABELS[f.niveauRisque] || f.niveauRisque || 'Non qualifié'} » avec un état de traitement actuel « ${ETAT_LABELS[f.etatAlerte] || f.etatAlerte || 'Non précisé'} ». Le contrôle qualité automatisé attribue un score de complétude de ${qScore}/100. Par ailleurs, la consultation de l'historique multi-années fait apparaître ${histNb} alerte(s) antérieure(s) sur cette même entité${histNb >= 3 ? ', ce qui caractérise un profil récurrent appelant une vigilance renforcée et un suivi de 2ᵉ contrôle rapproché' : ', permettant de situer cet écart dans son contexte opérationnel local'}. ${f.avisResponsable ? "L'avis du chef de centre a bien été consigné et intégré à l'évaluation de suivi." : "L'avis du chef de centre demeure à ce stade non renseigné (champ facultatif réservé à la saisie du responsable d'entité)."}`;
        }

        // 2b. Tableau KPIs & Comparaison N vs N-1
        const volComment = c && prev
            ? (k.total > prev.total
                ? `Le volume global s'établit à ${k.total} alerte(s), en hausse par rapport aux ${prev.total} alerte(s) enregistrées en N-1 (${c.volume.formatted}), ce qui traduit soit une intensification de la pression de contrôle, soit une dégradation localisée de la conformité.`
                : (k.total < prev.total
                    ? `Le volume global recule à ${k.total} alerte(s) contre ${prev.total} en N-1 (${c.volume.formatted}), signalant une amélioration tendancielle de la conformité ou un périmètre de contrôle plus ciblé.`
                    : `Le volume global demeure stable à ${k.total} alerte(s) par rapport à la période précédente (${prev.total}).`))
            : `Sur la période analysée, ${k.total} alerte(s) ont été recensées sur ${k.centresUniques} centre(s) contrôlé(s) (${k.couvertureParc} % du parc national de 140 centres).`;

        const critComment = k.parRisque.CRITIQUE > 0
            ? `Les anomalies de niveau Critique représentent ${k.parRisque.CRITIQUE} dossier(s) (${partCritique} % du volume total), dont ${k.critiquesOuvertes} demeure(nt) encore ouvert(s) (non clôturés ou en cours) et concentre(nt) l'essentiel du risque résiduel immédiat.`
            : `Aucune alerte de niveau Critique n'a été enregistrée sur la période, confirmant l'absence de défaillance majeure non maîtrisée sur ce périmètre.`;

        const clotComment = `Le taux de clôture atteint ${k.tauxCloture} % (${k.parEtat.CLOTUREE} alerte(s) soldée(s) sur ${k.total})${c && prev ? ` contre ${prev.tauxCloture} % en N-1 (${c.tauxCloture.formatted})` : ''}, tandis que ${totalOuvertes} dossier(s) restent ouverts et ${k.sansAvis} alerte(s) ouverte(s) sont encore en attente d'un avis du chef de centre.`;

        tableCommentaries.kpiComparatif = `Lecture analytique détaillée du tableau : ${volComment} ${critComment} ${clotComment} Sur le plan de la couverture territoriale, ${k.centresUniques} centre(s) ont fait l'objet d'un suivi actif (${k.couvertureParc} % du parc de référence), ce qui permet d'apprécier simultanément l'intensité des contrôles déployés et la capacité effective de redressement des entités.`;

        // 2c. Tableau Matrice Croisée État × Risque
        const m = k.matrice;
        const critOuvertesNonClot = (m.NON_CLOTUREE.CRITIQUE || 0) + (m.NON_CLOTUREE.ELEVE || 0);
        const critEnCours = (m.EN_COURS.CRITIQUE || 0) + (m.EN_COURS.ELEVE || 0);
        const clotCritEleve = (m.CLOTUREE.CRITIQUE || 0) + (m.CLOTUREE.ELEVE || 0);
        tableCommentaries.matrice = `Lecture analytique détaillée de la matrice : le croisement entre l'état d'avancement et le niveau de criticité met en évidence que les risques majeurs (Critique et Élevé) totalisent ${hautRisque} alerte(s), soit ${partHautRisque} % du portefeuille analysé (${k.parRisque.CRITIQUE} Critique(s), ${k.parRisque.ELEVE} Élevé(s), ${k.parRisque.MOYEN} Moyen(s) et ${k.parRisque.FAIBLE} Faible(s)). Dans la zone de risque résiduel prioritaire, on dénombre ${critOuvertesNonClot} dossier(s) Critique/Élevé encore « Non clôturé(s) » et ${critEnCours} dossier(s) Critique/Élevé « En cours » de régularisation, contre ${clotCritEleve} déjà « Clôturé(s) ». Les dossiers classés « Non clôturée » (${k.parEtat.NON_CLOTUREE} au total, soit ${pct(k.parEtat.NON_CLOTUREE, k.total)} %) requièrent une relance hiérarchique prioritaire avant toute dérive de délai, tandis que les ${k.parEtat.EN_COURS} dossier(s) « En cours » (${pct(k.parEtat.EN_COURS, k.total)} %) doivent faire l'objet d'une vérification documentaire lors du prochain 2ᵉ contrôle.`;

        // 2d. Tableau Processus / Causes Racines
        if (topDom1) {
            const cumul2 = topDom2 ? Math.round((Number(topDom1.part) + Number(topDom2.part)) * 10) / 10 : Number(topDom1.part);
            tableCommentaries.domaines = `Lecture analytique détaillée par processus : la ventilation des causes racines révèle une concentration marquée sur le processus « ${topDom1.domaine} », qui regroupe à lui seul ${topDom1.total} alerte(s), soit ${topDom1.part} % du total analysé${topDom2 ? `, suivi par le processus « ${topDom2.domaine} » avec ${topDom2.total} alerte(s) (${topDom2.part} %). Ensemble, ces deux processus concentrent ${cumul2} % des anomalies recensées (effet Pareto)` : ''}. Cette distribution indique que les vulnérabilités ne sont pas purement isolées mais reflètent des points de fragilité ciblés dans l'exécution opérationnelle et les contrôles de premier niveau. Un renforcement ciblé des procédures, des rappels de conformité et des grilles de vérification sur ${topDom1.domaine}${topDom2 ? ` et ${topDom2.domaine}` : ''} produira le levier de réduction de risque le plus rapide.`;
        } else {
            tableCommentaries.domaines = `Lecture analytique détaillée par processus : aucune concentration sectorielle significative n'est détectée sur la période analysée. Il convient de maintenir une surveillance équilibrée sur l'ensemble des processus métiers Barid Al-Maghrib (Caisse/Finance, Guichet, Courrier/Colis, Transport, Sécurité et Conformité).`;
        }

        // 2e. Tableau Top Entités Exposées
        if (topC1) {
            const top3Total = (topC1 ? topC1.total : 0) + (topC2 ? topC2.total : 0) + (topC3 ? topC3.total : 0);
            const top3Share = pct(top3Total, k.total);
            const top3List = [topC1, topC2, topC3].filter(Boolean).map((x) => `${x.centre} (${x.total} alerte(s), ${x.critiques} critique(s))`).join(', ');
            tableCommentaries.topZones = `Lecture analytique détaillée des entités exposées : le classement met en lumière une concentration territoriale notable autour des entités de tête : ${top3List}. Les ${[topC1, topC2, topC3].filter(Boolean).length} première(s) entité(s) totalisent ${top3Total} alerte(s), soit ${top3Share} % du volume global du périmètre. Le centre le plus exposé, ${topC1.centre} (Région ${topC1.region}), cumule ${topC1.total} alerte(s) dont ${topC1.critiques} Critique(s) et ${topC1.ouvertes} encore ouverte(s)${topC1.total >= 3 || topC1.critiques >= 1 ? ', justifiant un accompagnement managérial rapproché et, le cas échéant, la programmation d\'une mission de contrôle approfondi sur site' : ''}. Cette cartographie permet d'allouer prioritairement les visites de suivi là où l'exposition résiduelle est la plus élevée.`;
        } else {
            tableCommentaries.topZones = `Lecture analytique détaillée des entités exposées : aucune concentration anormale par centre n'est observée sur la période considérée.`;
        }

        // 2f. Tableau Registre Détaillé des Alertes / Historique Centre
        const listTable = isIndiv ? (model.historiqueCentre || []) : (model.alertesN || []);
        const maxRows = (fInfo && fInfo.maxAlertsInTable) || 60;
        const shownCount = Math.min(maxRows, listTable.length);
        if (isIndiv) {
            tableCommentaries.tableauAlertes = `Lecture analytique de l'historique multi-années : le tableau ci-dessus recense les ${shownCount} autre(s) alerte(s) archivée(s) sur le même centre (${(model.fiche && model.fiche.centreConcerne) || 'N/A'}) toutes années confondues. Cette mise en perspective longitudinale permet d'apprécier le caractère ponctuel ou structurel de l'anomalie actuelle, d'identifier d'éventuelles récurrences sur des thématiques identiques et de calibrer la sévérité des mesures correctives exigées.`;
        } else {
            const openInList = listTable.filter((a) => a && a.etatAlerte !== 'CLOTUREE').length;
            const critInList = listTable.filter((a) => a && a.niveauRisque === 'CRITIQUE').length;
            tableCommentaries.tableauAlertes = `Lecture analytique du registre détaillé : ce tableau présente ${shownCount} alerte(s) sur les ${listTable.length} recensée(s) sur la période ${perN}, classées pour faciliter le contrôle opérationnel ligne par ligne (date, région, centre, objet, criticité et état). Au sein de cet ensemble, ${critInList} dossier(s) présentent un niveau de risque Critique et ${openInList} dossier(s) demeurent encore ouverts (${pct(openInList, listTable.length)} %), constituant le portefeuille prioritaire à suivre avec les chefs de centre et les directions régionales jusqu'à clôture documentée.`;
        }

        // 3. CONCLUSION GÉNÉRALE DÉTAILLÉE (3 sous-paragraphes)
        let appreciationGlobale = '';
        if (k.total === 0) {
            appreciationGlobale = `Au terme de l'analyse menée sur « ${perim} » (${perN}), aucune alerte n'est recensée sur la fenêtre retenue. Il convient néanmoins de maintenir la vigilance préventive et la régularité des contrôles de premier et deuxième niveaux afin de sécuriser durablement la conformité du réseau.`;
        } else if (k.critiquesOuvertes === 0 && k.tauxCloture >= 75) {
            appreciationGlobale = `Le bilan global sur « ${perim} » (${perN}) témoigne d'un niveau de maîtrise des risques satisfaisant : aucune alerte Critique ne reste ouverte et le taux de clôture s'établit à ${k.tauxCloture} % (${k.parEtat.CLOTUREE}/${k.total} dossiers soldés). Les efforts doivent désormais porter sur la consolidation des bonnes pratiques et la clôture rapide des ${totalOuvertes} dossier(s) résiduel(s).`;
        } else if (k.critiquesOuvertes > 0 || k.tauxCloture < 50) {
            appreciationGlobale = `Le bilan global sur « ${perim} » (${perN}) appelle une mobilisation managériale soutenue : ${k.critiquesOuvertes} alerte(s) Critique(s) demeure(nt) encore ouverte(s) et le taux de clôture se situe à ${k.tauxCloture} % (${totalOuvertes} dossier(s) toujours en cours ou non clôturés sur ${k.total}). Une escalade ciblée et un suivi hebdomadaire resserré s'imposent pour résorber rapidement l'exposition résiduelle.`;
        } else {
            appreciationGlobale = `Le bilan global sur « ${perim} » (${perN}) fait apparaître un dispositif de contrôle actif mais perfectible : sur ${k.total} alerte(s) recensée(s), le taux de clôture atteint ${k.tauxCloture} %, tandis que ${totalOuvertes} dossier(s) restent à finaliser (${k.sansAvis} sans avis chef de centre). La résorption des écarts récurrents et l'accélération des régularisations constituent les leviers déterminants de la prochaine période.`;
        }

        const feuilleRoute = [
            `• Court terme (J+7) : traiter en urgence les ${k.critiquesOuvertes} alerte(s) Critique(s) ouverte(s) et relancer les responsables concernés sur les ${k.sansAvis} dossier(s) ouvert(s) sans avis du chef de centre, avec collecte immédiate des justificatifs de régularisation.`,
            `• Moyen terme (J+30) : déployer des vérifications ciblées (2ᵉ contrôle) sur ${topDom1 ? `le processus prioritaire « ${topDom1.domaine} » (${topDom1.part} %)` : 'les processus les plus exposés'} et sur ${topC1 ? `l'entité « ${topC1.centre} » (${topC1.total} alerte(s))` : 'les entités en tête du classement'}, afin de vérifier l'effectivité des plans d'action SMART.`,
            `• Structurant (J+90) : capitaliser sur les constats de ce ${mInfo.shortLabel.toLowerCase()} pour actualiser les grilles de contrôle permanent, renforcer la formation ciblée des équipes opérationnelles et mesurer l'amélioration obtenue lors du prochain comparatif N vs N-1.`
        ].join('\n');

        const gouvernanceConclusion = `Conformément aux standards de gouvernance de Barid Al-Maghrib (Direction Contrôle Générale — Division Contrôle Permanent), chaque recommandation formulée dans le présent document fera l'objet d'une traçabilité complète dans Gestion Des Alertes (GA) V2 jusqu'à validation probante du 2ᵉ contrôle et archivage officiel. Le présent livrable, préparé avec l'assistance d'Agent Contrôleur IA (AC) dans le Centre de rapports et présentation (Word-PDF-PPT), n'acquiert sa valeur officielle qu'après relecture et apposition du Visa de validation humaine ci-dessous.`;

        const conclusion = {
            titre: 'Conclusion Générale, Arbitrages & Dispositif de Suivi',
            sousParagraphes: [
                { titre: 'Bilan synthétique et appréciation du niveau de maîtrise des risques', texte: appreciationGlobale },
                { titre: 'Feuille de route prioritaire et échéancier d\'exécution (J+7 · J+30 · J+90)', texte: feuilleRoute },
                { titre: 'Gouvernance, suivi de 2ᵉ contrôle et validation humaine', texte: gouvernanceConclusion }
            ]
        };

        return {
            introduction,
            tableCommentaries,
            conclusion,
            introTexteEditable: introduction.sousParagraphes.map((p, i) => `1.${i + 1} ${p.titre} :\n${p.texte}`).join('\n\n'),
            conclusionTexteEditable: conclusion.sousParagraphes.map((p, i) => `• ${p.titre} :\n${p.texte}`).join('\n\n')
        };
    }

    // =========================================================================
    // 4. COMPILATION COMPLÈTE D'UN LIVRABLE
    // =========================================================================

    function compilerLivrable(config) {
        const IA = globalScope.AgentControleurIA;
        if (!IA) throw new Error('AgentControleurIA (agent-controleur-ia.js) doit être chargé avant agent-controleur-livrables.js.');

        const cfg = config || {};
        const type = REPORT_TYPES[cfg.type] ? cfg.type : 'MENSUEL';
        const modeleRapport = REPORT_MODELS[cfg.modeleRapport] ? cfg.modeleRapport : 'CONTROLE_AUDIT';
        const formeRapport = REPORT_FORMS[cfg.formeRapport] ? cfg.formeRapport : 'DETAILLE';
        const modelInfo = REPORT_MODELS[modeleRapport];
        const formInfo = REPORT_FORMS[formeRapport];
        const directionTemplate = cfg.useDirectionTemplate !== false ? (cfg.directionTemplate || getSavedDirectionTemplate()) : null;

        const user = cfg.user || getCurrentUserSafe() || { username: 'utilisateur', fonction: 'Contrôleur Permanent', region: 'SIEGE', role: 'CONTROLEUR' };
        const allAlerts = chargerAlertesDisponibles(cfg.alertes);

        if (type === 'DOSSIER_INDIVIDUEL') {
            const fiche = cfg.fiche || allAlerts[0] || {};
            const dupInfo = IA.detecterDoublonsEtRecurrences(fiche, allAlerts);
            const qualite = IA.controlerQualiteFiche(fiche, allAlerts);
            const suivi = IA.evaluerSuiviDeuxiemeControle(fiche, fiche.avisResponsable);
            const historiqueCentre = allAlerts
                .filter((a) => a && a.centreConcerne === fiche.centreConcerne && a.id !== fiche.id)
                .sort((a, b) => String(b.dateAlerte || '').localeCompare(String(a.dateAlerte || '')))
                .slice(0, 15);

            const titre = cfg.titre || `${modelInfo.shortLabel} · Dossier d'Alerte — ${fiche.centreConcerne || 'Centre'} (${formatDateFR(fiche.dateAlerte)})`;
            const sousTitre = `${fiche.reference || 'Fiche en cours'} · Modèle : ${modelInfo.shortLabel} (${formInfo.shortLabel}) · Criticité : ${RISQUE_LABELS[fiche.niveauRisque] || fiche.niveauRisque || 'N/A'}`;
            const syntheseExecutive = `[${modelInfo.label}] Dossier individuel relatif à l'anomalie « ${fiche.objet || 'Non précisé'} » relevée au centre ${fiche.centreConcerne || 'N/A'} (Région ${fiche.regionConcernee || 'N/A'}) le ${formatDateFR(fiche.dateAlerte)}. Criticité : ${RISQUE_LABELS[fiche.niveauRisque] || fiche.niveauRisque}. Score qualité AC : ${qualite.score}/100. Historique multi-années du centre : ${dupInfo.statsCentre.totalHistorique} autre(s) alerte(s) enregistrée(s) en BDD.`;

            const pointsVigilance = [];
            if (dupInfo.recurrences) pointsVigilance.push(dupInfo.recurrences.message);
            if (dupInfo.doublons.length) pointsVigilance.push(`${dupInfo.doublons.length} doublon(s) potentiel(s) détecté(s) sur l'historique multi-années.`);
            qualite.anomalies.forEach((a) => pointsVigilance.push(`[Qualité ${a.gravite}] ${a.titre} : ${a.detail}`));
            if (!pointsVigilance.length) pointsVigilance.push('Fiche conforme aux standards rédactionnels et de cohérence Barid Al-Maghrib.');

            const recommandations = [
                fiche.recommandation || 'Recommandation à compléter.',
                `Analyse suivi (2e contrôle) — ${suivi.decisionLabel} : ${suivi.noteSuivi}`
            ];

            const indivModel = {
                type, typeInfo: REPORT_TYPES[type],
                modeleRapport, modelInfo,
                formeRapport, formInfo,
                directionTemplate,
                modePpt: cfg.modePpt || formInfo.defaultPpt || 'FLASH',
                titre, sousTitre,
                perimetreLabel: `Centre ${fiche.centreConcerne || 'N/A'} (Région ${fiche.regionConcernee || 'N/A'})`,
                periodeLabel: `Date d'alerte : ${formatDateFR(fiche.dateAlerte)}`,
                periodePrecedenteLabel: `Historique multi-années (${dupInfo.statsCentre.totalHistorique} alerte(s))`,
                fiche, historiqueCentre, dupInfo, qualite, suivi,
                alertesN: [fiche], alertesN1: historiqueCentre,
                synthese: {
                    kpi: IA.utils.computeKpis([fiche]),
                    comparatif: null,
                    syntheseExecutive,
                    pointsVigilance,
                    prioritesManageriales: recommandations
                },
                sections: Object.assign({}, modelInfo.defaultSections, { matrice: false, topZones: false, domaines: false, tableauAlertes: true }, cfg.sections || {}),
                validateur: { username: user.username || 'utilisateur', fonction: user.fonction || user.role || 'Contrôleur Permanent', region: user.region || 'SIEGE', dateValidation: '' }
            };
            indivModel.structureDetaillee = construireStructureDetailleeRapport(indivModel);
            return indivModel;
        }

        const periodes = calculerPeriodes(type, cfg);
        const scoped = filtrerParPerimetre(allAlerts, user, cfg);
        const alertesN = filterByDateRange(scoped.alertes, periodes.startN, periodes.endN);
        const alertesN1 = filterByDateRange(scoped.alertes, periodes.startN1, periodes.endN1);

        const synthese = IA.genererSyntheseMultiNiveaux(alertesN, {
            niveau: scoped.niveau,
            perimetreLabel: scoped.perimetreLabel,
            periodeLabel: periodes.labelN,
            periodePrecedenteLabel: periodes.labelN1,
            alertesPrecedentes: alertesN1
        });
        synthese.syntheseExecutive = adapterSyntheseAuModele(synthese, modelInfo, formInfo, scoped.perimetreLabel, periodes.labelN, periodes.labelN1);

        const typeInfo = REPORT_TYPES[type];
        const titre = cfg.titre || `${typeInfo.shortLabel} (${modelInfo.shortLabel}) — ${scoped.perimetreLabel}`;
        const sousTitre = `${periodes.labelN} · Comparatif vs ${periodes.labelN1} · Forme : ${formInfo.shortLabel}`;

        const fullModel = {
            type, typeInfo,
            modeleRapport, modelInfo,
            formeRapport, formInfo,
            directionTemplate,
            modePpt: cfg.modePpt || formInfo.defaultPpt || 'STANDARD',
            titre, sousTitre,
            perimetreLabel: scoped.perimetreLabel,
            periodeLabel: periodes.labelN,
            periodePrecedenteLabel: periodes.labelN1,
            periodes, alertesN, alertesN1, synthese,
            sections: Object.assign({}, modelInfo.defaultSections, cfg.sections || {}),
            validateur: { username: user.username || 'utilisateur', fonction: user.fonction || user.role || 'Contrôleur Permanent', region: user.region || 'SIEGE', dateValidation: '' }
        };
        fullModel.structureDetaillee = construireStructureDetailleeRapport(fullModel);
        return fullModel;
    }

    // =========================================================================
    // 5. GÉNÉRATEUR DE MODÈLES TYPES VIERGES (TRAMES DIRECTION WORD / PDF / PPTX)
    // =========================================================================

    function buildBlankTemplateHtml(modeleId, formeId, forWord) {
        const mInfo = REPORT_MODELS[modeleId] || REPORT_MODELS.CONTROLE_AUDIT;
        const fInfo = REPORT_FORMS[formeId] || REPORT_FORMS.DETAILLE;
        const sectionsHtml = mInfo.trameSections.map((secTitle) => `
            <div class="doc-section">
                <h2>${escapeHtml(secTitle)}</h2>
                <div class="placeholder-box">
                    [Saisissez ici le contenu correspondant à cette rubrique selon les directives de la Direction Contrôle Générale — ou laissez Agent Contrôleur IA (AC) le pré-remplir automatiquement depuis vos données GA V2.]
                </div>
            </div>`).join('');

        const wordXmlHead = forWord
            ? `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">`
            : `<html lang="fr">`;

        return `<!DOCTYPE html>
${wordXmlHead}
<head>
<meta charset="UTF-8">
<title>Modèle Type — ${escapeHtml(mInfo.shortLabel)} (${escapeHtml(fInfo.shortLabel)})</title>
<style>
    @page { size: A4 portrait; margin: 16mm 14mm; }
    body { font-family: 'Calibri', 'Segoe UI', Arial, sans-serif; color: #1E293B; font-size: 10.5pt; line-height: 1.45; margin: 0; padding: ${forWord ? '0' : '18px'}; background: #FFFFFF; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .doc-banner { background: #1B365D; color: #FFFFFF; padding: 16px 20px; border-bottom: 4px solid #D4A017; margin-bottom: 16px; }
    .doc-org { font-size: 8.5pt; font-weight: 700; color: #F6E05E; text-transform: uppercase; margin-bottom: 4px; }
    .doc-title { font-size: 16pt; font-weight: 800; margin: 2px 0; }
    .doc-sub { font-size: 9.8pt; color: #E2E8F0; }
    .meta-table { width: 100%; border-collapse: collapse; margin-bottom: 14px; font-size: 9.5pt; }
    .meta-table td, .meta-table th { border: 1px solid #CBD5E1; padding: 6px 8px; }
    .meta-table th { background: #F1F5F9; color: #1B365D; width: 25%; text-align: left; }
    h2 { font-size: 12pt; color: #1B365D; border-bottom: 2px solid #D4A017; padding-bottom: 3px; margin: 14px 0 8px; }
    .placeholder-box { border: 1.5px dashed #94A3B8; background: #F8FAFC; padding: 12px 14px; color: #475569; min-height: 55px; }
    .visa-box { margin-top: 20px; border: 2px solid #1B365D; background: #FFFBEB; padding: 10px 12px; }
</style>
</head>
<body>
    <div class="doc-banner">
        <div class="doc-org">BARID AL-MAGHRIB — DIRECTION CONTRÔLE GÉNÉRALE — DIVISION CONTRÔLE PERMANENT</div>
        <div class="doc-title">MODÈLE TYPE OFFICIEL : RAPPORT ${escapeHtml(mInfo.shortLabel.toUpperCase())}</div>
        <div class="doc-sub">Forme : ${escapeHtml(fInfo.label)} · Objectif : ${escapeHtml(mInfo.objectif)}</div>
    </div>
    <table class="meta-table">
        <tr><th>Entité / Périmètre</th><td>[Centre / Direction Régionale / National]</td><th>Période analysée</th><td>[Du JJ/MM/AAAA au JJ/MM/AAAA]</td></tr>
        <tr><th>Contrôleur / Rédacteur</th><td>[Nom &amp; Fonction]</td><th>Période comparée (N-1)</th><td>[Période N-1]</td></tr>
    </table>
    ${sectionsHtml}
    <div class="visa-box">
        <strong>VISA &amp; VALIDATION HIÉRARCHIQUE :</strong><br>
        Rédigé par : ______________________ &nbsp;|&nbsp; Validé par : ______________________ &nbsp;|&nbsp; Date : ____ / ____ / 2026
    </div>
</body>
</html>`;
    }

    async function telechargerModeleType(format, modeleId, formeId) {
        const mInfo = REPORT_MODELS[modeleId] || REPORT_MODELS.CONTROLE_AUDIT;
        const fInfo = REPORT_FORMS[formeId] || REPORT_FORMS.DETAILLE;
        const baseName = sanitizeFilename(`Modele_Type_${mInfo.shortLabel}_${fInfo.shortLabel}_Barid`);

        if (format === 'WORD') {
            const html = '\ufeff' + buildBlankTemplateHtml(modeleId, formeId, true);
            const blob = new Blob([html], { type: 'application/msword;charset=utf-8' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `${baseName}.doc`;
            document.body.appendChild(a);
            a.click();
            a.remove();
            setTimeout(() => URL.revokeObjectURL(url), 1500);
            return { success: true, filename: a.download };
        }

        if (format === 'PDF') {
            const html = buildBlankTemplateHtml(modeleId, formeId, false);
            const win = globalScope.open('', '_blank', 'width=940,height=760');
            if (!win) return { success: false, message: "Autorisez les pop-ups pour ouvrir le modèle PDF." };
            win.document.open(); win.document.write(html); win.document.close(); win.focus();
            setTimeout(() => { try { win.print(); } catch (e) {} }, 400);
            return { success: true };
        }

        if (format === 'PPTX') {
            const PptxGenJS = await ensurePptxGenJS();
            const pptx = new PptxGenJS();
            pptx.layout = 'LAYOUT_16x9';
            pptx.company = 'Barid Al-Maghrib — Direction Contrôle Générale';
            pptx.title = `Modèle Type — ${mInfo.shortLabel}`;
            const NAVY = '1B365D';
            const GOLD = 'D4A017';

            const s1 = pptx.addSlide();
            s1.background = { color: NAVY };
            s1.addShape(pptx.ShapeType.rect, { x: 0, y: 4.95, w: 10, h: 0.12, fill: { color: GOLD } });
            s1.addText('BARID AL-MAGHRIB — DIRECTION CONTRÔLE GÉNÉRALE\nMODÈLE TYPE DE PRÉSENTATION', { x: 0.6, y: 0.6, w: 8.8, h: 0.7, fontSize: 12, bold: true, color: 'F6E05E' });
            s1.addText(`RAPPORT ${mInfo.shortLabel.toUpperCase()}`, { x: 0.6, y: 1.7, w: 8.8, h: 1.0, fontSize: 28, bold: true, color: 'FFFFFF' });
            s1.addText(`${fInfo.label}\n${mInfo.objectif}`, { x: 0.6, y: 2.9, w: 8.8, h: 1.1, fontSize: 13, color: 'E2E8F0' });

            mInfo.trameSections.forEach((secTitle) => {
                const sl = pptx.addSlide();
                sl.background = { color: 'FFFFFF' };
                sl.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 10, h: 0.78, fill: { color: NAVY } });
                sl.addShape(pptx.ShapeType.rect, { x: 0, y: 0.78, w: 10, h: 0.06, fill: { color: GOLD } });
                sl.addText(secTitle, { x: 0.4, y: 0.16, w: 8.2, h: 0.45, fontSize: 16, bold: true, color: 'FFFFFF' });
                sl.addShape(pptx.ShapeType.roundRect, { x: 0.5, y: 1.15, w: 9.0, h: 3.8, fill: { color: 'F8FAFC' }, line: { color: '94A3B8', pt: 1, dashType: 'dash' } });
                sl.addText('[Zone modifiable — Saisissez vos indicateurs, analyses et graphiques selon le modèle de la Direction]', { x: 0.8, y: 2.4, w: 8.4, h: 1.0, fontSize: 13, color: '475569', align: 'center' });
            });

            const filename = `${baseName}.pptx`;
            await pptx.writeFile({ fileName: filename });
            return { success: true, filename };
        }
        return { success: false, message: 'Format non supporté' };
    }

    // =========================================================================
    // 6. RENDU HTML INSTITUTIONNEL (WORD .doc & PDF A4) + INTÉGRATION MODÈLE DIRECTION
    // =========================================================================

    function parseStructuredParagraphs(editableText, fallbackSubParas, prefixBase) {
        const fallback = Array.isArray(fallbackSubParas) ? fallbackSubParas : [];
        const raw = String(editableText || '').trim();
        if (!raw) return fallback;
        const blocks = raw.split(/\n\s*\n+/).map((b) => b.trim()).filter(Boolean);
        if (!blocks.length) return fallback;
        return blocks.map((blk, idx) => {
            const lines = blk.split(/\r?\n/);
            const first = lines[0].trim();
            if (lines.length > 1 && /:\s*$/.test(first) && first.length <= 120) {
                const cleanTitle = first.replace(/^(?:\d+\.\d+\s*|[•\-–]\s*)/, '').replace(/:\s*$/, '').trim();
                return {
                    titre: cleanTitle || (fallback[idx] ? fallback[idx].titre : `${prefixBase}.${idx + 1} Sous-paragraphe`),
                    texte: lines.slice(1).join('\n').trim()
                };
            }
            return {
                titre: fallback[idx] ? fallback[idx].titre : `Sous-section ${idx + 1}`,
                texte: blk
            };
        });
    }

    function toRoman(num) {
        const romans = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];
        return romans[num - 1] || String(num);
    }

    function buildInstitutionalHtml(model, forWord) {
        if (!model.structureDetaillee) {
            model.structureDetaillee = construireStructureDetailleeRapport(model);
        }
        const st = model.structureDetaillee;
        const tc = st.tableCommentaries || {};
        const s = model.synthese;
        const k = s.kpi;
        const c = s.comparatif;
        const sec = model.sections;
        const v = model.validateur;
        const IA = globalScope.AgentControleurIA;
        const entite = (model.directionTemplate && model.directionTemplate.entete)
            || (IA && IA.IDENTITY.entite)
            || 'Barid Al-Maghrib — Direction Contrôle Générale — Division Contrôle Permanent';

        const introParas = parseStructuredParagraphs(
            model.customIntroText,
            st.introduction && st.introduction.sousParagraphes,
            '1'
        );
        const conclParas = parseStructuredParagraphs(
            model.customConclusionText,
            st.conclusion && st.conclusion.sousParagraphes,
            'C'
        );

        const kpiRow = (label, valN, valN1, deltaStr) => `
            <tr>
                <td style="font-weight:700;color:#1B365D;">${escapeHtml(label)}</td>
                <td style="text-align:center;font-weight:800;font-size:12pt;color:#0F2744;">${escapeHtml(valN)}</td>
                <td style="text-align:center;color:#475569;">${escapeHtml(valN1)}</td>
                <td style="text-align:center;font-weight:700;color:#1B365D;">${escapeHtml(deltaStr)}</td>
            </tr>`;

        const renderTableAnalysis = (subNum, title, commentary) => `
            <h3 class="sub-heading">${escapeHtml(subNum)} ${escapeHtml(title)}</h3>
            <div class="table-analysis-box">
                <div class="table-analysis-label">📌 Analyse et lecture détaillée du tableau :</div>
                <p style="margin:4px 0 0 0;text-align:justify;">${escapeHtml(commentary || '').replace(/\n/g, '<br>')}</p>
            </div>`;

        let chapIdx = 0;
        const nextChap = () => { chapIdx += 1; return { n: chapIdx, r: toRoman(chapIdx) }; };

        let bodySections = '';

        // Si un modèle officiel de la Direction a été importé, afficher sa référence & structure
        if (model.directionTemplate) {
            const tplSections = (model.directionTemplate.sections || []).map((stItem) => `<li>${escapeHtml(stItem)}</li>`).join('');
            bodySections += `
            <div class="doc-section" style="background:#EFF6FF;border:1.5px solid #93C5FD;padding:10px 14px;border-radius:6px;">
                <strong style="color:#1B365D;">Trame officielle de la Direction appliquée :</strong> ${escapeHtml(model.directionTemplate.nom)}
                ${tplSections ? `<ul style="margin:5px 0 0 18px;font-size:9pt;">${tplSections}</ul>` : ''}
            </div>`;
        }

        // CHAPITRE I : INTRODUCTION GÉNÉRALE DÉTAILLÉE (AVEC SOUS-PARAGRAPHES)
        const cIntro = nextChap();
        bodySections += `
            <div class="doc-section">
                <h2>${cIntro.r}. Introduction Générale &amp; Cadrage Méthodologique</h2>
                ${introParas.map((p, idx) => `
                    <div class="sub-para-block">
                        <h3 class="sub-heading">${cIntro.n}.${idx + 1}. ${escapeHtml(p.titre)}</h3>
                        <p class="para-text">${escapeHtml(p.texte).replace(/\n/g, '<br>')}</p>
                    </div>
                `).join('')}
            </div>`;

        // CHAPITRE II : SYNTHÈSE EXÉCUTIVE DÉCISIONNELLE
        const cSynth = nextChap();
        bodySections += `
            <div class="doc-section">
                <h2>${cSynth.r}. Synthèse Exécutive Décisionnelle — ${escapeHtml(model.modelInfo ? model.modelInfo.shortLabel : 'Contrôle Permanent')}</h2>
                <h3 class="sub-heading">${cSynth.n}.1. Diagnostic exécutif consolidé</h3>
                <div class="exec-box">${escapeHtml(s.syntheseExecutive).replace(/\n/g, '<br>')}</div>
                <h3 class="sub-heading">${cSynth.n}.2. Repères clés de volumétrie et de gouvernance</h3>
                <p class="para-text">Sur le périmètre <strong>${escapeHtml(model.perimetreLabel)}</strong> (${escapeHtml(model.periodeLabel)}), le portefeuille analysé totalise <strong>${k.total} alerte(s)</strong> réparties en <strong>${k.parRisque.CRITIQUE} Critique(s)</strong>, <strong>${k.parRisque.ELEVE} Élevée(s)</strong>, <strong>${k.parRisque.MOYEN} Moyenne(s)</strong> et <strong>${k.parRisque.FAIBLE} Faible(s)</strong>, avec un taux de clôture global de <strong>${k.tauxCloture} %</strong> (${k.parEtat.CLOTUREE} clôturée(s), ${k.parEtat.EN_COURS} en cours, ${k.parEtat.NON_CLOTUREE} non clôturée(s)) et une couverture de <strong>${k.centresUniques} centre(s)</strong> (${k.couvertureParc} % du parc).</p>
            </div>`;

        // CHAPITRE III : DOSSIER INDIVIDUEL OU INDICATEURS CLÉS N vs N-1 (+ PARAGRAPHE DÉTAILLÉ)
        if (model.type === 'DOSSIER_INDIVIDUEL' && model.fiche) {
            const f = model.fiche;
            const cFiche = nextChap();
            bodySections += `
            <div class="doc-section">
                <h2>${cFiche.r}. Instruction Détaillée de la Fiche d'Alerte</h2>
                <h3 class="sub-heading">${cFiche.n}.1. Tableau récapitulatif des 11 rubriques de l'alerte</h3>
                <table class="doc-table">
                    <tr><th style="width:28%;">Référence / Date</th><td>${escapeHtml(f.reference || 'En cours')} — ${escapeHtml(formatDateFR(f.dateAlerte))}</td></tr>
                    <tr><th>Région / Centre</th><td>${escapeHtml(f.regionConcernee || '')} — <strong>${escapeHtml(f.centreConcerne || '')}</strong></td></tr>
                    <tr><th>Contrôleur / État / Risque</th><td>${escapeHtml(f.controleur || '')} · <strong>${escapeHtml(ETAT_LABELS[f.etatAlerte] || f.etatAlerte || '')}</strong> · <strong>${escapeHtml(RISQUE_LABELS[f.niveauRisque] || f.niveauRisque || '')}</strong></td></tr>
                    <tr><th>Objet</th><td><strong>${escapeHtml(f.objet || '')}</strong></td></tr>
                    <tr><th>Constat détaillé</th><td>${escapeHtml(f.description || '').replace(/\n/g, '<br>')}</td></tr>
                    <tr><th>Risque identifié</th><td>${escapeHtml(f.risqueIdentifie || '').replace(/\n/g, '<br>')}</td></tr>
                    <tr><th>Recommandation SMART</th><td>${escapeHtml(f.recommandation || '').replace(/\n/g, '<br>')}</td></tr>
                    <tr><th>Avis du chef de centre (facultatif)</th><td>${escapeHtml(f.avisResponsable || 'Réservé à la saisie du chef de centre (non renseigné).')}</td></tr>
                </table>
                ${renderTableAnalysis(`${cFiche.n}.2.`, 'Commentaire et lecture analytique de la fiche', tc.ficheDetail)}
            </div>`;
        } else if (sec.kpiComparatif) {
            const prev = c ? c.precedent : null;
            const cKpi = nextChap();
            bodySections += `
            <div class="doc-section">
                <h2>${cKpi.r}. Indicateurs Clés de Performance &amp; Comparaison Automatique (N vs N-1)</h2>
                <h3 class="sub-heading">${cKpi.n}.1. Tableau comparatif des indicateurs de pilotage (${escapeHtml(model.periodeLabel)} vs ${escapeHtml(model.periodePrecedenteLabel)})</h3>
                <table class="doc-table">
                    <thead>
                        <tr>
                            <th>Indicateur de pilotage</th>
                            <th style="text-align:center;">${escapeHtml(model.periodeLabel)}</th>
                            <th style="text-align:center;">${escapeHtml(model.periodePrecedenteLabel)}</th>
                            <th style="text-align:center;">Évolution N vs N-1</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${kpiRow("Volume total d'alertes", k.total, prev ? prev.total : '—', c ? c.volume.formatted : '—')}
                        ${kpiRow('Alertes Critiques', k.parRisque.CRITIQUE, prev ? prev.parRisque.CRITIQUE : '—', c ? c.critiques.formatted : '—')}
                        ${kpiRow('Alertes Critiques encore ouvertes', k.critiquesOuvertes, prev ? prev.critiquesOuvertes : '—', prev ? `${k.critiquesOuvertes - prev.critiquesOuvertes >= 0 ? '+' : ''}${k.critiquesOuvertes - prev.critiquesOuvertes}` : '—')}
                        ${kpiRow('Alertes Clôturées', k.parEtat.CLOTUREE, prev ? prev.parEtat.CLOTUREE : '—', c ? c.cloturees.formatted : '—')}
                        ${kpiRow('Taux de clôture (%)', `${k.tauxCloture} %`, prev ? `${prev.tauxCloture} %` : '—', c ? c.tauxCloture.formatted : '—')}
                        ${kpiRow('Alertes ouvertes sans avis chef de centre', k.sansAvis, prev ? prev.sansAvis : '—', c ? c.sansAvis.formatted : '—')}
                        ${kpiRow('Centres contrôlés / Couverture parc (140)', `${k.centresUniques} (${k.couvertureParc} %)`, prev ? `${prev.centresUniques} (${prev.couvertureParc} %)` : '—', prev ? `${k.centresUniques - prev.centresUniques >= 0 ? '+' : ''}${k.centresUniques - prev.centresUniques} centre(s)` : '—')}
                    </tbody>
                </table>
                ${renderTableAnalysis(`${cKpi.n}.2.`, 'Description et interprétation détaillée des écarts N vs N-1', tc.kpiComparatif)}
            </div>`;
        }

        // CHAPITRE : MATRICE CROISÉE ÉTAT × RISQUE (+ PARAGRAPHE DÉTAILLÉ)
        if (sec.matrice && model.type !== 'DOSSIER_INDIVIDUEL') {
            const m = k.matrice;
            const cMat = nextChap();
            bodySections += `
            <div class="doc-section">
                <h2>${cMat.r}. Cartographie &amp; Matrice Croisée État × Niveau de Risque</h2>
                <h3 class="sub-heading">${cMat.n}.1. Tableau matriciel de croisement État d'avancement × Criticité</h3>
                <table class="doc-table">
                    <thead>
                        <tr>
                            <th>État de l'alerte</th>
                            <th style="text-align:center;background:#991B1B;color:#fff;">Critique</th>
                            <th style="text-align:center;background:#C2410C;color:#fff;">Élevé</th>
                            <th style="text-align:center;background:#B45309;color:#fff;">Moyen</th>
                            <th style="text-align:center;background:#166534;color:#fff;">Faible</th>
                            <th style="text-align:center;">Total</th>
                        </tr>
                    </thead>
                    <tbody>
                        <tr><td><strong>Non clôturée</strong></td><td style="text-align:center;font-weight:800;color:#991B1B;">${m.NON_CLOTUREE.CRITIQUE}</td><td style="text-align:center;">${m.NON_CLOTUREE.ELEVE}</td><td style="text-align:center;">${m.NON_CLOTUREE.MOYEN}</td><td style="text-align:center;">${m.NON_CLOTUREE.FAIBLE}</td><td style="text-align:center;font-weight:800;">${k.parEtat.NON_CLOTUREE}</td></tr>
                        <tr><td><strong>En cours</strong></td><td style="text-align:center;font-weight:800;color:#991B1B;">${m.EN_COURS.CRITIQUE}</td><td style="text-align:center;">${m.EN_COURS.ELEVE}</td><td style="text-align:center;">${m.EN_COURS.MOYEN}</td><td style="text-align:center;">${m.EN_COURS.FAIBLE}</td><td style="text-align:center;font-weight:800;">${k.parEtat.EN_COURS}</td></tr>
                        <tr><td><strong>Clôturée</strong></td><td style="text-align:center;">${m.CLOTUREE.CRITIQUE}</td><td style="text-align:center;">${m.CLOTUREE.ELEVE}</td><td style="text-align:center;">${m.CLOTUREE.MOYEN}</td><td style="text-align:center;">${m.CLOTUREE.FAIBLE}</td><td style="text-align:center;font-weight:800;">${k.parEtat.CLOTUREE}</td></tr>
                    </tbody>
                </table>
                ${renderTableAnalysis(`${cMat.n}.2.`, 'Analyse détaillée de l\'exposition résiduelle par niveau de risque', tc.matrice)}
            </div>`;
        }

        // CHAPITRE : CAUSES RACINES PAR PROCESSUS (+ PARAGRAPHE DÉTAILLÉ)
        if (sec.domaines && k.topDomaines.length > 0 && model.type !== 'DOSSIER_INDIVIDUEL') {
            const cDom = nextChap();
            const rows = k.topDomaines.map((d, idx) => `<tr><td style="text-align:center;font-weight:700;">#${idx + 1}</td><td><strong>${escapeHtml(d.domaine)}</strong></td><td style="text-align:center;font-weight:700;">${d.total}</td><td style="text-align:center;">${d.part} %</td></tr>`).join('');
            bodySections += `
            <div class="doc-section">
                <h2>${cDom.r}. Analyse des Causes Racines par Processus Métier Barid Al-Maghrib</h2>
                <h3 class="sub-heading">${cDom.n}.1. Tableau de répartition des anomalies par domaine / processus opérationnel</h3>
                <table class="doc-table">
                    <thead><tr><th style="text-align:center;width:10%;">Rang</th><th>Processus / Domaine métier</th><th style="text-align:center;width:18%;">Nombre d'alertes</th><th style="text-align:center;width:18%;">Poids relatif (%)</th></tr></thead>
                    <tbody>${rows}</tbody>
                </table>
                ${renderTableAnalysis(`${cDom.n}.2.`, 'Commentaire analytique des vulnérabilités par processus (loi de Pareto)', tc.domaines)}
            </div>`;
        }

        // CHAPITRE : TOP ENTITÉS EXPOSÉES (+ PARAGRAPHE DÉTAILLÉ)
        if (sec.topZones && k.topCentres.length > 0 && model.type !== 'DOSSIER_INDIVIDUEL') {
            const cTop = nextChap();
            const rows = k.topCentres.map((ct, idx) => `<tr><td style="text-align:center;font-weight:700;">#${idx + 1}</td><td><strong>${escapeHtml(ct.centre)}</strong></td><td>${escapeHtml(ct.region)}</td><td style="text-align:center;font-weight:700;">${ct.total}</td><td style="text-align:center;color:#991B1B;font-weight:700;">${ct.critiques}</td><td style="text-align:center;">${ct.ouvertes}</td></tr>`).join('');
            bodySections += `
            <div class="doc-section">
                <h2>${cTop.r}. Cartographie Territoriale &amp; Top Entités Exposées</h2>
                <h3 class="sub-heading">${cTop.n}.1. Tableau de classement des centres présentant la plus forte exposition</h3>
                <table class="doc-table">
                    <thead><tr><th style="text-align:center;">Rang</th><th>Centre / Agence</th><th>Direction Régionale</th><th style="text-align:center;">Total alertes</th><th style="text-align:center;">Critiques</th><th style="text-align:center;">Ouvertes</th></tr></thead>
                    <tbody>${rows}</tbody>
                </table>
                ${renderTableAnalysis(`${cTop.n}.2.`, 'Analyse détaillée de la concentration territoriale et ciblage des missions', tc.topZones)}
            </div>`;
        }

        // CHAPITRE : POINTS DE VIGILANCE & PLAN D'ACTION RECOMMANDÉ (AVEC SOUS-PARAGRAPHES)
        if (sec.recommandations) {
            const cRec = nextChap();
            const vigHtml = (s.pointsVigilance || []).map((x) => `<li>${escapeHtml(x)}</li>`).join('');
            const prioHtml = (s.prioritesManageriales || []).map((x) => `<li>${escapeHtml(x)}</li>`).join('');
            bodySections += `
            <div class="doc-section">
                <h2>${cRec.r}. Points de Vigilance &amp; Plan d'Action Managérial Recommandé</h2>
                <h3 class="sub-heading" style="color:#991B1B;">${cRec.n}.1. Diagnostic détaillé des zones de vigilance prioritaire</h3>
                <div class="vigilance-box"><ul>${vigHtml}</ul></div>
                <h3 class="sub-heading">${cRec.n}.2. Dispositif correctif, recommandations SMART et priorités managériales</h3>
                <div class="reco-box"><ul>${prioHtml}</ul></div>
            </div>`;
        }

        // CHAPITRE : REGISTRE DÉTAILLÉ DES ALERTES (+ PARAGRAPHE DÉTAILLÉ)
        const maxRows = (model.formInfo && model.formInfo.maxAlertsInTable) || 60;
        const listTable = model.type === 'DOSSIER_INDIVIDUEL' ? (model.historiqueCentre || []) : (model.alertesN || []);
        if (sec.tableauAlertes && listTable.length > 0) {
            const cTab = nextChap();
            const tableTitle = model.type === 'DOSSIER_INDIVIDUEL'
                ? 'Historique Multi-Années du Même Centre (Analyse de Récurrence)'
                : `Registre Détaillé des Alertes de la Période (${Math.min(maxRows, listTable.length)} / ${listTable.length})`;
            const rows = listTable.slice(0, maxRows).map((a, idx) => `
                <tr>
                    <td style="text-align:center;">${idx + 1}</td>
                    <td>${escapeHtml(formatDateFR(a.dateAlerte))}</td>
                    <td>${escapeHtml(a.regionConcernee || '')}</td>
                    <td><strong>${escapeHtml(a.centreConcerne || '')}</strong></td>
                    <td>${escapeHtml(a.objet || '')}</td>
                    <td style="text-align:center;font-weight:700;">${escapeHtml(RISQUE_LABELS[a.niveauRisque] || a.niveauRisque || '')}</td>
                    <td style="text-align:center;">${escapeHtml(ETAT_LABELS[a.etatAlerte] || a.etatAlerte || '')}</td>
                </tr>`).join('');
            bodySections += `
            <div class="doc-section">
                <h2>${cTab.r}. ${escapeHtml(tableTitle)}</h2>
                <h3 class="sub-heading">${cTab.n}.1. Tableau nominatif détaillé des dossiers enregistrés</h3>
                <table class="doc-table doc-table-compact">
                    <thead><tr><th style="text-align:center;width:5%;">N°</th><th style="width:12%;">Date</th><th style="width:14%;">Région</th><th style="width:18%;">Centre</th><th>Objet de l'alerte</th><th style="text-align:center;width:11%;">Risque</th><th style="text-align:center;width:12%;">État</th></tr></thead>
                    <tbody>${rows}</tbody>
                </table>
                ${renderTableAnalysis(`${cTab.n}.2.`, 'Lecture analytique et synthèse du registre détaillé des alertes', tc.tableauAlertes)}
            </div>`;
        }

        // CHAPITRE FINAL : CONCLUSION GÉNÉRALE DÉTAILLÉE (AVEC SOUS-PARAGRAPHES)
        const cConcl = nextChap();
        bodySections += `
            <div class="doc-section">
                <h2>${cConcl.r}. Conclusion Générale, Arbitrages &amp; Dispositif de Suivi</h2>
                ${conclParas.map((p, idx) => `
                    <div class="sub-para-block">
                        <h3 class="sub-heading">${cConcl.n}.${idx + 1}. ${escapeHtml(p.titre)}</h3>
                        <div class="concl-para-box">${escapeHtml(p.texte).replace(/\n/g, '<br>')}</div>
                    </div>
                `).join('')}
            </div>`;

        const visaBlock = `
            <div class="visa-box">
                <div class="visa-title">VISA DE VALIDATION HUMAINE &amp; TRAÇABILITÉ OFFICIELLE</div>
                <table class="visa-table">
                    <tr><td><strong>Source :</strong> Agent Contrôleur IA (AC) — Centre de rapports et présentation (Word-PDF-PPT)</td><td><strong>Modèle &amp; Forme :</strong> ${escapeHtml(model.modelInfo ? model.modelInfo.shortLabel : 'Contrôle')} / ${escapeHtml(model.formInfo ? model.formInfo.shortLabel : 'Standard')}</td></tr>
                    <tr><td><strong>Périmètre :</strong> ${escapeHtml(model.perimetreLabel)}</td><td><strong>Validé par :</strong> ${escapeHtml(v.username)} (${escapeHtml(v.fonction)} — ${escapeHtml(v.region)})</td></tr>
                    <tr><td colspan="2"><strong>Période comparée :</strong> ${escapeHtml(model.periodeLabel)} vs ${escapeHtml(model.periodePrecedenteLabel)} &nbsp;|&nbsp; <strong>Validé le :</strong> ${escapeHtml(v.dateValidation || formatDateTimeFR(new Date()))}</td></tr>
                </table>
            </div>`;

        const wordXmlHead = forWord
            ? `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">`
            : `<html lang="fr">`;

        return `<!DOCTYPE html>
${wordXmlHead}
<head>
<meta charset="UTF-8">
<title>${escapeHtml(model.titre)}</title>
<style>
    @page { size: A4 portrait; margin: 15mm 14mm; }
    body { font-family: 'Calibri', 'Segoe UI', Arial, sans-serif; color: #1E293B; font-size: 10.5pt; line-height: 1.5; margin: 0; padding: ${forWord ? '0' : '18px'}; background: #FFFFFF; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .doc-banner { background: #082567; color: #FFFFFF; padding: 18px 22px; border-bottom: 5px solid #FFD60A; margin-bottom: 14px; }
    .doc-org { font-size: 8.5pt; font-weight: 700; letter-spacing: 0.6px; color: #FFD60A; text-transform: uppercase; margin-bottom: 5px; }
    .doc-title { font-size: 16.5pt; font-weight: 800; margin: 2px 0 4px; color: #FFFFFF; }
    .doc-subtitle { font-size: 10pt; color: #E2E8F0; margin: 0; }
    .meta-bar { background: #F1F5F9; border: 1px solid #CBD5E1; border-left: 4px solid #082567; padding: 8px 12px; font-size: 9.2pt; margin-bottom: 16px; }
    .doc-section { margin-bottom: 18px; }
    h2 { font-size: 12.5pt; font-weight: 800; color: #082567; background: #F8FAFC; border-left: 5px solid #082567; border-bottom: 2px solid #D4A017; padding: 6px 10px; margin: 0 0 10px 0; }
    h3.sub-heading { font-size: 10.6pt; font-weight: 800; color: #0D3B8E; margin: 10px 0 5px 0; padding-left: 6px; border-left: 3px solid #D4A017; }
    .para-text { margin: 4px 0 8px 0; text-align: justify; color: #1E293B; }
    .sub-para-block { margin-bottom: 8px; }
    .exec-box { background: #F8FAFC; border: 1px solid #CBD5E1; border-left: 4px solid #082567; padding: 10px 14px; text-align: justify; margin-bottom: 8px; }
    .table-analysis-box { background: #EFF6FF; border: 1px solid #BFDBFE; border-left: 4px solid #1D4ED8; padding: 9px 13px; margin-top: 6px; font-size: 9.8pt; color: #0F172A; }
    .table-analysis-label { font-weight: 800; color: #082567; font-size: 9.6pt; }
    .vigilance-box { background: #FEF2F2; border: 1px solid #FECACA; border-left: 4px solid #991B1B; padding: 8px 12px; margin-bottom: 8px; }
    .reco-box { background: #F0FDF4; border: 1px solid #BBF7D0; border-left: 4px solid #166534; padding: 8px 12px; }
    .concl-para-box { background: #FFFDF5; border: 1px solid #FDE68A; border-left: 4px solid #D4A017; padding: 9px 13px; text-align: justify; }
    .doc-table { width: 100%; border-collapse: collapse; font-size: 9.4pt; margin-top: 4px; }
    .doc-table th { background: #082567; color: #FFFFFF; padding: 6px 8px; text-align: left; border: 1px solid #082567; font-weight: 700; }
    .doc-table td { padding: 6px 8px; border: 1px solid #CBD5E1; vertical-align: top; }
    .doc-table tbody tr:nth-child(even) { background: #F8FAFC; }
    .doc-table-compact td, .doc-table-compact th { font-size: 8.4pt; padding: 4px 6px; }
    ul { margin: 4px 0 4px 18px; padding: 0; } li { margin-bottom: 4px; text-align: justify; }
    .visa-box { margin-top: 20px; border: 2px solid #082567; background: #FFFBEB; padding: 10px 12px; page-break-inside: avoid; }
    .visa-title { font-size: 9.5pt; font-weight: 800; color: #082567; border-bottom: 1px solid #D4A017; padding-bottom: 4px; margin-bottom: 6px; }
    .visa-table { width: 100%; border-collapse: collapse; font-size: 9pt; }
    .visa-table td { padding: 3px 6px; border: none; }
</style>
</head>
<body>
    <div class="doc-banner">
        <div class="doc-org">${escapeHtml(entite)}</div>
        <div class="doc-title">${escapeHtml(model.titre)}</div>
        <div class="doc-subtitle">${escapeHtml(model.sousTitre)}</div>
    </div>
    <div class="meta-bar">
        <strong>Centre de rapports et présentation (Word-PDF-PPT)</strong> &nbsp;|&nbsp;
        <strong>Modèle :</strong> ${escapeHtml(model.modelInfo ? model.modelInfo.label : 'Contrôle / Audit')} &nbsp;|&nbsp;
        <strong>Forme :</strong> ${escapeHtml(model.formInfo ? model.formInfo.shortLabel : 'Détaillé')} &nbsp;|&nbsp;
        <strong>Périmètre :</strong> ${escapeHtml(model.perimetreLabel)}
    </div>
    ${bodySections}
    ${visaBlock}
</body>
</html>`;
    }

    // =========================================================================
    // 7. EXPORTS NATIFS : WORD (.doc), PDF (A4) & POWERPOINT MODIFIABLE (.pptx)
    // =========================================================================

    function sanitizeFilename(name) {
        return String(name || 'Rapport_AC_GA_V2').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-zA-Z0-9_-]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 75);
    }

    function logExportAudit(model, format) {
        try {
            const db = globalScope.GADatabase || globalScope.GADBManager;
            if (db && typeof db.enregistrerActionHistorique === 'function') {
                db.enregistrerActionHistorique({
                    action: 'EXPORT_RAPPORT_AC',
                    type: 'EXPORT_RAPPORT_AC',
                    objet: model.titre || model.typeInfo.shortLabel,
                    details: `Export ${format} validé (${model.modelInfo ? model.modelInfo.shortLabel : 'Contrôle'}) — ${model.perimetreLabel} · ${model.periodeLabel}`,
                    regionConcernee: (model.validateur && model.validateur.region) || 'SIEGE'
                });
            }
        } catch (e) {}
    }

    function exporterWord(model) {
        model.validateur.dateValidation = formatDateTimeFR(new Date());
        const html = '\ufeff' + buildInstitutionalHtml(model, true);
        const blob = new Blob([html], { type: 'application/msword;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `${sanitizeFilename(model.titre)}_${toISO(new Date())}.doc`;
        document.body.appendChild(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1500);
        logExportAudit(model, 'WORD (.doc)');
        return { success: true, format: 'WORD', filename: a.download };
    }

    function exporterPDF(model) {
        model.validateur.dateValidation = formatDateTimeFR(new Date());
        const res = genererRapportPdfDirect(model);
        logExportAudit(model, 'PDF (.pdf)');
        return res;
    }

    function ensurePptxGenJS() {
        return new Promise((resolve, reject) => {
            if (typeof globalScope.PptxGenJS === 'function') { resolve(globalScope.PptxGenJS); return; }
            if (typeof document === 'undefined') { reject(new Error('PptxGenJS requiert un navigateur.')); return; }
            const existing = document.querySelector('script[data-ac-pptx="1"]');
            if (existing) {
                existing.addEventListener('load', () => resolve(globalScope.PptxGenJS));
                existing.addEventListener('error', () => reject(new Error('Impossible de charger PptxGenJS.')));
                return;
            }
            const sc = document.createElement('script');
            sc.src = PPTXGEN_CDN_URL; sc.async = true; sc.setAttribute('data-ac-pptx', '1');
            sc.onload = () => (typeof globalScope.PptxGenJS === 'function' ? resolve(globalScope.PptxGenJS) : reject(new Error('PptxGenJS indisponible.')));
            sc.onerror = () => reject(new Error('Échec de chargement PptxGenJS (vérifiez la connexion internet).'));
            document.head.appendChild(sc);
        });
    }

    async function exporterPowerPoint(model) {
        model.validateur.dateValidation = formatDateTimeFR(new Date());
        if (!model.structureDetaillee) {
            model.structureDetaillee = construireStructureDetailleeRapport(model);
        }
        const st = model.structureDetaillee;
        const tc = st.tableCommentaries || {};
        const introParas = parseStructuredParagraphs(
            model.customIntroText,
            st.introduction && st.introduction.sousParagraphes,
            '1'
        );
        const conclParas = parseStructuredParagraphs(
            model.customConclusionText,
            st.conclusion && st.conclusion.sousParagraphes,
            'C'
        );

        const PptxGenJS = await ensurePptxGenJS();
        const pptx = new PptxGenJS();
        pptx.layout = 'LAYOUT_16x9';
        pptx.author = model.validateur.username || 'Agent Contrôleur IA (AC)';
        pptx.company = 'Barid Al-Maghrib — Direction Contrôle Générale';
        pptx.title = model.titre;

        const NAVY = '082567', NAVY_SOFT = '1B365D', GOLD = 'D4A017', LIGHT = 'F8FAFC', INFO_BG = 'EFF6FF', INFO_BORDER = '93C5FD', BORDER = 'CBD5E1', RED = '991B1B', DARK = '1E293B';

        const addHeader = (slide, title, subtitle) => {
            slide.background = { color: 'FFFFFF' };
            slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 10, h: 0.76, fill: { color: NAVY } });
            slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0.76, w: 10, h: 0.06, fill: { color: GOLD } });
            slide.addText(title, { x: 0.35, y: 0.08, w: 7.5, h: 0.36, fontSize: 15, bold: true, color: 'FFFFFF', fontFace: 'Calibri' });
            if (subtitle) slide.addText(subtitle, { x: 0.35, y: 0.44, w: 7.5, h: 0.24, fontSize: 9.2, color: 'E2E8F0', fontFace: 'Calibri' });
            slide.addText('BARID AL-MAGHRIB · GA V2 · AC', { x: 7.85, y: 0.22, w: 1.85, h: 0.28, fontSize: 8.3, bold: true, color: 'FFD60A', align: 'right', fontFace: 'Calibri' });
            slide.addText(`Centre de rapports et présentation (Word-PDF-PPT) · Modèle : ${model.modelInfo ? model.modelInfo.shortLabel : 'Contrôle'} · Validé par ${model.validateur.username} (${model.validateur.region}) · ${model.validateur.dateValidation}`, {
                x: 0.35, y: 5.33, w: 9.3, h: 0.22, fontSize: 7.6, color: '64748B', fontFace: 'Calibri'
            });
        };

        const addTableAnalysisBox = (slide, subTitle, commentary, yPos, boxH) => {
            const y = yPos || 3.85;
            const h = boxH || 1.35;
            slide.addShape(pptx.ShapeType.roundRect, { x: 0.35, y, w: 9.3, h, fill: { color: INFO_BG }, line: { color: INFO_BORDER, pt: 1 } });
            slide.addShape(pptx.ShapeType.rect, { x: 0.35, y, w: 0.09, h, fill: { color: '1D4ED8' } });
            slide.addText(`📌 ${subTitle}`, { x: 0.52, y: y + 0.06, w: 8.95, h: 0.24, fontSize: 9.6, bold: true, color: NAVY, fontFace: 'Calibri' });
            slide.addText(String(commentary || '').trim(), {
                x: 0.52, y: y + 0.30, w: 8.95, h: h - 0.35, fontSize: 8.7, color: DARK, fontFace: 'Calibri', valign: 'top', breakLine: true
            });
        };

        const s = model.synthese, k = s.kpi, c = s.comparatif, sec = model.sections;

        // SLIDE 1 : Couverture & Architecture détaillée
        const slide1 = pptx.addSlide();
        slide1.background = { color: NAVY };
        slide1.addShape(pptx.ShapeType.rect, { x: 0, y: 4.98, w: 10, h: 0.12, fill: { color: GOLD } });
        slide1.addText((model.directionTemplate && model.directionTemplate.entete) || 'BARID AL-MAGHRIB — DIRECTION CONTRÔLE GÉNÉRALE\nDIVISION CONTRÔLE PERMANENT · CENTRE DE RAPPORTS ET PRÉSENTATION (WORD-PDF-PPT)', {
            x: 0.55, y: 0.42, w: 8.9, h: 0.62, fontSize: 10.5, bold: true, color: 'FFD60A', fontFace: 'Calibri'
        });
        slide1.addText(model.titre, { x: 0.55, y: 1.18, w: 8.9, h: 1.25, fontSize: 23, bold: true, color: 'FFFFFF', fontFace: 'Calibri', valign: 'middle' });
        slide1.addText(model.sousTitre, { x: 0.55, y: 2.52, w: 8.9, h: 0.45, fontSize: 12, color: 'E2E8F0', fontFace: 'Calibri' });
        slide1.addShape(pptx.ShapeType.roundRect, { x: 0.55, y: 3.15, w: 8.9, h: 1.58, fill: { color: '14377A' }, line: { color: GOLD, pt: 1.2 } });
        slide1.addText(
            `ARCHITECTURE DÉTAILLÉE DE LA PRÉSENTATION :\n` +
            `• I. Introduction Générale & Cadrage Méthodologique (Contexte · Périmètre · Grille de criticité)   • II. Synthèse Exécutive\n` +
            `• III–VII. Tableaux de Pilotage N vs N-1, Matrice État × Risque, Processus, Top Entités & Registre — avec analyse détaillée sous chaque tableau\n` +
            `• VIII. Conclusion Générale, Feuille de route (J+7 · J+30 · J+90) & Visa de Validation : ${model.validateur.username} (${model.validateur.fonction})`,
            { x: 0.72, y: 3.24, w: 8.55, h: 1.40, fontSize: 9.2, color: 'FFFFFF', fontFace: 'Calibri', valign: 'middle' }
        );

        // SLIDE 2 : I. Introduction Générale Détaillée (3 sous-paragraphes)
        const slideIntro = pptx.addSlide();
        addHeader(slideIntro, 'I. Introduction Générale & Cadrage Méthodologique', `${model.perimetreLabel} · ${model.periodeLabel}`);
        introParas.slice(0, 3).forEach((p, idx) => {
            const y = 0.96 + idx * 1.42;
            slideIntro.addShape(pptx.ShapeType.roundRect, { x: 0.35, y, w: 9.3, h: 1.30, fill: { color: idx % 2 === 0 ? LIGHT : INFO_BG }, line: { color: BORDER, pt: 1 } });
            slideIntro.addShape(pptx.ShapeType.rect, { x: 0.35, y, w: 0.09, h: 1.30, fill: { color: idx === 0 ? NAVY : (idx === 1 ? GOLD : '1D4ED8') } });
            slideIntro.addText(`1.${idx + 1}. ${p.titre}`, { x: 0.54, y: y + 0.07, w: 8.9, h: 0.25, fontSize: 10.2, bold: true, color: NAVY, fontFace: 'Calibri' });
            slideIntro.addText(p.texte, { x: 0.54, y: y + 0.33, w: 8.9, h: 0.90, fontSize: 8.8, color: DARK, fontFace: 'Calibri', valign: 'top', breakLine: true });
        });

        // SLIDE 3 : II. Synthèse Exécutive & KPIs
        const slide2 = pptx.addSlide();
        addHeader(slide2, `II. Synthèse Exécutive Décisionnelle — ${model.modelInfo ? model.modelInfo.shortLabel : 'Contrôle'}`, `${model.perimetreLabel} · ${model.periodeLabel}`);
        const cards = [
            { label: 'TOTAL ALERTES', val: String(k.total), sub: c ? c.volume.formatted : model.periodeLabel, color: NAVY },
            { label: 'CRITIQUES', val: String(k.parRisque.CRITIQUE), sub: `${k.critiquesOuvertes} ouverte(s)`, color: RED },
            { label: 'TAUX DE CLÔTURE', val: `${k.tauxCloture} %`, sub: c ? c.tauxCloture.formatted : `${k.parEtat.CLOTUREE} clôturée(s)`, color: '166534' },
            { label: 'SANS AVIS CHEF', val: String(k.sansAvis), sub: `Couverture : ${k.couvertureParc} %`, color: 'B45309' }
        ];
        cards.forEach((cd, idx) => {
            const x = 0.35 + idx * 2.38;
            slide2.addShape(pptx.ShapeType.roundRect, { x, y: 0.96, w: 2.18, h: 1.18, fill: { color: LIGHT }, line: { color: BORDER, pt: 1 } });
            slide2.addShape(pptx.ShapeType.rect, { x, y: 0.96, w: 2.18, h: 0.07, fill: { color: cd.color } });
            slide2.addText(cd.label, { x: x + 0.08, y: 1.07, w: 2.02, h: 0.22, fontSize: 8.2, bold: true, color: '475569', align: 'center' });
            slide2.addText(cd.val, { x: x + 0.08, y: 1.30, w: 2.02, h: 0.45, fontSize: 20, bold: true, color: cd.color, align: 'center' });
            slide2.addText(cd.sub, { x: x + 0.08, y: 1.80, w: 2.02, h: 0.25, fontSize: 8.2, color: '334155', align: 'center' });
        });
        slide2.addShape(pptx.ShapeType.roundRect, { x: 0.35, y: 2.28, w: 9.3, h: 1.72, fill: { color: LIGHT }, line: { color: NAVY_SOFT, pt: 1 } });
        slide2.addText('2.1. DIAGNOSTIC EXÉCUTIF CONSOLIDÉ', { x: 0.52, y: 2.36, w: 8.9, h: 0.26, fontSize: 10.2, bold: true, color: NAVY });
        slide2.addText(s.syntheseExecutive, { x: 0.52, y: 2.64, w: 8.9, h: 1.28, fontSize: 9.8, color: DARK, valign: 'top', breakLine: true });

        slide2.addShape(pptx.ShapeType.roundRect, { x: 0.35, y: 4.10, w: 9.3, h: 1.10, fill: { color: INFO_BG }, line: { color: INFO_BORDER, pt: 1 } });
        slide2.addText('2.2. STRUCTURE DU PORTEFEUILLE DE RISQUES', { x: 0.52, y: 4.17, w: 8.9, h: 0.24, fontSize: 9.6, bold: true, color: NAVY });
        slide2.addText(
            `Répartition par criticité : ${k.parRisque.CRITIQUE} Critique(s) · ${k.parRisque.ELEVE} Élevée(s) · ${k.parRisque.MOYEN} Moyenne(s) · ${k.parRisque.FAIBLE} Faible(s).\n` +
            `État de traitement : ${k.parEtat.CLOTUREE} Clôturée(s) (${k.tauxCloture} %) · ${k.parEtat.EN_COURS} En cours · ${k.parEtat.NON_CLOTUREE} Non clôturée(s) · ${k.centresUniques} centre(s) contrôlé(s).`,
            { x: 0.52, y: 4.43, w: 8.9, h: 0.70, fontSize: 8.9, color: DARK, valign: 'top' }
        );

        // SLIDE 4 : Dossier Individuel OU Comparatif N vs N-1 (+ Paragraphe analytique du tableau)
        if (model.type === 'DOSSIER_INDIVIDUEL' && model.fiche) {
            const f = model.fiche;
            const slideIndiv = pptx.addSlide();
            addHeader(slideIndiv, "III. Instruction Détaillée de la Fiche d'Alerte", `${f.centreConcerne || ''} · ${formatDateFR(f.dateAlerte)}`);
            const fRows = [
                [{ text: 'Rubrique', options: { bold: true, fill: NAVY, color: 'FFFFFF' } }, { text: 'Détail constaté & qualification', options: { bold: true, fill: NAVY, color: 'FFFFFF' } }],
                ['Référence / Date / Centre', `${f.reference || 'En cours'} · ${formatDateFR(f.dateAlerte)} · ${f.regionConcernee || ''} — ${f.centreConcerne || ''}`],
                ['État / Criticité / Contrôleur', `${ETAT_LABELS[f.etatAlerte] || f.etatAlerte || ''} · ${RISQUE_LABELS[f.niveauRisque] || f.niveauRisque || ''} · ${f.controleur || ''}`],
                ['Objet', String(f.objet || '').slice(0, 160)],
                ['Constat résumé', String(f.description || '').slice(0, 220)],
                ['Recommandation SMART', String(f.recommandation || '').slice(0, 200)]
            ];
            slideIndiv.addTable(fRows, { x: 0.35, y: 0.95, w: 9.3, colW: [2.3, 7.0], rowH: 0.40, fontSize: 8.8, border: { pt: 1, color: BORDER } });
            addTableAnalysisBox(slideIndiv, '3.2. Analyse et lecture détaillée de la fiche', tc.ficheDetail, 3.72, 1.48);
        } else if (sec.kpiComparatif) {
            const slide3 = pptx.addSlide();
            addHeader(slide3, 'III. Indicateurs Clés & Comparaison Automatique N vs N-1', `${model.periodeLabel} vs ${model.periodePrecedenteLabel}`);
            const prev = c ? c.precedent : null;
            const tableRows = [
                [
                    { text: '3.1. Indicateur de pilotage', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                    { text: model.periodeLabel, options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                    { text: model.periodePrecedenteLabel, options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                    { text: 'Évolution N vs N-1', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } }
                ],
                ["Volume total d'alertes", String(k.total), prev ? String(prev.total) : '—', c ? c.volume.formatted : '—'],
                ['Alertes Critiques (dont ouvertes)', `${k.parRisque.CRITIQUE} (${k.critiquesOuvertes})`, prev ? `${prev.parRisque.CRITIQUE} (${prev.critiquesOuvertes})` : '—', c ? c.critiques.formatted : '—'],
                ['Alertes Clôturées', String(k.parEtat.CLOTUREE), prev ? String(prev.parEtat.CLOTUREE) : '—', c ? c.cloturees.formatted : '—'],
                ['Taux de clôture (%)', `${k.tauxCloture} %`, prev ? `${prev.tauxCloture} %` : '—', c ? c.tauxCloture.formatted : '—'],
                ['Sans avis chef de centre', String(k.sansAvis), prev ? String(prev.sansAvis) : '—', c ? c.sansAvis.formatted : '—'],
                ['Centres contrôlés (/140)', `${k.centresUniques} (${k.couvertureParc} %)`, prev ? `${prev.centresUniques} (${prev.couvertureParc} %)` : '—', prev ? `${k.centresUniques - prev.centresUniques >= 0 ? '+' : ''}${k.centresUniques - prev.centresUniques}` : '—']
            ];
            slide3.addTable(tableRows, { x: 0.35, y: 0.94, w: 9.3, rowH: 0.36, fontSize: 9.3, border: { pt: 1, color: BORDER } });
            addTableAnalysisBox(slide3, '3.2. Lecture analytique et interprétation détaillée du tableau comparatif', tc.kpiComparatif, 3.66, 1.54);
        }

        // SLIDE 5 : Matrice État × Risque (+ Paragraphe analytique de la matrice)
        if (sec.matrice && model.type !== 'DOSSIER_INDIVIDUEL') {
            const slide4 = pptx.addSlide();
            addHeader(slide4, 'IV. Cartographie & Matrice Croisée État × Niveau de Risque', model.perimetreLabel);
            const m = k.matrice;
            const matRows = [
                [
                    { text: '4.1. État de l\'alerte', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                    { text: 'Critique', options: { bold: true, fill: RED, color: 'FFFFFF', align: 'center' } },
                    { text: 'Élevé', options: { bold: true, fill: 'C2410C', color: 'FFFFFF', align: 'center' } },
                    { text: 'Moyen', options: { bold: true, fill: 'B45309', color: 'FFFFFF', align: 'center' } },
                    { text: 'Faible', options: { bold: true, fill: '166534', color: 'FFFFFF', align: 'center' } },
                    { text: 'Total', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } }
                ],
                ['Non clôturée', String(m.NON_CLOTUREE.CRITIQUE), String(m.NON_CLOTUREE.ELEVE), String(m.NON_CLOTUREE.MOYEN), String(m.NON_CLOTUREE.FAIBLE), String(k.parEtat.NON_CLOTUREE)],
                ['En cours', String(m.EN_COURS.CRITIQUE), String(m.EN_COURS.ELEVE), String(m.EN_COURS.MOYEN), String(m.EN_COURS.FAIBLE), String(k.parEtat.EN_COURS)],
                ['Clôturée', String(m.CLOTUREE.CRITIQUE), String(m.CLOTUREE.ELEVE), String(m.CLOTUREE.MOYEN), String(m.CLOTUREE.FAIBLE), String(k.parEtat.CLOTUREE)]
            ];
            slide4.addTable(matRows, { x: 0.35, y: 0.98, w: 9.3, rowH: 0.54, fontSize: 10.8, border: { pt: 1, color: BORDER }, align: 'center' });
            addTableAnalysisBox(slide4, '4.2. Description et analyse détaillée de la matrice des risques', tc.matrice, 3.42, 1.78);
        }

        // SLIDE 6 : Causes Racines par Processus (+ Tableau + Paragraphe analytique)
        if (sec.domaines && model.type !== 'DOSSIER_INDIVIDUEL' && k.topDomaines.length > 0) {
            const slideDom = pptx.addSlide();
            addHeader(slideDom, 'V. Analyse des Causes Racines par Processus Métier Barid Al-Maghrib', model.perimetreLabel);
            const topD = k.topDomaines.slice(0, 6);
            slideDom.addChart(pptx.ChartType.bar, [{ name: 'Alertes', labels: topD.map((d) => d.domaine.slice(0, 24)), values: topD.map((d) => d.total) }], {
                x: 0.35, y: 0.96, w: 4.5, h: 2.65, barDir: 'bar', chartColors: [NAVY_SOFT], showLegend: false, title: '5.1. Ventilation par processus', showTitle: true
            });
            const domRows = [[
                { text: 'Processus métier', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                { text: 'Alertes', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                { text: 'Part (%)', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } }
            ]];
            topD.forEach((d) => domRows.push([d.domaine.slice(0, 32), String(d.total), `${d.part} %`]));
            slideDom.addTable(domRows, { x: 5.0, y: 0.98, w: 4.65, rowH: 0.35, fontSize: 8.8, border: { pt: 1, color: BORDER } });
            addTableAnalysisBox(slideDom, '5.2. Commentaire analytique détaillé par processus opérationnel', tc.domaines, 3.72, 1.48);
        }

        // SLIDE 7 : Top Entités Exposées (+ Tableau + Paragraphe analytique)
        if (sec.topZones && model.type !== 'DOSSIER_INDIVIDUEL' && k.topCentres.length > 0) {
            const slideTop = pptx.addSlide();
            addHeader(slideTop, 'VI. Cartographie Territoriale & Top Entités Exposées', model.perimetreLabel);
            const rows = [[
                { text: 'Rang', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                { text: 'Centre / Agence', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                { text: 'Région', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                { text: 'Total', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                { text: 'Critiques', options: { bold: true, fill: RED, color: 'FFFFFF', align: 'center' } },
                { text: 'Ouvertes', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } }
            ]];
            k.topCentres.slice(0, 6).forEach((ct, idx) => rows.push([`#${idx + 1}`, ct.centre.slice(0, 32), String(ct.region || '').slice(0, 22), String(ct.total), String(ct.critiques), String(ct.ouvertes)]));
            slideTop.addTable(rows, { x: 0.35, y: 0.96, w: 9.3, rowH: 0.36, fontSize: 9.0, border: { pt: 1, color: BORDER } });
            addTableAnalysisBox(slideTop, '6.2. Analyse détaillée de la concentration territoriale des alertes', tc.topZones, 3.72, 1.48);
        }

        // SLIDE 8 : Vigilance & Plan d'Action Managérial (avec sous-paragraphes)
        if (sec.recommandations) {
            const slide6 = pptx.addSlide();
            addHeader(slide6, "VII. Points de Vigilance & Plan d'Action Managérial Recommandé", model.perimetreLabel);
            slide6.addShape(pptx.ShapeType.roundRect, { x: 0.35, y: 1.0, w: 4.5, h: 4.15, fill: { color: 'FEF2F2' }, line: { color: RED, pt: 1 } });
            slide6.addText('7.1. DIAGNOSTIC DES ZONES DE VIGILANCE', { x: 0.5, y: 1.12, w: 4.2, h: 0.28, fontSize: 10.2, bold: true, color: RED });
            slide6.addText((s.pointsVigilance || []).map((t) => `• ${t}`).join('\n\n'), { x: 0.5, y: 1.46, w: 4.2, h: 3.55, fontSize: 9.4, color: DARK, valign: 'top' });

            slide6.addShape(pptx.ShapeType.roundRect, { x: 5.05, y: 1.0, w: 4.6, h: 4.15, fill: { color: 'F0FDF4' }, line: { color: '166534', pt: 1 } });
            slide6.addText('7.2. RECOMMANDATIONS SMART & PRIORITÉS', { x: 5.2, y: 1.12, w: 4.3, h: 0.28, fontSize: 10.2, bold: true, color: '166534' });
            slide6.addText((s.prioritesManageriales || []).map((t) => `• ${t}`).join('\n\n'), { x: 5.2, y: 1.46, w: 4.3, h: 3.55, fontSize: 9.4, color: DARK, valign: 'top' });
        }

        // SLIDE 9 : Registre des Alertes Prioritaires (+ Paragraphe analytique)
        const pptTableSource = model.type === 'DOSSIER_INDIVIDUEL' ? (model.historiqueCentre || []) : (model.alertesN || []);
        if (sec.tableauAlertes && model.modePpt !== 'FLASH' && pptTableSource.length > 0) {
            const slide7 = pptx.addSlide();
            addHeader(slide7, model.type === 'DOSSIER_INDIVIDUEL' ? 'VIII. Historique Multi-Années du Centre' : 'VIII. Registre Détaillé des Alertes Prioritaires', `${Math.min(6, pptTableSource.length)} dossier(s) affiché(s) sur ${pptTableSource.length}`);
            const sorted = pptTableSource.slice().sort((a, b) => ({ CRITIQUE: 4, ELEVE: 3, MOYEN: 2, FAIBLE: 1 }[b.niveauRisque] || 0) - ({ CRITIQUE: 4, ELEVE: 3, MOYEN: 2, FAIBLE: 1 }[a.niveauRisque] || 0)).slice(0, 6);
            const rows = [[
                { text: 'Date', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                { text: 'Centre', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                { text: 'Objet de l\'alerte', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                { text: 'Risque', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                { text: 'État', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } }
            ]];
            sorted.forEach((a) => rows.push([formatDateFR(a.dateAlerte), String(a.centreConcerne || '').slice(0, 22), String(a.objet || '').slice(0, 48), RISQUE_LABELS[a.niveauRisque] || '', ETAT_LABELS[a.etatAlerte] || '']));
            slide7.addTable(rows, { x: 0.35, y: 0.96, w: 9.3, rowH: 0.37, fontSize: 8.8, border: { pt: 1, color: BORDER } });
            addTableAnalysisBox(slide7, '8.2. Lecture analytique du portefeuille détaillé des alertes', tc.tableauAlertes, 3.74, 1.46);
        }

        // SLIDE 10 : Conclusion Générale Détaillée & Feuille de Route (3 sous-paragraphes)
        const slideConcl = pptx.addSlide();
        addHeader(slideConcl, 'IX. Conclusion Générale, Arbitrages & Dispositif de Suivi', `${model.perimetreLabel} · Échéancier J+7 · J+30 · J+90`);
        conclParas.slice(0, 3).forEach((p, idx) => {
            const y = 0.95 + idx * 1.43;
            slideConcl.addShape(pptx.ShapeType.roundRect, { x: 0.35, y, w: 9.3, h: 1.32, fill: { color: idx === 1 ? 'FFFDF5' : LIGHT }, line: { color: idx === 1 ? GOLD : BORDER, pt: 1 } });
            slideConcl.addShape(pptx.ShapeType.rect, { x: 0.35, y, w: 0.09, h: 1.32, fill: { color: idx === 0 ? NAVY : (idx === 1 ? GOLD : '166534') } });
            slideConcl.addText(`9.${idx + 1}. ${p.titre}`, { x: 0.54, y: y + 0.06, w: 8.9, h: 0.24, fontSize: 10.0, bold: true, color: NAVY, fontFace: 'Calibri' });
            slideConcl.addText(p.texte, { x: 0.54, y: y + 0.31, w: 8.9, h: 0.95, fontSize: 8.5, color: DARK, fontFace: 'Calibri', valign: 'top', breakLine: true });
        });

        // SLIDE FINALE : Visa & Traçabilité
        const slideLast = pptx.addSlide();
        addHeader(slideLast, 'Visa de Validation Humaine & Traçabilité Officielle', 'Gouvernance Humaine Souveraine — Barid Al-Maghrib');
        slideLast.addShape(pptx.ShapeType.roundRect, { x: 0.7, y: 1.30, w: 8.6, h: 3.35, fill: { color: 'FFFBEB' }, line: { color: GOLD, pt: 2 } });
        slideLast.addText(
            `VISA OFFICIEL DE VALIDATION\n\n` +
            `• Source : Agent Contrôleur IA (AC) — Centre de rapports et présentation (Word-PDF-PPT)\n` +
            `• Modèle & Forme : ${model.modelInfo ? model.modelInfo.label : 'Contrôle'} (${model.formInfo ? model.formInfo.shortLabel : 'Standard'})\n` +
            `• Périmètre : ${model.perimetreLabel}\n` +
            `• Période comparée : ${model.periodeLabel} vs ${model.periodePrecedenteLabel}\n` +
            `• Validateur : ${model.validateur.username} (${model.validateur.fonction} — ${model.validateur.region})\n` +
            `• Date et heure de validation : ${model.validateur.dateValidation}`,
            { x: 1.0, y: 1.48, w: 8.0, h: 2.95, fontSize: 11.2, color: NAVY, fontFace: 'Calibri', valign: 'middle' }
        );

        const filename = `${sanitizeFilename(model.titre)}_${toISO(new Date())}.pptx`;
        await pptx.writeFile({ fileName: filename });
        logExportAudit(model, 'POWERPOINT (.pptx)');
        return { success: true, format: 'PPTX', filename };
    }

    // =========================================================================
    // 8. ATELIER MODAL INTERACTIF — CENTRE DE RAPPORTS ET PRÉSENTATION (WORD-PDF-PPT)
    // =========================================================================

    function ouvrirStudioRapports(options) {
        if (typeof document === 'undefined') return;
        const IA = globalScope.AgentControleurIA;
        if (!IA) { alert('Module AgentControleurIA non chargé.'); return; }

        const opts = options || {};
        const user = opts.user || getCurrentUserSafe() || { username: 'utilisateur', fonction: 'Contrôleur Permanent', region: 'SIEGE', role: 'CONTROLEUR' };
        const isSiege = isSiegeUserSafe(user);
        const allAlerts = chargerAlertesDisponibles(opts.alertes);
        const initialType = opts.type && REPORT_TYPES[opts.type] ? opts.type : (opts.fiche ? 'DOSSIER_INDIVIDUEL' : 'MENSUEL');
        const initialModel = opts.modeleRapport && REPORT_MODELS[opts.modeleRapport] ? opts.modeleRapport : (opts.fiche ? 'INCIDENT_ENQUETE' : 'CONTROLE_AUDIT');
        const initialForm = opts.formeRapport && REPORT_FORMS[opts.formeRapport] ? opts.formeRapport : 'DETAILLE';

        const prev = document.getElementById('ac-studio-overlay');
        if (prev) prev.remove();

        const initDates = getDefaultDateRangeForType(initialType);
        const initDebut = opts.dateDebut || initDates.dateDebut;
        const initFin = opts.dateFin || initDates.dateFin;
        const regionKeys = Object.keys(IA.CENTRES_PAR_REGION).filter((r) => r !== 'SIEGE');
        let activeDirectionTpl = getSavedDirectionTemplate();

        const overlay = document.createElement('div');
        overlay.id = 'ac-studio-overlay';
        overlay.className = 'ac-modal-overlay';
        overlay.setAttribute('role', 'dialog');
        overlay.setAttribute('aria-modal', 'true');

        overlay.innerHTML = `
        <div class="ac-studio-modal">
            <div class="ac-studio-header">
                <div class="ac-studio-brand">
                    <img src="${escapeHtml(IA.IDENTITY.avatarPath)}" alt="Agent Contrôleur IA" class="ac-avatar-sm">
                    <div>
                        <div class="ac-studio-title">Centre de rapports et présentation (Word-PDF-PPT) — Agent Contrôleur IA (AC)</div>
                        <div class="ac-studio-sub">7 Modèles détaillés · Introduction, analyses détaillées de chaque tableau &amp; Conclusion structurées · Agenda Date début/fin · Word · PDF · PPTX</div>
                    </div>
                </div>
                <button type="button" class="ac-btn-close" id="ac-studio-close" title="Fermer">✕</button>
            </div>

            <div class="ac-stepper">
                <div class="ac-step active" data-step="1"><span>1</span> Modèle &amp; Périmètre</div>
                <div class="ac-step" data-step="2"><span>2</span> Compilation &amp; N vs N-1</div>
                <div class="ac-step" data-step="3"><span>3</span> Prévisualisation &amp; Édition</div>
                <div class="ac-step" data-step="4"><span>4</span> Visa &amp; Export</div>
            </div>

            <div class="ac-studio-body">
                <div id="ac-studio-step1">
                    <div class="ac-form-grid">
                        <div class="ac-field">
                            <label for="ac-rep-modele">Modèle de rapport professionnel (Objectif)</label>
                            <select id="ac-rep-modele" class="ac-input">
                                ${Object.values(REPORT_MODELS).map((m) => `<option value="${m.id}" ${m.id === initialModel ? 'selected' : ''}>${escapeHtml(m.label)}</option>`).join('')}
                            </select>
                            <small id="ac-rep-modele-hint" class="ac-hint"></small>
                        </div>

                        <div class="ac-field">
                            <label for="ac-rep-forme">Forme &amp; Destinataire</label>
                            <select id="ac-rep-forme" class="ac-input">
                                ${Object.values(REPORT_FORMS).map((f) => `<option value="${f.id}" ${f.id === initialForm ? 'selected' : ''}>${escapeHtml(f.label)}</option>`).join('')}
                            </select>
                        </div>

                        <div class="ac-field">
                            <label for="ac-rep-type">Périodicité / Type de livrable</label>
                            <select id="ac-rep-type" class="ac-input">
                                ${Object.values(REPORT_TYPES).map((t) => `<option value="${t.id}" ${t.id === initialType ? 'selected' : ''}>${escapeHtml(t.label)}</option>`).join('')}
                            </select>
                            <small id="ac-rep-type-hint" class="ac-hint"></small>
                        </div>

                        <div class="ac-field">
                            <label for="ac-rep-niveau">Périmètre d'analyse ${!isSiege ? '(verrouillé à votre région)' : ''}</label>
                            <select id="ac-rep-niveau" class="ac-input">
                                ${isSiege ? `<option value="NATIONAL" ${(!opts.niveau || opts.niveau === 'NATIONAL') ? 'selected' : ''}>National (Siège &amp; 10 Régions)</option>` : ''}
                                <option value="REGION" ${(opts.niveau === 'REGION' || (!isSiege && opts.niveau !== 'CENTRE')) ? 'selected' : ''}>Direction Régionale</option>
                                <option value="CENTRE" ${opts.niveau === 'CENTRE' ? 'selected' : ''}>Centre spécifique</option>
                            </select>
                        </div>

                        <div class="ac-field" id="ac-rep-region-wrap">
                            <label for="ac-rep-region">Région</label>
                            <select id="ac-rep-region" class="ac-input" ${!isSiege ? 'disabled' : ''}>
                                ${regionKeys.map((rk) => `<option value="${rk}" ${(opts.region || user.region) === rk ? 'selected' : ''}>${escapeHtml(IA.REGION_LABELS[rk] || rk)}</option>`).join('')}
                            </select>
                        </div>

                        <div class="ac-field" id="ac-rep-centre-wrap" style="display:none;">
                            <label for="ac-rep-centre">Centre</label>
                            <select id="ac-rep-centre" class="ac-input"></select>
                        </div>

                        <div class="ac-field" id="ac-rep-debut-wrap">
                            <label for="ac-rep-debut">📅 Date début (Agenda)</label>
                            <input type="date" id="ac-rep-debut" class="ac-input" value="${initDebut}">
                            <small id="ac-rep-n1-preview" class="ac-hint" style="color:#1B365D;font-weight:700;"></small>
                        </div>

                        <div class="ac-field" id="ac-rep-fin-wrap">
                            <label for="ac-rep-fin">📅 Date fin (Agenda)</label>
                            <input type="date" id="ac-rep-fin" class="ac-input" value="${initFin}">
                            <small class="ac-hint">Modifiable librement depuis l'agenda ; le comparatif N-1 est recalculé automatiquement.</small>
                        </div>

                        <div class="ac-field">
                            <label for="ac-rep-ppt-mode">Format PowerPoint (.pptx)</label>
                            <select id="ac-rep-ppt-mode" class="ac-input">
                                <option value="FLASH">Flash (6–7 slides synthétiques détaillées)</option>
                                <option value="STANDARD" selected>Standard (9–11 slides comité structurées)</option>
                                <option value="COMPLET">Complet (10–12 slides direction exhaustives)</option>
                            </select>
                        </div>
                    </div>

                    <!-- ESPACE MODÈLE TYPE DIRECTION (TÉLÉCHARGER VIERGE OU IMPORTER MODÈLE DIRECTION) -->
                    <div class="ac-edit-block" style="margin-top:10px;background:#EFF6FF;border-color:#93C5FD;">
                        <div style="font-size:0.84rem;font-weight:800;color:#1B365D;margin-bottom:6px;">
                            Modèles Types de la Direction (Word / PDF / PowerPoint)
                        </div>
                        <div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:8px;">
                            <span style="font-size:0.78rem;font-weight:700;color:#334155;">Télécharger la trame vierge du modèle choisi :</span>
                            <button type="button" class="ac-btn ac-btn-word" id="ac-dl-tpl-word" style="padding:5px 10px;font-size:0.76rem;">⬇ Modèle Word (.doc)</button>
                            <button type="button" class="ac-btn ac-btn-pdf" id="ac-dl-tpl-pdf" style="padding:5px 10px;font-size:0.76rem;">⬇ Modèle PDF</button>
                            <button type="button" class="ac-btn ac-btn-ppt" id="ac-dl-tpl-ppt" style="padding:5px 10px;font-size:0.76rem;">⬇ Modèle PowerPoint (.pptx)</button>
                        </div>
                        <div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;border-top:1px dashed #93C5FD;padding-top:8px;">
                            <label style="font-size:0.78rem;font-weight:700;color:#1B365D;">Importer un modèle officiel fourni par votre Direction (.docx, .doc, .html, .txt) :</label>
                            <input type="file" id="ac-upload-dir-tpl" accept=".docx,.doc,.html,.htm,.txt,.md,.json" style="font-size:0.78rem;">
                            <button type="button" class="ac-btn ac-btn-ghost" id="ac-clear-dir-tpl" style="padding:4px 9px;font-size:0.74rem;display:${activeDirectionTpl ? '' : 'none'};">Retirer le modèle importé</button>
                        </div>
                        <div id="ac-dir-tpl-status" class="ac-hint" style="margin-top:5px;font-weight:700;color:#1B365D;">
                            ${activeDirectionTpl ? `✓ Modèle Direction actif : ${escapeHtml(activeDirectionTpl.nom)} (${(activeDirectionTpl.sections || []).length} rubriques détectées)` : 'Aucun modèle Direction personnalisé importé (la trame Barid Al-Maghrib du modèle choisi sera utilisée).'}
                        </div>
                    </div>

                    <div class="ac-studio-actions">
                        <button type="button" class="ac-btn ac-btn-primary" id="ac-btn-compile">
                            Compiler les données &amp; Prévisualiser (Étape 2 → 3)
                        </button>
                    </div>
                </div>

                <!-- ÉTAPES 3 & 4 : PRÉVISUALISATION DÉTAILLÉE, ÉDITION LIBRE & VISA -->
                <div id="ac-studio-preview" style="display:none;">
                    <div class="ac-preview-toolbar">
                        <button type="button" class="ac-btn ac-btn-ghost" id="ac-btn-back-step1">← Modifier modèle / paramètres</button>
                        <span class="ac-badge-info" id="ac-preview-meta-pill"></span>
                    </div>

                    <div class="ac-preview-kpi-grid" id="ac-preview-kpis"></div>

                    <div class="ac-edit-block">
                        <div class="ac-field">
                            <label for="ac-edit-titre">Titre du document (modifiable librement)</label>
                            <input type="text" id="ac-edit-titre" class="ac-input">
                        </div>
                        <div class="ac-field">
                            <label for="ac-edit-intro">I. Introduction Générale détaillée (3 sous-paragraphes structurés — modifiable librement)</label>
                            <textarea id="ac-edit-intro" class="ac-textarea" rows="5"></textarea>
                        </div>
                        <div class="ac-field">
                            <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;margin-bottom:4px;">
                                <label for="ac-edit-synthese" style="margin:0;">II. Synthèse Exécutive rédigée par AC selon le modèle choisi (modifiable librement)</label>
                                <button type="button" class="ac-btn ac-btn-gold" id="ac-btn-enrich-report-ai" style="padding:4px 10px;font-size:0.74rem;" title="Utiliser l'IA Générative (Gemini / ChatGPT / Groq) pour élever la rédaction de la synthèse, des points de vigilance et des priorités">🧠 Enrichir par IA Générative</button>
                            </div>
                            <textarea id="ac-edit-synthese" class="ac-textarea" rows="4"></textarea>
                        </div>
                        <div class="ac-field">
                            <label>III–VIII. Paragraphes analytiques automatiques intégrés sous chaque tableau (Word · PDF · PPTX)</label>
                            <div id="ac-preview-table-analyses" style="background:#EFF6FF;border:1px solid #BFDBFE;border-left:4px solid #1D4ED8;border-radius:8px;padding:10px 12px;font-size:0.79rem;color:#0F172A;max-height:170px;overflow-y:auto;line-height:1.48;"></div>
                        </div>
                        <div class="ac-form-grid">
                            <div class="ac-field">
                                <label for="ac-edit-vigilance">Points de vigilance (1 point par ligne)</label>
                                <textarea id="ac-edit-vigilance" class="ac-textarea" rows="4"></textarea>
                            </div>
                            <div class="ac-field">
                                <label for="ac-edit-recos">Recommandations &amp; priorités (1 point par ligne)</label>
                                <textarea id="ac-edit-recos" class="ac-textarea" rows="4"></textarea>
                            </div>
                        </div>
                        <div class="ac-field">
                            <label for="ac-edit-conclusion">IX. Conclusion Générale détaillée &amp; Feuille de route J+7 · J+30 · J+90 (3 sous-paragraphes — modifiable librement)</label>
                            <textarea id="ac-edit-conclusion" class="ac-textarea" rows="5"></textarea>
                        </div>
                    </div>

                    <div class="ac-sections-check">
                        <strong>Sections &amp; tableaux commentés à inclure :</strong>
                        <label><input type="checkbox" id="ac-sec-kpi" checked> KPIs &amp; Comparatifs N vs N-1 (+ analyse)</label>
                        <label><input type="checkbox" id="ac-sec-matrice" checked> Matrice État × Risque (+ analyse)</label>
                        <label><input type="checkbox" id="ac-sec-domaines" checked> Causes racines Processus (+ analyse)</label>
                        <label><input type="checkbox" id="ac-sec-top" checked> Top entités exposées (+ analyse)</label>
                        <label><input type="checkbox" id="ac-sec-recos" checked> Vigilance &amp; Plan d'action</label>
                        <label><input type="checkbox" id="ac-sec-table" checked> Tableau détaillé des alertes (+ analyse)</label>
                    </div>

                    <div class="ac-visa-panel">
                        <div class="ac-visa-head">Étape 4 — Validation Humaine Obligatoire avant tout Export</div>
                        <label class="ac-visa-check">
                            <input type="checkbox" id="ac-visa-confirm">
                            <span>Je confirme avoir relu, vérifié et validé ce livrable en tant que <strong>${escapeHtml(user.username)}</strong> (${escapeHtml(user.fonction || user.role)} — ${escapeHtml(user.region)}). Mon visa figurera officiellement sur le document généré.</span>
                        </label>
                        <div class="ac-export-buttons">
                            <button type="button" class="ac-btn ac-btn-word" id="ac-export-word" disabled>Valider &amp; Générer Word (.doc)</button>
                            <button type="button" class="ac-btn ac-btn-pdf" id="ac-export-pdf" disabled>Valider &amp; Générer PDF (.pdf)</button>
                            <button type="button" class="ac-btn ac-btn-ppt" id="ac-export-ppt" disabled>Valider &amp; Générer PowerPoint (.pptx)</button>
                        </div>
                        <div id="ac-export-status" class="ac-export-status"></div>
                    </div>
                </div>
            </div>
        </div>`;

        document.body.appendChild(overlay);

        const elModele = overlay.querySelector('#ac-rep-modele');
        const elModeleHint = overlay.querySelector('#ac-rep-modele-hint');
        const elForme = overlay.querySelector('#ac-rep-forme');
        const elType = overlay.querySelector('#ac-rep-type');
        const elHint = overlay.querySelector('#ac-rep-type-hint');
        const elNiveau = overlay.querySelector('#ac-rep-niveau');
        const elRegionWrap = overlay.querySelector('#ac-rep-region-wrap');
        const elRegion = overlay.querySelector('#ac-rep-region');
        const elCentreWrap = overlay.querySelector('#ac-rep-centre-wrap');
        const elCentre = overlay.querySelector('#ac-rep-centre');
        const elDebutWrap = overlay.querySelector('#ac-rep-debut-wrap');
        const elFinWrap = overlay.querySelector('#ac-rep-fin-wrap');
        const elDebut = overlay.querySelector('#ac-rep-debut');
        const elFin = overlay.querySelector('#ac-rep-fin');
        const elN1Preview = overlay.querySelector('#ac-rep-n1-preview');
        const elPptMode = overlay.querySelector('#ac-rep-ppt-mode');
        const elDirStatus = overlay.querySelector('#ac-dir-tpl-status');
        const btnClearTpl = overlay.querySelector('#ac-clear-dir-tpl');
        const step1Div = overlay.querySelector('#ac-studio-step1');
        const previewDiv = overlay.querySelector('#ac-studio-preview');
        const visaCheck = overlay.querySelector('#ac-visa-confirm');
        const btnWord = overlay.querySelector('#ac-export-word');
        const btnPdf = overlay.querySelector('#ac-export-pdf');
        const btnPpt = overlay.querySelector('#ac-export-ppt');
        const exportStatus = overlay.querySelector('#ac-export-status');

        let compiledModel = null;

        function setStepActive(stepNum) {
            overlay.querySelectorAll('.ac-step').forEach((st) => {
                const n = Number(st.getAttribute('data-step'));
                st.classList.toggle('active', n === stepNum);
                st.classList.toggle('done', n < stepNum);
            });
        }

        function populateCentres() {
            const reg = elRegion.value;
            const list = (IA.CENTRES_PAR_REGION && IA.CENTRES_PAR_REGION[reg]) || [];
            elCentre.innerHTML = list.map((c) => `<option value="${escapeHtml(c)}" ${opts.centre === c ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('');
        }

        function updateN1Preview() {
            if (!elN1Preview || !elDebut || !elFin) return;
            if (!elDebut.value || !elFin.value) { elN1Preview.textContent = ''; return; }
            const per = calculerPeriodes(elType.value, { dateDebut: elDebut.value, dateFin: elFin.value });
            elN1Preview.textContent = `Comparatif auto : ${per.labelN1}`;
        }

        function syncVisibility(resetDatesFromType) {
            const mInfo = REPORT_MODELS[elModele.value];
            elModeleHint.textContent = mInfo ? mInfo.objectif : '';
            const fInfo = REPORT_FORMS[elForme.value];
            if (fInfo && elPptMode) elPptMode.value = fInfo.defaultPpt;

            const t = elType.value;
            const info = REPORT_TYPES[t];
            elHint.textContent = info ? `${info.comparaisonDesc} — ${info.usage}` : '';

            const niv = elNiveau.value;
            elRegionWrap.style.display = niv === 'NATIONAL' ? 'none' : '';
            elCentreWrap.style.display = niv === 'CENTRE' ? '' : 'none';
            if (niv === 'CENTRE') populateCentres();

            const isIndiv = t === 'DOSSIER_INDIVIDUEL';
            elDebutWrap.style.display = isIndiv ? 'none' : '';
            elFinWrap.style.display = isIndiv ? 'none' : '';
            if (resetDatesFromType && !isIndiv) {
                const def = getDefaultDateRangeForType(t);
                elDebut.value = def.dateDebut;
                elFin.value = def.dateFin;
            }
            updateN1Preview();
        }

        elModele.addEventListener('change', () => syncVisibility(false));
        elForme.addEventListener('change', () => syncVisibility(false));
        elType.addEventListener('change', () => syncVisibility(true));
        elNiveau.addEventListener('change', () => syncVisibility(false));
        elRegion.addEventListener('change', populateCentres);
        elDebut.addEventListener('change', updateN1Preview);
        elFin.addEventListener('change', updateN1Preview);
        syncVisibility(false);

        // Télécharger modèle vierge (Word / PDF / PPTX)
        overlay.querySelector('#ac-dl-tpl-word').addEventListener('click', () => telechargerModeleType('WORD', elModele.value, elForme.value));
        overlay.querySelector('#ac-dl-tpl-pdf').addEventListener('click', () => telechargerModeleType('PDF', elModele.value, elForme.value));
        overlay.querySelector('#ac-dl-tpl-ppt').addEventListener('click', async () => {
            elDirStatus.textContent = 'Génération du modèle type PowerPoint (.pptx)...';
            try {
                const r = await telechargerModeleType('PPTX', elModele.value, elForme.value);
                elDirStatus.textContent = r.success ? `✓ Modèle type PowerPoint téléchargé : ${r.filename}` : 'Erreur génération modèle PPTX.';
            } catch (err) {
                elDirStatus.textContent = `Erreur : ${err.message}`;
            }
        });

        // Importer modèle officiel de la Direction
        overlay.querySelector('#ac-upload-dir-tpl').addEventListener('change', async (e) => {
            const file = e.target.files && e.target.files[0];
            if (!file) return;
            elDirStatus.textContent = `Lecture du modèle Direction « ${file.name} » en cours...`;
            try {
                activeDirectionTpl = await importerModeleDirection(file);
                elDirStatus.textContent = `✓ Modèle Direction importé & activé : ${activeDirectionTpl.nom} (${(activeDirectionTpl.sections || []).length} rubriques détectées)`;
                btnClearTpl.style.display = '';
            } catch (err) {
                elDirStatus.textContent = `⚠ Impossible de lire le modèle : ${err.message}`;
            }
        });

        btnClearTpl.addEventListener('click', () => {
            activeDirectionTpl = null;
            saveDirectionTemplate(null);
            btnClearTpl.style.display = 'none';
            overlay.querySelector('#ac-upload-dir-tpl').value = '';
            elDirStatus.textContent = 'Modèle personnalisé retiré (trame Barid Al-Maghrib par défaut active).';
        });

        function applyEditsToModel() {
            if (!compiledModel) return;
            compiledModel.titre = overlay.querySelector('#ac-edit-titre').value.trim() || compiledModel.titre;
            compiledModel.customIntroText = overlay.querySelector('#ac-edit-intro').value.trim();
            compiledModel.synthese.syntheseExecutive = overlay.querySelector('#ac-edit-synthese').value.trim();
            compiledModel.synthese.pointsVigilance = overlay.querySelector('#ac-edit-vigilance').value.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
            compiledModel.synthese.prioritesManageriales = overlay.querySelector('#ac-edit-recos').value.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
            compiledModel.customConclusionText = overlay.querySelector('#ac-edit-conclusion').value.trim();
            compiledModel.sections = {
                kpiComparatif: overlay.querySelector('#ac-sec-kpi').checked,
                matrice: overlay.querySelector('#ac-sec-matrice').checked,
                domaines: overlay.querySelector('#ac-sec-domaines').checked,
                topZones: overlay.querySelector('#ac-sec-top').checked,
                recommandations: overlay.querySelector('#ac-sec-recos').checked,
                tableauAlertes: overlay.querySelector('#ac-sec-table').checked
            };
        }

        overlay.querySelector('#ac-btn-compile').addEventListener('click', () => {
            compiledModel = compilerLivrable({
                type: elType.value,
                modeleRapport: elModele.value,
                formeRapport: elForme.value,
                directionTemplate: activeDirectionTpl,
                niveau: elNiveau.value,
                region: elRegion.value,
                centre: elCentre.value,
                dateDebut: elDebut.value,
                dateFin: elFin.value,
                modePpt: elPptMode.value,
                fiche: opts.fiche || null,
                alertes: allAlerts,
                user
            });

            const k = compiledModel.synthese.kpi, c = compiledModel.synthese.comparatif;
            const st = compiledModel.structureDetaillee || construireStructureDetailleeRapport(compiledModel);
            const tc = st.tableCommentaries || {};

            overlay.querySelector('#ac-preview-meta-pill').textContent = `${compiledModel.modelInfo.shortLabel} (${compiledModel.formInfo.shortLabel}) · ${compiledModel.perimetreLabel}`;
            overlay.querySelector('#ac-preview-kpis').innerHTML = `
                <div class="ac-kpi-card"><div class="ac-kpi-lbl">Total alertes</div><div class="ac-kpi-val">${k.total}</div><div class="ac-kpi-delta">${c ? escapeHtml(c.volume.formatted) : 'Fiche ciblée'}</div></div>
                <div class="ac-kpi-card ac-kpi-red"><div class="ac-kpi-lbl">Critiques (ouvertes)</div><div class="ac-kpi-val">${k.parRisque.CRITIQUE} (${k.critiquesOuvertes})</div><div class="ac-kpi-delta">${c ? escapeHtml(c.critiques.formatted) : '—'}</div></div>
                <div class="ac-kpi-card ac-kpi-green"><div class="ac-kpi-lbl">Taux de clôture</div><div class="ac-kpi-val">${k.tauxCloture} %</div><div class="ac-kpi-delta">${c ? escapeHtml(c.tauxCloture.formatted) : '—'}</div></div>
                <div class="ac-kpi-card ac-kpi-amber"><div class="ac-kpi-lbl">Sans avis chef</div><div class="ac-kpi-val">${k.sansAvis}</div><div class="ac-kpi-delta">Parc : ${k.couvertureParc} %</div></div>`;

            overlay.querySelector('#ac-edit-titre').value = compiledModel.titre;
            overlay.querySelector('#ac-edit-intro').value = st.introTexteEditable || '';
            overlay.querySelector('#ac-edit-synthese').value = compiledModel.synthese.syntheseExecutive;
            overlay.querySelector('#ac-edit-vigilance').value = (compiledModel.synthese.pointsVigilance || []).join('\n');
            overlay.querySelector('#ac-edit-recos').value = (compiledModel.synthese.prioritesManageriales || []).join('\n');
            overlay.querySelector('#ac-edit-conclusion').value = st.conclusionTexteEditable || '';

            const analysesItems = compiledModel.type === 'DOSSIER_INDIVIDUEL'
                ? [
                    ['Tableau Fiche d\'alerte', tc.ficheDetail],
                    ['Tableau Historique multi-années', tc.tableauAlertes]
                ]
                : [
                    ['Tableau KPIs & Comparaison N vs N-1', tc.kpiComparatif],
                    ['Tableau Matrice État × Risque', tc.matrice],
                    ['Tableau Processus / Causes racines', tc.domaines],
                    ['Tableau Top Entités Exposées', tc.topZones],
                    ['Tableau Registre détaillé des alertes', tc.tableauAlertes]
                ];
            overlay.querySelector('#ac-preview-table-analyses').innerHTML = analysesItems
                .filter((x) => x[1])
                .map((x) => `<div style="margin-bottom:8px;"><strong style="color:#082567;">📌 ${escapeHtml(x[0])} :</strong> ${escapeHtml(x[1])}</div>`)
                .join('');

            // Appliquer les cases cochées recommandées par le modèle choisi
            overlay.querySelector('#ac-sec-kpi').checked = Boolean(compiledModel.sections.kpiComparatif);
            overlay.querySelector('#ac-sec-matrice').checked = Boolean(compiledModel.sections.matrice);
            overlay.querySelector('#ac-sec-domaines').checked = Boolean(compiledModel.sections.domaines);
            overlay.querySelector('#ac-sec-top').checked = Boolean(compiledModel.sections.topZones);
            overlay.querySelector('#ac-sec-recos').checked = Boolean(compiledModel.sections.recommandations);
            overlay.querySelector('#ac-sec-table').checked = Boolean(compiledModel.sections.tableauAlertes);

            visaCheck.checked = false;
            btnWord.disabled = true; btnPdf.disabled = true; btnPpt.disabled = true;
            exportStatus.textContent = '';
            step1Div.style.display = 'none';
            previewDiv.style.display = '';
            setStepActive(3);
        });

        overlay.querySelector('#ac-btn-back-step1').addEventListener('click', () => {
            previewDiv.style.display = 'none';
            step1Div.style.display = '';
            setStepActive(1);
        });

        const btnEnrichAI = overlay.querySelector('#ac-btn-enrich-report-ai');
        if (btnEnrichAI) {
            btnEnrichAI.addEventListener('click', async () => {
                if (!compiledModel || typeof IA.genererSyntheseMultiNiveauxAsync !== 'function') return;
                if (!IA.isCloudModeReady()) {
                    exportStatus.textContent = 'ℹ️ IA Générative Cloud non activée : synthèse et analyses détaillées rédigées par le Moteur Expert Barid intégré. Activez Gemini dans Feuille 4 (Onglet 5) pour enrichir par IA Cloud.';
                    return;
                }
                const origTxt = btnEnrichAI.textContent;
                btnEnrichAI.disabled = true;
                btnEnrichAI.textContent = '⏳ Gemini enrichit le rapport...';
                exportStatus.textContent = 'Enrichissement du rapport par IA Générative en cours...';
                try {
                    const enhanced = await IA.genererSyntheseMultiNiveauxAsync(compiledModel.alertesN || [], {
                        niveau: (compiledModel.synthese && compiledModel.synthese.niveau) || 'NATIONAL',
                        perimetreLabel: compiledModel.perimetreLabel,
                        periodeLabel: compiledModel.periodeLabel,
                        alertesPrecedentes: compiledModel.alertesN1 || [],
                        periodePrecedenteLabel: compiledModel.periodePrecedenteLabel || ''
                    });
                    compiledModel.synthese = enhanced;
                    compiledModel.structureDetaillee = construireStructureDetailleeRapport(compiledModel);
                    overlay.querySelector('#ac-edit-intro').value = compiledModel.structureDetaillee.introTexteEditable || '';
                    overlay.querySelector('#ac-edit-synthese').value = enhanced.syntheseExecutive || '';
                    overlay.querySelector('#ac-edit-vigilance').value = (enhanced.pointsVigilance || []).join('\n');
                    overlay.querySelector('#ac-edit-recos').value = (enhanced.prioritesManageriales || []).join('\n');
                    overlay.querySelector('#ac-edit-conclusion').value = compiledModel.structureDetaillee.conclusionTexteEditable || '';
                    exportStatus.textContent = enhanced.isOfflineMode
                        ? 'Bascule automatique vers le Moteur Expert Barid (service Cloud temporairement indisponible).'
                        : `✓ Rapport détaillé enrichi avec succès par ${enhanced.moteurLabel || 'IA Générative'}. Relisez puis cochez votre visa avant export.`;
                } finally {
                    btnEnrichAI.disabled = false;
                    btnEnrichAI.textContent = origTxt;
                }
            });
        }

        visaCheck.addEventListener('change', () => {
            const ok = visaCheck.checked;
            btnWord.disabled = !ok; btnPdf.disabled = !ok; btnPpt.disabled = !ok;
            setStepActive(ok ? 4 : 3);
        });

        btnWord.addEventListener('click', () => {
            applyEditsToModel();
            const res = exporterWord(compiledModel);
            exportStatus.textContent = res.success ? `✓ Document Word détaillé validé et téléchargé : ${res.filename}` : (res.message || 'Erreur export Word');
        });

        btnPdf.addEventListener('click', () => {
            applyEditsToModel();
            const res = exporterPDF(compiledModel);
            exportStatus.textContent = res.success ? `✓ Document PDF détaillé validé et téléchargé : ${res.filename || 'Rapport.pdf'}` : (res.message || 'Erreur export PDF');
        });

        btnPpt.addEventListener('click', async () => {
            applyEditsToModel();
            btnPpt.disabled = true;
            exportStatus.textContent = 'Génération de la présentation PowerPoint modifiable (.pptx) en cours...';
            try {
                const res = await exporterPowerPoint(compiledModel);
                exportStatus.textContent = `✓ Présentation PowerPoint modifiable validée et téléchargée : ${res.filename}`;
            } catch (err) {
                exportStatus.textContent = `Erreur PowerPoint : ${err && err.message ? err.message : 'Échec de génération.'}`;
            } finally {
                btnPpt.disabled = !visaCheck.checked;
            }
        });

        const closeModal = () => overlay.remove();
        overlay.querySelector('#ac-studio-close').addEventListener('click', closeModal);
        overlay.addEventListener('click', (e) => { if (e.target === overlay) closeModal(); });

        if (opts.autoCompile && opts.fiche) {
            overlay.querySelector('#ac-btn-compile').click();
        }
    }

    // =========================================================================
    // 10. MOTEUR PDF 1.4 NATIF HORS-LIGNE (0 CDN, 0 POP-UP) & EXPORT SYNTHÈSE
    // =========================================================================

    const WINANSI_SPECIAL_MAP = {
        0x20AC: 0x80, // €
        0x201A: 0x82,
        0x0192: 0x83,
        0x201E: 0x84,
        0x2026: 0x85, // …
        0x2020: 0x86,
        0x2021: 0x87,
        0x02C6: 0x88,
        0x2030: 0x89,
        0x0160: 0x8A,
        0x2039: 0x8B,
        0x0152: 0x8C, // Œ
        0x017D: 0x8E,
        0x2018: 0x91, // ‘
        0x2019: 0x92, // ’
        0x201C: 0x93, // “
        0x201D: 0x94, // ”
        0x2022: 0x95, // •
        0x2013: 0x96, // –
        0x2014: 0x97, // —
        0x02DC: 0x98,
        0x2122: 0x99,
        0x0161: 0x9A,
        0x203A: 0x9B,
        0x0153: 0x9C, // œ
        0x017E: 0x9E,
        0x0178: 0x9F  // Ÿ
    };

    function pdfSafeText(str) {
        return String(str == null ? '' : str)
            .replace(/[\u00A0\u202F]/g, ' ')
            .replace(/[\u{1F000}-\u{1FFFF}\u2600-\u27BF\uFE0F]/gu, '')
            .replace(/\r\n/g, '\n')
            .replace(/\r/g, '\n')
            .replace(/[ \t]{2,}/g, ' ')
            .trim();
    }

    function encodePdfWinAnsi(str) {
        let out = '';
        for (let i = 0; i < str.length; i++) {
            const code = str.charCodeAt(i);
            let b = -1;
            if (code >= 0x20 && code <= 0x7E) {
                b = code;
            } else if (code >= 0xA0 && code <= 0xFF) {
                b = code;
            } else if (WINANSI_SPECIAL_MAP[code] !== undefined) {
                b = WINANSI_SPECIAL_MAP[code];
            } else if (code === 0x09) {
                b = 0x20;
            }
            if (b < 0) continue;
            if (b === 0x28) out += '\\(';
            else if (b === 0x29) out += '\\)';
            else if (b === 0x5C) out += '\\\\';
            else if (b >= 0x20 && b <= 0x7E) out += String.fromCharCode(b);
            else out += '\\' + b.toString(8).padStart(3, '0');
        }
        return out;
    }

    function estimatePdfTextWidthPt(text, fontSize, isBold) {
        const s = String(text || '');
        const boldFactor = isBold ? 1.06 : 1.0;
        let units = 0;
        for (let i = 0; i < s.length; i++) {
            const ch = s[i];
            if (ch === ' ') units += 0.28;
            else if ("ilIjtfr1.,:;!'|()[]".indexOf(ch) >= 0) units += 0.30;
            else if ('mwMW@%€Œœ'.indexOf(ch) >= 0) units += 0.84;
            else if (ch >= 'A' && ch <= 'Z') units += 0.68;
            else if ('ÉÈÊËÀÂÄÇÙÛÜÎÏÔÖ'.indexOf(ch) >= 0) units += 0.68;
            else if (ch >= '0' && ch <= '9') units += 0.56;
            else units += 0.53;
        }
        return units * fontSize * boldFactor;
    }

    function createNativePdfWriter() {
        const MM = 2.83464567;
        const PAGE_W_MM = 210;
        const PAGE_H_MM = 297;
        const PAGE_W_PT = 595.28;
        const PAGE_H_PT = 841.89;
        const pages = [[]];
        let currentPageIdx = 0;

        const f2 = (n) => Number(n).toFixed(2);
        const rgb = (arr) => `${(arr[0] / 255).toFixed(3)} ${(arr[1] / 255).toFixed(3)} ${(arr[2] / 255).toFixed(3)}`;

        function pushOp(op) {
            pages[currentPageIdx].push(op);
        }

        function addPage() {
            pages.push([]);
            currentPageIdx = pages.length - 1;
            return currentPageIdx;
        }

        function setPage(idx) {
            if (idx >= 0 && idx < pages.length) currentPageIdx = idx;
        }

        function rect(xMm, yMm, wMm, hMm, opts) {
            const o = opts || {};
            const rx = f2(xMm * MM);
            const ry = f2(PAGE_H_PT - (yMm + hMm) * MM);
            const rw = f2(wMm * MM);
            const rh = f2(hMm * MM);
            let cmd = 'q ';
            if (o.fill) cmd += `${rgb(o.fill)} rg `;
            if (o.stroke) cmd += `${rgb(o.stroke)} RG `;
            if (o.lineWidth) cmd += `${f2(o.lineWidth)} w `;
            const op = o.fill && o.stroke ? 'B' : (o.stroke ? 'S' : 'f');
            cmd += `${rx} ${ry} ${rw} ${rh} re ${op} Q`;
            pushOp(cmd);
        }

        function line(x1Mm, y1Mm, x2Mm, y2Mm, colorRgb, widthPt) {
            const x1 = f2(x1Mm * MM);
            const y1 = f2(PAGE_H_PT - y1Mm * MM);
            const x2 = f2(x2Mm * MM);
            const y2 = f2(PAGE_H_PT - y2Mm * MM);
            pushOp(`q ${rgb(colorRgb || [203, 213, 225])} RG ${f2(widthPt || 0.6)} w ${x1} ${y1} m ${x2} ${y2} l S Q`);
        }

        function wrapText(text, maxWidthMm, fontSize, isBold) {
            const maxPt = maxWidthMm * MM;
            const paragraphs = pdfSafeText(text).split('\n');
            const out = [];
            paragraphs.forEach((para) => {
                const trimmed = para.trim();
                if (!trimmed) { out.push(''); return; }
                const words = trimmed.split(/\s+/);
                let lineStr = '';
                words.forEach((word) => {
                    const candidate = lineStr ? `${lineStr} ${word}` : word;
                    if (estimatePdfTextWidthPt(candidate, fontSize, isBold) <= maxPt) {
                        lineStr = candidate;
                    } else {
                        if (lineStr) out.push(lineStr);
                        // Couper les mots exceptionnellement longs
                        if (estimatePdfTextWidthPt(word, fontSize, isBold) > maxPt) {
                            let chunk = '';
                            for (let c = 0; c < word.length; c++) {
                                if (estimatePdfTextWidthPt(chunk + word[c], fontSize, isBold) > maxPt && chunk) {
                                    out.push(chunk);
                                    chunk = word[c];
                                } else {
                                    chunk += word[c];
                                }
                            }
                            lineStr = chunk;
                        } else {
                            lineStr = word;
                        }
                    }
                });
                if (lineStr) out.push(lineStr);
            });
            return out.length ? out : [''];
        }

        function drawText(textOrLines, xMm, yMm, opts) {
            const o = opts || {};
            const size = o.size || 10;
            const bold = !!o.bold;
            const color = o.color || [15, 23, 42];
            const align = o.align || 'left';
            const lineHeightMm = o.lineHeightMm || (size * 0.44);
            const fontKey = bold ? '/F2' : '/F1';
            const lines = Array.isArray(textOrLines) ? textOrLines : [String(textOrLines || '')];

            lines.forEach((ln, idx) => {
                const clean = pdfSafeText(ln);
                if (!clean) return;
                const encoded = encodePdfWinAnsi(clean);
                if (!encoded) return;
                const wPt = estimatePdfTextWidthPt(clean, size, bold);
                let tx = xMm * MM;
                if (align === 'center') tx -= wPt / 2;
                else if (align === 'right') tx -= wPt;
                const ty = PAGE_H_PT - (yMm + idx * lineHeightMm) * MM;
                pushOp(`BT ${fontKey} ${f2(size)} Tf ${rgb(color)} rg ${f2(tx)} ${f2(ty)} Td (${encoded}) Tj ET`);
            });
        }

        function buildPdfString() {
            const objs = [];
            const pageIds = [];
            // Obj 1: Catalog, Obj 2: Pages, Obj 3: Helvetica, Obj 4: Helvetica-Bold
            for (let i = 0; i < pages.length; i++) {
                pageIds.push(5 + i * 2);
            }
            objs.push('1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n');
            objs.push(`2 0 obj\n<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pages.length} >>\nendobj\n`);
            objs.push('3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj\n');
            objs.push('4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>\nendobj\n');

            pages.forEach((ops, i) => {
                const pageObjId = 5 + i * 2;
                const contentObjId = 6 + i * 2;
                const stream = ops.join('\n');
                objs.push(`${pageObjId} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_W_PT} ${PAGE_H_PT}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentObjId} 0 R >>\nendobj\n`);
                objs.push(`${contentObjId} 0 obj\n<< /Length ${stream.length} >>\nstream\n${stream}\nendstream\nendobj\n`);
            });

            let pdf = '%PDF-1.4\n%GA-V2-AC\n';
            const offsets = [0];
            objs.forEach((objStr) => {
                offsets.push(pdf.length);
                pdf += objStr;
            });

            const xrefPos = pdf.length;
            pdf += `xref\n0 ${objs.length + 1}\n`;
            pdf += '0000000000 65535 f \n';
            for (let i = 1; i < offsets.length; i++) {
                pdf += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
            }
            pdf += `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
            return pdf;
        }

        function addFooters(leftLabel) {
            const total = pages.length;
            for (let i = 0; i < total; i++) {
                setPage(i);
                line(14, PAGE_H_MM - 13, PAGE_W_MM - 14, PAGE_H_MM - 13, [203, 213, 225], 0.5);
                drawText(leftLabel || 'Barid Al-Maghrib — Gestion Des Alertes V2 — Agent Contrôleur IA (AC)', 14, PAGE_H_MM - 8.5, {
                    size: 7.8, color: [100, 116, 139]
                });
                drawText(`Page ${i + 1} / ${total}`, PAGE_W_MM - 14, PAGE_H_MM - 8.5, {
                    size: 7.8, bold: true, color: [71, 85, 105], align: 'right'
                });
            }
        }

        return {
            PAGE_W_MM, PAGE_H_MM,
            addPage, setPage, rect, line, wrapText, drawText, addFooters, buildPdfString,
            getPageCount: () => pages.length
        };
    }

    function downloadPdfString(pdfStr, filename) {
        const bytes = new Uint8Array(pdfStr.length);
        for (let i = 0; i < pdfStr.length; i++) bytes[i] = pdfStr.charCodeAt(i) & 0xFF;
        const blob = new Blob([bytes], { type: 'application/pdf' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        setTimeout(() => { try { document.body.removeChild(a); } catch (e) {} URL.revokeObjectURL(url); }, 1000);
        return { success: true, format: 'PDF', filename, directDownload: true, byteLength: bytes.length };
    }

    function genererSynthesePdfDirect(synthese, opts) {
        const pdf = createNativePdfWriter();
        const marginX = 14;
        const contentW = 210 - marginX * 2; // 182 mm
        const bottomLimit = 278;
        const user = (opts && opts.user) || getCurrentUserSafe() || { username: 'utilisateur', fonction: 'Contrôleur Permanent', region: 'SIEGE' };
        const recurrences = Array.isArray(opts && opts.recurrences) ? opts.recurrences : [];
        const titreDoc = (opts && opts.titre) || `Synthèse Décisionnelle — ${synthese.perimetreLabel || 'Barid Al-Maghrib'}`;
        const k = synthese.kpi;
        const c = synthese.comparatif;
        const nowStr = new Date().toLocaleString('fr-FR');
        const dateFile = new Date().toISOString().slice(0, 10);

        let y = 12;
        function ensureSpace(mm) {
            if (y + mm > bottomLimit) {
                pdf.addPage();
                y = 16;
            }
        }
        function sectionTitle(title, isAlert) {
            ensureSpace(14);
            pdf.drawText(title, marginX, y, {
                size: 11, bold: true, color: isAlert ? [153, 27, 27] : [27, 54, 93]
            });
            y += 2.2;
            pdf.line(marginX, y, 210 - marginX, y, isAlert ? [220, 38, 38] : [217, 166, 30], 1.2);
            y += 5.5;
        }

        // 1. Bannière officielle Barid Al-Maghrib
        const titleLines = pdf.wrapText(titreDoc, contentW - 10, 13.5, true);
        const subLines = pdf.wrapText(`Périmètre : ${synthese.perimetreLabel || ''}  |  Période : ${synthese.periodeLabel || ''}`, contentW - 10, 8.8, false);
        const bannerH = 11 + titleLines.length * 5.6 + subLines.length * 4.2 + 4;
        pdf.rect(marginX, y, contentW, bannerH, { fill: [27, 54, 93] });
        pdf.rect(marginX, y + bannerH, contentW, 1.5, { fill: [217, 166, 30] });
        pdf.drawText('BARID AL-MAGHRIB · DIRECTION CONTRÔLE GÉNÉRALE · DIVISION CONTRÔLE PERMANENT', marginX + 5, y + 6.5, {
            size: 7.8, bold: true, color: [253, 230, 138]
        });
        pdf.drawText(titleLines, marginX + 5, y + 13, { size: 13.5, bold: true, color: [255, 255, 255], lineHeightMm: 5.6 });
        pdf.drawText(subLines, marginX + 5, y + 13 + titleLines.length * 5.6 + 1, { size: 8.8, color: [226, 232, 240], lineHeightMm: 4.2 });
        y += bannerH + 5;

        // 2. Barre métadonnées
        const metaStr = `Généré le : ${nowStr}   |   Contrôleur : ${user.username || ''} (${user.fonction || user.role || ''} — ${user.region || ''})   |   Moteur : ${synthese.moteurLabel || 'Agent Contrôleur IA (AC)'}`;
        const metaLines = pdf.wrapText(metaStr, contentW - 6, 8.2, false);
        const metaH = metaLines.length * 4.0 + 4.5;
        pdf.rect(marginX, y, contentW, metaH, { fill: [248, 250, 252], stroke: [203, 213, 225], lineWidth: 0.6 });
        pdf.drawText(metaLines, marginX + 3, y + 5, { size: 8.2, color: [51, 65, 85], lineHeightMm: 4.0 });
        y += metaH + 5;

        // 3. 4 Cartes KPI
        const kpiCards = [
            { lbl: 'ALERTES PÉRIMÈTRE', val: String(k.total), sub: c ? c.volume.formatted : `${k.centresUniques} centre(s)`, rgb: [27, 54, 93] },
            { lbl: 'CRITIQUES (OUVERTES)', val: `${k.parRisque.CRITIQUE} (${k.critiquesOuvertes})`, sub: c ? c.critiques.formatted : `${k.parRisque.ELEVE} élevée(s)`, rgb: [185, 28, 28] },
            { lbl: 'TAUX DE CLÔTURE', val: `${k.tauxCloture} %`, sub: c ? c.tauxCloture.formatted : `${k.parEtat.CLOTUREE} clôturée(s)`, rgb: [4, 120, 87] },
            { lbl: 'OUVERTES SANS AVIS', val: String(k.sansAvis), sub: `Couverture : ${k.couvertureParc} %`, rgb: [180, 83, 9] }
        ];
        const cardW = (contentW - 6) / 4;
        const cardH = 20;
        kpiCards.forEach((item, idx) => {
            const cx = marginX + idx * (cardW + 2);
            pdf.rect(cx, y, cardW, cardH, { fill: [248, 250, 252], stroke: [203, 213, 225], lineWidth: 0.5 });
            pdf.rect(cx, y, cardW, 1.3, { fill: item.rgb });
            pdf.drawText(item.lbl, cx + cardW / 2, y + 5.6, { size: 7.0, bold: true, color: [71, 85, 105], align: 'center' });
            pdf.drawText(item.val, cx + cardW / 2, y + 12.2, { size: 12.5, bold: true, color: item.rgb, align: 'center' });
            pdf.drawText(pdfSafeText(item.sub).slice(0, 26), cx + cardW / 2, y + 17.5, { size: 7.2, color: [51, 65, 85], align: 'center' });
        });
        y += cardH + 7;

        // 4. Synthèse Exécutive
        sectionTitle('1. Note de Synthèse Exécutive', false);
        const execParas = pdfSafeText(synthese.syntheseExecutive || '').split(/\n+/).filter(Boolean);
        execParas.forEach((para) => {
            const lines = pdf.wrapText(para, contentW - 8, 9.6, false);
            const boxH = lines.length * 4.6 + 4.5;
            ensureSpace(boxH + 2);
            pdf.rect(marginX, y - 3.2, contentW, boxH, { fill: [248, 250, 252] });
            pdf.rect(marginX, y - 3.2, 1.5, boxH, { fill: [27, 54, 93] });
            pdf.drawText(lines, marginX + 4.5, y + 1.2, { size: 9.6, color: [15, 23, 42], lineHeightMm: 4.6 });
            y += boxH + 2.5;
        });
        y += 2;

        // 5. Points de Vigilance
        sectionTitle('2. Points de Vigilance', false);
        (synthese.pointsVigilance || []).forEach((pt) => {
            const lines = pdf.wrapText(`• ${pt}`, contentW - 4, 9.4, false);
            ensureSpace(lines.length * 4.5 + 2);
            pdf.drawText(lines, marginX + 2, y, { size: 9.4, color: [15, 23, 42], lineHeightMm: 4.5 });
            y += lines.length * 4.5 + 1.8;
        });
        y += 2;

        // 6. Priorités Managériales
        sectionTitle("3. Priorités Managériales & Plan d'Action Recommandé", false);
        (synthese.prioritesManageriales || []).forEach((pt) => {
            const lines = pdf.wrapText(`• ${pt}`, contentW - 4, 9.4, false);
            ensureSpace(lines.length * 4.5 + 2);
            pdf.drawText(lines, marginX + 2, y, { size: 9.4, color: [15, 23, 42], lineHeightMm: 4.5 });
            y += lines.length * 4.5 + 1.8;
        });
        y += 2;

        // 7. Processus les plus exposés
        if (k.topDomaines && k.topDomaines.length) {
            sectionTitle('4. Processus les plus exposés', false);
            ensureSpace(14);
            pdf.rect(marginX, y - 3.5, contentW, 7, { fill: [27, 54, 93] });
            pdf.drawText('Processus / Domaine métier', marginX + 3, y + 1.2, { size: 8.8, bold: true, color: [255, 255, 255] });
            pdf.drawText('Alertes', marginX + contentW - 42, y + 1.2, { size: 8.8, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Part (%)', marginX + contentW - 14, y + 1.2, { size: 8.8, bold: true, color: [255, 255, 255], align: 'center' });
            y += 4.5;

            k.topDomaines.slice(0, 6).forEach((d, idx) => {
                ensureSpace(7);
                pdf.rect(marginX, y - 1, contentW, 6.5, {
                    fill: idx % 2 === 1 ? [248, 250, 252] : [255, 255, 255],
                    stroke: [203, 213, 225],
                    lineWidth: 0.4
                });
                pdf.drawText(pdfSafeText(d.domaine).slice(0, 62), marginX + 3, y + 3.2, { size: 8.8, color: [15, 23, 42] });
                pdf.drawText(String(d.total), marginX + contentW - 42, y + 3.2, { size: 8.8, bold: true, color: [27, 54, 93], align: 'center' });
                pdf.drawText(`${d.part} %`, marginX + contentW - 14, y + 3.2, { size: 8.8, color: [51, 65, 85], align: 'center' });
                y += 6.5;
            });
            y += 4;
        }

        // 8. Récurrences multi-années
        if (recurrences.length) {
            sectionTitle("5. Récurrences Multi-Années Détectées (Mission d'inspection conseillée)", true);
            recurrences.forEach((r) => {
                const txt = `• ${r.centre} (${r.region || ''}) : ${r.total} alerte(s) cumulées sur l'historique BDD dont ${r.critiques} critique(s).`;
                const lines = pdf.wrapText(txt, contentW - 6, 9.2, false);
                const boxH = lines.length * 4.5 + 2.5;
                ensureSpace(boxH + 2);
                pdf.rect(marginX, y - 3.2, contentW, boxH, { fill: [254, 242, 242], stroke: [252, 165, 165], lineWidth: 0.4 });
                pdf.drawText(lines, marginX + 3, y + 0.8, { size: 9.2, color: [127, 29, 29], lineHeightMm: 4.5 });
                y += boxH + 1.5;
            });
            y += 3;
        }

        // 9. Bloc Visa Contrôle Permanent
        ensureSpace(20);
        pdf.rect(marginX, y, contentW, 15, { fill: [255, 251, 235], stroke: [27, 54, 93], lineWidth: 0.8 });
        pdf.drawText(`Visa Contrôle Permanent : ${user.username || ''} (${user.region || ''})`, marginX + 4, y + 6, {
            size: 9, bold: true, color: [27, 54, 93]
        });
        pdf.drawText('Date & Signature : _____________________________', 210 - marginX - 4, y + 11.5, {
            size: 8.8, color: [51, 65, 85], align: 'right'
        });

        pdf.addFooters('Barid Al-Maghrib — Gestion Des Alertes V2 — Agent Contrôleur IA (AC)');
        const safeSlug = sanitizeFilename(synthese.perimetreLabel || synthese.niveau || 'Synthese');
        const filename = `GA_V2_Synthese_${safeSlug}_${dateFile}.pdf`;
        return downloadPdfString(pdf.buildPdfString(), filename);
    }

    function genererRapportPdfDirect(model) {
        if (!model.structureDetaillee) {
            model.structureDetaillee = construireStructureDetailleeRapport(model);
        }
        const st = model.structureDetaillee;
        const tc = st.tableCommentaries || {};
        const introParas = parseStructuredParagraphs(
            model.customIntroText,
            st.introduction && st.introduction.sousParagraphes,
            '1'
        );
        const conclParas = parseStructuredParagraphs(
            model.customConclusionText,
            st.conclusion && st.conclusion.sousParagraphes,
            'C'
        );

        const s = model.synthese;
        const k = s.kpi;
        const c = s.comparatif;
        const sec = model.sections || {};
        const v = model.validateur || {};
        const pdf = createNativePdfWriter();
        const marginX = 14;
        const contentW = 210 - marginX * 2;
        const bottomLimit = 278;
        let y = 12;
        let chapNum = 0;

        function nextChap() {
            chapNum += 1;
            return { n: chapNum, r: toRoman(chapNum) };
        }
        function ensureSpace(mm) {
            if (y + mm > bottomLimit) { pdf.addPage(); y = 16; }
        }
        function sectionTitle(title) {
            ensureSpace(15);
            pdf.rect(marginX, y - 4.2, contentW, 7.2, { fill: [248, 250, 252] });
            pdf.rect(marginX, y - 4.2, 1.6, 7.2, { fill: [8, 37, 103] });
            pdf.drawText(title, marginX + 3.8, y + 0.8, { size: 10.6, bold: true, color: [8, 37, 103] });
            y += 3.2;
            pdf.line(marginX, y, 210 - marginX, y, [217, 166, 30], 1.0);
            y += 5.2;
        }
        function subHeading(subLabel, colorRgb) {
            ensureSpace(10);
            pdf.rect(marginX, y - 3.2, 1.2, 4.8, { fill: [217, 166, 30] });
            pdf.drawText(subLabel, marginX + 3.0, y + 0.4, { size: 9.4, bold: true, color: colorRgb || [13, 59, 142] });
            y += 4.6;
        }
        function drawParagraphBox(text, bgRgb, barRgb) {
            pdfSafeText(text || '').split(/\n+/).filter(Boolean).forEach((para) => {
                const lines = pdf.wrapText(para, contentW - 8, 9.0, false);
                const boxH = lines.length * 4.2 + 3.6;
                ensureSpace(boxH + 2);
                pdf.rect(marginX, y - 2.8, contentW, boxH, { fill: bgRgb || [248, 250, 252], stroke: [226, 232, 240], lineWidth: 0.35 });
                pdf.rect(marginX, y - 2.8, 1.4, boxH, { fill: barRgb || [8, 37, 103] });
                pdf.drawText(lines, marginX + 4.2, y + 1.0, { size: 9.0, color: [15, 23, 42], lineHeightMm: 4.2 });
                y += boxH + 2.0;
            });
        }
        function drawTableAnalysis(subNum, heading, commentary) {
            if (!commentary) return;
            subHeading(`${subNum} ${heading}`);
            drawParagraphBox(`Analyse et lecture détaillée du tableau : ${commentary}`, [239, 246, 255], [29, 78, 216]);
            y += 1.5;
        }

        // Bannière institutionnelle
        const titleLines = pdf.wrapText(model.titre || 'Rapport de Contrôle Permanent', contentW - 10, 13.5, true);
        const subLines = pdf.wrapText(model.sousTitre || `${model.perimetreLabel} · ${model.periodeLabel}`, contentW - 10, 8.8, false);
        const bannerH = 11 + titleLines.length * 5.6 + subLines.length * 4.2 + 4;
        pdf.rect(marginX, y, contentW, bannerH, { fill: [8, 37, 103] });
        pdf.rect(marginX, y + bannerH, contentW, 1.6, { fill: [255, 214, 10] });
        pdf.drawText('BARID AL-MAGHRIB · DIRECTION CONTRÔLE GÉNÉRALE · DIVISION CONTRÔLE PERMANENT', marginX + 5, y + 6.5, {
            size: 7.8, bold: true, color: [255, 214, 10]
        });
        pdf.drawText(titleLines, marginX + 5, y + 13, { size: 13.5, bold: true, color: [255, 255, 255], lineHeightMm: 5.6 });
        pdf.drawText(subLines, marginX + 5, y + 13 + titleLines.length * 5.6 + 1, { size: 8.8, color: [226, 232, 240], lineHeightMm: 4.2 });
        y += bannerH + 5;

        // Meta bar
        const metaLines = pdf.wrapText(
            `Centre de rapports et présentation (Word-PDF-PPT)  |  Modèle : ${model.modelInfo ? model.modelInfo.shortLabel : 'Contrôle'}  |  Forme : ${model.formInfo ? model.formInfo.shortLabel : 'Standard'}  |  Périmètre : ${model.perimetreLabel}`,
            contentW - 6, 8.1, false
        );
        const metaH = metaLines.length * 4 + 4.5;
        pdf.rect(marginX, y, contentW, metaH, { fill: [241, 245, 249], stroke: [203, 213, 225], lineWidth: 0.5 });
        pdf.drawText(metaLines, marginX + 3, y + 5, { size: 8.1, color: [51, 65, 85], lineHeightMm: 4 });
        y += metaH + 5;

        // CHAPITRE I : INTRODUCTION GÉNÉRALE DÉTAILLÉE
        const cIntro = nextChap();
        sectionTitle(`${cIntro.r}. Introduction Générale & Cadrage Méthodologique`);
        introParas.forEach((p, idx) => {
            subHeading(`${cIntro.n}.${idx + 1}. ${p.titre}`);
            drawParagraphBox(p.texte, [248, 250, 252], [8, 37, 103]);
        });
        y += 1.5;

        // CHAPITRE II : SYNTHÈSE EXÉCUTIVE DÉCISIONNELLE
        const cSynth = nextChap();
        sectionTitle(`${cSynth.r}. Synthèse Exécutive Décisionnelle — ${model.modelInfo ? model.modelInfo.shortLabel : 'Contrôle Permanent'}`);
        subHeading(`${cSynth.n}.1. Diagnostic exécutif consolidé`);
        drawParagraphBox(s.syntheseExecutive || '', [248, 250, 252], [8, 37, 103]);
        subHeading(`${cSynth.n}.2. Repères clés de volumétrie et de gouvernance`);
        drawParagraphBox(
            `Portefeuille analysé sur « ${model.perimetreLabel} » (${model.periodeLabel}) : ${k.total} alerte(s) (${k.parRisque.CRITIQUE} Critique(s), ${k.parRisque.ELEVE} Élevée(s), ${k.parRisque.MOYEN} Moyenne(s), ${k.parRisque.FAIBLE} Faible(s)) · Taux de clôture : ${k.tauxCloture} % (${k.parEtat.CLOTUREE} clôturée(s), ${k.parEtat.EN_COURS} en cours, ${k.parEtat.NON_CLOTUREE} non clôturée(s)) · Couverture : ${k.centresUniques} centre(s) (${k.couvertureParc} % du parc).`,
            [248, 250, 252],
            [217, 166, 30]
        );
        y += 1.5;

        // CHAPITRE III : DOSSIER INDIVIDUEL OU INDICATEURS CLÉS N vs N-1 (+ ANALYSE DÉTAILLÉE)
        if (model.type === 'DOSSIER_INDIVIDUEL' && model.fiche) {
            const f = model.fiche;
            const cFiche = nextChap();
            sectionTitle(`${cFiche.r}. Instruction Détaillée de la Fiche d'Alerte`);
            subHeading(`${cFiche.n}.1. Tableau récapitulatif des rubriques de l'alerte`);
            const fPairs = [
                ['Référence / Date', `${f.reference || 'En cours'} — ${formatDateFR(f.dateAlerte)}`],
                ['Région / Centre', `${f.regionConcernee || ''} — ${f.centreConcerne || ''}`],
                ['Contrôleur / État / Risque', `${f.controleur || ''} · ${ETAT_LABELS[f.etatAlerte] || f.etatAlerte || ''} · ${RISQUE_LABELS[f.niveauRisque] || f.niveauRisque || ''}`],
                ['Objet', f.objet || ''],
                ['Constat détaillé', f.description || ''],
                ['Risque identifié', f.risqueIdentifie || ''],
                ['Recommandation SMART', f.recommandation || ''],
                ['Avis chef de centre', f.avisResponsable || 'Réservé à la saisie du chef de centre (non renseigné).']
            ];
            fPairs.forEach((pair, idx) => {
                const valLines = pdf.wrapText(pdfSafeText(pair[1]), contentW - 54, 8.6, false);
                const rowH = Math.max(6.5, valLines.length * 4.0 + 2.5);
                ensureSpace(rowH + 1);
                pdf.rect(marginX, y - 2.5, 48, rowH, { fill: [241, 245, 249], stroke: [203, 213, 225], lineWidth: 0.4 });
                pdf.rect(marginX + 48, y - 2.5, contentW - 48, rowH, { fill: idx % 2 === 1 ? [248, 250, 252] : [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.4 });
                pdf.drawText(pair[0], marginX + 2.5, y + 1.5, { size: 8.3, bold: true, color: [8, 37, 103] });
                pdf.drawText(valLines, marginX + 50.5, y + 1.5, { size: 8.6, color: [15, 23, 42], lineHeightMm: 4.0 });
                y += rowH;
            });
            y += 3;
            drawTableAnalysis(`${cFiche.n}.2.`, 'Commentaire et lecture analytique de la fiche', tc.ficheDetail);
        } else if (sec.kpiComparatif !== false) {
            const cKpi = nextChap();
            sectionTitle(`${cKpi.r}. Indicateurs Clés & Comparaison Automatique (N vs N-1)`);
            subHeading(`${cKpi.n}.1. Tableau comparatif des indicateurs de pilotage`);
            const prev = c ? c.precedent : null;
            const rows = [
                ["Volume total d'alertes", String(k.total), prev ? String(prev.total) : '—', c ? c.volume.formatted : '—'],
                ['Alertes Critiques (ouvertes)', `${k.parRisque.CRITIQUE} (${k.critiquesOuvertes})`, prev ? `${prev.parRisque.CRITIQUE} (${prev.critiquesOuvertes})` : '—', c ? c.critiques.formatted : '—'],
                ['Alertes Clôturées', String(k.parEtat.CLOTUREE), prev ? String(prev.parEtat.CLOTUREE) : '—', c ? c.cloturees.formatted : '—'],
                ['Taux de clôture (%)', `${k.tauxCloture} %`, prev ? `${prev.tauxCloture} %` : '—', c ? c.tauxCloture.formatted : '—'],
                ['Alertes ouvertes sans avis', String(k.sansAvis), prev ? String(prev.sansAvis) : '—', c ? c.sansAvis.formatted : '—'],
                ['Centres contrôlés / Couverture', `${k.centresUniques} (${k.couvertureParc} %)`, prev ? `${prev.centresUniques} (${prev.couvertureParc} %)` : '—', prev ? `${k.centresUniques - prev.centresUniques >= 0 ? '+' : ''}${k.centresUniques - prev.centresUniques}` : '—']
            ];
            ensureSpace(14);
            pdf.rect(marginX, y - 3.5, contentW, 7, { fill: [8, 37, 103] });
            pdf.drawText('Indicateur de pilotage', marginX + 3, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255] });
            pdf.drawText('Période N', marginX + 96, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Période N-1', marginX + 128, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Évolution', marginX + 162, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            y += 4.5;
            rows.forEach((r, idx) => {
                ensureSpace(7);
                pdf.rect(marginX, y - 1, contentW, 6.5, { fill: idx % 2 === 1 ? [248, 250, 252] : [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.4 });
                pdf.drawText(r[0], marginX + 3, y + 3.2, { size: 8.5, bold: true, color: [8, 37, 103] });
                pdf.drawText(r[1], marginX + 96, y + 3.2, { size: 8.5, bold: true, color: [15, 23, 42], align: 'center' });
                pdf.drawText(r[2], marginX + 128, y + 3.2, { size: 8.5, color: [71, 85, 105], align: 'center' });
                pdf.drawText(r[3].slice(0, 22), marginX + 162, y + 3.2, { size: 8.2, bold: true, color: [8, 37, 103], align: 'center' });
                y += 6.5;
            });
            y += 3.5;
            drawTableAnalysis(`${cKpi.n}.2.`, 'Description et interprétation détaillée des écarts N vs N-1', tc.kpiComparatif);
        }

        // CHAPITRE : MATRICE CROISÉE ÉTAT × RISQUE (+ ANALYSE DÉTAILLÉE)
        if (sec.matrice && model.type !== 'DOSSIER_INDIVIDUEL') {
            const cMat = nextChap();
            const m = k.matrice;
            sectionTitle(`${cMat.r}. Cartographie & Matrice Croisée État × Niveau de Risque`);
            subHeading(`${cMat.n}.1. Tableau matriciel État d'avancement × Criticité`);
            ensureSpace(28);
            pdf.rect(marginX, y - 3.5, contentW, 7, { fill: [8, 37, 103] });
            pdf.drawText('État de l\'alerte', marginX + 3, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255] });
            pdf.drawText('Critique', marginX + 74, y + 1.2, { size: 8.5, bold: true, color: [254, 202, 202], align: 'center' });
            pdf.drawText('Élevé', marginX + 101, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Moyen', marginX + 128, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Faible', marginX + 154, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Total', marginX + 174, y + 1.2, { size: 8.5, bold: true, color: [255, 214, 10], align: 'center' });
            y += 4.5;
            const matData = [
                ['Non clôturée', m.NON_CLOTUREE.CRITIQUE, m.NON_CLOTUREE.ELEVE, m.NON_CLOTUREE.MOYEN, m.NON_CLOTUREE.FAIBLE, k.parEtat.NON_CLOTUREE],
                ['En cours', m.EN_COURS.CRITIQUE, m.EN_COURS.ELEVE, m.EN_COURS.MOYEN, m.EN_COURS.FAIBLE, k.parEtat.EN_COURS],
                ['Clôturée', m.CLOTUREE.CRITIQUE, m.CLOTUREE.ELEVE, m.CLOTUREE.MOYEN, m.CLOTUREE.FAIBLE, k.parEtat.CLOTUREE]
            ];
            matData.forEach((mr, idx) => {
                ensureSpace(7);
                pdf.rect(marginX, y - 1, contentW, 6.5, { fill: idx % 2 === 1 ? [248, 250, 252] : [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.4 });
                pdf.drawText(mr[0], marginX + 3, y + 3.2, { size: 8.5, bold: true, color: [8, 37, 103] });
                pdf.drawText(String(mr[1]), marginX + 74, y + 3.2, { size: 8.6, bold: true, color: [153, 27, 27], align: 'center' });
                pdf.drawText(String(mr[2]), marginX + 101, y + 3.2, { size: 8.5, color: [15, 23, 42], align: 'center' });
                pdf.drawText(String(mr[3]), marginX + 128, y + 3.2, { size: 8.5, color: [15, 23, 42], align: 'center' });
                pdf.drawText(String(mr[4]), marginX + 154, y + 3.2, { size: 8.5, color: [15, 23, 42], align: 'center' });
                pdf.drawText(String(mr[5]), marginX + 174, y + 3.2, { size: 8.6, bold: true, color: [8, 37, 103], align: 'center' });
                y += 6.5;
            });
            y += 3.5;
            drawTableAnalysis(`${cMat.n}.2.`, "Analyse détaillée de l'exposition résiduelle par niveau de risque", tc.matrice);
        }

        // CHAPITRE : PROCESSUS / CAUSES RACINES (+ ANALYSE DÉTAILLÉE)
        if (sec.domaines && k.topDomaines && k.topDomaines.length && model.type !== 'DOSSIER_INDIVIDUEL') {
            const cDom = nextChap();
            sectionTitle(`${cDom.r}. Analyse des Causes Racines par Processus Métier Barid Al-Maghrib`);
            subHeading(`${cDom.n}.1. Tableau de répartition des anomalies par processus opérationnel`);
            ensureSpace(14);
            pdf.rect(marginX, y - 3.5, contentW, 7, { fill: [8, 37, 103] });
            pdf.drawText('Rang', marginX + 8, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Processus / Domaine métier', marginX + 22, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255] });
            pdf.drawText('Nb alertes', marginX + 140, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Part (%)', marginX + 168, y + 1.2, { size: 8.5, bold: true, color: [255, 255, 255], align: 'center' });
            y += 4.5;
            k.topDomaines.slice(0, 7).forEach((d, idx) => {
                ensureSpace(7);
                pdf.rect(marginX, y - 1, contentW, 6.5, { fill: idx % 2 === 1 ? [248, 250, 252] : [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.4 });
                pdf.drawText(`#${idx + 1}`, marginX + 8, y + 3.2, { size: 8.4, bold: true, color: [8, 37, 103], align: 'center' });
                pdf.drawText(pdfSafeText(d.domaine).slice(0, 56), marginX + 22, y + 3.2, { size: 8.5, color: [15, 23, 42] });
                pdf.drawText(String(d.total), marginX + 140, y + 3.2, { size: 8.5, bold: true, color: [8, 37, 103], align: 'center' });
                pdf.drawText(`${d.part} %`, marginX + 168, y + 3.2, { size: 8.5, color: [51, 65, 85], align: 'center' });
                y += 6.5;
            });
            y += 3.5;
            drawTableAnalysis(`${cDom.n}.2.`, 'Commentaire analytique des vulnérabilités par processus', tc.domaines);
        }

        // CHAPITRE : TOP ENTITÉS EXPOSÉES (+ ANALYSE DÉTAILLÉE)
        if (sec.topZones && k.topCentres && k.topCentres.length && model.type !== 'DOSSIER_INDIVIDUEL') {
            const cTop = nextChap();
            sectionTitle(`${cTop.r}. Cartographie Territoriale & Top Entités Exposées`);
            subHeading(`${cTop.n}.1. Tableau de classement des centres les plus exposés`);
            ensureSpace(14);
            pdf.rect(marginX, y - 3.5, contentW, 7, { fill: [8, 37, 103] });
            pdf.drawText('Rang', marginX + 8, y + 1.2, { size: 8.4, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Centre / Agence', marginX + 20, y + 1.2, { size: 8.4, bold: true, color: [255, 255, 255] });
            pdf.drawText('Région', marginX + 96, y + 1.2, { size: 8.4, bold: true, color: [255, 255, 255] });
            pdf.drawText('Total', marginX + 138, y + 1.2, { size: 8.4, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('Crit.', marginX + 156, y + 1.2, { size: 8.4, bold: true, color: [254, 202, 202], align: 'center' });
            pdf.drawText('Ouv.', marginX + 173, y + 1.2, { size: 8.4, bold: true, color: [255, 255, 255], align: 'center' });
            y += 4.5;
            k.topCentres.slice(0, 8).forEach((ct, idx) => {
                ensureSpace(7);
                pdf.rect(marginX, y - 1, contentW, 6.5, { fill: idx % 2 === 1 ? [248, 250, 252] : [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.4 });
                pdf.drawText(`#${idx + 1}`, marginX + 8, y + 3.2, { size: 8.4, bold: true, color: [8, 37, 103], align: 'center' });
                pdf.drawText(pdfSafeText(ct.centre).slice(0, 36), marginX + 20, y + 3.2, { size: 8.4, bold: true, color: [15, 23, 42] });
                pdf.drawText(pdfSafeText(ct.region).slice(0, 22), marginX + 96, y + 3.2, { size: 8.3, color: [71, 85, 105] });
                pdf.drawText(String(ct.total), marginX + 138, y + 3.2, { size: 8.4, bold: true, color: [8, 37, 103], align: 'center' });
                pdf.drawText(String(ct.critiques), marginX + 156, y + 3.2, { size: 8.4, bold: true, color: [153, 27, 27], align: 'center' });
                pdf.drawText(String(ct.ouvertes), marginX + 173, y + 3.2, { size: 8.4, color: [15, 23, 42], align: 'center' });
                y += 6.5;
            });
            y += 3.5;
            drawTableAnalysis(`${cTop.n}.2.`, 'Analyse détaillée de la concentration territoriale', tc.topZones);
        }

        // CHAPITRE : POINTS DE VIGILANCE & PLAN D'ACTION RECOMMANDÉ
        if (sec.recommandations !== false) {
            const cRec = nextChap();
            sectionTitle(`${cRec.r}. Points de Vigilance & Plan d'Action Managérial Recommandé`);
            subHeading(`${cRec.n}.1. Diagnostic détaillé des zones de vigilance prioritaire`, [153, 27, 27]);
            (s.pointsVigilance || []).forEach((pt) => {
                const lines = pdf.wrapText(`• ${pt}`, contentW - 6, 9.0, false);
                ensureSpace(lines.length * 4.3 + 2);
                pdf.drawText(lines, marginX + 3, y, { size: 9.0, color: [127, 29, 29], lineHeightMm: 4.3 });
                y += lines.length * 4.3 + 1.4;
            });
            y += 1.5;
            subHeading(`${cRec.n}.2. Dispositif correctif, recommandations SMART et priorités managériales`, [22, 101, 52]);
            (s.prioritesManageriales || []).forEach((pt) => {
                const lines = pdf.wrapText(`• ${pt}`, contentW - 6, 9.0, false);
                ensureSpace(lines.length * 4.3 + 2);
                pdf.drawText(lines, marginX + 3, y, { size: 9.0, color: [15, 23, 42], lineHeightMm: 4.3 });
                y += lines.length * 4.3 + 1.4;
            });
            y += 2;
        }

        // CHAPITRE : REGISTRE DÉTAILLÉ DES ALERTES (+ ANALYSE DÉTAILLÉE)
        const maxRowsPdf = Math.min((model.formInfo && model.formInfo.maxAlertsInTable) || 35, 35);
        const listTablePdf = model.type === 'DOSSIER_INDIVIDUEL' ? (model.historiqueCentre || []) : (model.alertesN || []);
        if (sec.tableauAlertes && listTablePdf.length > 0) {
            const cTab = nextChap();
            const tblTitle = model.type === 'DOSSIER_INDIVIDUEL'
                ? 'Historique Multi-Années du Même Centre (Analyse de Récurrence)'
                : `Registre Détaillé des Alertes de la Période (${Math.min(maxRowsPdf, listTablePdf.length)} / ${listTablePdf.length})`;
            sectionTitle(`${cTab.r}. ${tblTitle}`);
            subHeading(`${cTab.n}.1. Tableau nominatif détaillé des dossiers enregistrés`);
            ensureSpace(14);
            pdf.rect(marginX, y - 3.5, contentW, 7, { fill: [8, 37, 103] });
            pdf.drawText('Date', marginX + 2.5, y + 1.2, { size: 8.0, bold: true, color: [255, 255, 255] });
            pdf.drawText('Centre', marginX + 24, y + 1.2, { size: 8.0, bold: true, color: [255, 255, 255] });
            pdf.drawText('Objet de l\'alerte', marginX + 66, y + 1.2, { size: 8.0, bold: true, color: [255, 255, 255] });
            pdf.drawText('Risque', marginX + 146, y + 1.2, { size: 8.0, bold: true, color: [255, 255, 255], align: 'center' });
            pdf.drawText('État', marginX + 168, y + 1.2, { size: 8.0, bold: true, color: [255, 255, 255], align: 'center' });
            y += 4.5;
            listTablePdf.slice(0, maxRowsPdf).forEach((a, idx) => {
                ensureSpace(6.8);
                pdf.rect(marginX, y - 1, contentW, 6.2, { fill: idx % 2 === 1 ? [248, 250, 252] : [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.35 });
                pdf.drawText(formatDateFR(a.dateAlerte), marginX + 2.5, y + 3.0, { size: 7.8, color: [51, 65, 85] });
                pdf.drawText(pdfSafeText(a.centreConcerne || '').slice(0, 22), marginX + 24, y + 3.0, { size: 7.9, bold: true, color: [15, 23, 42] });
                pdf.drawText(pdfSafeText(a.objet || '').slice(0, 44), marginX + 66, y + 3.0, { size: 7.8, color: [15, 23, 42] });
                pdf.drawText(pdfSafeText(RISQUE_LABELS[a.niveauRisque] || a.niveauRisque || '').slice(0, 10), marginX + 146, y + 3.0, { size: 7.8, bold: true, color: a.niveauRisque === 'CRITIQUE' ? [153, 27, 27] : [8, 37, 103], align: 'center' });
                pdf.drawText(pdfSafeText(ETAT_LABELS[a.etatAlerte] || a.etatAlerte || '').slice(0, 12), marginX + 168, y + 3.0, { size: 7.8, color: [51, 65, 85], align: 'center' });
                y += 6.2;
            });
            y += 3.5;
            drawTableAnalysis(`${cTab.n}.2.`, 'Lecture analytique et synthèse du registre détaillé des alertes', tc.tableauAlertes);
        }

        // CHAPITRE FINAL : CONCLUSION GÉNÉRALE DÉTAILLÉE
        const cConcl = nextChap();
        sectionTitle(`${cConcl.r}. Conclusion Générale, Arbitrages & Dispositif de Suivi`);
        conclParas.forEach((p, idx) => {
            subHeading(`${cConcl.n}.${idx + 1}. ${p.titre}`);
            drawParagraphBox(p.texte, [255, 253, 245], [217, 166, 30]);
        });
        y += 2;

        // VISA DE VALIDATION HUMAINE
        ensureSpace(24);
        pdf.rect(marginX, y, contentW, 20, { fill: [255, 251, 235], stroke: [8, 37, 103], lineWidth: 0.9 });
        pdf.drawText('VISA DE VALIDATION HUMAINE & TRAÇABILITÉ OFFICIELLE', marginX + 4, y + 5.5, { size: 8.8, bold: true, color: [8, 37, 103] });
        pdf.drawText(`Validé par : ${v.username || ''} (${v.fonction || ''} — ${v.region || ''})`, marginX + 4, y + 11.5, { size: 8.5, color: [15, 23, 42] });
        pdf.drawText(`Validé le : ${v.dateValidation || formatDateTimeFR(new Date())}   |   Signature : ___________________`, marginX + 4, y + 16.8, { size: 8.5, color: [51, 65, 85] });

        pdf.addFooters('Barid Al-Maghrib — Gestion Des Alertes V2 — Centre de rapports et présentation (Word-PDF-PPT)');
        const filename = `${sanitizeFilename(model.titre)}_${toISO(new Date())}.pdf`;
        return downloadPdfString(pdf.buildPdfString(), filename);
    }

    async function exporterSyntheseRapide(synthese, format, options) {
        if (!synthese || !synthese.kpi) return { success: false, message: 'Aucune synthèse disponible à télécharger.' };
        const opts = options || {};
        const fmt = String(format || 'WORD').toUpperCase();
        const user = opts.user || getCurrentUserSafe() || { username: 'utilisateur', fonction: 'Contrôleur Permanent', region: 'SIEGE' };
        const recurrences = Array.isArray(opts.recurrences) ? opts.recurrences : [];
        const titreDoc = opts.titre || `Synthèse Décisionnelle — ${synthese.perimetreLabel || 'Barid Al-Maghrib'}`;
        const k = synthese.kpi;
        const c = synthese.comparatif;
        const nowStr = new Date().toLocaleString('fr-FR');
        const dateFile = new Date().toISOString().slice(0, 10);

        try {
            const db = globalScope.GADatabase || globalScope.GADBManager;
            if (db && typeof db.enregistrerActionHistorique === 'function') {
                db.enregistrerActionHistorique({
                    action: 'EXPORT_SYNTHESE_AC',
                    type: 'EXPORT_SYNTHESE_AC',
                    objet: titreDoc,
                    details: `Téléchargement synthèse ${fmt} — ${synthese.perimetreLabel || ''} · ${synthese.periodeLabel || ''}`,
                    regionConcernee: (user && user.region) || 'SIEGE'
                });
            }
        } catch (e) {}

        // Téléchargement direct d'un vrai fichier .pdf natif (100% hors-ligne, 0 CDN, 0 fenêtre d'impression)
        if (fmt === 'PDF') {
            return genererSynthesePdfDirect(synthese, opts);
        }

        const recHtml = recurrences.length
            ? `<div class="sec" style="background:#FEF2F2;border:1.5px solid #FCA5A5;padding:10px 12px;">
                <h2 style="color:#991B1B;border-color:#FCA5A5;">Récurrences multi-années détectées (Mission d'inspection conseillée)</h2>
                <ul>${recurrences.map((r) => `<li><strong>${escapeHtml(r.centre)}</strong> (${escapeHtml(r.region || '')}) : ${r.total} alerte(s) cumulées sur l'historique BDD dont ${r.critiques} critique(s).</li>`).join('')}</ul>
               </div>`
            : '';

        const domHtml = k.topDomaines && k.topDomaines.length
            ? `<div class="sec">
                <h2>Processus les plus exposés</h2>
                <table><thead><tr><th>Processus / Domaine</th><th style="text-align:center;">Alertes</th><th style="text-align:center;">Part (%)</th></tr></thead>
                <tbody>${k.topDomaines.slice(0, 6).map((d) => `<tr><td>${escapeHtml(d.domaine)}</td><td style="text-align:center;"><strong>${d.total}</strong></td><td style="text-align:center;">${d.part} %</td></tr>`).join('')}</tbody></table>
               </div>`
            : '';

        const docHtml = `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta charset="UTF-8">
<title>${escapeHtml(titreDoc)}</title>
<style>
  @page { size: A4 portrait; margin: 16mm 14mm; }
  body { font-family: 'Calibri', 'Segoe UI', Arial, sans-serif; color: #0F172A; margin: 0; font-size: 10.5pt; line-height: 1.5; background: #FFFFFF; }
  .banner { background: #1B365D; color: #FFFFFF; padding: 14px 18px; border-bottom: 4px solid #D9A61E; margin-bottom: 14px; }
  .banner .org { font-size: 8.5pt; letter-spacing: 0.6px; color: #FDE68A; font-weight: bold; text-transform: uppercase; }
  .banner h1 { margin: 4px 0 4px 0; font-size: 15pt; color: #FFFFFF; }
  .banner .sub { font-size: 9.5pt; color: #E2E8F0; }
  .meta { font-size: 9pt; color: #475569; margin-bottom: 14px; background: #F8FAFC; padding: 8px 12px; border: 1px solid #CBD5E1; }
  table.kpi { width: 100%; border-collapse: collapse; margin-bottom: 14px; }
  table.kpi td { width: 25%; border: 1px solid #CBD5E1; padding: 9px 10px; text-align: center; background: #F8FAFC; }
  table.kpi .lbl { font-size: 8.2pt; color: #475569; text-transform: uppercase; font-weight: bold; }
  table.kpi .val { font-size: 15pt; font-weight: bold; color: #1B365D; margin: 3px 0; }
  table.kpi .sub { font-size: 8.2pt; color: #334155; }
  .sec { margin-bottom: 14px; page-break-inside: avoid; }
  h2 { font-size: 11.5pt; color: #1B365D; border-bottom: 2px solid #D9A61E; padding-bottom: 3px; margin: 0 0 8px 0; }
  .exec-box { background: #F8FAFC; border-left: 4px solid #1B365D; padding: 10px 13px; text-align: justify; }
  ul { margin: 4px 0 0 18px; padding: 0; }
  li { margin-bottom: 4px; }
  table { width: 100%; border-collapse: collapse; font-size: 9.8pt; }
  th { background: #1B365D; color: #FFFFFF; text-align: left; padding: 6px 8px; border: 1px solid #1B365D; }
  td { border: 1px solid #CBD5E1; padding: 5px 8px; vertical-align: top; }
  .visa-box { margin-top: 18px; border: 1.5px solid #1B365D; background: #FFFBEB; padding: 10px 12px; page-break-inside: avoid; }
  .visa-box table td { border: none; padding: 3px 6px; font-size: 9.2pt; }
</style>
</head>
<body>
  <div class="banner">
    <div class="org">Barid Al-Maghrib · Direction Contrôle Générale · Division Contrôle Permanent</div>
    <h1>${escapeHtml(titreDoc)}</h1>
    <div class="sub">Périmètre : ${escapeHtml(synthese.perimetreLabel || '')} · Période : ${escapeHtml(synthese.periodeLabel || '')}</div>
  </div>
  <div class="meta">
    <strong>Généré le :</strong> ${escapeHtml(nowStr)} &nbsp;|&nbsp;
    <strong>Contrôleur :</strong> ${escapeHtml(user.username || '')} (${escapeHtml(user.fonction || user.role || '')} — ${escapeHtml(user.region || '')}) &nbsp;|&nbsp;
    <strong>Moteur :</strong> ${escapeHtml(synthese.moteurLabel || 'Agent Contrôleur IA (AC) — Barid Al-Maghrib')}
  </div>
  <table class="kpi">
    <tr>
      <td><div class="lbl">Alertes périmètre</div><div class="val">${k.total}</div><div class="sub">${c ? escapeHtml(c.volume.formatted) : `${k.centresUniques} centre(s)`}</div></td>
      <td><div class="lbl">Critiques (ouvertes)</div><div class="val" style="color:#B91C1C;">${k.parRisque.CRITIQUE} (${k.critiquesOuvertes})</div><div class="sub">${c ? escapeHtml(c.critiques.formatted) : `${k.parRisque.ELEVE} élevée(s)`}</div></td>
      <td><div class="lbl">Taux de clôture</div><div class="val" style="color:#047857;">${k.tauxCloture} %</div><div class="sub">${c ? escapeHtml(c.tauxCloture.formatted) : `${k.parEtat.CLOTUREE} clôturée(s)`}</div></td>
      <td><div class="lbl">Ouvertes sans avis</div><div class="val" style="color:#B45309;">${k.sansAvis}</div><div class="sub">Couverture parc : ${k.couvertureParc} %</div></td>
    </tr>
  </table>
  <div class="sec">
    <h2>Note de Synthèse Exécutive</h2>
    <div class="exec-box">${escapeHtml(synthese.syntheseExecutive || '').replace(/\n/g, '<br>')}</div>
  </div>
  <div class="sec">
    <h2>Points de Vigilance</h2>
    <ul>${(synthese.pointsVigilance || []).map((p) => `<li>${escapeHtml(p)}</li>`).join('')}</ul>
  </div>
  <div class="sec">
    <h2>Priorités Managériales &amp; Plan d'Action Recommandé</h2>
    <ul>${(synthese.prioritesManageriales || []).map((p) => `<li>${escapeHtml(p)}</li>`).join('')}</ul>
  </div>
  ${domHtml}
  ${recHtml}
  <div class="visa-box">
    <table>
      <tr>
        <td><strong>Visa Contrôle Permanent :</strong> ${escapeHtml(user.username || '')} (${escapeHtml(user.region || '')})</td>
        <td style="text-align:right;"><strong>Date &amp; Signature :</strong> _________________________</td>
      </tr>
    </table>
  </div>
</body>
</html>`;

        const safeSlug = sanitizeFilename(synthese.perimetreLabel || synthese.niveau || 'Synthese');
        const filename = `GA_V2_Synthese_${safeSlug}_${dateFile}.doc`;
        const blob = new Blob(['\ufeff', docHtml], { type: 'application/msword;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        setTimeout(() => { try { document.body.removeChild(a); } catch (e) {} URL.revokeObjectURL(url); }, 800);
        return { success: true, format: 'WORD', filename, directDownload: true };
    }

    // =========================================================================
    // 11. EXPORTS UNIVERSELS DIRECTS (EXCEL · WORD · PDF NATIF) POUR TOUTES LES FEUILLES GA
    // =========================================================================

    function triggerBlobDownload(blob, filename) {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        setTimeout(() => { try { document.body.removeChild(a); } catch (e) {} URL.revokeObjectURL(url); }, 1000);
    }

    /**
     * Exporte une ou plusieurs tables en Excel (.xlsx via SheetJS si présent, sinon .xls Excel HTML natif hors-ligne).
     * @param {Array<{name:string, rows:Array<Object>}>} sheets
     * @param {string} filenameBase
     */
    function exporterExcelUniversel(sheets, filenameBase) {
        const list = (Array.isArray(sheets) ? sheets : []).filter((s) => s && Array.isArray(s.rows) && s.rows.length > 0);
        if (!list.length) return { success: false, message: 'Aucune donnée à exporter en Excel.' };
        const stamp = toISO(new Date());
        const base = sanitizeFilename(filenameBase || 'GA_V2_Export');

        if (globalScope.XLSX && globalScope.XLSX.utils) {
            const wb = globalScope.XLSX.utils.book_new();
            list.forEach((sh, idx) => {
                const ws = globalScope.XLSX.utils.json_to_sheet(sh.rows);
                const sheetName = String(sh.name || `Feuille_${idx + 1}`).replace(/[\\/?*[\]:]/g, ' ').slice(0, 31) || `Feuille_${idx + 1}`;
                globalScope.XLSX.utils.book_append_sheet(wb, ws, sheetName);
            });
            const filename = `${base}_${stamp}.xlsx`;
            globalScope.XLSX.writeFile(wb, filename);
            return { success: true, format: 'EXCEL', filename, directDownload: true };
        }

        // Repli 100 % hors-ligne : classeur Excel HTML UTF-8 (.xls) reconnu nativement par Microsoft Excel
        const tablesHtml = list.map((sh) => {
            const headers = Object.keys(sh.rows[0]);
            const headHtml = headers.map((h) => `<th style="background:#1B365D;color:#FFFFFF;font-weight:bold;border:1px solid #0F2744;padding:6px 8px;text-align:left;">${escapeHtml(h)}</th>`).join('');
            const bodyHtml = sh.rows.map((r, rIdx) => {
                const bg = rIdx % 2 === 1 ? '#F8FAFC' : '#FFFFFF';
                return `<tr>${headers.map((h) => `<td style="background:${bg};border:1px solid #CBD5E1;padding:5px 8px;vertical-align:top;">${escapeHtml(r[h] == null ? '' : String(r[h])).replace(/\n/g, '<br>')}</td>`).join('')}</tr>`;
            }).join('');
            return `<h3 style="color:#1B365D;font-family:Calibri,Arial,sans-serif;">${escapeHtml(sh.name || 'Données')}</h3>
                    <table border="1" cellspacing="0" cellpadding="4" style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:10pt;margin-bottom:16px;">
                        <thead><tr>${headHtml}</tr></thead>
                        <tbody>${bodyHtml}</tbody>
                    </table>`;
        }).join('');

        const xlsHtml = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="UTF-8"><style>table{border-collapse:collapse;}td,th{mso-number-format:"\\@";}</style></head>
<body>${tablesHtml}</body></html>`;
        const filename = `${base}_${stamp}.xls`;
        const blob = new Blob(['\ufeff', xlsHtml], { type: 'application/vnd.ms-excel;charset=utf-8' });
        triggerBlobDownload(blob, filename);
        return { success: true, format: 'EXCEL', filename, directDownload: true };
    }

    /**
     * Exporte une feuille GA complète au format Word (.doc) institutionnel Barid Al-Maghrib.
     */
    function exporterWordUniversel(config) {
        const cfg = config || {};
        const user = cfg.user || getCurrentUserSafe() || { username: 'utilisateur', fonction: 'Contrôleur Permanent', region: 'SIEGE' };
        const stamp = toISO(new Date());
        const nowStr = new Date().toLocaleString('fr-FR');
        const titre = cfg.titre || 'Export Gestion Des Alertes (GA) V2';
        const sousTitre = cfg.sousTitre || 'Barid Al-Maghrib · Direction Contrôle Générale · Division Contrôle Permanent';
        const meta = cfg.meta || `Exporté le ${nowStr} par ${user.username || ''} (${user.fonction || user.role || ''} — ${user.region || ''})`;

        let body = '';
        if (Array.isArray(cfg.kpis) && cfg.kpis.length) {
            const cells = cfg.kpis.slice(0, 4).map((kp) => `
                <td style="width:${Math.floor(100 / Math.min(4, cfg.kpis.length))}%;border:1px solid #CBD5E1;padding:9px;text-align:center;background:#F8FAFC;">
                    <div style="font-size:8pt;color:#475569;text-transform:uppercase;font-weight:bold;">${escapeHtml(kp.label)}</div>
                    <div style="font-size:14pt;font-weight:bold;color:#1B365D;margin:3px 0;">${escapeHtml(kp.value)}</div>
                    ${kp.sub ? `<div style="font-size:8pt;color:#334155;">${escapeHtml(kp.sub)}</div>` : ''}
                </td>`).join('');
            body += `<table style="width:100%;border-collapse:collapse;margin-bottom:14px;"><tr>${cells}</tr></table>`;
        }

        if (Array.isArray(cfg.keyValues) && cfg.keyValues.length) {
            const kvRows = cfg.keyValues.map((kv) => `
                <tr>
                    <th style="width:28%;background:#EEF2FF;color:#1B365D;border:1px solid #CBD5E1;padding:7px 9px;text-align:left;vertical-align:top;">${escapeHtml(kv.label)}</th>
                    <td style="background:#FFFFFF;color:#0F172A;border:1px solid #CBD5E1;padding:7px 9px;vertical-align:top;">${escapeHtml(kv.value || '—').replace(/\n/g, '<br>')}</td>
                </tr>`).join('');
            body += `<div class="sec"><table class="tbl">${kvRows}</table></div>`;
        }

        if (Array.isArray(cfg.sections) && cfg.sections.length) {
            cfg.sections.forEach((sec) => {
                let inner = '';
                (sec.paragraphs || []).forEach((p) => { inner += `<p class="exec">${escapeHtml(p).replace(/\n/g, '<br>')}</p>`; });
                if (Array.isArray(sec.bullets) && sec.bullets.length) {
                    inner += `<ul>${sec.bullets.map((b) => `<li>${escapeHtml(b)}</li>`).join('')}</ul>`;
                }
                body += `<div class="sec"><h2>${escapeHtml(sec.title || '')}</h2>${inner}</div>`;
            });
        }

        if (Array.isArray(cfg.tables) && cfg.tables.length) {
            cfg.tables.forEach((tbl) => {
                if (!tbl || !Array.isArray(tbl.headers) || !tbl.headers.length) return;
                const ths = tbl.headers.map((h) => `<th>${escapeHtml(h)}</th>`).join('');
                const trs = (tbl.rows || []).length
                    ? tbl.rows.map((r) => `<tr>${r.map((cell) => `<td>${escapeHtml(cell == null ? '' : String(cell)).replace(/\n/g, '<br>')}</td>`).join('')}</tr>`).join('')
                    : `<tr><td colspan="${tbl.headers.length}" style="text-align:center;color:#64748B;">Aucune donnée disponible.</td></tr>`;
                body += `<div class="sec">${tbl.title ? `<h2>${escapeHtml(tbl.title)}</h2>` : ''}<table class="tbl"><thead><tr>${ths}</tr></thead><tbody>${trs}</tbody></table></div>`;
            });
        }

        const docHtml = `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta charset="UTF-8">
<title>${escapeHtml(titre)}</title>
<style>
  @page { size: A4 portrait; margin: 15mm 14mm; }
  body { font-family: 'Calibri', 'Segoe UI', Arial, sans-serif; color: #0F172A; font-size: 10pt; line-height: 1.45; margin: 0; background: #FFFFFF; }
  .banner { background: #1B365D; color: #FFFFFF; padding: 14px 18px; border-bottom: 4px solid #D9A61E; margin-bottom: 12px; }
  .banner .org { font-size: 8.5pt; color: #FDE68A; font-weight: bold; text-transform: uppercase; letter-spacing: 0.5px; }
  .banner h1 { margin: 4px 0; font-size: 14.5pt; color: #FFFFFF; }
  .banner .sub { font-size: 9.2pt; color: #E2E8F0; }
  .meta { background: #F8FAFC; border: 1px solid #CBD5E1; padding: 7px 11px; font-size: 8.8pt; color: #475569; margin-bottom: 12px; }
  .sec { margin-bottom: 14px; }
  h2 { font-size: 11.2pt; color: #1B365D; border-bottom: 2px solid #D9A61E; padding-bottom: 3px; margin: 0 0 7px 0; }
  .exec { background: #F8FAFC; border-left: 4px solid #1B365D; padding: 8px 12px; margin: 0 0 7px 0; }
  ul { margin: 4px 0 6px 18px; padding: 0; } li { margin-bottom: 3px; }
  table.tbl { width: 100%; border-collapse: collapse; font-size: 9pt; }
  table.tbl th { background: #1B365D; color: #FFFFFF; padding: 6px 7px; border: 1px solid #1B365D; text-align: left; }
  table.tbl td { border: 1px solid #CBD5E1; padding: 5px 7px; vertical-align: top; }
  table.tbl tbody tr:nth-child(even) { background: #F8FAFC; }
  .visa { margin-top: 16px; border: 1.5px solid #1B365D; background: #FFFBEB; padding: 9px 12px; }
  .visa table { width: 100%; border-collapse: collapse; font-size: 9pt; }
  .visa td { border: none; padding: 2px 4px; }
</style>
</head>
<body>
  <div class="banner">
    <div class="org">Barid Al-Maghrib · Direction Contrôle Générale · Division Contrôle Permanent</div>
    <h1>${escapeHtml(titre)}</h1>
    <div class="sub">${escapeHtml(sousTitre)}</div>
  </div>
  <div class="meta">${escapeHtml(meta)}</div>
  ${body}
  <div class="visa">
    <table><tr>
      <td><strong>Visa Contrôle Permanent :</strong> ${escapeHtml(user.username || '')} (${escapeHtml(user.region || '')})</td>
      <td style="text-align:right;"><strong>Date &amp; Signature :</strong> _________________________</td>
    </tr></table>
  </div>
</body>
</html>`;

        const filename = `${sanitizeFilename(cfg.filenameBase || titre)}_${stamp}.doc`;
        const blob = new Blob(['\ufeff', docHtml], { type: 'application/msword;charset=utf-8' });
        triggerBlobDownload(blob, filename);
        return { success: true, format: 'WORD', filename, directDownload: true };
    }

    /**
     * Exporte une feuille GA complète directement en fichier .pdf natif 1.4 (0 CDN, 0 pop-up, 0 impression).
     */
    function exporterPdfUniversel(config) {
        const cfg = config || {};
        const user = cfg.user || getCurrentUserSafe() || { username: 'utilisateur', fonction: 'Contrôleur Permanent', region: 'SIEGE' };
        const stamp = toISO(new Date());
        const nowStr = new Date().toLocaleString('fr-FR');
        const titre = cfg.titre || 'Export Gestion Des Alertes (GA) V2';
        const sousTitre = cfg.sousTitre || 'Barid Al-Maghrib · Direction Contrôle Générale · Division Contrôle Permanent';
        const meta = cfg.meta || `Exporté le ${nowStr}  |  Utilisateur : ${user.username || ''} (${user.fonction || user.role || ''} — ${user.region || ''})`;

        const pdf = createNativePdfWriter();
        const marginX = 13;
        const contentW = 210 - marginX * 2; // 184 mm
        const bottomLimit = 278;
        let y = 12;

        function ensureSpace(mm) {
            if (y + mm > bottomLimit) {
                pdf.addPage();
                y = 15;
            }
        }
        function drawSectionHeading(title) {
            ensureSpace(13);
            pdf.drawText(title, marginX, y, { size: 10.8, bold: true, color: [27, 54, 93] });
            y += 2.1;
            pdf.line(marginX, y, 210 - marginX, y, [217, 166, 30], 1.1);
            y += 5.2;
        }

        // 1. Bannière
        const titleLines = pdf.wrapText(titre, contentW - 10, 13.5, true);
        const subLines = pdf.wrapText(sousTitre, contentW - 10, 8.8, false);
        const bannerH = 11 + titleLines.length * 5.6 + subLines.length * 4.1 + 4;
        pdf.rect(marginX, y, contentW, bannerH, { fill: [27, 54, 93] });
        pdf.rect(marginX, y + bannerH, contentW, 1.5, { fill: [217, 166, 30] });
        pdf.drawText('BARID AL-MAGHRIB · DIRECTION CONTRÔLE GÉNÉRALE · DIVISION CONTRÔLE PERMANENT', marginX + 5, y + 6.5, {
            size: 7.7, bold: true, color: [253, 230, 138]
        });
        pdf.drawText(titleLines, marginX + 5, y + 13, { size: 13.5, bold: true, color: [255, 255, 255], lineHeightMm: 5.6 });
        pdf.drawText(subLines, marginX + 5, y + 13 + titleLines.length * 5.6 + 0.8, { size: 8.8, color: [226, 232, 240], lineHeightMm: 4.1 });
        y += bannerH + 4.5;

        // 2. Meta
        const metaLines = pdf.wrapText(meta, contentW - 6, 8.0, false);
        const metaH = metaLines.length * 3.9 + 4;
        pdf.rect(marginX, y, contentW, metaH, { fill: [248, 250, 252], stroke: [203, 213, 225], lineWidth: 0.5 });
        pdf.drawText(metaLines, marginX + 3, y + 4.6, { size: 8.0, color: [51, 65, 85], lineHeightMm: 3.9 });
        y += metaH + 5;

        // 3. KPIs (optionnel)
        if (Array.isArray(cfg.kpis) && cfg.kpis.length) {
            const list = cfg.kpis.slice(0, 4);
            const cardW = (contentW - (list.length - 1) * 2) / list.length;
            const cardH = 19;
            ensureSpace(cardH + 4);
            list.forEach((kp, idx) => {
                const cx = marginX + idx * (cardW + 2);
                const accent = kp.rgb || [27, 54, 93];
                pdf.rect(cx, y, cardW, cardH, { fill: [248, 250, 252], stroke: [203, 213, 225], lineWidth: 0.5 });
                pdf.rect(cx, y, cardW, 1.3, { fill: accent });
                pdf.drawText(pdfSafeText(kp.label).slice(0, 24), cx + cardW / 2, y + 5.5, { size: 6.9, bold: true, color: [71, 85, 105], align: 'center' });
                pdf.drawText(pdfSafeText(kp.value).slice(0, 18), cx + cardW / 2, y + 11.8, { size: 12, bold: true, color: accent, align: 'center' });
                if (kp.sub) {
                    pdf.drawText(pdfSafeText(kp.sub).slice(0, 26), cx + cardW / 2, y + 16.8, { size: 7.0, color: [51, 65, 85], align: 'center' });
                }
            });
            y += cardH + 6;
        }

        // 4. Champs clé/valeur (ex. Fiche des alertes 11 champs)
        if (Array.isArray(cfg.keyValues) && cfg.keyValues.length) {
            if (cfg.keyValuesTitle) drawSectionHeading(cfg.keyValuesTitle);
            const lblW = 48;
            const valW = contentW - lblW;
            cfg.keyValues.forEach((kv) => {
                const lLines = pdf.wrapText(kv.label || '', lblW - 4, 8.6, true);
                const vLines = pdf.wrapText(kv.value || '—', valW - 5, 9.0, false);
                const rowH = Math.max(lLines.length * 4.2, vLines.length * 4.3) + 4.2;
                if (rowH > bottomLimit - 20) {
                    // Troncature sécurisée pour un texte exceptionnellement long sur une seule cellule
                    const maxLines = Math.floor((bottomLimit - 30) / 4.3);
                    const sliced = vLines.slice(0, maxLines);
                    const hCap = sliced.length * 4.3 + 4.2;
                    ensureSpace(hCap);
                    pdf.rect(marginX, y, lblW, hCap, { fill: [238, 242, 255], stroke: [203, 213, 225], lineWidth: 0.45 });
                    pdf.rect(marginX + lblW, y, valW, hCap, { fill: [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.45 });
                    pdf.drawText(lLines, marginX + 2.2, y + 4.6, { size: 8.6, bold: true, color: [27, 54, 93], lineHeightMm: 4.2 });
                    pdf.drawText(sliced, marginX + lblW + 2.5, y + 4.6, { size: 9.0, color: [15, 23, 42], lineHeightMm: 4.3 });
                    y += hCap;
                } else {
                    ensureSpace(rowH);
                    pdf.rect(marginX, y, lblW, rowH, { fill: [238, 242, 255], stroke: [203, 213, 225], lineWidth: 0.45 });
                    pdf.rect(marginX + lblW, y, valW, rowH, { fill: [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.45 });
                    pdf.drawText(lLines, marginX + 2.2, y + 4.6, { size: 8.6, bold: true, color: [27, 54, 93], lineHeightMm: 4.2 });
                    pdf.drawText(vLines, marginX + lblW + 2.5, y + 4.6, { size: 9.0, color: [15, 23, 42], lineHeightMm: 4.3 });
                    y += rowH;
                }
            });
            y += 5;
        }

        // 5. Sections narratives / listes
        if (Array.isArray(cfg.sections) && cfg.sections.length) {
            cfg.sections.forEach((sec) => {
                if (sec.title) drawSectionHeading(sec.title);
                (sec.paragraphs || []).forEach((p) => {
                    const lines = pdf.wrapText(p, contentW - 7, 9.2, false);
                    const boxH = lines.length * 4.4 + 4;
                    ensureSpace(Math.min(boxH + 2, 30));
                    if (y + boxH <= bottomLimit) {
                        pdf.rect(marginX, y - 3, contentW, boxH, { fill: [248, 250, 252] });
                        pdf.rect(marginX, y - 3, 1.4, boxH, { fill: [27, 54, 93] });
                        pdf.drawText(lines, marginX + 4, y + 1.1, { size: 9.2, color: [15, 23, 42], lineHeightMm: 4.4 });
                        y += boxH + 2;
                    } else {
                        lines.forEach((ln) => {
                            ensureSpace(5);
                            pdf.drawText(ln, marginX + 3, y, { size: 9.2, color: [15, 23, 42] });
                            y += 4.4;
                        });
                        y += 2;
                    }
                });
                (sec.bullets || []).forEach((b) => {
                    const lines = pdf.wrapText(`• ${b}`, contentW - 4, 9.0, false);
                    ensureSpace(lines.length * 4.3 + 2);
                    pdf.drawText(lines, marginX + 2, y, { size: 9.0, color: [15, 23, 42], lineHeightMm: 4.3 });
                    y += lines.length * 4.3 + 1.4;
                });
                y += 2;
            });
        }

        // 6. Tableaux multi-colonnes avec répétition automatique des en-têtes sur saut de page
        if (Array.isArray(cfg.tables) && cfg.tables.length) {
            cfg.tables.forEach((tbl) => {
                if (!tbl || !Array.isArray(tbl.headers) || !tbl.headers.length) return;
                if (tbl.title) drawSectionHeading(tbl.title);
                const colCount = tbl.headers.length;
                const rawWeights = (Array.isArray(tbl.colWidths) && tbl.colWidths.length === colCount)
                    ? tbl.colWidths
                    : tbl.headers.map(() => 100 / colCount);
                const sumW = rawWeights.reduce((a, b) => a + b, 0) || 100;
                const colW = rawWeights.map((w) => (w / sumW) * contentW);
                const fontSize = colCount >= 7 ? 7.3 : (colCount >= 5 ? 7.9 : 8.5);
                const lineH = fontSize * 0.48;

                function drawTableHeader() {
                    ensureSpace(12);
                    const hdrH = 7.2;
                    let cx = marginX;
                    tbl.headers.forEach((h, i) => {
                        pdf.rect(cx, y, colW[i], hdrH, { fill: [27, 54, 93], stroke: [27, 54, 93], lineWidth: 0.4 });
                        const hLines = pdf.wrapText(h, colW[i] - 2.4, fontSize, true).slice(0, 2);
                        pdf.drawText(hLines, cx + 1.3, y + 4.4, { size: fontSize, bold: true, color: [255, 255, 255], lineHeightMm: lineH });
                        cx += colW[i];
                    });
                    y += hdrH;
                }

                drawTableHeader();
                const dataRows = Array.isArray(tbl.rows) ? tbl.rows : [];
                if (!dataRows.length) {
                    pdf.rect(marginX, y, contentW, 7, { fill: [255, 255, 255], stroke: [203, 213, 225], lineWidth: 0.4 });
                    pdf.drawText('Aucune donnée disponible.', marginX + contentW / 2, y + 4.6, { size: 8.5, color: [100, 116, 139], align: 'center' });
                    y += 9;
                } else {
                    dataRows.forEach((row, rIdx) => {
                        const wrappedCells = tbl.headers.map((_, cIdx) => {
                            const val = row[cIdx] == null ? '' : String(row[cIdx]);
                            return pdf.wrapText(val, Math.max(8, colW[cIdx] - 2.4), fontSize, false).slice(0, 6);
                        });
                        const maxLines = Math.max(1, ...wrappedCells.map((wc) => wc.length));
                        const rowH = maxLines * lineH + 3.2;
                        if (y + rowH > bottomLimit) {
                            pdf.addPage();
                            y = 15;
                            drawTableHeader();
                        }
                        let cx = marginX;
                        const fillBg = rIdx % 2 === 1 ? [248, 250, 252] : [255, 255, 255];
                        wrappedCells.forEach((lines, cIdx) => {
                            pdf.rect(cx, y, colW[cIdx], rowH, { fill: fillBg, stroke: [203, 213, 225], lineWidth: 0.35 });
                            pdf.drawText(lines, cx + 1.3, y + 3.6, { size: fontSize, color: [15, 23, 42], lineHeightMm: lineH });
                            cx += colW[cIdx];
                        });
                        y += rowH;
                    });
                    y += 4;
                }
            });
        }

        // 7. Bloc Visa
        ensureSpace(19);
        pdf.rect(marginX, y, contentW, 14.5, { fill: [255, 251, 235], stroke: [27, 54, 93], lineWidth: 0.8 });
        pdf.drawText(`Visa Contrôle Permanent : ${user.username || ''} (${user.region || ''})`, marginX + 4, y + 5.8, {
            size: 8.8, bold: true, color: [27, 54, 93]
        });
        pdf.drawText('Date & Signature : _____________________________', 210 - marginX - 4, y + 11.2, {
            size: 8.6, color: [51, 65, 85], align: 'right'
        });

        pdf.addFooters('Barid Al-Maghrib — Gestion Des Alertes (GA) V2');
        const filename = `${sanitizeFilename(cfg.filenameBase || titre)}_${stamp}.pdf`;
        return downloadPdfString(pdf.buildPdfString(), filename);
    }

    const api = {
        REPORT_TYPES,
        REPORT_MODELS,
        REPORT_FORMS,
        calculerPeriodes,
        filtrerParPerimetre,
        compilerLivrable,
        buildInstitutionalHtml,
        buildBlankTemplateHtml,
        telechargerModeleType,
        importerModeleDirection,
        getSavedDirectionTemplate,
        saveDirectionTemplate,
        exporterWord,
        exporterPDF,
        exporterPowerPoint,
        exporterSyntheseRapide,
        exporterExcelUniversel,
        exporterWordUniversel,
        exporterPdfUniversel,
        ouvrirStudioRapports
    };

    if (typeof module !== 'undefined' && module.exports) module.exports = api;
    if (globalScope) globalScope.AgentControleurLivrables = api;
})(typeof window !== 'undefined' ? window : (typeof global !== 'undefined' ? global : this));
