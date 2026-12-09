/**
 * ============================================================================
 * AGENT CONTRÔLEUR IA (AC) — MOTEUR UNIVERSEL DE RAPPORTS & PRÉSENTATIONS
 * ============================================================================
 * Module autonome (Tâche 9 & Section 4 du Cahier des Charges) réutilisable dans :
 *   - GA V2 (Fiches + BDD + Analyse), FCI et futures applications Audit / Inspection
 *
 * Fonctionnalités embarquées :
 *   - 7 types de livrables : Journalier (J vs J-1), Hebdomadaire (S vs S-1),
 *     Mensuel (M vs M-1), Trimestriel/Semestriel/Annuel (N vs N-1),
 *     Période personnalisée, Dossier d'Alerte Individuel, Présentation Comité (.pptx)
 *   - Agrégation multi-feuilles avec respect strict du périmètre utilisateur
 *   - Circuit obligatoire de Prévisualisation, Édition libre & Visa de Validation
 *   - Génération native Word (.doc), PDF (A4 vectoriel) et PowerPoint modifiable (.pptx via PptxGenJS)
 * ============================================================================
 */
(function (globalScope) {
    'use strict';

    const PPTXGEN_CDN_URL = 'https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js';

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
            usage: 'Comité mensuel régional ou national : classements, causes racines, plan d\'action.'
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
            comparaisonDesc: 'Comparatif vs historique du même centre (récurrences)',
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

    const ETAT_LABELS = {
        NON_CLOTUREE: 'Non clôturée',
        EN_COURS: 'En cours',
        CLOTUREE: 'Clôturée'
    };

    const RISQUE_LABELS = {
        CRITIQUE: 'Critique',
        ELEVE: 'Élevé',
        MOYEN: 'Moyen',
        FAIBLE: 'Faible'
    };

    // =========================================================================
    // 1. UTILITAIRES DATES & CALCUL AUTOMATIQUE DES PÉRIODES N vs N-1
    // =========================================================================

    function pad2(n) { return String(n).padStart(2, '0'); }

    function toISO(dateObj) {
        return `${dateObj.getFullYear()}-${pad2(dateObj.getMonth() + 1)}-${pad2(dateObj.getDate())}`;
    }

    function parseISO(iso) {
        if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return new Date();
        const [y, m, d] = iso.split('-').map(Number);
        return new Date(y, m - 1, d);
    }

    function addDays(dateObj, days) {
        const d = new Date(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate());
        d.setDate(d.getDate() + days);
        return d;
    }

    function formatDateFR(iso) {
        if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '';
        const [y, m, d] = iso.split('-');
        return `${d}/${m}/${y}`;
    }

    function formatDateTimeFR(dateObj) {
        const d = dateObj instanceof Date ? dateObj : new Date();
        return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()} à ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
    }

    function escapeHtml(str) {
        return String(str || '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
    }

    function calculerPeriodes(type, params) {
        const p = params || {};
        const refDate = parseISO(p.dateRef || toISO(new Date()));
        const y = Number(p.annee || refDate.getFullYear());
        const m = Number(p.mois || (refDate.getMonth() + 1)); // 1..12

        let startN, endN, startN1, endN1, labelN, labelN1;

        if (type === 'JOURNALIER') {
            startN = endN = toISO(refDate);
            const prev = addDays(refDate, -1);
            startN1 = endN1 = toISO(prev);
            labelN = `Journée du ${formatDateFR(startN)}`;
            labelN1 = `Jour J-1 (${formatDateFR(startN1)})`;
        } else if (type === 'HEBDOMADAIRE') {
            endN = toISO(refDate);
            const sN = addDays(refDate, -6);
            startN = toISO(sN);
            const eN1 = addDays(sN, -1);
            const sN1 = addDays(eN1, -6);
            startN1 = toISO(sN1);
            endN1 = toISO(eN1);
            labelN = `Semaine du ${formatDateFR(startN)} au ${formatDateFR(endN)}`;
            labelN1 = `Semaine S-1 (${formatDateFR(startN1)} au ${formatDateFR(endN1)})`;
        } else if (type === 'MENSUEL') {
            const first = new Date(y, m - 1, 1);
            const last = new Date(y, m, 0);
            const prevFirst = new Date(y, m - 2, 1);
            const prevLast = new Date(y, m - 1, 0);
            startN = toISO(first);
            endN = toISO(last);
            startN1 = toISO(prevFirst);
            endN1 = toISO(prevLast);
            labelN = `Mois ${pad2(m)}/${y}`;
            labelN1 = `Mois M-1 (${pad2(prevFirst.getMonth() + 1)}/${prevFirst.getFullYear()})`;
        } else if (type === 'TRIMESTRIEL') {
            const trim = Number(p.trimestre || Math.ceil(m / 3)); // 1..4
            const startMonth = (trim - 1) * 3;
            startN = toISO(new Date(y, startMonth, 1));
            endN = toISO(new Date(y, startMonth + 3, 0));
            const prevTrimYear = trim === 1 ? y - 1 : y;
            const prevTrim = trim === 1 ? 4 : trim - 1;
            const prevStartMonth = (prevTrim - 1) * 3;
            startN1 = toISO(new Date(prevTrimYear, prevStartMonth, 1));
            endN1 = toISO(new Date(prevTrimYear, prevStartMonth + 3, 0));
            labelN = `T${trim} ${y}`;
            labelN1 = `T${prevTrim} ${prevTrimYear}`;
        } else if (type === 'SEMESTRIEL') {
            const sem = Number(p.semestre || (m <= 6 ? 1 : 2)); // 1..2
            const startMonth = sem === 1 ? 0 : 6;
            startN = toISO(new Date(y, startMonth, 1));
            endN = toISO(new Date(y, startMonth + 6, 0));
            const prevYear = sem === 1 ? y - 1 : y;
            const prevSem = sem === 1 ? 2 : 1;
            const prevStart = prevSem === 1 ? 0 : 6;
            startN1 = toISO(new Date(prevYear, prevStart, 1));
            endN1 = toISO(new Date(prevYear, prevStart + 6, 0));
            labelN = `S${sem} ${y}`;
            labelN1 = `S${prevSem} ${prevYear}`;
        } else if (type === 'ANNUEL') {
            startN = `${y}-01-01`;
            endN = `${y}-12-31`;
            startN1 = `${y - 1}-01-01`;
            endN1 = `${y - 1}-12-31`;
            labelN = `Année ${y}`;
            labelN1 = `Année ${y - 1}`;
        } else {
            // PERSONNALISE ou PRESENTATION_COMITE
            const d1 = parseISO(p.dateDebut || toISO(addDays(new Date(), -29)));
            const d2 = parseISO(p.dateFin || toISO(new Date()));
            const orderedStart = d1 <= d2 ? d1 : d2;
            const orderedEnd = d1 <= d2 ? d2 : d1;
            const durationDays = Math.max(1, Math.round((orderedEnd - orderedStart) / 86400000) + 1);
            const prevEnd = addDays(orderedStart, -1);
            const prevStart = addDays(prevEnd, -(durationDays - 1));
            startN = toISO(orderedStart);
            endN = toISO(orderedEnd);
            startN1 = toISO(prevStart);
            endN1 = toISO(prevEnd);
            labelN = `Du ${formatDateFR(startN)} au ${formatDateFR(endN)}`;
            labelN1 = `Période précédente (${formatDateFR(startN1)} au ${formatDateFR(endN1)})`;
        }

        return { startN, endN, startN1, endN1, labelN, labelN1 };
    }

    // =========================================================================
    // 2. AGRÉGATION MULTI-FEUILLES & CONTRÔLE STRICT DES PÉRIMÈTRES
    // =========================================================================

    function getCurrentUserSafe() {
        try {
            if (globalScope.GAAuth && typeof globalScope.GAAuth.getCurrentUser === 'function') {
                return globalScope.GAAuth.getCurrentUser();
            }
        } catch (e) {}
        return null;
    }

    function isSiegeUserSafe(user) {
        try {
            if (globalScope.GAAuth && typeof globalScope.GAAuth.isSiegeUser === 'function') {
                return globalScope.GAAuth.isSiegeUser(user);
            }
        } catch (e) {}
        return Boolean(user && (user.region === 'SIEGE' || ['ADMIN', 'DIRECTEUR', 'CHEF_SERVICE'].includes(user.role)));
    }

    function chargerAlertesDisponibles(sourceAlertes) {
        if (Array.isArray(sourceAlertes)) return sourceAlertes.slice();
        try {
            if (globalScope.GADatabase && typeof globalScope.GADatabase.readLocalAlerts === 'function') {
                return globalScope.GADatabase.readLocalAlerts() || [];
            }
            if (globalScope.GADBManager && typeof globalScope.GADBManager.lireAlertesLocales === 'function') {
                return globalScope.GADBManager.lireAlertesLocales() || [];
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

        // Sécurité absolue : un utilisateur régional ne peut jamais sortir de sa région
        if (!isSiege && userRegion) {
            if (niveau === 'NATIONAL') niveau = 'REGION';
            region = userRegion;
        }

        const filtered = (alertes || []).filter((a) => {
            if (!a) return false;
            if (niveau === 'CENTRE' && centre) {
                return String(a.centreConcerne || '').toUpperCase() === String(centre).toUpperCase();
            }
            if (niveau === 'REGION' && region) {
                return String(a.regionConcernee || '').toUpperCase() === String(region).toUpperCase();
            }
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
            if (!d) return false;
            return d >= startISO && d <= endISO;
        });
    }

    // =========================================================================
    // 3. COMPILATION COMPLÈTE D'UN LIVRABLE (DONNÉES + N vs N-1 + RÉDACTION AC)
    // =========================================================================

    function compilerLivrable(config) {
        const IA = globalScope.AgentControleurIA;
        if (!IA) throw new Error('Le noyau AgentControleurIA (agent-controleur-ia.js) doit être chargé avant agent-controleur-livrables.js.');

        const cfg = config || {};
        const type = REPORT_TYPES[cfg.type] ? cfg.type : 'MENSUEL';
        const user = cfg.user || getCurrentUserSafe() || { username: 'utilisateur', fonction: 'Contrôleur Permanent', region: 'SIEGE', role: 'CONTROLEUR' };
        const allAlerts = chargerAlertesDisponibles(cfg.alertes);

        // Cas spécial : Dossier d'Alerte Individuel
        if (type === 'DOSSIER_INDIVIDUEL') {
            const fiche = cfg.fiche || allAlerts[0] || {};
            const dupInfo = IA.detecterDoublonsEtRecurrences(fiche, allAlerts);
            const qualite = IA.controlerQualiteFiche(fiche, allAlerts);
            const suivi = IA.evaluerSuiviDeuxiemeControle(fiche, fiche.avisResponsable);
            const historiqueCentre = allAlerts
                .filter((a) => a && a.centreConcerne === fiche.centreConcerne && a.id !== fiche.id)
                .sort((a, b) => String(b.dateAlerte || '').localeCompare(String(a.dateAlerte || '')))
                .slice(0, 10);

            const titre = cfg.titre || `Dossier d'Instruction d'Alerte — ${fiche.centreConcerne || 'Centre'} (${formatDateFR(fiche.dateAlerte)})`;
            const sousTitre = `${fiche.reference || 'Fiche en cours'} · Criticité : ${RISQUE_LABELS[fiche.niveauRisque] || fiche.niveauRisque || 'N/A'} · État : ${ETAT_LABELS[fiche.etatAlerte] || fiche.etatAlerte || 'N/A'}`;
            const syntheseExecutive = `Dossier individuel relatif à l'anomalie « ${fiche.objet || 'Non précisé'} » relevée au centre ${fiche.centreConcerne || 'N/A'} (Région ${fiche.regionConcernee || 'N/A'}) le ${formatDateFR(fiche.dateAlerte)}. Niveau de risque évalué : ${RISQUE_LABELS[fiche.niveauRisque] || fiche.niveauRisque}. Score de contrôle qualité AC : ${qualite.score}/100. Historique du centre : ${dupInfo.statsCentre.totalHistorique} autre(s) alerte(s) recensée(s) dont ${dupInfo.statsCentre.sur90Jours} sur les 90 derniers jours.`;

            const pointsVigilance = [];
            if (dupInfo.recurrences) pointsVigilance.push(dupInfo.recurrences.message);
            if (dupInfo.doublons.length) pointsVigilance.push(`${dupInfo.doublons.length} doublon(s) potentiel(s) détecté(s) dans l'historique récent.`);
            qualite.anomalies.forEach((a) => pointsVigilance.push(`[Qualité ${a.gravite}] ${a.titre} : ${a.detail}`));
            if (pointsVigilance.length === 0) pointsVigilance.push('Fiche conforme aux standards rédactionnels et de cohérence Barid Al-Maghrib.');

            const recommandations = [
                fiche.recommandation || 'Recommandation à compléter.',
                `Aide au suivi (2e contrôle) — ${suivi.decisionLabel} : ${suivi.noteSuivi}`
            ];

            return {
                type,
                typeInfo: REPORT_TYPES[type],
                modePpt: cfg.modePpt || 'FLASH',
                titre,
                sousTitre,
                perimetreLabel: `Centre ${fiche.centreConcerne || 'N/A'} (Région ${fiche.regionConcernee || 'N/A'})`,
                periodeLabel: `Date d'alerte : ${formatDateFR(fiche.dateAlerte)}`,
                periodePrecedenteLabel: `Historique centre (${dupInfo.statsCentre.totalHistorique} alerte(s))`,
                fiche,
                historiqueCentre,
                dupInfo,
                qualite,
                suivi,
                alertesN: [fiche],
                alertesN1: historiqueCentre,
                synthese: {
                    kpi: IA.utils.computeKpis([fiche]),
                    comparatif: null,
                    syntheseExecutive,
                    pointsVigilance,
                    prioritesManageriales: recommandations
                },
                sections: Object.assign({
                    kpiComparatif: true,
                    matrice: false,
                    topZones: false,
                    domaines: false,
                    tableauAlertes: true,
                    recommandations: true
                }, cfg.sections || {}),
                validateur: {
                    username: user.username || 'utilisateur',
                    fonction: user.fonction || user.role || 'Contrôleur Permanent',
                    region: user.region || 'SIEGE',
                    dateValidation: ''
                }
            };
        }

        // Rapports périodiques & Présentation Comité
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

        const typeInfo = REPORT_TYPES[type];
        const titre = cfg.titre || `${typeInfo.shortLabel} — ${scoped.perimetreLabel}`;
        const sousTitre = `${periodes.labelN} · Comparatif automatique vs ${periodes.labelN1}`;

        return {
            type,
            typeInfo,
            modePpt: cfg.modePpt || (type === 'JOURNALIER' ? 'FLASH' : type === 'MENSUEL' || type === 'ANNUEL' ? 'COMPLET' : 'STANDARD'),
            titre,
            sousTitre,
            perimetreLabel: scoped.perimetreLabel,
            periodeLabel: periodes.labelN,
            periodePrecedenteLabel: periodes.labelN1,
            periodes,
            alertesN,
            alertesN1,
            synthese,
            sections: Object.assign({
                kpiComparatif: true,
                matrice: true,
                topZones: true,
                domaines: true,
                tableauAlertes: true,
                recommandations: true
            }, cfg.sections || {}),
            validateur: {
                username: user.username || 'utilisateur',
                fonction: user.fonction || user.role || 'Contrôleur Permanent',
                region: user.region || 'SIEGE',
                dateValidation: ''
            }
        };
    }

    // =========================================================================
    // 4. RENDU HTML INSTITUTIONNEL UNIFIÉ (UTILISÉ POUR WORD .doc ET PDF A4)
    // =========================================================================

    function buildInstitutionalHtml(model, forWord) {
        const s = model.synthese;
        const k = s.kpi;
        const c = s.comparatif;
        const sec = model.sections;
        const v = model.validateur;
        const IA = globalScope.AgentControleurIA;
        const entite = (IA && IA.IDENTITY.entite) || 'Barid Al-Maghrib — Direction Contrôle Générale — Division Contrôle Permanent';

        const kpiRow = (label, valN, valN1, deltaStr) => `
            <tr>
                <td style="font-weight:700;color:#1B365D;">${escapeHtml(label)}</td>
                <td style="text-align:center;font-weight:800;font-size:13pt;color:#0F2744;">${escapeHtml(valN)}</td>
                <td style="text-align:center;color:#475569;">${escapeHtml(valN1)}</td>
                <td style="text-align:center;font-weight:700;color:#1B365D;">${escapeHtml(deltaStr)}</td>
            </tr>`;

        let bodySections = '';

        // 1. Synthèse Exécutive
        bodySections += `
            <div class="doc-section">
                <h2>1. Synthèse Exécutive</h2>
                <div class="exec-box">${escapeHtml(s.syntheseExecutive).replace(/\n/g, '<br>')}</div>
            </div>`;

        // 2. Cas Dossier Individuel : Fiche complète
        if (model.type === 'DOSSIER_INDIVIDUEL' && model.fiche) {
            const f = model.fiche;
            bodySections += `
            <div class="doc-section">
                <h2>2. Détail Intégral de la Fiche d'Alerte</h2>
                <table class="doc-table">
                    <tr><th style="width:28%;">Référence / Date</th><td>${escapeHtml(f.reference || 'En cours')} — ${escapeHtml(formatDateFR(f.dateAlerte))}</td></tr>
                    <tr><th>Région / Centre</th><td>${escapeHtml(f.regionConcernee || '')} — <strong>${escapeHtml(f.centreConcerne || '')}</strong></td></tr>
                    <tr><th>Contrôleur / État / Risque</th><td>${escapeHtml(f.controleur || '')} · <strong>${escapeHtml(ETAT_LABELS[f.etatAlerte] || f.etatAlerte || '')}</strong> · <strong>${escapeHtml(RISQUE_LABELS[f.niveauRisque] || f.niveauRisque || '')}</strong></td></tr>
                    <tr><th>Objet</th><td><strong>${escapeHtml(f.objet || '')}</strong></td></tr>
                    <tr><th>Constat détaillé</th><td>${escapeHtml(f.description || '').replace(/\n/g, '<br>')}</td></tr>
                    <tr><th>Risque identifié</th><td>${escapeHtml(f.risqueIdentifie || '')}</td></tr>
                    <tr><th>Recommandation SMART</th><td>${escapeHtml(f.recommandation || '')}</td></tr>
                    <tr><th>Avis du responsable</th><td>${escapeHtml(f.avisResponsable || 'Aucun avis renseigné à ce stade.')}</td></tr>
                </table>
            </div>`;
        } else if (sec.kpiComparatif) {
            // 2. Tableau KPIs & Comparatifs N vs N-1
            const prev = c ? c.precedent : null;
            bodySections += `
            <div class="doc-section">
                <h2>2. Indicateurs Clés &amp; Comparaison Automatique (N vs N-1)</h2>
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
                        ${kpiRow('Alertes ouvertes sans avis responsable', k.sansAvis, prev ? prev.sansAvis : '—', c ? c.sansAvis.formatted : '—')}
                        ${kpiRow('Centres contrôlés / Couverture parc (140)', `${k.centresUniques} (${k.couvertureParc} %)`, prev ? `${prev.centresUniques} (${prev.couvertureParc} %)` : '—', prev ? `${k.centresUniques - prev.centresUniques >= 0 ? '+' : ''}${k.centresUniques - prev.centresUniques} centre(s)` : '—')}
                    </tbody>
                </table>
            </div>`;
        }

        // 3. Matrice État x Risque
        if (sec.matrice && model.type !== 'DOSSIER_INDIVIDUEL') {
            const m = k.matrice;
            bodySections += `
            <div class="doc-section">
                <h2>3. Matrice Croisée État × Niveau de Risque</h2>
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
                        <tr>
                            <td><strong>Non clôturée</strong></td>
                            <td style="text-align:center;font-weight:800;color:#991B1B;">${m.NON_CLOTUREE.CRITIQUE}</td>
                            <td style="text-align:center;">${m.NON_CLOTUREE.ELEVE}</td>
                            <td style="text-align:center;">${m.NON_CLOTUREE.MOYEN}</td>
                            <td style="text-align:center;">${m.NON_CLOTUREE.FAIBLE}</td>
                            <td style="text-align:center;font-weight:800;">${k.parEtat.NON_CLOTUREE}</td>
                        </tr>
                        <tr>
                            <td><strong>En cours</strong></td>
                            <td style="text-align:center;font-weight:800;color:#991B1B;">${m.EN_COURS.CRITIQUE}</td>
                            <td style="text-align:center;">${m.EN_COURS.ELEVE}</td>
                            <td style="text-align:center;">${m.EN_COURS.MOYEN}</td>
                            <td style="text-align:center;">${m.EN_COURS.FAIBLE}</td>
                            <td style="text-align:center;font-weight:800;">${k.parEtat.EN_COURS}</td>
                        </tr>
                        <tr>
                            <td><strong>Clôturée</strong></td>
                            <td style="text-align:center;">${m.CLOTUREE.CRITIQUE}</td>
                            <td style="text-align:center;">${m.CLOTUREE.ELEVE}</td>
                            <td style="text-align:center;">${m.CLOTUREE.MOYEN}</td>
                            <td style="text-align:center;">${m.CLOTUREE.FAIBLE}</td>
                            <td style="text-align:center;font-weight:800;">${k.parEtat.CLOTUREE}</td>
                        </tr>
                    </tbody>
                </table>
            </div>`;
        }

        // 4. Causes racines / Domaines & Top entités exposées
        if (sec.domaines && k.topDomaines.length > 0 && model.type !== 'DOSSIER_INDIVIDUEL') {
            const rows = k.topDomaines.map((d) => `
                <tr><td>${escapeHtml(d.domaine)}</td><td style="text-align:center;font-weight:700;">${d.total}</td><td style="text-align:center;">${d.part} %</td></tr>
            `).join('');
            bodySections += `
            <div class="doc-section">
                <h2>4. Analyse des Causes Racines (Familles Métier)</h2>
                <table class="doc-table">
                    <thead><tr><th>Domaine métier Barid Al-Maghrib</th><th style="text-align:center;">Nb alertes</th><th style="text-align:center;">Part (%)</th></tr></thead>
                    <tbody>${rows}</tbody>
                </table>
            </div>`;
        }

        if (sec.topZones && k.topCentres.length > 0 && model.type !== 'DOSSIER_INDIVIDUEL') {
            const rows = k.topCentres.map((cItem, idx) => `
                <tr>
                    <td style="text-align:center;font-weight:700;">#${idx + 1}</td>
                    <td><strong>${escapeHtml(cItem.centre)}</strong></td>
                    <td>${escapeHtml(cItem.region)}</td>
                    <td style="text-align:center;font-weight:700;">${cItem.total}</td>
                    <td style="text-align:center;color:#991B1B;font-weight:700;">${cItem.critiques}</td>
                    <td style="text-align:center;">${cItem.ouvertes}</td>
                </tr>`).join('');
            bodySections += `
            <div class="doc-section">
                <h2>5. Top Entités Exposées</h2>
                <table class="doc-table">
                    <thead><tr><th style="text-align:center;">Rang</th><th>Centre</th><th>Région</th><th style="text-align:center;">Total</th><th style="text-align:center;">Critiques</th><th style="text-align:center;">Ouvertes</th></tr></thead>
                    <tbody>${rows}</tbody>
                </table>
            </div>`;
        }

        // 5. Points de vigilance & Recommandations / Plan d'action
        if (sec.recommandations) {
            const vigHtml = (s.pointsVigilance || []).map((x) => `<li>${escapeHtml(x)}</li>`).join('');
            const prioHtml = (s.prioritesManageriales || []).map((x) => `<li>${escapeHtml(x)}</li>`).join('');
            bodySections += `
            <div class="doc-section">
                <h2>Points de Vigilance &amp; Plan d'Action Recommandé</h2>
                <h3 style="color:#991B1B;margin:8px 0 4px;">Points de vigilance</h3>
                <ul>${vigHtml}</ul>
                <h3 style="color:#1B365D;margin:10px 0 4px;">Recommandations &amp; priorités managériales</h3>
                <ul>${prioHtml}</ul>
            </div>`;
        }

        // 6. Tableau détaillé des alertes (ou historique du centre pour Dossier Individuel)
        const listTable = model.type === 'DOSSIER_INDIVIDUEL' ? (model.historiqueCentre || []) : (model.alertesN || []);
        if (sec.tableauAlertes && listTable.length > 0) {
            const tableTitle = model.type === 'DOSSIER_INDIVIDUEL'
                ? 'Historique des Alertes du Même Centre (Analyse de Récurrence)'
                : `Registre Détaillé des Alertes de la Période (${listTable.length})`;
            const rows = listTable.slice(0, 80).map((a) => `
                <tr>
                    <td>${escapeHtml(formatDateFR(a.dateAlerte))}</td>
                    <td>${escapeHtml(a.regionConcernee || '')}</td>
                    <td><strong>${escapeHtml(a.centreConcerne || '')}</strong></td>
                    <td>${escapeHtml(a.objet || '')}</td>
                    <td style="text-align:center;font-weight:700;">${escapeHtml(RISQUE_LABELS[a.niveauRisque] || a.niveauRisque || '')}</td>
                    <td style="text-align:center;">${escapeHtml(ETAT_LABELS[a.etatAlerte] || a.etatAlerte || '')}</td>
                </tr>`).join('');
            bodySections += `
            <div class="doc-section">
                <h2>${escapeHtml(tableTitle)}</h2>
                <table class="doc-table doc-table-compact">
                    <thead><tr><th>Date</th><th>Région</th><th>Centre</th><th>Objet</th><th style="text-align:center;">Risque</th><th style="text-align:center;">État</th></tr></thead>
                    <tbody>${rows}</tbody>
                </table>
            </div>`;
        }

        // Cartouche Visa & Traçabilité officielle obligatoire
        const visaBlock = `
            <div class="visa-box">
                <div class="visa-title">VISA DE VALIDATION HUMAINE &amp; TRAÇABILITÉ OFFICIELLE</div>
                <table class="visa-table">
                    <tr>
                        <td><strong>Source de génération :</strong> Agent Contrôleur IA (AC) — Gestion Des Alertes (GA) V2</td>
                        <td><strong>Périmètre :</strong> ${escapeHtml(model.perimetreLabel)}</td>
                    </tr>
                    <tr>
                        <td><strong>Période &amp; comparatif :</strong> ${escapeHtml(model.periodeLabel)} vs ${escapeHtml(model.periodePrecedenteLabel)}</td>
                        <td><strong>Validé par :</strong> ${escapeHtml(v.username)} (${escapeHtml(v.fonction)} — ${escapeHtml(v.region)})</td>
                    </tr>
                    <tr>
                        <td colspan="2"><strong>Date &amp; heure de validation :</strong> ${escapeHtml(v.dateValidation || formatDateTimeFR(new Date()))} — Document relu, vérifié et approuvé avant diffusion.</td>
                    </tr>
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
    @page { size: A4 portrait; margin: 16mm 14mm 16mm 14mm; }
    body { font-family: 'Calibri', 'Segoe UI', Arial, sans-serif; color: #1E293B; font-size: 10.5pt; line-height: 1.45; margin: 0; padding: ${forWord ? '0' : '18px'}; background: #FFFFFF; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .doc-banner { background: #1B365D; color: #FFFFFF; padding: 16px 20px; border-bottom: 4px solid #D4A017; margin-bottom: 16px; }
    .doc-org { font-size: 8.5pt; font-weight: 700; letter-spacing: 0.7px; color: #F6E05E; text-transform: uppercase; margin-bottom: 4px; }
    .doc-title { font-size: 16pt; font-weight: 800; margin: 2px 0; color: #FFFFFF; }
    .doc-subtitle { font-size: 10pt; color: #E2E8F0; margin: 0; }
    .meta-bar { background: #F1F5F9; border: 1px solid #CBD5E1; padding: 8px 12px; font-size: 9.2pt; margin-bottom: 14px; }
    .doc-section { margin-bottom: 16px; page-break-inside: avoid; }
    h2 { font-size: 12pt; color: #1B365D; border-bottom: 2px solid #D4A017; padding-bottom: 3px; margin: 0 0 8px 0; }
    h3 { font-size: 10.5pt; }
    .exec-box { background: #F8FAFC; border-left: 4px solid #1B365D; padding: 10px 14px; text-align: justify; }
    .doc-table { width: 100%; border-collapse: collapse; font-size: 9.5pt; margin-top: 4px; }
    .doc-table th { background: #1B365D; color: #FFFFFF; padding: 6px 8px; text-align: left; border: 1px solid #1B365D; font-weight: 700; }
    .doc-table td { padding: 6px 8px; border: 1px solid #CBD5E1; vertical-align: top; }
    .doc-table tbody tr:nth-child(even) { background: #F8FAFC; }
    .doc-table-compact td, .doc-table-compact th { font-size: 8.5pt; padding: 4px 6px; }
    ul { margin: 4px 0 6px 18px; padding: 0; }
    li { margin-bottom: 4px; }
    .visa-box { margin-top: 18px; border: 2px solid #1B365D; background: #FFFBEB; padding: 10px 12px; page-break-inside: avoid; }
    .visa-title { font-size: 9.5pt; font-weight: 800; color: #1B365D; border-bottom: 1px solid #D4A017; padding-bottom: 4px; margin-bottom: 6px; letter-spacing: 0.4px; }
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
        <strong>Type de livrable :</strong> ${escapeHtml(model.typeInfo.shortLabel)} &nbsp;|&nbsp;
        <strong>Périmètre :</strong> ${escapeHtml(model.perimetreLabel)} &nbsp;|&nbsp;
        <strong>Produit par :</strong> Agent Contrôleur IA (AC)
    </div>
    ${bodySections}
    ${visaBlock}
</body>
</html>`;
    }

    // =========================================================================
    // 5. EXPORTS NATIFS : WORD (.doc), PDF (A4) & POWERPOINT MODIFIABLE (.pptx)
    // =========================================================================

    function sanitizeFilename(name) {
        return String(name || 'Rapport_AC_GA_V2')
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .replace(/[^a-zA-Z0-9_-]+/g, '_')
            .replace(/^_+|_+$/g, '')
            .slice(0, 70);
    }

    function logExportAudit(model, format) {
        try {
            const db = globalScope.GADatabase || globalScope.GADBManager;
            if (db && typeof db.enregistrerActionHistorique === 'function') {
                db.enregistrerActionHistorique({
                    action: 'EXPORT_RAPPORT_AC',
                    type: 'EXPORT_RAPPORT_AC',
                    objet: model.titre || model.typeInfo.shortLabel,
                    details: `Export ${format} validé — ${model.typeInfo.shortLabel} (${model.perimetreLabel} · ${model.periodeLabel})`,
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
        const stamp = toISO(new Date());
        a.href = url;
        a.download = `${sanitizeFilename(model.titre)}_${stamp}.doc`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1500);
        logExportAudit(model, 'WORD (.doc)');
        return { success: true, format: 'WORD', filename: a.download };
    }

    function exporterPDF(model) {
        model.validateur.dateValidation = formatDateTimeFR(new Date());
        const html = buildInstitutionalHtml(model, false);
        const win = globalScope.open('', '_blank', 'width=980,height=780');
        if (!win) {
            return { success: false, message: "Autorisez l'ouverture des fenêtres pop-up pour générer le PDF." };
        }
        win.document.open();
        win.document.write(html);
        win.document.close();
        win.focus();
        setTimeout(() => {
            try { win.print(); } catch (e) {}
        }, 450);
        logExportAudit(model, 'PDF');
        return { success: true, format: 'PDF' };
    }

    function ensurePptxGenJS() {
        return new Promise((resolve, reject) => {
            if (typeof globalScope.PptxGenJS === 'function') {
                resolve(globalScope.PptxGenJS);
                return;
            }
            if (typeof document === 'undefined') {
                reject(new Error('PptxGenJS requiert un environnement navigateur.'));
                return;
            }
            const existing = document.querySelector('script[data-ac-pptx="1"]');
            if (existing) {
                existing.addEventListener('load', () => resolve(globalScope.PptxGenJS));
                existing.addEventListener('error', () => reject(new Error('Impossible de charger PptxGenJS.')));
                return;
            }
            const sc = document.createElement('script');
            sc.src = PPTXGEN_CDN_URL;
            sc.async = true;
            sc.setAttribute('data-ac-pptx', '1');
            sc.onload = () => {
                if (typeof globalScope.PptxGenJS === 'function') resolve(globalScope.PptxGenJS);
                else reject(new Error('PptxGenJS non disponible après chargement.'));
            };
            sc.onerror = () => reject(new Error('Échec de chargement de la bibliothèque PptxGenJS (vérifiez la connexion internet).'));
            document.head.appendChild(sc);
        });
    }

    async function exporterPowerPoint(model) {
        model.validateur.dateValidation = formatDateTimeFR(new Date());
        const PptxGenJS = await ensurePptxGenJS();
        const pptx = new PptxGenJS();
        pptx.layout = 'LAYOUT_16x9';
        pptx.author = model.validateur.username || 'Agent Contrôleur IA (AC)';
        pptx.company = 'Barid Al-Maghrib — Direction Contrôle Générale';
        pptx.title = model.titre;

        const NAVY = '1B365D';
        const GOLD = 'D4A017';
        const LIGHT = 'F8FAFC';
        const BORDER = 'CBD5E1';
        const RED = '991B1B';
        const DARK = '1E293B';

        const addHeader = (slide, title, subtitle) => {
            slide.background = { color: 'FFFFFF' };
            slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 10, h: 0.78, fill: { color: NAVY } });
            slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0.78, w: 10, h: 0.06, fill: { color: GOLD } });
            slide.addText(title, { x: 0.4, y: 0.1, w: 7.4, h: 0.38, fontSize: 16, bold: true, color: 'FFFFFF', fontFace: 'Calibri' });
            if (subtitle) {
                slide.addText(subtitle, { x: 0.4, y: 0.46, w: 7.4, h: 0.25, fontSize: 9.5, color: 'E2E8F0', fontFace: 'Calibri' });
            }
            slide.addText('BARID AL-MAGHRIB · GA V2 · AC', { x: 7.8, y: 0.24, w: 1.9, h: 0.3, fontSize: 8.5, bold: true, color: 'F6E05E', align: 'right', fontFace: 'Calibri' });
            slide.addText(`Validé par ${model.validateur.username} (${model.validateur.region}) · ${model.validateur.dateValidation}`, {
                x: 0.4, y: 5.3, w: 9.2, h: 0.24, fontSize: 8, color: '64748B', fontFace: 'Calibri'
            });
        };

        const s = model.synthese;
        const k = s.kpi;
        const c = s.comparatif;
        const sec = model.sections;

        // SLIDE 1 : Couverture institutionnelle
        const slide1 = pptx.addSlide();
        slide1.background = { color: NAVY };
        slide1.addShape(pptx.ShapeType.rect, { x: 0, y: 4.95, w: 10, h: 0.12, fill: { color: GOLD } });
        slide1.addText('BARID AL-MAGHRIB — DIRECTION CONTRÔLE GÉNÉRALE\nDIVISION CONTRÔLE PERMANENT', {
            x: 0.6, y: 0.55, w: 8.8, h: 0.65, fontSize: 11, bold: true, color: 'F6E05E', fontFace: 'Calibri'
        });
        slide1.addText(model.titre, {
            x: 0.6, y: 1.45, w: 8.8, h: 1.35, fontSize: 26, bold: true, color: 'FFFFFF', fontFace: 'Calibri', valign: 'middle'
        });
        slide1.addText(model.sousTitre, {
            x: 0.6, y: 2.95, w: 8.8, h: 0.55, fontSize: 13.5, color: 'E2E8F0', fontFace: 'Calibri'
        });
        slide1.addShape(pptx.ShapeType.roundRect, { x: 0.6, y: 3.75, w: 8.8, h: 0.9, fill: { color: '24467A' }, line: { color: GOLD, pt: 1 } });
        slide1.addText(
            `Périmètre : ${model.perimetreLabel}\nProduit avec Agent Contrôleur IA (AC) · Validé par : ${model.validateur.username} (${model.validateur.fonction}) le ${model.validateur.dateValidation}`,
            { x: 0.8, y: 3.85, w: 8.4, h: 0.7, fontSize: 10.5, color: 'FFFFFF', fontFace: 'Calibri' }
        );

        // SLIDE 2 : Synthèse Exécutive & KPIs Clés
        const slide2 = pptx.addSlide();
        addHeader(slide2, 'Synthèse Exécutive & Indicateurs Clés', `${model.perimetreLabel} · ${model.periodeLabel}`);
        const cards = [
            { label: 'TOTAL ALERTES', val: String(k.total), sub: c ? c.volume.formatted : model.periodeLabel, color: NAVY },
            { label: 'CRITIQUES', val: String(k.parRisque.CRITIQUE), sub: `${k.critiquesOuvertes} ouverte(s)`, color: RED },
            { label: 'TAUX DE CLÔTURE', val: `${k.tauxCloture} %`, sub: c ? c.tauxCloture.formatted : `${k.parEtat.CLOTUREE} clôturée(s)`, color: '166534' },
            { label: 'SANS AVIS', val: String(k.sansAvis), sub: `Couverture : ${k.couvertureParc} %`, color: 'B45309' }
        ];
        cards.forEach((cd, idx) => {
            const x = 0.4 + idx * 2.35;
            slide2.addShape(pptx.ShapeType.roundRect, { x, y: 1.05, w: 2.2, h: 1.25, fill: { color: LIGHT }, line: { color: BORDER, pt: 1 } });
            slide2.addShape(pptx.ShapeType.rect, { x, y: 1.05, w: 2.2, h: 0.08, fill: { color: cd.color } });
            slide2.addText(cd.label, { x: x + 0.1, y: 1.18, w: 2.0, h: 0.25, fontSize: 8.5, bold: true, color: '475569', align: 'center' });
            slide2.addText(cd.val, { x: x + 0.1, y: 1.43, w: 2.0, h: 0.48, fontSize: 22, bold: true, color: cd.color, align: 'center' });
            slide2.addText(cd.sub, { x: x + 0.1, y: 1.94, w: 2.0, h: 0.28, fontSize: 8.5, color: '334155', align: 'center' });
        });
        slide2.addShape(pptx.ShapeType.rect, { x: 0.4, y: 2.55, w: 9.2, h: 2.45, fill: { color: LIGHT }, line: { color: NAVY, pt: 1 } });
        slide2.addText('SYNTHÈSE EXÉCUTIVE VALIDÉE', { x: 0.6, y: 2.68, w: 8.8, h: 0.3, fontSize: 11, bold: true, color: NAVY });
        slide2.addText(s.syntheseExecutive, { x: 0.6, y: 3.02, w: 8.8, h: 1.85, fontSize: 11.5, color: DARK, valign: 'top', breakLine: true });

        // SLIDE 3 : Comparatif N vs N-1 (si rapport périodique et section cochée)
        if (sec.kpiComparatif && model.type !== 'DOSSIER_INDIVIDUEL') {
            const slide3 = pptx.addSlide();
            addHeader(slide3, 'Comparaison Automatique N vs N-1', `${model.periodeLabel} vs ${model.periodePrecedenteLabel}`);
            const prev = c ? c.precedent : null;
            const tableRows = [
                [
                    { text: 'Indicateur', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                    { text: model.periodeLabel, options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                    { text: model.periodePrecedenteLabel, options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                    { text: 'Évolution', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } }
                ],
                ['Volume total d\'alertes', String(k.total), prev ? String(prev.total) : '—', c ? c.volume.formatted : '—'],
                ['Alertes Critiques', String(k.parRisque.CRITIQUE), prev ? String(prev.parRisque.CRITIQUE) : '—', c ? c.critiques.formatted : '—'],
                ['Alertes Clôturées', String(k.parEtat.CLOTUREE), prev ? String(prev.parEtat.CLOTUREE) : '—', c ? c.cloturees.formatted : '—'],
                ['Taux de clôture (%)', `${k.tauxCloture} %`, prev ? `${prev.tauxCloture} %` : '—', c ? c.tauxCloture.formatted : '—'],
                ['Alertes sans avis responsable', String(k.sansAvis), prev ? String(prev.sansAvis) : '—', c ? c.sansAvis.formatted : '—'],
                ['Centres contrôlés (/140)', `${k.centresUniques} (${k.couvertureParc} %)`, prev ? `${prev.centresUniques} (${prev.couvertureParc} %)` : '—', prev ? `${k.centresUniques - prev.centresUniques >= 0 ? '+' : ''}${k.centresUniques - prev.centresUniques}` : '—']
            ];
            slide3.addTable(tableRows, { x: 0.4, y: 1.15, w: 9.2, rowH: 0.5, fontSize: 10.5, border: { pt: 1, color: BORDER }, align: 'left' });
        }

        // SLIDE 4 : Matrice État x Risque (si cochée)
        if (sec.matrice && model.type !== 'DOSSIER_INDIVIDUEL') {
            const slide4 = pptx.addSlide();
            addHeader(slide4, 'Matrice Croisée État × Niveau de Risque', model.perimetreLabel);
            const m = k.matrice;
            const matRows = [
                [
                    { text: 'État', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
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
            slide4.addTable(matRows, { x: 0.4, y: 1.25, w: 9.2, rowH: 0.65, fontSize: 12, border: { pt: 1, color: BORDER }, align: 'center' });
        }

        // SLIDE 5 : Causes Racines & Top Entités (avec graphique natif modifiable!)
        if ((sec.domaines || sec.topZones) && model.type !== 'DOSSIER_INDIVIDUEL' && (k.topDomaines.length > 0 || k.topCentres.length > 0)) {
            const slide5 = pptx.addSlide();
            addHeader(slide5, 'Causes Racines & Top Entités Exposées', model.perimetreLabel);
            if (sec.domaines && k.topDomaines.length > 0) {
                const topD = k.topDomaines.slice(0, 6);
                slide5.addChart(pptx.ChartType.bar, [
                    { name: 'Alertes', labels: topD.map((d) => d.domaine.slice(0, 26)), values: topD.map((d) => d.total) }
                ], {
                    x: 0.4, y: 1.1, w: 4.6, h: 3.9, barDir: 'bar',
                    chartColors: [NAVY], showLegend: false, title: 'Répartition par domaine métier', showTitle: true
                });
            }
            if (sec.topZones && k.topCentres.length > 0) {
                const rows = [
                    [
                        { text: 'Centre', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                        { text: 'Total', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                        { text: 'Crit.', options: { bold: true, fill: RED, color: 'FFFFFF', align: 'center' } }
                    ]
                ];
                k.topCentres.slice(0, 7).forEach((ct) => {
                    rows.push([ct.centre.slice(0, 30), String(ct.total), String(ct.critiques)]);
                });
                slide5.addTable(rows, { x: 5.2, y: 1.15, w: 4.4, rowH: 0.45, fontSize: 9.5, border: { pt: 1, color: BORDER } });
            }
        }

        // SLIDE 6 : Points de vigilance & Plan d'action (si cochée)
        if (sec.recommandations) {
            const slide6 = pptx.addSlide();
            addHeader(slide6, "Points de Vigilance & Plan d'Action Recommandé", model.perimetreLabel);
            slide6.addShape(pptx.ShapeType.rect, { x: 0.4, y: 1.1, w: 4.45, h: 3.95, fill: { color: 'FEF2F2' }, line: { color: RED, pt: 1 } });
            slide6.addText('POINTS DE VIGILANCE', { x: 0.55, y: 1.22, w: 4.15, h: 0.3, fontSize: 11, bold: true, color: RED });
            slide6.addText((s.pointsVigilance || []).map((t) => `• ${t}`).join('\n\n'), {
                x: 0.55, y: 1.6, w: 4.15, h: 3.3, fontSize: 10, color: DARK, valign: 'top'
            });

            slide6.addShape(pptx.ShapeType.rect, { x: 5.1, y: 1.1, w: 4.5, h: 3.95, fill: { color: LIGHT }, line: { color: NAVY, pt: 1 } });
            slide6.addText('RECOMMANDATIONS & PRIORITÉS', { x: 5.25, y: 1.22, w: 4.2, h: 0.3, fontSize: 11, bold: true, color: NAVY });
            slide6.addText((s.prioritesManageriales || []).map((t) => `• ${t}`).join('\n\n'), {
                x: 5.25, y: 1.6, w: 4.2, h: 3.3, fontSize: 10, color: DARK, valign: 'top'
            });
        }

        // SLIDE 7 (mode STANDARD / COMPLET ou DOSSIER_INDIVIDUEL) : Focus Alertes Prioritaires
        if (sec.tableauAlertes && model.modePpt !== 'FLASH' && (model.alertesN || []).length > 0) {
            const slide7 = pptx.addSlide();
            addHeader(slide7, 'Focus Alertes Prioritaires de la Période', `${Math.min(8, model.alertesN.length)} alerte(s) affichée(s) sur ${model.alertesN.length}`);
            const sorted = model.alertesN.slice().sort((a, b) => {
                const rank = { CRITIQUE: 4, ELEVE: 3, MOYEN: 2, FAIBLE: 1 };
                return (rank[b.niveauRisque] || 0) - (rank[a.niveauRisque] || 0);
            }).slice(0, 8);
            const rows = [
                [
                    { text: 'Date', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                    { text: 'Centre', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                    { text: 'Objet', options: { bold: true, fill: NAVY, color: 'FFFFFF' } },
                    { text: 'Risque', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } },
                    { text: 'État', options: { bold: true, fill: NAVY, color: 'FFFFFF', align: 'center' } }
                ]
            ];
            sorted.forEach((a) => {
                rows.push([
                    formatDateFR(a.dateAlerte),
                    String(a.centreConcerne || '').slice(0, 22),
                    String(a.objet || '').slice(0, 48),
                    RISQUE_LABELS[a.niveauRisque] || a.niveauRisque || '',
                    ETAT_LABELS[a.etatAlerte] || a.etatAlerte || ''
                ]);
            });
            slide7.addTable(rows, { x: 0.4, y: 1.1, w: 9.2, rowH: 0.44, fontSize: 9, border: { pt: 1, color: BORDER } });
        }

        // SLIDE FINALE : Visa & Gouvernance
        const slideLast = pptx.addSlide();
        addHeader(slideLast, 'Visa de Validation & Traçabilité', 'Gouvernance Humaine Souveraine — Barid Al-Maghrib');
        slideLast.addShape(pptx.ShapeType.roundRect, { x: 0.8, y: 1.35, w: 8.4, h: 3.2, fill: { color: 'FFFBEB' }, line: { color: GOLD, pt: 2 } });
        slideLast.addText(
            `VISA OFFICIEL DE VALIDATION\n\n` +
            `• Source : Agent Contrôleur IA (AC) — Gestion Des Alertes (GA) V2\n` +
            `• Livrable : ${model.typeInfo.shortLabel}\n` +
            `• Périmètre : ${model.perimetreLabel}\n` +
            `• Période comparée : ${model.periodeLabel} vs ${model.periodePrecedenteLabel}\n` +
            `• Validateur : ${model.validateur.username} (${model.validateur.fonction} — ${model.validateur.region})\n` +
            `• Date et heure de validation : ${model.validateur.dateValidation}`,
            { x: 1.1, y: 1.55, w: 7.8, h: 2.8, fontSize: 12, color: NAVY, fontFace: 'Calibri', valign: 'middle' }
        );

        const filename = `${sanitizeFilename(model.titre)}_${toISO(new Date())}.pptx`;
        await pptx.writeFile({ fileName: filename });
        logExportAudit(model, 'POWERPOINT (.pptx)');
        return { success: true, format: 'PPTX', filename };
    }

    // =========================================================================
    // 6. ATELIER MODAL INTERACTIF (4 ÉTAPES + PRÉVISUALISATION & VISA OBLIGATOIRE)
    // =========================================================================

    function ouvrirStudioRapports(options) {
        if (typeof document === 'undefined') return;
        const IA = globalScope.AgentControleurIA;
        if (!IA) {
            alert('Module AgentControleurIA non chargé.');
            return;
        }

        const opts = options || {};
        const user = opts.user || getCurrentUserSafe() || { username: 'utilisateur', fonction: 'Contrôleur Permanent', region: 'SIEGE', role: 'CONTROLEUR' };
        const isSiege = isSiegeUserSafe(user);
        const allAlerts = chargerAlertesDisponibles(opts.alertes);
        const initialType = opts.type && REPORT_TYPES[opts.type] ? opts.type : (opts.fiche ? 'DOSSIER_INDIVIDUEL' : 'MENSUEL');

        // Supprimer un modal existant si déjà ouvert
        const prev = document.getElementById('ac-studio-overlay');
        if (prev) prev.remove();

        const today = toISO(new Date());
        const nowYear = new Date().getFullYear();
        const nowMonth = new Date().getMonth() + 1;
        const regionKeys = Object.keys(IA.CENTRES_PAR_REGION).filter((r) => r !== 'SIEGE');

        const overlay = document.createElement('div');
        overlay.id = 'ac-studio-overlay';
        overlay.className = 'ac-modal-overlay';
        overlay.setAttribute('role', 'dialog');
        overlay.setAttribute('aria-modal', 'true');
        overlay.setAttribute('aria-label', 'Centre de Rapports et Présentations Agent Contrôleur IA');

        overlay.innerHTML = `
        <div class="ac-studio-modal">
            <div class="ac-studio-header">
                <div class="ac-studio-brand">
                    <img src="${escapeHtml(IA.IDENTITY.avatarPath)}" alt="Agent Contrôleur IA" class="ac-avatar-sm">
                    <div>
                        <div class="ac-studio-title">Centre de Rapports &amp; Présentations — Agent Contrôleur IA (AC)</div>
                        <div class="ac-studio-sub">Word (.doc) · PDF · PowerPoint modifiable (.pptx) · Comparatifs N vs N-1 · Validation obligatoire</div>
                    </div>
                </div>
                <button type="button" class="ac-btn-close" id="ac-studio-close" title="Fermer">✕</button>
            </div>

            <div class="ac-stepper">
                <div class="ac-step active" data-step="1"><span>1</span> Sélection du besoin</div>
                <div class="ac-step" data-step="2"><span>2</span> Compilation &amp; N vs N-1</div>
                <div class="ac-step" data-step="3"><span>3</span> Prévisualisation &amp; Édition libre</div>
                <div class="ac-step" data-step="4"><span>4</span> Visa &amp; Génération finale</div>
            </div>

            <div class="ac-studio-body">
                <!-- PANNEAU CONFIGURATION (ÉTAPE 1) -->
                <div id="ac-studio-step1">
                    <div class="ac-form-grid">
                        <div class="ac-field">
                            <label for="ac-rep-type">Type de livrable</label>
                            <select id="ac-rep-type" class="ac-input">
                                ${Object.values(REPORT_TYPES).map((t) => `<option value="${t.id}" ${t.id === initialType ? 'selected' : ''}>${escapeHtml(t.label)}</option>`).join('')}
                            </select>
                            <small id="ac-rep-type-hint" class="ac-hint"></small>
                        </div>

                        <div class="ac-field">
                            <label for="ac-rep-niveau">Périmètre d'analyse ${!isSiege ? '(verrouillé à votre région)' : ''}</label>
                            <select id="ac-rep-niveau" class="ac-input">
                                ${isSiege ? '<option value="NATIONAL" selected>National (Siège &amp; 10 Régions)</option>' : ''}
                                <option value="REGION" ${!isSiege ? 'selected' : ''}>Direction Régionale</option>
                                <option value="CENTRE">Centre spécifique</option>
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

                        <div class="ac-field" id="ac-rep-date-ref-wrap">
                            <label for="ac-rep-date-ref">Date de référence (Jour J / Fin de semaine)</label>
                            <input type="date" id="ac-rep-date-ref" class="ac-input" value="${today}">
                        </div>

                        <div class="ac-field" id="ac-rep-mois-wrap">
                            <label for="ac-rep-mois">Mois (M)</label>
                            <select id="ac-rep-mois" class="ac-input">
                                ${['Janvier','Février','Mars','Avril','Mai','Juin','Juillet','Août','Septembre','Octobre','Novembre','Décembre'].map((mn, i) => `<option value="${i + 1}" ${i + 1 === nowMonth ? 'selected' : ''}>${pad2(i + 1)} — ${mn}</option>`).join('')}
                            </select>
                        </div>

                        <div class="ac-field" id="ac-rep-trim-wrap" style="display:none;">
                            <label for="ac-rep-trim">Trimestre</label>
                            <select id="ac-rep-trim" class="ac-input">
                                <option value="1">T1 (Jan–Mar)</option><option value="2">T2 (Avr–Juin)</option>
                                <option value="3">T3 (Juil–Sep)</option><option value="4" selected>T4 (Oct–Déc)</option>
                            </select>
                        </div>

                        <div class="ac-field" id="ac-rep-sem-wrap" style="display:none;">
                            <label for="ac-rep-sem">Semestre</label>
                            <select id="ac-rep-sem" class="ac-input">
                                <option value="1">S1 (Jan–Juin)</option><option value="2" selected>S2 (Juil–Déc)</option>
                            </select>
                        </div>

                        <div class="ac-field" id="ac-rep-annee-wrap">
                            <label for="ac-rep-annee">Année</label>
                            <input type="number" id="ac-rep-annee" class="ac-input" value="${nowYear}" min="2024" max="2035">
                        </div>

                        <div class="ac-field" id="ac-rep-custom-wrap" style="display:none;">
                            <label>Période personnalisée (Du / Au)</label>
                            <div style="display:flex;gap:8px;">
                                <input type="date" id="ac-rep-debut" class="ac-input" value="${toISO(addDays(new Date(), -29))}">
                                <input type="date" id="ac-rep-fin" class="ac-input" value="${today}">
                            </div>
                        </div>

                        <div class="ac-field" id="ac-rep-ppt-mode-wrap">
                            <label for="ac-rep-ppt-mode">Format de présentation PowerPoint (.pptx)</label>
                            <select id="ac-rep-ppt-mode" class="ac-input">
                                <option value="FLASH">Flash (4–5 slides synthétiques)</option>
                                <option value="STANDARD" selected>Standard (6–8 slides comité)</option>
                                <option value="COMPLET">Complet (8–12 slides direction)</option>
                            </select>
                        </div>
                    </div>

                    <div class="ac-studio-actions">
                        <button type="button" class="ac-btn ac-btn-primary" id="ac-btn-compile">
                            Compiler les données &amp; Prévisualiser (Étape 2 → 3)
                        </button>
                    </div>
                </div>

                <!-- PANNEAU PRÉVISUALISATION, ÉDITION LIBRE & VISA (ÉTAPES 3 & 4) -->
                <div id="ac-studio-preview" style="display:none;">
                    <div class="ac-preview-toolbar">
                        <button type="button" class="ac-btn ac-btn-ghost" id="ac-btn-back-step1">← Modifier les paramètres</button>
                        <span class="ac-badge-info" id="ac-preview-meta-pill"></span>
                    </div>

                    <div class="ac-preview-kpi-grid" id="ac-preview-kpis"></div>

                    <div class="ac-edit-block">
                        <div class="ac-field">
                            <label for="ac-edit-titre">Titre du document (modifiable librement)</label>
                            <input type="text" id="ac-edit-titre" class="ac-input">
                        </div>
                        <div class="ac-field">
                            <label for="ac-edit-synthese">Synthèse exécutive rédigée par AC (modifiable librement)</label>
                            <textarea id="ac-edit-synthese" class="ac-textarea" rows="4"></textarea>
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
                    </div>

                    <div class="ac-sections-check">
                        <strong>Sections &amp; tableaux à inclure dans l'export :</strong>
                        <label><input type="checkbox" id="ac-sec-kpi" checked> KPIs &amp; Comparatifs N vs N-1</label>
                        <label><input type="checkbox" id="ac-sec-matrice" checked> Matrice État × Risque</label>
                        <label><input type="checkbox" id="ac-sec-domaines" checked> Causes racines (Domaines)</label>
                        <label><input type="checkbox" id="ac-sec-top" checked> Top entités exposées</label>
                        <label><input type="checkbox" id="ac-sec-recos" checked> Vigilance &amp; Plan d'action</label>
                        <label><input type="checkbox" id="ac-sec-table" checked> Tableau détaillé des alertes</label>
                    </div>

                    <div class="ac-visa-panel">
                        <div class="ac-visa-head">Étape 4 — Validation Humaine Obligatoire avant tout Export</div>
                        <label class="ac-visa-check">
                            <input type="checkbox" id="ac-visa-confirm">
                            <span>Je confirme avoir relu, vérifié et validé ce livrable en tant que <strong>${escapeHtml(user.username)}</strong> (${escapeHtml(user.fonction || user.role)} — ${escapeHtml(user.region)}). Mon visa figurera officiellement sur le document généré.</span>
                        </label>
                        <div class="ac-export-buttons">
                            <button type="button" class="ac-btn ac-btn-word" id="ac-export-word" disabled>Valider &amp; Générer Word (.doc)</button>
                            <button type="button" class="ac-btn ac-btn-pdf" id="ac-export-pdf" disabled>Valider &amp; Générer PDF</button>
                            <button type="button" class="ac-btn ac-btn-ppt" id="ac-export-ppt" disabled>Valider &amp; Générer PowerPoint (.pptx)</button>
                        </div>
                        <div id="ac-export-status" class="ac-export-status"></div>
                    </div>
                </div>
            </div>
        </div>`;

        document.body.appendChild(overlay);

        const elType = overlay.querySelector('#ac-rep-type');
        const elHint = overlay.querySelector('#ac-rep-type-hint');
        const elNiveau = overlay.querySelector('#ac-rep-niveau');
        const elRegionWrap = overlay.querySelector('#ac-rep-region-wrap');
        const elRegion = overlay.querySelector('#ac-rep-region');
        const elCentreWrap = overlay.querySelector('#ac-rep-centre-wrap');
        const elCentre = overlay.querySelector('#ac-rep-centre');
        const elDateRefWrap = overlay.querySelector('#ac-rep-date-ref-wrap');
        const elMoisWrap = overlay.querySelector('#ac-rep-mois-wrap');
        const elTrimWrap = overlay.querySelector('#ac-rep-trim-wrap');
        const elSemWrap = overlay.querySelector('#ac-rep-sem-wrap');
        const elAnneeWrap = overlay.querySelector('#ac-rep-annee-wrap');
        const elCustomWrap = overlay.querySelector('#ac-rep-custom-wrap');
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

        function syncVisibility() {
            const t = elType.value;
            const info = REPORT_TYPES[t];
            elHint.textContent = info ? `${info.comparaisonDesc} — ${info.usage}` : '';

            const niv = elNiveau.value;
            elRegionWrap.style.display = niv === 'NATIONAL' ? 'none' : '';
            elCentreWrap.style.display = niv === 'CENTRE' ? '' : 'none';
            if (niv === 'CENTRE') populateCentres();

            elDateRefWrap.style.display = (t === 'JOURNALIER' || t === 'HEBDOMADAIRE') ? '' : 'none';
            elMoisWrap.style.display = (t === 'MENSUEL') ? '' : 'none';
            elTrimWrap.style.display = (t === 'TRIMESTRIEL') ? '' : 'none';
            elSemWrap.style.display = (t === 'SEMESTRIEL') ? '' : 'none';
            elAnneeWrap.style.display = (t === 'MENSUEL' || t === 'TRIMESTRIEL' || t === 'SEMESTRIEL' || t === 'ANNUEL') ? '' : 'none';
            elCustomWrap.style.display = (t === 'PERSONNALISE' || t === 'PRESENTATION_COMITE') ? '' : 'none';
        }

        elType.addEventListener('change', syncVisibility);
        elNiveau.addEventListener('change', syncVisibility);
        elRegion.addEventListener('change', populateCentres);
        syncVisibility();

        function applyEditsToModel() {
            if (!compiledModel) return;
            compiledModel.titre = overlay.querySelector('#ac-edit-titre').value.trim() || compiledModel.titre;
            compiledModel.synthese.syntheseExecutive = overlay.querySelector('#ac-edit-synthese').value.trim();
            compiledModel.synthese.pointsVigilance = overlay.querySelector('#ac-edit-vigilance').value
                .split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
            compiledModel.synthese.prioritesManageriales = overlay.querySelector('#ac-edit-recos').value
                .split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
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
                niveau: elNiveau.value,
                region: elRegion.value,
                centre: elCentre.value,
                dateRef: overlay.querySelector('#ac-rep-date-ref').value,
                mois: overlay.querySelector('#ac-rep-mois').value,
                trimestre: overlay.querySelector('#ac-rep-trim').value,
                semestre: overlay.querySelector('#ac-rep-sem').value,
                annee: overlay.querySelector('#ac-rep-annee').value,
                dateDebut: overlay.querySelector('#ac-rep-debut').value,
                dateFin: overlay.querySelector('#ac-rep-fin').value,
                modePpt: overlay.querySelector('#ac-rep-ppt-mode').value,
                fiche: opts.fiche || null,
                alertes: allAlerts,
                user
            });

            // Remplir l'écran de prévisualisation & édition libre
            const k = compiledModel.synthese.kpi;
            const c = compiledModel.synthese.comparatif;
            overlay.querySelector('#ac-preview-meta-pill').textContent = `${compiledModel.perimetreLabel} · ${compiledModel.periodeLabel} vs ${compiledModel.periodePrecedenteLabel}`;
            overlay.querySelector('#ac-preview-kpis').innerHTML = `
                <div class="ac-kpi-card"><div class="ac-kpi-lbl">Total alertes</div><div class="ac-kpi-val">${k.total}</div><div class="ac-kpi-delta">${c ? escapeHtml(c.volume.formatted) : 'Fiche ciblée'}</div></div>
                <div class="ac-kpi-card ac-kpi-red"><div class="ac-kpi-lbl">Critiques (ouvertes)</div><div class="ac-kpi-val">${k.parRisque.CRITIQUE} (${k.critiquesOuvertes})</div><div class="ac-kpi-delta">${c ? escapeHtml(c.critiques.formatted) : '—'}</div></div>
                <div class="ac-kpi-card ac-kpi-green"><div class="ac-kpi-lbl">Taux de clôture</div><div class="ac-kpi-val">${k.tauxCloture} %</div><div class="ac-kpi-delta">${c ? escapeHtml(c.tauxCloture.formatted) : '—'}</div></div>
                <div class="ac-kpi-card ac-kpi-amber"><div class="ac-kpi-lbl">Sans avis</div><div class="ac-kpi-val">${k.sansAvis}</div><div class="ac-kpi-delta">Parc : ${k.couvertureParc} %</div></div>`;

            overlay.querySelector('#ac-edit-titre').value = compiledModel.titre;
            overlay.querySelector('#ac-edit-synthese').value = compiledModel.synthese.syntheseExecutive;
            overlay.querySelector('#ac-edit-vigilance').value = (compiledModel.synthese.pointsVigilance || []).join('\n');
            overlay.querySelector('#ac-edit-recos').value = (compiledModel.synthese.prioritesManageriales || []).join('\n');

            visaCheck.checked = false;
            btnWord.disabled = true;
            btnPdf.disabled = true;
            btnPpt.disabled = true;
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

        visaCheck.addEventListener('change', () => {
            const ok = visaCheck.checked;
            btnWord.disabled = !ok;
            btnPdf.disabled = !ok;
            btnPpt.disabled = !ok;
            setStepActive(ok ? 4 : 3);
        });

        btnWord.addEventListener('click', () => {
            applyEditsToModel();
            const res = exporterWord(compiledModel);
            exportStatus.textContent = res.success ? `✓ Document Word validé et téléchargé : ${res.filename}` : (res.message || 'Erreur export Word');
        });

        btnPdf.addEventListener('click', () => {
            applyEditsToModel();
            const res = exporterPDF(compiledModel);
            exportStatus.textContent = res.success ? '✓ Aperçu PDF A4 ouvert — choisissez « Enregistrer au format PDF » dans la boîte d\'impression.' : (res.message || 'Erreur export PDF');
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

        // Si un dossier individuel est demandé directement depuis une fiche, lancer la compilation immédiatement !
        if (opts.autoCompile && opts.fiche) {
            overlay.querySelector('#ac-btn-compile').click();
        }
    }

    const api = {
        REPORT_TYPES,
        calculerPeriodes,
        filtrerParPerimetre,
        compilerLivrable,
        buildInstitutionalHtml,
        exporterWord,
        exporterPDF,
        exporterPowerPoint,
        ouvrirStudioRapports
    };

    if (typeof module !== 'undefined' && module.exports) {
        module.exports = api;
    }
    if (globalScope) {
        globalScope.AgentControleurLivrables = api;
    }
})(typeof window !== 'undefined' ? window : (typeof global !== 'undefined' ? global : this));
