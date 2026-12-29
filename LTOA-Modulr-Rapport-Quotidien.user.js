// ==UserScript==
// @name         LTOA Modulr - Rapport Quotidien
// @namespace    https://github.com/BiggerThanTheMall/tampermonkey-ltoa
// @version      5.10.3
// @description  Génération automatique du rapport d’activité quotidien dans Modulr
// @author       LTOA Assurances
// @match        https://courtage.modulr.fr/*
// @exclude      https://courtage.modulr.fr/fr/intranet/edm/preview/document/*
// @exclude      https://courtage.modulr.fr/fr/intranet/edm/display/Client/*
// @exclude      https://courtage.modulr.fr/fr/scripts/sent_emails/sent_emails_frame.php?sent_email_id*
// @run-at       document-end
// @grant        GM_xmlhttpRequest
// @grant        GM_openInTab
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_registerMenuCommand
// @connect      courtage.modulr.fr
//
// @updateURL    https://raw.githubusercontent.com/BiggerThanTheMall/G-n-re-un-rapport-d-activit-quotidien-complet-emails-t-ches-journalisation-vulgaris-e-/main/LTOA-Modulr-Rapport-Quotidien.user.js
// @downloadURL  https://raw.githubusercontent.com/BiggerThanTheMall/G-n-re-un-rapport-d-activit-quotidien-complet-emails-t-ches-journalisation-vulgaris-e-/main/LTOA-Modulr-Rapport-Quotidien.user.js
// ==/UserScript==

(function() {
    'use strict';


    // ============================================
    // CONFIGURATION
    // ============================================
    const CONFIG = {
        // Pour créer le webhook Teams :
        // 1. Ouvrir Teams > Canal "GENERAL LTOA"
        // 2. Clic droit sur le canal > "Connecteurs"
        // 3. Chercher "Incoming Webhook" > Configurer
        // 4. Donner un nom (ex: "Rapport LTOA") > Créer
        // 5. Copier l'URL générée et la coller ici :
        TEAMS_WEBHOOK_URL: '',

        DEBUG: false,
        DELAY_BETWEEN_REQUESTS: 240,
        DELAY_EMAIL_BODY: 260,
        MAX_PAGES_TO_CHECK: 100,

        // Configuration Aircall
        AIRCALL_ENABLED: true,
        AIRCALL_TIMEOUT: 900000, // jusqu'à 15 minutes si de nombreux appels sont enrichis
    };

    // ============================================
    // DATE SÉLECTIONNÉE POUR LE RAPPORT
    // ============================================
    let SELECTED_REPORT_DATE = null; // Format: DD/MM/YYYY ou null pour aujourd'hui
    let REPORT_NOTES = '';

    // ============================================
    // MAPPING DES UTILISATEURS
    // ============================================
    const USER_MAP = {
        'Doryan KALAH': { taskValue: 'user_id:33', logValue: '33', emailFilter: 'Doryan KALAH' },
        'Eddy KALAH': { taskValue: 'user_id:23', logValue: '23', emailFilter: 'Eddy KALAH' },
        'Ghais Kalah': { taskValue: 'user_id:24', logValue: '24', emailFilter: 'Ghais Kalah' },
        'GHAIS KALAH': { taskValue: 'user_id:24', logValue: '24', emailFilter: 'Ghais Kalah' },
        'Jake CASIMIR': { taskValue: 'user_id:28', logValue: '28', emailFilter: 'Jake CASIMIR' },
        'Louli VULLIOD-PIN': { taskValue: 'user_id:36', logValue: '36', emailFilter: 'Louli VULLIOD-PIN' },
        'Nadia KALAH': { taskValue: 'user_id:22', logValue: '22', emailFilter: 'Nadia KALAH' },
        'Sheana KRIEF': { taskValue: 'user_id:2', logValue: '2', emailFilter: 'Sheana KRIEF' },
        'Youness OUACHBAB': { taskValue: 'user_id:39', logValue: '39', emailFilter: 'Youness OUACHBAB' },
        'Faicel BEN LASWED': { taskValue: 'user_id:32', logValue: '32', emailFilter: 'Faicel BEN LASWED' },
        'Inssaf CHOUAOUA': { taskValue: 'user_id:25', logValue: '25', emailFilter: 'Inssaf CHOUAOUA' },
        'Wesley DAUX': { taskValue: 'user_id:29', logValue: '29', emailFilter: 'Wesley DAUX' },
    };

    // ============================================
    // TRADUCTIONS POUR VULGARISATION
    // ============================================
    const TRANSLATIONS = {
        // Noms de tables
        tables: {
            'Tâches': 'Tâches',
            'Tasks': 'Tâches',
            'Emails envoyés': 'Emails',
            'sent_emails': 'Emails',
            'Clients': 'Clients',
            'clients': 'Clients',
            'Prospects': 'Prospects',
            'Contrats': 'Contrats',
            'contracts': 'Contrats',
            'Sinistres': 'Sinistres',
            'claims': 'Sinistres',
            'Devis': 'Devis',
            'estimates': 'Devis',
        },

        // Noms de champs techniques -> noms lisibles
        fields: {
            // Identité
            'name': 'Nom',
            'first_name': 'Prénom',
            'firstname': 'Prénom',
            'last_name': 'Nom',
            'lastname': 'Nom',
            'title': 'Civilité',
            'civility': 'Civilité',
            'birth_date': 'Date de naissance',
            'birthdate': 'Date de naissance',
            'birth_country': 'Pays de naissance',
            'birth_location': 'Lieu de naissance',
            'birth_place': 'Lieu de naissance',
            'nationality': 'Nationalité',

            // Coordonnées
            'email': 'Email',
            'phone': 'Téléphone',
            'phone_1': 'Téléphone 1',
            'phone_2': 'Téléphone 2',
            'mobile': 'Mobile',
            'mobile_phone': 'Téléphone mobile',
            'fax': 'Fax',
            'address': 'Adresse',
            'address_1': 'Adresse',
            'address_2': 'Complément adresse',
            'postal_code': 'Code postal',
            'zip_code': 'Code postal',
            'city': 'Ville',
            'country': 'Pays',

            // Coordonnées bancaires
            'iban': 'IBAN',
            'bic': 'BIC',
            'bank_name': 'Banque',
            'bank_domiciliation': 'Domiciliation bancaire',
            'bank_account_holder': 'Titulaire du compte',

            // Statuts et dates système
            'status': 'Statut',
            'client_status': 'Statut client',
            'creation_date': 'Date de création',
            'last_update': 'Dernière modification',
            'last_update_user_id': 'Modifié par (ID)',
            'creation_user_id': 'Créé par (ID)',

            // Devis
            'estimate_id': 'N° Devis',
            'input_date': 'Date de saisie',
            'validity_date': 'Date de validité',
            'expiry_date': 'Date d\'expiration',
            'expiration_date': 'Date d\'expiration',
            'product_type_id': 'Type de produit',
            'product_id': 'Produit',
            'company_id': 'Compagnie',
            'premium': 'Prime',
            'total_amount': 'Montant total',
            'commission': 'Commission',
            'office_id': 'Bureau',
            'firm_id': 'Cabinet',
            'bank_account_id': 'Compte bancaire',
            'client_id': 'Client (ID)',
            'referent_user_id': 'Gestionnaire référent',
            'client_communications_recipient': 'Destinataire communications',

            // Contrats
            'policy_id': 'N° Contrat',
            'ref': 'Référence',
            'reference': 'Référence',
            'effective_date': 'Date d\'effet',
            'start_date': 'Date de début',
            'end_date': 'Date de fin',
            'renewal_date': 'Date de renouvellement',
            'expiration_date': 'Date d\'expiration',
            'expiration_detail': 'Détail expiration',
            'displayed_in_extranet': 'Visible sur extranet',
            'beneficiaries': 'Bénéficiaires',
            'end_date_annual_declaration': 'Fin déclaration annuelle',
            'deducted_commissions': 'Commissions déduites',
            'business_type': 'Type d\'affaire',
            'application_fee_calculation_source': 'Source calcul frais',
            'application_fee_on_premium_per_type': 'Frais sur prime par type',
            'claim_payment_external': 'Paiement sinistre externe',
            'update_guarantee_from_index': 'MAJ garantie depuis index',

            // Sinistres
            'claim_id': 'N° Sinistre',
            'claim_date': 'Date du sinistre',
            'declaration_date': 'Date de déclaration',
            'closing_date': 'Date de clôture',
            'trouble_ticket': 'N° Dossier',
            'client_reference': 'Référence client',
            'guarantee_id': 'Garantie',
            'comment': 'Commentaire',

            // Tâches
            'task_id': 'N° Tâche',
            'task_type': 'Type de tâche',
            'event_type': 'Type d\'événement',
            'due_date': 'Date d\'échéance',
            'priority': 'Priorité',
            'recipient': 'Destinataire',
            'creator': 'Créateur',
            'description': 'Description',
            'content': 'Contenu',
            'origin': 'Origine',
            'notes': 'Notes',

            // Emails
            'subject': 'Objet',
            'body': 'Contenu',
            'to': 'Destinataire',
            'from': 'Expéditeur',
            'cc': 'Copie',
            'bcc': 'Copie cachée',
            'attachments': 'Pièces jointes',
            'email_origin': 'Origine de l\'email',
        },

        // Valeurs de champs -> valeurs lisibles
        values: {
            // Booléens
            'yes': 'Oui',
            'no': 'Non',
            'true': 'Oui',
            'false': 'Non',
            '1': 'Oui',
            '0': 'Non',

            // Statuts devis
            'current': 'En cours',
            'pricing': 'En tarification',
            'delivered': 'Remis',
            'pending_parts': 'Attente pièces',
            'pending_approval': 'Attente approbation',
            'deferred': 'Différé',
            'lost': 'Perdu',
            'transformed': 'Transformé',
            'subscription': 'En souscription',
            'underwriting': 'En souscription',
            'in_subscription': 'En souscription',
            'accepted': 'Accepté',
            'refused': 'Refusé',
            'expired': 'Expiré',
            'canceled': 'Annulé',
            'cancelled': 'Annulé',
            'waiting': 'En attente',
            'validated': 'Validé',

            // Statuts contrat
            'active': 'Actif',
            'inactive': 'Inactif',
            'suspended': 'Suspendu',
            'terminated': 'Résilié',
            'renewed': 'Renouvelé',
            'in_force': 'En vigueur',
            '10': 'En vigueur',

            // Statuts sinistre
            'open': 'Ouvert',
            'closed': 'Clôturé',
            'in_progress': 'En cours',
            '4': 'En cours de traitement',

            // Destinataires communications
            'client': 'Client',
            'producer': 'Apporteur',
            'manager': 'Gestionnaire',

            // Priorités
            'high': 'Haute',
            'normal': 'Normale',
            'low': 'Basse',

            // Statuts tâche
            'pending': 'En attente',
            'finished': 'Terminée',

            // Pays
            'FRANCE': 'France',
            'France': 'France',

            // Origines
            'automatic': 'Automatique',
            'manual': 'Manuel',
            'system': 'Système',
        }
    };

    // ============================================
    // VULGARISATEUR DE LOGS
    // ============================================
    const LogVulgarizer = {
        // Générer un résumé vulgarisé d'une entrée de log
        vulgarize(entry) {
            const action = entry.actionRaw || entry.action;
            const table = entry.table || entry.tableRaw;
            const entityName = entry.entityName || '';
            const changes = entry.changes || [];

            // Déterminer l'icône et le verbe selon l'action
            let icon = '📝';
            let verb = '';

            if (action.includes('Insertion')) {
                icon = '✨';
                verb = this.getCreationVerb(table);
            } else if (action.includes('Mise à jour')) {
                icon = '✏️';
                verb = this.getUpdateVerb(table);
            } else if (action.includes('Suppression')) {
                icon = '🗑️';
                verb = this.getDeleteVerb(table);
            }

            // Construire le titre vulgarisé
            let title = `${icon} ${verb}`;
            if (entityName && entityName !== 'N/A') {
                title += ` : ${entityName}`;
            }

            // Résumer les changements importants
            const summary = this.summarizeChanges(changes, table, action);

            return {
                icon,
                title,
                summary,
                details: this.formatChangesForDisplay(changes)
            };
        },

        getCreationVerb(table) {
            const verbs = {
                'Clients': 'Nouveau client créé',
                'Client': 'Nouveau client créé',
                'Devis': 'Nouveau devis créé',
                'Contrats': 'Nouveau contrat souscrit',
                'Sinistres': 'Nouveau sinistre déclaré',
            };
            return verbs[table] || `Création ${table}`;
        },

        getUpdateVerb(table) {
            const verbs = {
                'Clients': 'Fiche client modifiée',
                'Client': 'Fiche client modifiée',
                'Devis': 'Devis mis à jour',
                'Contrats': 'Contrat modifié',
                'Sinistres': 'Sinistre mis à jour',
            };
            return verbs[table] || `Mise à jour ${table}`;
        },

        getDeleteVerb(table) {
            const verbs = {
                'Clients': 'Client supprimé',
                'Devis': 'Devis supprimé',
                'Contrats': 'Contrat supprimé',
                'Sinistres': 'Sinistre supprimé',
            };
            return verbs[table] || `Suppression ${table}`;
        },

        summarizeChanges(changes, table, action) {
            if (!changes || changes.length === 0) {
                if (action.includes('Insertion')) {
                    return 'Nouvelle entrée créée';
                }
                return '';
            }

            // Filtrer les champs système
            const systemFields = ['last_update', 'last_update_user_id', 'creation_date', 'creation_user_id', 'id'];
            const meaningfulChanges = changes.filter(c => !systemFields.includes(c.fieldRaw));

            if (meaningfulChanges.length === 0) return '';

            // Générer un résumé intelligent
            const summaryParts = [];
            const processedCategories = new Set();

            for (const change of meaningfulChanges) {
                const field = change.fieldRaw;
                const newVal = change.newValueRaw || change.newValue || '';
                const oldVal = change.oldValueRaw || change.oldValue || '';

                // Grouper par catégorie pour éviter répétitions
                if ((field.includes('address') || field === 'city' || field === 'postal_code' || field === 'country') && !processedCategories.has('address')) {
                    summaryParts.push('📍 Adresse modifiée');
                    processedCategories.add('address');
                } else if ((field.includes('iban') || field.includes('bic') || field.includes('bank')) && !processedCategories.has('bank')) {
                    summaryParts.push('🏦 Coordonnées bancaires');
                    processedCategories.add('bank');
                } else if (field === 'status') {
                    const translatedNew = Utils.translateValue(newVal);
                    summaryParts.push(`📊 Statut → ${translatedNew}`);
                } else if (field === 'comment' && !processedCategories.has('comment')) {
                    summaryParts.push('💬 Commentaire ajouté');
                    processedCategories.add('comment');
                } else if (!processedCategories.has(field) && summaryParts.length < 3) {
                    const fieldName = Utils.translateField(field);
                    if (oldVal === '-' || oldVal === '' || String(oldVal).startsWith('Taille')) {
                        summaryParts.push(`${fieldName} renseigné`);
                    } else {
                        summaryParts.push(`${fieldName} modifié`);
                    }
                    processedCategories.add(field);
                }
            }

            // Limiter et indiquer si plus de changements
            if (meaningfulChanges.length > 3 && summaryParts.length >= 3) {
                return summaryParts.slice(0, 2).join(' • ') + ` (+${meaningfulChanges.length - 2} autres)`;
            }
            return summaryParts.join(' • ');
        },

        formatChangesForDisplay(changes) {
            if (!changes || changes.length === 0) return [];

            const systemFields = ['last_update', 'last_update_user_id', 'creation_date', 'creation_user_id'];

            return changes
                .filter(c => !systemFields.includes(c.fieldRaw))
                .map(c => ({
                    field: Utils.translateField(c.fieldRaw),
                    oldValue: Utils.translateValue(c.oldValueRaw || c.oldValue),
                    newValue: Utils.translateValue(c.newValueRaw || c.newValue)
                }));
        }
    };


    // ============================================
    // UTILITAIRES
    // ============================================
    const Utils = {
        log: (msg, data = null) => {
            if (CONFIG.DEBUG) {
                console.log(`[LTOA-Report] ${msg}`, data || '');
            }
        },

        // Retourne la date du rapport (sélectionnée ou aujourd'hui)
        getTodayDate: () => {
            // Si une date est sélectionnée, l'utiliser
            if (SELECTED_REPORT_DATE) {
                return SELECTED_REPORT_DATE;
            }
            // Sinon, date du jour
            const today = new Date();
            const day = String(today.getDate()).padStart(2, '0');
            const month = String(today.getMonth() + 1).padStart(2, '0');
            const year = today.getFullYear();
            return `${day}/${month}/${year}`;
        },

        // Retourne la date réelle d'aujourd'hui (pour comparaisons)
        getRealTodayDate: () => {
            const today = new Date();
            const day = String(today.getDate()).padStart(2, '0');
            const month = String(today.getMonth() + 1).padStart(2, '0');
            const year = today.getFullYear();
            return `${day}/${month}/${year}`;
        },

        // Retourne J-1 par rapport à la date du rapport
        getYesterdayFromReportDate: () => {
            let baseDate;
            if (SELECTED_REPORT_DATE) {
                // Parser la date sélectionnée DD/MM/YYYY
                const parts = SELECTED_REPORT_DATE.split('/');
                baseDate = new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
            } else {
                baseDate = new Date();
            }
            baseDate.setDate(baseDate.getDate() - 1);
            const day = String(baseDate.getDate()).padStart(2, '0');
            const month = String(baseDate.getMonth() + 1).padStart(2, '0');
            const year = baseDate.getFullYear();
            return `${day}/${month}/${year}`;
        },

        // Convertir DD/MM/YYYY en objet Date
        parseDate: (dateStr) => {
            if (!dateStr) return null;
            const parts = dateStr.split('/');
            if (parts.length !== 3) return null;
            return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
        },

        // Nettoyer le texte (enlever les \r\n\t, balises HTML, entités, caractères spéciaux)
        cleanText: (text) => {
            if (!text) return '';

            let result = text;

            // Étape 1: Convertir les balises de saut de ligne en marqueur temporaire
            result = result.replace(/<br\s*\/?>/gi, '[[NEWLINE]]');
            result = result.replace(/<\/p>/gi, '[[NEWLINE]]');
            result = result.replace(/<\/div>/gi, '[[NEWLINE]]');
            result = result.replace(/<\/li>/gi, '[[NEWLINE]]');

            // Étape 2: Supprimer toutes les autres balises HTML
            result = result.replace(/<[^>]+>/g, '');

            // Étape 3: Décoder les entités HTML
            result = result.replace(/&nbsp;/g, ' ');
            result = result.replace(/&amp;/g, '&');
            result = result.replace(/&lt;/g, '<');
            result = result.replace(/&gt;/g, '>');
            result = result.replace(/&quot;/g, '"');
            result = result.replace(/&#0*39;/g, "'"); // &#39; ou &#039;
            result = result.replace(/&apos;/g, "'");
            result = result.replace(/&#0*34;/g, '"'); // &#34; ou &#034;
            result = result.replace(/&#(\d+);/g, (match, dec) => String.fromCharCode(parseInt(dec)));
            result = result.replace(/&#x([0-9a-f]+);/gi, (match, hex) => String.fromCharCode(parseInt(hex, 16)));

            // Étape 4: Nettoyer les séquences d'échappement littérales (comme dans le texte "\n")
            // Ces patterns apparaissent quand le texte contient littéralement \n, \r, \t
            result = result.replace(/\\r\\n/g, '[[NEWLINE]]');
            result = result.replace(/\\n\\r/g, '[[NEWLINE]]');
            result = result.replace(/\\r/g, '[[NEWLINE]]');
            result = result.replace(/\\n/g, '[[NEWLINE]]');
            result = result.replace(/\\t/g, ' ');

            // Étape 5: Nettoyer les vrais caractères de contrôle
            result = result.replace(/\r\n/g, '[[NEWLINE]]');
            result = result.replace(/\n\r/g, '[[NEWLINE]]');
            result = result.replace(/\r/g, '[[NEWLINE]]');
            result = result.replace(/\n/g, '[[NEWLINE]]');
            result = result.replace(/\t/g, ' ');

            // Étape 6: Supprimer les caractères de contrôle et non-imprimables
            result = result.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');

            // Étape 7: Restaurer les sauts de ligne
            result = result.replace(/\[\[NEWLINE\]\]/g, '\n');

            // Étape 8: Normaliser les espaces et sauts de ligne
            result = result.replace(/\n{3,}/g, '\n\n');  // Max 2 sauts de ligne consécutifs
            result = result.replace(/[ \t]+/g, ' ');     // Espaces multiples -> 1 espace
            result = result.replace(/^ +/gm, '');        // Espaces en début de ligne
            result = result.replace(/ +$/gm, '');        // Espaces en fin de ligne
            result = result.replace(/\n +\n/g, '\n\n');  // Lignes avec seulement des espaces

            return result.trim();
        },

        cleanRichText: (text) => {
            if (!text) return '';

            let value = String(text)
                .replace(/\\r\\n/g, '\n')
                .replace(/\\n/g, '\n')
                .replace(/\\r/g, '\n')
                .replace(/\\t/g, ' ')
                .replace(/\\\//g, '/');

            // Certaines notes Modulr sont encodées plusieurs fois :
            // &amp;#x20; -> &#x20; -> espace. On décode jusqu'à stabilisation.
            const decoder = document.createElement('textarea');
            for (let i = 0; i < 5; i++) {
                const before = value;
                decoder.innerHTML = value;
                value = decoder.value;
                value = value
                    .replace(/&#x([0-9a-f]+);/gi, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
                    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)));
                if (value === before) break;
            }

            value = value
                .replace(/<br\s*\/?>/gi, '\n')
                .replace(/<\/p>/gi, '\n')
                .replace(/<\/div>/gi, '\n')
                .replace(/<\/li>/gi, '\n')
                .replace(/<li[^>]*>/gi, '• ')
                .replace(/<[^>]+>/g, '')
                .replace(/&nbsp;/gi, ' ');

            // Dernier passage après suppression des balises.
            for (let i = 0; i < 3; i++) {
                const before = value;
                decoder.innerHTML = value;
                value = decoder.value;
                if (value === before) break;
            }

            return value
                .replace(/\\t/g, ' ')
                .replace(/\r\n/g, '\n')
                .replace(/\r/g, '\n')
                .replace(/[\u00a0\u2000-\u200b\u202f\u205f\u3000\ufeff]/g, ' ')
                .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '')
                .replace(/[ \t]+/g, ' ')
                .replace(/ *\n */g, '\n')
                .replace(/\n{3,}/g, '\n\n')
                .trim();
        },

        normalizeUserName: (value) => {
            return String(value || '')
                .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                .toLowerCase()
                .replace(/[-_.,'’]/g, ' ')
                .replace(/\s+/g, ' ')
                .trim();
        },

        resolveUserKey: (value) => {
            const canon = v => Utils.normalizeUserName(v).split(' ').filter(Boolean).sort().join(' ');
            const target = canon(value);
            if (!target.includes(' ')) return null;
            const matches = Object.keys(USER_MAP).filter(name => canon(name) === target);
            return new Set(matches.map(key => USER_MAP[key].logValue)).size === 1 ? matches[0] : null;
        },

        getConnectedUser: () => {
            const users = Object.keys(USER_MAP);
            const names = [...document.querySelectorAll('.connectedUser .app_header_user_name')];
            const legacy = document.querySelector('.connectedUser span.tooltip');
            const candidates = names.length ? names.map(n=>n.textContent) :
                [legacy?.getAttribute('title'),legacy?.getAttribute('oldtitle'),legacy?.textContent];
            const matches = new Set(candidates.map(Utils.resolveUserKey).filter(Boolean));
            if (matches.size === 1) return [...matches][0];

            // Dernier recours manuel, avec la même résolution robuste.
            Utils.log('Utilisateur non détecté, demande manuelle');
            const uniqueUsers = users.filter((u, i, arr) =>
                arr.findIndex(x => Utils.normalizeUserName(x) === Utils.normalizeUserName(u)) === i
            );
            const choice = prompt(`Utilisateur non détecté.\n\nQui êtes-vous ?\n${uniqueUsers.join('\n')}`);
            if (choice) {
                const resolved = Utils.resolveUserKey(choice);
                if (resolved) {
                    Utils.log('Utilisateur choisi:', resolved);
                    return resolved;
                }
            }

            return 'Utilisateur inconnu';
        },

        getUserData: (name) => {
            const userKey = Utils.resolveUserKey(name);
            if (!userKey || !USER_MAP[userKey]) {
                throw new Error(`Collaborateur Modulr non reconnu : "${name}". Aucun rapport n'a été généré pour éviter d'utiliser les données d'un autre utilisateur.`);
            }
            return USER_MAP[userKey];
        },

        delay: (ms) => new Promise(resolve => setTimeout(resolve, ms)),

        fetchPage: (url) => {
            return new Promise((resolve, reject) => {
                GM_xmlhttpRequest({
                    method: 'GET',
                    url: url,
                    timeout: 35000,
                    ontimeout: () => reject(new Error('Délai de réponse dépassé')),
                    onload: (response) => {
                        if (response.status === 200 && (!response.finalUrl || new URL(response.finalUrl,url).origin===location.origin) && !/<input[^>]*type=["']password["']/i.test(response.responseText||'')) {
                            resolve(response.responseText);
                        } else {
                            reject(new Error(`HTTP ${response.status}`));
                        }
                    },
                    onerror: (error) => reject(error)
                });
            });
        },

        rememberFilter: async (url, selector, pattern) => {
            const page=Utils.parseHTML(await Utils.fetchPage(url));
            const form=page.querySelector(selector)?.closest('form');
            if(!form)throw new Error('Formulaire de filtre introuvable');
            const fields=new URLSearchParams();
            for(const e of form.querySelectorAll('input[name],select[name]')){
                const name=e.getAttribute('name');
                if(!pattern.test(name)||e.disabled||e.type==='password')continue;
                if(e.matches('input[type="checkbox"],input[type="radio"]')&&!e.checked)continue;
                if(e.matches('select[multiple]')){
                    for(const option of e.options)if(option.selected)fields.append(name,option.value);
                }else fields.append(name,e.value);
            }
            return fields;
        },

        // Requête POST (pour les formulaires comme UsersLogsList)
        fetchPagePost: (url, data) => {
            return new Promise((resolve, reject) => {
                GM_xmlhttpRequest({
                    method: 'POST',
                    url: url,
                    timeout: 35000,
                    ontimeout: () => reject(new Error('Délai de réponse dépassé')),
                    headers: {
                        'Content-Type': 'application/x-www-form-urlencoded'
                    },
                    data: data,
                    onload: (response) => {
                        if (response.status === 200 && (!response.finalUrl || new URL(response.finalUrl,url).origin===location.origin) && !/<input[^>]*type=["']password["']/i.test(response.responseText||'')) {
                            resolve(response.responseText);
                        } else {
                            reject(new Error(`HTTP ${response.status}`));
                        }
                    },
                    onerror: (error) => reject(error)
                });
            });
        },

        parseHTML: (html) => {
            const parser = new DOMParser();
            return parser.parseFromString(html, 'text/html');
        },

        // Traduire un nom de champ
        translateField: (field) => {
            return TRANSLATIONS.fields[field] || field;
        },

        // Traduire une valeur
        translateValue: (value) => {
            if (value === null || value === undefined || value === '-') return '-';
            let strValue = String(value).trim();
            // Nettoyer les balises HTML si présentes
            if (strValue.includes('<') && strValue.includes('>')) {
                strValue = Utils.cleanText(strValue);
            }
            // Décoder les entités HTML
            strValue = strValue.replace(/&#0*39;/g, "'").replace(/&#0*34;/g, '"').replace(/&amp;/g, '&');
            return TRANSLATIONS.values[strValue] || TRANSLATIONS.values[strValue.toLowerCase()] || strValue;
        },

        // Traduire un nom de table
        translateTable: (table) => {
            return TRANSLATIONS.tables[table] || table;
        },

        // Tronquer un texte
        truncate: (text, maxLength = 100) => {
            if (!text) return '';
            if (text.length <= maxLength) return text;
            return text.substring(0, maxLength) + '...';
        },

        // Échapper HTML
        escapeHtml: (text) => {
            if (!text) return '';
            const div = document.createElement('div');
            div.textContent = text;
            return div.innerHTML;
        }
    };

    // ============================================
    // CACHE DES NOMS DE CLIENTS
    // ============================================
    const ClientCache = {
        cache: {},

        async getClientName(clientId) {
            if (!clientId || clientId === '-') return null;

            // Vérifier le cache
            if (this.cache[clientId]) {
                return this.cache[clientId];
            }

            try {
                const url = `https://courtage.modulr.fr/fr/scripts/clients/clients_card.php?id=${clientId}`;
                const html = await Utils.fetchPage(url);
                const doc = Utils.parseHTML(html);

                // Chercher le nom du client dans la page
                // Généralement dans un h1 ou un élément avec le nom
                let name = null;

                // Essayer différents sélecteurs
                const nameSelectors = [
                    'h1',
                    '.client_name',
                    '.entity_name',
                    '#client_name',
                    'span.font_size_higher'
                ];

                for (const selector of nameSelectors) {
                    const el = doc.querySelector(selector);
                    if (el && el.textContent.trim()) {
                        name = el.textContent.trim();
                        break;
                    }
                }

                // Alternative: chercher prénom + nom
                if (!name) {
                    const firstName = doc.querySelector('input[name="first_name"], #first_name');
                    const lastName = doc.querySelector('input[name="last_name"], #last_name');
                    const companyName = doc.querySelector('input[name="company_name"], #company_name');

                    if (companyName && companyName.value) {
                        name = companyName.value;
                    } else if (firstName || lastName) {
                        name = [
                            firstName?.value || '',
                            lastName?.value || ''
                        ].filter(Boolean).join(' ');
                    }
                }

                if (name) {
                    this.cache[clientId] = name;
                    return name;
                }

                return null;
            } catch (error) {
                Utils.log(`Erreur récupération client ${clientId}:`, error);
                return null;
            }
        }
    };

    // ============================================
    // COLLECTEUR D'EMAILS ENVOYÉS
    // ============================================
    const EmailsSentCollector = {
        async collect(connectedUser, updateLoader) {
            Utils.log('Collecte des emails envoyés...');
            const results = [];
            const reportDate = Utils.getTodayDate(); // Date du rapport (peut être dans le passé)
            const reportDateObj = Utils.parseDate(reportDate);

            let currentPage = 1;
            let hasMorePages = true;
            let emailCount = 0;
            let foundReportDateEmails = false;
            let passedReportDate = false; // True quand on a dépassé la date du rapport (emails plus anciens)

            try {
                while (hasMorePages && currentPage <= CONFIG.MAX_PAGES_TO_CHECK && !passedReportDate) {
                    updateLoader(`Emails envoyés - Page ${currentPage}...`);

                    // URL des emails envoyés
                    const url = `https://courtage.modulr.fr/fr/scripts/emails/emails_list.php?sent_email_page=${currentPage}#entity_menu_emails=1`;
                    const html = await Utils.fetchPage(url);
                    const doc = Utils.parseHTML(html);

                    // Les lignes principales sont s_main_XXXX (pas e_main_)
                    const emailRows = doc.querySelectorAll('tr[id^="s_main_"]');

                    Utils.log(`Page ${currentPage}: ${emailRows.length} emails trouvés`);

                    if (emailRows.length === 0) {
                        if(!/Emails envoyés\s*\(0\)/i.test(doc.body?.textContent||''))warnReport('Liste des mails envoyés non reconnue');
                        hasMorePages = false;
                        break;
                    }

                    for (const row of emailRows) {
                        // Récupérer toutes les cellules td avec data-sent_email_id
                        const cells = row.querySelectorAll('td[data-sent_email_id]');
                        if (cells.length < 3) continue;

                        // 1ère cellule = Date
                        const dateCell = cells[0];
                        const dateSpan = dateCell.querySelector('span.middle_fade');
                        const dateText = dateSpan ? dateSpan.textContent.trim() : '';

                        // Extraire la date au format DD/MM/YYYY
                        const dateMatch = dateText.match(/(\d{2}\/\d{2}\/\d{4})/);
                        const emailDate = dateMatch ? dateMatch[1] : '';
                        const emailDateObj = Utils.parseDate(emailDate);

                        // Extraire l'heure au format HH:MM
                        const timeMatch = dateText.match(/(\d{1,2}):(\d{2})/);
                        const emailTime = timeMatch ? `${timeMatch[1].padStart(2, '0')}:${timeMatch[2]}` : '';

                        Utils.log(`Email date: "${emailDate}", reportDate: "${reportDate}"`);

                        // Comparer les dates
                        if (emailDateObj && reportDateObj) {
                            // Si l'email est APRÈS la date du rapport → continuer (pas encore arrivé)
                            if (emailDateObj > reportDateObj) {
                                Utils.log(`  Email plus récent que ${reportDate}, on continue...`);
                                continue;
                            }

                            // Si l'email est à la date du rapport → collecter
                            if (emailDate === reportDate) {
                                foundReportDateEmails = true;
                                emailCount++;

                                // ID de l'email
                                const emailId = dateCell.getAttribute('data-sent_email_id');

                                if(!emailId || results.some(e=>e.id===emailId))continue;
                                // 3ème cellule = Destinataire (index 2)
                                const toCell = cells[2];
                                const toSpan = toCell.querySelector('span.middle_fade');
                                const toEmail = toSpan ? toSpan.textContent.trim() : 'N/A';

                                // Objet - dans la ligne de détails s_details_XXXX
                                const detailsRow = doc.querySelector(`#s_details_${emailId}`);
                                let subject = 'N/A';
                                if (detailsRow) {
                                    const subjectTd = detailsRow.querySelector('td[data-sent_email_id]');
                                    if (subjectTd) {
                                        subject = subjectTd.textContent.trim();
                                    }
                                }

                                // Pièce jointe
                                const hasAttachment = !!row.querySelector('.fa-paperclip');

                                // Récupérer le corps de l'email
                                updateLoader(`Lecture email ${emailCount}...`);
                                const body = await this.getEmailBody(emailId);
                                await Utils.delay(CONFIG.DELAY_EMAIL_BODY);

                                results.push({
                                    id: emailId,
                                    date: dateText,
                                    time: emailTime,
                                    toEmail: toEmail,
                                    subject: subject,
                                    body: body,
                                    hasAttachment: hasAttachment
                                });

                                Utils.log(`Email collecté: ${emailId} -> ${toEmail} | ${subject}`);
                            }
                            // Si l'email est AVANT la date du rapport → on a dépassé, arrêter
                            else if (emailDateObj < reportDateObj) {
                                Utils.log(`Email ${emailDate} antérieur à ${reportDate}, arrêt`);
                                passedReportDate = true;
                                break;
                            }
                        }
                    }

                    // Vérifier pagination - continuer tant qu'on n'a pas dépassé la date du rapport
                    const nextPageLink = doc.querySelector(`a[href*="sent_email_page=${currentPage + 1}"]`);
                    if (!nextPageLink || emailRows.length === 0 || passedReportDate) {
                        hasMorePages = false;
                    } else {
                        currentPage++;
                        await Utils.delay(CONFIG.DELAY_BETWEEN_REQUESTS);
                    }
                }

                Utils.log(`Total: ${results.length} emails envoyés pour le ${reportDate}`);
            } catch (error) {
                warnReport('Mails envoyés partiels');
            }

            return results;
        },

        async getEmailBody(emailId) {
            try {
                // Le contenu de l'email est dans une iframe: sent_emails_frame.php
                const url = `https://courtage.modulr.fr/fr/scripts/sent_emails/sent_emails_frame.php?sent_email_id=${emailId}`;
                Utils.log(`Récupération corps email ${emailId} depuis iframe: ${url}`);

                const html = await Utils.fetchPage(url);
                Utils.log(`HTML iframe reçu (500 chars): ${html.substring(0, 500)}`);

                // Le contenu de l'iframe est directement le corps de l'email
                // Nettoyer le HTML pour extraire le texte
                const doc = Utils.parseHTML(html);

                // Chercher le body ou le contenu principal
                const body = doc.body || doc.querySelector('body');
                if (body) {
                    // Nettoyer le texte
                    let text = body.innerHTML || '';
                    text = text
                        .replace(/<br\s*\/?>/gi, '\n')
                        .replace(/<\/p>/gi, '\n')
                        .replace(/<\/div>/gi, '\n')
                        .replace(/<[^>]+>/g, '')
                        .replace(/&nbsp;/g, ' ')
                        .replace(/&amp;/g, '&')
                        .replace(/&lt;/g, '<')
                        .replace(/&gt;/g, '>')
                        .replace(/&quot;/g, '"')
                        .replace(/&#39;/g, "'")
                        .replace(/\n{3,}/g, '\n\n')
                        .trim();

                    if (text && text.length > 10) {
                        Utils.log(`Corps email ${emailId} trouvé (${text.length} chars): ${text.substring(0, 100)}...`);
                        return text;
                    }
                }

                // Fallback: extraire tout le texte du HTML avec regex
                let fallbackText = html
                    .replace(/<script[^>]*>[\s\S]*?<\/script>/gi, '')
                    .replace(/<style[^>]*>[\s\S]*?<\/style>/gi, '')
                    .replace(/<br\s*\/?>/gi, '\n')
                    .replace(/<\/p>/gi, '\n')
                    .replace(/<\/div>/gi, '\n')
                    .replace(/<[^>]+>/g, '')
                    .replace(/&nbsp;/g, ' ')
                    .replace(/&amp;/g, '&')
                    .replace(/\n{3,}/g, '\n\n')
                    .trim();

                if (fallbackText && fallbackText.length > 10) {
                    Utils.log(`Corps email ${emailId} trouvé via fallback (${fallbackText.length} chars)`);
                    return fallbackText;
                }

                Utils.log(`Aucun corps trouvé pour email ${emailId}`);
                return '';
            } catch (error) {
                Utils.log('Erreur lecture corps email:', error);
                return '';
            }
        }
    };

  // ============================================
    // COLLECTEUR D'EMAILS AFFECTÉS (v4.8.2 - POST+GET)
    // ============================================
    const EmailsAffectedCollector = {
        async collect(connectedUser, updateLoader, classifiedIds=null) {
            const results=[], reportDate=Utils.getTodayDate();
            const MAX_PAGES=20, base='https://courtage.modulr.fr/fr/scripts/emails/emails_list.php';
            let previous, changed=false, evidence=0, rowsChecked=0;
            try {
                previous=await Utils.rememberFilter(base,'select[name="assigned_to"]',/^(?:emails_filters\[|assigned_to$|mailbox_id$)/);
                previous.set('action','filter');
                const q=new URLSearchParams({'action':'filter','emails_filters[show_associated_emails]':'1','mailbox_id':'all'});
                updateLoader('Lecture des classements de la boîte…');
                changed=true;
                await Utils.fetchPagePost(base,q.toString());
                const fingerprints=new Set();
                for(let page=1;page<=MAX_PAGES;page++){
                    updateLoader('Classements · page '+page);
                    const doc=Utils.parseHTML(await Utils.fetchPage(base+'?email_page='+page));
                    if(!doc.querySelector('input[name="emails_filters[show_associated_emails]"]')?.checked)throw new Error('Filtre des mails traités inactif');
                    const emailRows=[...doc.querySelectorAll('tr[id^="e_main_"]')];
                    if(!emailRows.length)break;
                    const key=emailRows.map(r=>r.id).join(',');
                    if(fingerprints.has(key))throw new Error('Pagination des mails répétée');
                    fingerprints.add(key);
                    rowsChecked+=emailRows.length;
                    for (const row of emailRows) {
                        const emailId = row.id.replace('e_main_', '');

                        let affectedTo = '';
                        let affectedDate = '';
                        let affectedBy = '';

                        // Un même mail peut avoir plusieurs historiques d'affectation.
                        // Il faut donc parcourir TOUTES les traces et non s'arrêter à la première.
                        const connectedUserKey = Utils.resolveUserKey(connectedUser);
                        if (!connectedUserKey) continue;

                        const affectationEvents = [];
                        const hiddenSpans = row.querySelectorAll('span.hidden, .email_association_history, [title*="Affecté à"]');
                        for (const span of hiddenSpans) {
                            const txt = (span.title || span.textContent || '').replace(/\s+/g, ' ').trim();
                            const regex = /Affecté\s+à\s+(.+?)\s+par\s+(.+?)\s+le\s+(\d{2}\/\d{2}\/\d{4})/gi;
                            let match;
                            while ((match = regex.exec(txt)) !== null) {
                                affectationEvents.push({
                                    to: match[1].trim(),
                                    by: match[2].trim(),
                                    date: match[3]
                                });
                            }
                        }

                        // On compte ce mail si AU MOINS UNE affectation à une fiche
                        // a été effectuée par le collaborateur le jour du rapport.
                        evidence+=affectationEvents.length;
                        const matchingEvent = affectationEvents.find(event =>
                            event.date === reportDate &&
                            Utils.resolveUserKey(event.by) === connectedUserKey
                        );

                        if (!matchingEvent) continue;

                        affectedTo = matchingEvent.to;
                        affectedBy = matchingEvent.by;
                        affectedDate = matchingEvent.date;

                        const dateTimeSpan = row.querySelector('span[id^="e_datetime_"]');
                        let emailTime = '';
                        if (dateTimeSpan) {
                            const timeMatch = dateTimeSpan.textContent.match(/(\d{1,2}:\d{2})/);
                            if (timeMatch) emailTime = timeMatch[1];
                        }

                        const fromSpan = row.querySelector('span[id^="e_from_"]');
                        const fromText = fromSpan ? fromSpan.textContent.trim() : 'N/A';

                        let fromEmail = '';
                        const emailInput = row.querySelector('input.association_email_email');
                        if (emailInput) fromEmail = emailInput.value;

                        let subject = 'N/A';
                        const subjectInput = row.querySelector('input.association_email_subject');
                        if (subjectInput && subjectInput.value) subject = subjectInput.value;

                        if (!results.find(r => r.id === emailId)) {
                            results.push({
                                id: emailId,
                                date: affectedDate,
                                time: emailTime,
                                from: fromText,
                                fromEmail: fromEmail,
                                subject: subject,
                                affectedTo: affectedTo,
                                hasAttachment: !!row.querySelector('.fa-paperclip')
                            });
                        }
                    }
                    // Le journal couvre la journée entière, y compris les classements de messages anciens.
                    if(classifiedIds && [...classifiedIds].every(id=>results.some(m=>m.id===id)))break;
                    const next=doc.querySelector('a[href*="?email_page='+(page+1)+'"], a[href*="&email_page='+(page+1)+'"]');
                    if(!next)break;
                    if(page===MAX_PAGES)warnReport('Mails classés · contrôle des 20 premières pages');
                    await Utils.delay(110);
                }
                if(rowsChecked&&!evidence&&(!classifiedIds||classifiedIds.size))warnReport('Historique des classements non identifié');
                if(classifiedIds&&[...classifiedIds].some(id=>!results.some(m=>m.id===id)))warnReport('Certains classements figurent uniquement dans le journal');
            } catch(error) {
                warnReport('Mails classés · '+error.message);
            } finally {
                if(changed)try{await Utils.fetchPagePost(base,previous.toString());}
                catch{warnReport('Vérifier le filtre Traités de la boîte');}
            }
            return results;
        }
    };

    // ============================================
    // COLLECTEUR NOMBRE D'EMAILS EN ATTENTE
    // ============================================
    // Récupère le nombre d'emails assignés (en attente) pour l'utilisateur
    // depuis la liste des utilisateurs dans le menu d'affectation
    const PendingEmailsCollector = {
        normalizeName(value) {
            return Utils.normalizeUserName(value);
        },

        async collect(connectedUser, updateLoader) {
            Utils.log('=== COLLECTE EMAILS EN ATTENTE ===');
            Utils.log('Utilisateur recherché:', connectedUser);

            try {
                if (typeof updateLoader === 'function') updateLoader('Récupération emails en attente...');

                const connectedUserKey = Utils.resolveUserKey(connectedUser);
                if (!connectedUserKey) {
                    Utils.log('Utilisateur non reconnu pour le compteur emails:', connectedUser);
                    return null;
                }

                const url = 'https://courtage.modulr.fr/fr/scripts/emails/emails_list.php?email_page=1';
                const html = await Utils.fetchPage(url);
                const doc = Utils.parseHTML(html);

                // Le compteur de l'onglet n'est personnel qu'avec le filtre du compte, sans autre restriction.
                const assignee=doc.querySelector('select[name="assigned_to"]'), form=assignee?.closest('form');
                const selected=assignee?.value===Utils.getUserData(connectedUser).logValue;
                const inbox=doc.querySelector('.entity_menu_item_0')?.textContent?.trim().match(/^Emails reçus\s*\(\s*(\d+)\s*\)$/i);
                const generic=form&&!Array.from(form.querySelectorAll('input[type="checkbox"],input[type="text"],select[multiple]')).some(e=>e.checked||e.type!=='checkbox'&&e.value?.trim());
                const box=form?.querySelector('select[name="mailbox_id"]')?.value;
                if(selected&&inbox&&generic&&box==='all')return Number(inbox[1]);
                // Priorité aux vrais liens d'affectation Modulr, comme dans la version
                // qui fonctionnait avant la refonte. Fallback élargi si le markup varie.
                let candidates = Array.from(doc.querySelectorAll('a[href*="emails/assign"]'));
                if (!candidates.length) {
                    candidates = Array.from(doc.querySelectorAll('a, button, li, span'))
                        .filter(el => /\(\s*\d+\s*\)\s*$/.test((el.textContent || '').trim()));
                }

                for (const el of candidates) {
                    const text = (el.textContent || '').replace(/\s+/g, ' ').trim();
                    const match = text.match(/^(.+?)\s*\(\s*(\d+)\s*\)\s*$/);
                    if (!match) continue;

                    const candidateUserKey = Utils.resolveUserKey(match[1]);
                    if (candidateUserKey && candidateUserKey === connectedUserKey) {
                        const count = parseInt(match[2], 10) || 0;
                        Utils.log(`✓ ${match[1].trim()} : ${count} emails actuellement affectés`);
                        return count;
                    }
                }

                Utils.log('Compteur email utilisateur introuvable pour:', connectedUser);
                return null;
            } catch (error) {
                Utils.log('Erreur collecte emails en attente:', error);
                return null;
            }
        }
    };
    // ============================================
    // COLLECTEUR D'APPELS AIRCALL
    // ============================================
    // Accès Aircall sécurisé via un relais serveur : aucun secret dans Tampermonkey.
    const AircallCollector = {
        lastStatus: { state: 'not_started', source: null, message: '' },
        API_ROOT: 'https://aircallmodulr.netlify.app',

        request(path) {
            return new Promise((resolve, reject) => {
                const controller = new AbortController();
                const timer = setTimeout(() => controller.abort(), 30000);
                fetch(`${this.API_ROOT}${path}`, {
                    method: 'GET', mode: 'cors', credentials: 'omit',
                    headers: { Accept: 'application/json' }, signal: controller.signal
                }).then(async response => {
                    clearTimeout(timer);
                    let body = null;
                    try { body = await response.json(); } catch (_) {}
                    if (response.ok && body) resolve(body);
                    else reject(new Error(body?.error || `Aircall HTTP ${response.status}`));
                }).catch(error => {
                    clearTimeout(timer);
                    reject(new Error(error?.name === 'AbortError' ? 'Délai API Aircall dépassé' : 'Connexion API Aircall impossible'));
                });
            });
        },

        normalizeName(value) {
            return String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                .toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
        },

        async findUserId(userName) {
            const aliases = {
                'Doryan KALAH': 'Doryan Kalah', 'Eddy KALAH': 'Eddy Kalah',
                'Ghais Kalah': 'Ghais Kalah', 'GHAIS KALAH': 'Ghais Kalah',
                'Jake CASIMIR': 'Jake CASIMIR', 'Louli VULLIOD-PIN': 'Louli VULLIOD',
                'Nadia KALAH': 'Nadia Kalah', 'Youness OUACHBAB': 'Youness OUACHBAB',
                'Sheana KRIEF': 'Sheana KRIEF'
            };
            const wanted = this.normalizeName(aliases[userName] || userName);
            for (let page = 1; page <= 250; page++) {
                const payload = await this.request(`/api/report/users?per_page=50&page=${page}`);
                const user = (payload.users || []).find(item => this.normalizeName(item.name) === wanted);
                if (user) return user.id;
                if (!payload.meta?.next_page_link) break;
            }
            throw new Error(`Collaborateur Aircall introuvable : ${userName}`);
        },

        dateRange(dateStr) {
            const [day, month, year] = String(dateStr).split('/').map(Number);
            if (!day || !month || !year) throw new Error('Date Aircall invalide');
            return {
                from: Math.floor(new Date(year, month - 1, day, 0, 0, 0).getTime() / 1000),
                to: Math.floor(new Date(year, month - 1, day + 1, 0, 0, 0).getTime() / 1000) - 1
            };
        },

        async insight(callId, endpoint) {
            await Utils.delay(650);
            try {
                return await this.request(`/api/report/calls/${encodeURIComponent(callId)}/${encodeURIComponent(endpoint)}`);
            } catch (error) {
                Utils.log(`Aircall ${endpoint} indisponible pour ${callId}: ${error.message}`);
                return null;
            }
        },

        async collectDirect(connectedUser, reportDate, updateLoader) {
            const userId = await this.findUserId(connectedUser);
            const range = this.dateRange(reportDate);
            const calls = [], seen = new Set();
            for (let page = 1; page <= 250; page++) {
                updateLoader(`Aircall : page ${page}...`);
                const q = new URLSearchParams({
                    user_id: String(userId), from: String(range.from), to: String(range.to),
                    order: 'asc', per_page: '50', fetch_contact: 'true', page: String(page)
                });
                const payload = await this.request(`/api/report/calls?${q.toString()}`);
                for (const call of payload.calls || []) {
                    if (seen.has(call.id)) continue;
                    seen.add(call.id);
                    const contact = call.contact?.first_name || call.contact?.last_name
                        ? [call.contact.first_name, call.contact.last_name].filter(Boolean).join(' ')
                        : (call.contact?.name || call.raw_digits || 'Inconnu');
                    calls.push({
                        id: call.id,
                        type: call.direction === 'inbound' ? 'entrant' : 'sortant',
                        user: call.user?.name || connectedUser,
                        contact,
                        phone: call.raw_digits || '',
                        durationSeconds: Number(call.duration) || 0,
                        duration: `${Math.floor((Number(call.duration) || 0) / 60)}m ${(Number(call.duration) || 0) % 60}s`,
                        time: call.started_at ? new Date(call.started_at * 1000).toLocaleTimeString('fr-FR', {hour:'2-digit', minute:'2-digit'}) : '',
                        answered: Boolean(call.answered_at),
                        missedReason: call.missed_call_reason || null,
                        tags: (call.tags || []).map(tag => tag.name).filter(Boolean),
                        summary: (call.comments || []).map(item => item.content).filter(Boolean).join(' — ') || null,
                        source: 'api'
                    });
                }
                if (!payload.meta?.next_page_link) break;
            }

            const answered = calls.filter(call => call.answered);
            for (let index = 0; index < answered.length; index++) {
                const call = answered[index];
                updateLoader(`Analyses Aircall ${index + 1}/${answered.length}...`);
                const summaryPayload = await this.insight(call.id, 'summary');
                const sentimentPayload = await this.insight(call.id, 'sentiments');
                const topicsPayload = await this.insight(call.id, 'topics');
                const actionsPayload = await this.insight(call.id, 'action_items');
                const transcriptPayload = await this.insight(call.id, 'transcription');
                const externalSentiment = sentimentPayload?.sentiment?.participants?.find(p => p.type === 'external')?.value
                    || sentimentPayload?.sentiment?.participants?.[0]?.value || null;
                const moodMap = { POSITIVE: 'Positif', NEGATIVE: 'Négatif', NEUTRAL: 'Neutre' };
                const utterances = transcriptPayload?.transcription?.content?.utterances || [];
                call.summary = summaryPayload?.summary?.content || call.summary || null;
                call.mood = moodMap[String(externalSentiment || '').toUpperCase()] || externalSentiment || null;
                call.topics = Array.isArray(topicsPayload?.topic?.content) ? topicsPayload.topic.content : [];
                call.actionItems = (actionsPayload?.action_items || []).map(item => typeof item === 'string' ? item : item?.content).filter(Boolean);
                call.transcript = utterances.map(item => {
                    const speaker = item.participant_type === 'internal' ? 'Collaborateur' : (item.participant_type === 'external' ? 'Interlocuteur' : 'Autre');
                    return `${speaker} : ${item.text || ''}`;
                }).filter(line => !line.endsWith(': ')).join('\n');
                call.transcriptLanguage = transcriptPayload?.transcription?.content?.language || null;
            }
            return calls;
        },

        async collect(connectedUser, reportDate, updateLoader) {
            if (!CONFIG.AIRCALL_ENABLED) {
                this.lastStatus = { state: 'disabled', source: null, message: 'Aircall désactivé' };
                return [];
            }
            try {
                updateLoader('Connexion à Aircall...');
                const calls = await this.collectDirect(connectedUser, reportDate, updateLoader);
                this.lastStatus = { state: 'complete', source: 'api', message: `Aircall : ${calls.length} appel${calls.length > 1 ? 's' : ''} trouvé${calls.length > 1 ? 's' : ''}` };
                return calls;
            } catch (error) {
                this.lastStatus = { state: 'error', source: 'api', message: `Erreur API Aircall : ${error.message}` };
                throw error;
            }
        }
    };

    // ============================================
    // COLLECTEUR DES DEVIS ACTUELLEMENT ASSIGNÉS
    // ============================================
    const EstimatesAssignmentCollector = {
        read(doc, id) {
            const statuses = new Map();
            const groups = [...doc.querySelectorAll('section.dashboard_widget')].filter(s =>
                s.querySelector('a.ui_chart_legend_item[href*="EstimatesList.php"][href*="referent_user_id="]'));
            const legacy = [...doc.querySelectorAll('table.box_statistics')].filter(t => /mes devis/i.test(t.textContent));
            const modern = groups.length > 0;
            const widgets = modern ? groups : legacy;
            if (widgets.length !== 1) return null;
            const links = widgets[0].querySelectorAll(modern ? 'a.ui_chart_legend_item[href*="EstimatesList.php"]' :
                'tr.box_statistics_line a[href*="referent_user_id="]');
            for (const link of links) {
                const url = new URL(link.getAttribute('href'),location.href);
                const q = url.searchParams;
                if (url.origin !== location.origin || q.get('no_referent') === '1') continue;
                if (q.get('referent_user_id') !== id) {
                    if (modern) return null;
                    continue;
                }
                const status = q.get('status');
                const labelNode = modern ? link.querySelector('.ui_chart_legend_label') :
                    link.closest('tr')?.querySelector('.box_statistics_status');
                const label = labelNode?.textContent?.replace(/\s+/g,' ').trim();
                const raw = link.querySelector(modern ? '.ui_chart_legend_value' : '.widget_number')?.textContent.replace(/\s+/g,'');
                if (!label || !status || !/^\d+$/.test(raw || '') || !Number.isSafeInteger(Number(raw))) return null;
                if (/sans référent/i.test(label)) continue;
                const count = Number(raw);
                const previous = statuses.get(status);
                if (previous && (previous.label !== label || previous.count !== count)) return null;
                statuses.set(status,{status,label,count});
            }
            if (!statuses.size) return null;
            const values = [...statuses.values()];
            return {total:values.reduce((sum,s)=>sum+s.count,0), statuses:values};
        },

        async fromAll(doc,id,update) {
            // Les liens du widget « Tous » contiennent l’identifiant 0. Ne jamais en additionner les totaux.
            if(!/^[1-9]\d*$/.test(id))return null;
            // Le tableau peut être hydraté après chargement. Les liens personnels reprennent
            // exactement les six états publiés par le composant « Mes devis ».
            const known={pending_parts:'En attente de pièce',current:'En cours',pricing:'En tarification',pending_approval:'En attente de validation',delivered:'Remis',refused:'Refus'};
            const items=Object.entries(known).map(([status,label])=>{
                const url=new URL('/scripts/estimates/EstimatesList.php',location.href);
                url.search=new URLSearchParams({status,associated_clients_user_id:'0',referent_user_id:id}).toString();
                return {status,label,url};
            });
            const statuses=[];
            for(const {url,status,label} of items) {
                update?.('Devis personnels · '+label);
                let count=0,current=url.href,seenPages=new Set();
                while(current){
                    if(seenPages.has(current)||seenPages.size>99)return null;
                    seenPages.add(current);
                    const page=Utils.parseHTML(await Utils.fetchPage(current));
                    const tables=[...page.querySelectorAll('table.table_list')].filter(t=>/client/i.test(t.textContent)&&/date\s+de\s+demande/i.test(t.textContent));
                    const empty=[...page.querySelectorAll('p,td')].some(e=>/^aucun devis trouvé[.!]?$/i.test(e.textContent.trim()));
                    if(tables.length!==1){if(empty&&!count)break;throw new Error(label+' · liste absente');}
                    const rows=[...tables[0].querySelectorAll('tr.pointer')].filter(r=>r.closest('table')===tables[0]&&r.children.length>=5);
                    if(!rows.length&&!empty)throw new Error(label+' · lignes absentes');
                    const norm=v=>Utils.normalizeUserName(v).replace(/[^\p{L}\d]+/gu,' ').trim();
                    if(rows.some(r=>!norm(r.children[2].textContent).includes(norm(label))))throw new Error(label+' · état incohérent');
                    count+=rows.length;
                    const next=page.querySelector('a[title="Page suivante"]:not(.disabled):not([aria-disabled="true"])');
                    if(!next || next.getAttribute('href')==='#')break;
                    const u=new URL(next.getAttribute('href'),current);
                    if(u.origin!==url.origin||!u.pathname.endsWith('/EstimatesList.php')||!u.searchParams.has('page'))return null;
                    for(const [k,v] of url.searchParams)u.searchParams.set(k,v);
                    current=u.href;
                }

                statuses.push({status,label,count});
            }
            return {total:statuses.reduce((n,x)=>n+x.count,0),statuses,source:'listes'};
        },


        async collect(userId, updateLoader) {
            const unknown = { total:null, statuses:[], unavailable:true };
            const id = String(userId?.logValue || '').trim();
            if (!/^[1-9]\d*$/.test(id)) return unknown;
            try {
                updateLoader?.('Comptage des devis actuellement assignés…');
                const live = this.read(document,id);
                if (live) return live;
                const html = await Utils.fetchPage('https://courtage.modulr.fr/fr/scripts/dashboard/dashboard.php');
                const page=Utils.parseHTML(html);
                return this.read(page,id) || await this.fromAll(page,id,updateLoader) || unknown;
            } catch (error) {
                unknown.reason=String(error?.message||'').slice(0,90);
                return unknown;
            }
        }
    };

    // ============================================
    // COLLECTEUR DE TÂCHES TERMINÉES
    // ============================================
    const TaskListUtils = {
        baseUrl: 'https://courtage.modulr.fr/fr/scripts/Tasks/TasksList.php',

        taskId(row) {
            const direct = row?.getAttribute?.('data-task-id');
            if (direct && /^\d+$/.test(direct)) return direct;
            const id = row?.id || '';
            const match = id.match(/^task[:_-](\d+)$/i);
            return match ? match[1] : null;
        },

        rows(doc) {
            const scope=doc.querySelector('.entity_info_block_0 table.task_list') || doc.querySelector('.entity_info_block_0') || doc;
            return Array.from(scope.querySelectorAll('tr')).filter(row=>this.taskId(row)&&!row.closest('.entity_info_block_1'));
        },

        dueDate(row) {
            const norm = s => s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim().toLowerCase().replace(/\s+/g,' ');
            const table = row.closest('table');
            const title = [...(table?.querySelectorAll('th') || [])].find(el =>
                el.closest('table') === table && norm(el.textContent) === 'date prevue');
            const cells = [...row.children];
            let dates;
            if (title) {
                const columns = [...title.parentElement.children];
                if (columns.length !== cells.length || columns.some(c=>Number(c.getAttribute('colspan') || 1) !== 1)) return '';
                dates = [cells[columns.indexOf(title)]];
            } else dates = cells.filter(c=>c.matches('td.task_card.nowrap,td.align_center'));
            for (const cell of dates) {
                const text = cell.textContent.replace(/\s+/g, ' ').trim();
                const match = text.match(/\b(\d{2}\/\d{2}\/\d{4})(?:\s+(?:à\s*)?(\d{1,2}:\d{2}))?/);
                if (match) return match[1] + (match[2] ? ' à '+match[2] : '');
            }
            return '';
        },

        closeDate(row) {
            const badge=row.querySelector('.status_badge');
            const label=badge?.querySelector('.status_badge_label')?.textContent?.trim()||'';
            if(label && !/^(?:terminée?|achevée?|clôturée?)$/i.test(label))return '';
            const title=badge?.getAttribute('title')||badge?.getAttribute('oldtitle')||'';
            return title.match(/(?:terminée?|achevée?|clôturée?)\s+le\s+(\d{2}\/\d{2}\/\d{4})/i)?.[1]||'';
        },

        audit(row) {
            const hidden = row.querySelector('.hidden');
            const raw = hidden ? ((hidden.textContent || '') + ' ' + (hidden.innerHTML || '')) : '';
            const normalized = raw.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/gi, ' ').replace(/\s+/g, ' ').trim();

            let lastModifiedDate = '';
            let lastModifiedTime = '';
            let lastModifiedBy = '';
            const mod = normalized.match(/Derni[èe]re modification\s*:?\s*(.*?)\s+(\d{2}\/\d{2}\/\d{4})(?:\s+(\d{1,2}:\d{2})(?::\d{2})?)?/i);
            if (mod) {
                lastModifiedBy = (mod[1] || '').trim();
                lastModifiedDate = mod[2] || '';
                lastModifiedTime = mod[3] || '';
            }

            let createdDate = '';
            let createdBy = '';
            const creation = normalized.match(/Cr[ée]ation\s*:?\s*(.*?)\s+(\d{2}\/\d{2}\/\d{4})/i);
            if (creation) {
                createdBy = (creation[1] || '').trim();
                createdDate = creation[2] || '';
            }

            return { lastModifiedDate, lastModifiedTime, lastModifiedBy, createdDate, createdBy };
        },

        isOverdue(row, dueDate) {
            const label = row.querySelector('.status_badge_label')?.textContent?.trim();
            if (/^(terminée?|annulée?|clôturée?)$/i.test(label || '')) return false;
            if (/^en retard$/i.test(label || '')) return true;
            if (/^(à faire|en cours)$/i.test(label || '')) return false;
            const byStyle = row.classList.contains('task_late_background_color') ||
                !!row.querySelector('.task_late_icon, .task_late_divider, .fa-exclamation-triangle, .task_overdue');
            return byStyle || TasksOverdueCollector.calculateDaysOverdue(dueDate) > 0;
        },

        nextPageUrl(doc, currentUrl, visited) {
            const links = Array.from(doc.querySelectorAll('a[href]')).filter(a=>{
                if(a.matches('.disabled,[aria-disabled="true"]'))return false;
                try{
                    const url=new URL(a.getAttribute('href'),currentUrl);
                    return url.origin===location.origin && url.pathname===new URL(currentUrl).pathname &&
                        [...url.searchParams].some(([k,v])=>/page/i.test(k)&&/^\d+$/.test(v)&&Number(v)>Number(new URL(currentUrl).searchParams.get(k)||1));
                }catch{return false;}
            });
            const direct = links.find(a => {
                const hint = [
                    a.getAttribute('rel') || '',
                    a.getAttribute('title') || '',
                    a.getAttribute('aria-label') || '',
                    a.textContent || ''
                ].join(' ').replace(/\s+/g, ' ').trim();
                return /(^|\s)(next|suivant|page suivante)(\s|$)|^[›»>]$/i.test(hint);
            });

            const normalize = href => {
                try { return new URL(href, currentUrl).href; } catch (_) { return null; }
            };

            if (direct) {
                const url = normalize(direct.getAttribute('href'));
                if (url && !visited.has(url)) return url;
            }

            // Fallback : Modulr change parfois le nom du paramètre de pagination.
            // On détecte donc tout paramètre contenant "page".
            const numeric = [];
            for (const a of links) {
                const url = normalize(a.getAttribute('href'));
                if (!url || visited.has(url)) continue;
                try {
                    const parsed = new URL(url);
                    if (!/TasksList\.php/i.test(parsed.pathname)) continue;
                    for (const [key, value] of parsed.searchParams.entries()) {
                        if (/page/i.test(key) && /^\d+$/.test(value)) {
                            numeric.push({ url, page: parseInt(value, 10) });
                        }
                    }
                } catch (_) {}
            }
            numeric.sort((a, b) => a.page - b.page);
            return numeric.length ? numeric[0].url : null;
        },

        async fetchAll(params, updateLoader, label) {
            let currentUrl = `${this.baseUrl}?${params.toString()}`;
            const visited = new Set();
            const pages = [];

            for (let page = 1; page <= 30 && currentUrl && !visited.has(currentUrl); page++) {
                visited.add(currentUrl);
                if (typeof updateLoader === 'function') updateLoader(`${label} - page ${page}...`);
                const html = await Utils.fetchPage(currentUrl);
                const doc = Utils.parseHTML(html);
                const recipient=doc.querySelector('select[name="tasks_filters[task_recipient]"]');
                const status=doc.querySelector('select[name="tasks_filters[task_status]"]');
                if(recipient && recipient.value!==params.get(recipient.getAttribute('name'))) throw new Error('Filtre des tâches ignoré');
                if(status && status.value!==params.get(status.getAttribute('name'))) throw new Error('État des tâches ignoré');
                const rows = this.rows(doc);
                if(!rows.length&&(!recipient||!/aucun|aucune|\(\s*0\s*\)/i.test(doc.body.textContent)))throw new Error('Liste de tâches non reconnue');
                if(rows.length && !rows.some(r=>r.querySelector('.task_list_name,span.font_size_higher')))throw new Error('Colonne de tâche absente');
                pages.push({ url: currentUrl, html, doc, rows, allRows: Array.from(doc.querySelectorAll('tr')) });

                const next = this.nextPageUrl(doc.querySelector('.entity_info_block_0')||doc, currentUrl, visited);
                if(next && page===30)throw new Error('Liste des tâches incomplète');
                if (!next || rows.length === 0) break;
                currentUrl = next;
                await Utils.delay(120);
            }

            return pages;
        },

        contentNearRow(page, row) {
            const rowIndex = page.allRows.indexOf(row);
            if (rowIndex >= 0 && rowIndex < page.allRows.length - 1) {
                const nextRow = page.allRows[rowIndex + 1];
                if (!this.taskId(nextRow)) {
                    const contentCell = nextRow.querySelector('td[colspan] p, td[colspan] div, td[colspan]');
                    if (contentCell) return Utils.cleanRichText(contentCell.innerHTML || contentCell.textContent || '');
                }
            }
            return '';
        }
    };

    // ============================================
    // COLLECTEUR DE TÂCHES TERMINÉES
    // ============================================
    const TasksCompletedCollector = {
        async collect(userId, connectedUser, updateLoader) {
            Utils.log('Collecte des tâches terminées par', connectedUser);
            const results = [];
            const reportDate = Utils.getTodayDate();
            const seen = new Set();

            try {
                const params = new URLSearchParams({
                    'tasks_filters[task_recipient]': userId.taskValue,
                    'tasks_filters[task_status]': 'finished'
                });
                const pages = await TaskListUtils.fetchAll(params, updateLoader, 'Tâches terminées');
                const dates=pages.flatMap(p=>p.rows.map(r=>TaskListUtils.closeDate(r))).filter(Boolean);
                const ymd=v=>v.split('/').reverse().join('');
                if(dates.length>=50 && dates.every(d=>ymd(d)>=ymd(reportDate)))warnReport('Tâches clôturées · limite des 50 dernières atteinte, consulter aussi le journal');

                for (const page of pages) {
                    for (const row of page.rows) {
                        const taskId = TaskListUtils.taskId(row);
                        if (!taskId || seen.has(taskId)) continue;

                        const audit = TaskListUtils.audit(row);
                        const completedDate = TaskListUtils.closeDate(row);
                        if (!completedDate) { warnReport('Date de clôture absente sur certaines tâches'); continue; }
                        const sameDay=audit.lastModifiedDate===completedDate;
                        if (completedDate !== reportDate) continue;
                        seen.add(taskId);

                        const titleSpan = row.querySelector('.task_list_name, span.font_size_higher');
                        const clientLink = row.querySelector('a[href*="clients_card"]');
                        let content = TaskListUtils.contentNearRow(page, row);

                        if (!content) {
                            if (typeof updateLoader === 'function') updateLoader(`Lecture tâche terminée ${results.length + 1}...`);
                            const taskDetails = await this.getTaskDetails(taskId);
                            content = taskDetails.content || '';
                        }

                        results.push({
                            id: taskId,
                            title: Utils.cleanRichText(titleSpan?.textContent || 'Tâche'),
                            content: Utils.cleanRichText(content),
                            client: Utils.cleanRichText(clientLink?.textContent || 'Non associé'),
                            clientId: clientLink ? (clientLink.href.match(/id=(\d+)/) || [])[1] : null,
                            assignedTo: connectedUser,
                            completedDate,
                            time: sameDay ? audit.lastModifiedTime : '',
                            closedTime: sameDay ? audit.lastModifiedTime : '',
                            closedBy: '',lastModifiedBy:sameDay?audit.lastModifiedBy:'',
                            createdBy: audit.createdBy || '',
                            createdDate: audit.createdDate || '',
                            isPriority: !!row.querySelector('.fa-exclamation'),
                            hasBookmark: !!row.querySelector('.fa-bookmark')
                        });
                    }
                }

                results.sort((a, b) => String(a.closedTime || '').localeCompare(String(b.closedTime || '')));
                Utils.log(`Total: ${results.length} tâches clôturées le ${reportDate}`);
            } catch (error) {
                warnReport('Tâches terminées indisponibles');
            }

            return results;
        },

        async getTaskDetails(taskId) {
            try {
                const url = `https://courtage.modulr.fr/fr/scripts/Tasks/TasksCard.php?task_id=${taskId}`;
                const html = await Utils.fetchPage(url);
                const doc = Utils.parseHTML(html);

                const notes = doc.querySelector('#task_container .task_card_notes');
                if (notes) return {content:Utils.cleanRichText(notes.innerHTML)};
                const candidates = [
                    doc.querySelector('td[colspan] p'),
                    doc.querySelector('textarea'),
                    doc.querySelector('[name="content"]'),
                    doc.querySelector('[name="description"]')
                ].filter(Boolean);

                let content = '';
                for (const el of candidates) {
                    const value = 'value' in el ? el.value : (el.innerHTML || el.textContent || '');
                    const cleaned = Utils.cleanRichText(value);
                    if (cleaned && cleaned.length > content.length) content = cleaned;
                }
                return { content };
            } catch (error) {
                Utils.log('Erreur lecture tâche:', error);
                return { content: '' };
            }
        }
    };

    // ============================================
    // COLLECTEUR DES TÂCHES ACTUELLEMENT À TRAITER
    // ============================================
    const PendingTasksCollector = {
        async collect(userId, connectedUser, updateLoader) {
            const results = [];
            const seen = new Set();

            try {
                const params = new URLSearchParams({
                    'tasks_filters[task_recipient]': userId.taskValue,
                    'tasks_filters[task_status]': 'not_finished'
                });
                const pages = await TaskListUtils.fetchAll(params, updateLoader, 'Tâches à traiter');

                for (const page of pages) {
                    for (const row of page.rows) {
                        const taskId = TaskListUtils.taskId(row);
                        if (!taskId || seen.has(taskId)) continue;
                        seen.add(taskId);

                        const title = Utils.cleanRichText(row.querySelector('.task_list_name, span.font_size_higher')?.textContent || 'Tâche');
                        const clientLink = row.querySelector('a[href*="clients_card"]');
                        const dueDate = TaskListUtils.dueDate(row);
                        const daysOverdue = TasksOverdueCollector.calculateDaysOverdue(dueDate);
                        const isOverdue = TaskListUtils.isOverdue(row, dueDate);

                        results.push({
                            id: taskId,
                            title,
                            content: TaskListUtils.contentNearRow(page, row),
                            client: Utils.cleanRichText(clientLink?.textContent || 'Non associé'),
                            clientId: clientLink ? (clientLink.href.match(/id=(\d+)/) || [])[1] : null,
                            assignedTo: connectedUser,
                            dueDate,
                            daysOverdue,
                            isOverdue
                        });
                    }
                }

                Utils.log(`${results.length} tâches actuellement à traiter trouvées sur ${pages.length} page(s)`);
            } catch (error) {
                warnReport('Tâches à traiter indisponibles');
            }
            return results;
        }
    };

    // ============================================
    // COLLECTEUR DE TÂCHES EN RETARD
    // ============================================
    const TasksOverdueCollector = {
        async collect(userId, connectedUser, updateLoader) {
            Utils.log('Collecte des tâches en retard pour', connectedUser);
            const results = [];

            try {
                updateLoader('Tâches en retard...');

                // URL des tâches non terminées pour l'utilisateur
                const baseUrl = 'https://courtage.modulr.fr/fr/scripts/Tasks/TasksList.php';
                const params = new URLSearchParams({
                    'tasks_filters[task_recipient]': userId.taskValue,
                    'tasks_filters[task_status]': '' // Vide = toutes les tâches non terminées
                });

                const url = `${baseUrl}?${params.toString()}`;
                Utils.log('URL tâches en retard:', url);

                const html = await Utils.fetchPage(url);
                const doc = Utils.parseHTML(html);

                // Récupérer toutes les lignes pour pouvoir naviguer
                const allRows = Array.from(doc.querySelectorAll('tr'));
                const taskRows = allRows.filter(row => row.id && row.id.startsWith('task:'));
                Utils.log(`${taskRows.length} tâches trouvées au total`);

                let taskCount = 0;

                for (const row of taskRows) {
                    const dueDate = TaskListUtils.dueDate(row);
                    if (TaskListUtils.isOverdue(row,dueDate)) {
                        taskCount++;
                        const taskId = row.id.replace('task:', '');

                        const titleSpan = row.querySelector('.task_list_name, span.font_size_higher');
                        const clientLink = row.querySelector('a[href*="clients_card"]');

                        const daysOverdue = this.calculateDaysOverdue(dueDate);

                        // Chercher le contenu dans la ligne suivante (comme pour les tâches terminées)
                        let content = '';
                        const rowIndex = allRows.indexOf(row);
                        if (rowIndex >= 0 && rowIndex < allRows.length - 1) {
                            const nextRow = allRows[rowIndex + 1];
                            if (!nextRow.id || !nextRow.id.startsWith('task:')) {
                                const contentCell = nextRow.querySelector('td[colspan] p');
                                if (contentCell) {
                                    content = Utils.cleanRichText(contentCell.innerHTML);
                                    Utils.log(`Contenu tâche retard trouvé: ${content.substring(0, 50)}...`);
                                }
                            }
                        }

                        // Si pas trouvé et moins de 10 tâches, aller chercher sur la page
                        if (!content && taskCount <= 10) {
                            updateLoader(`Lecture tâche retard ${taskCount}...`);
                            const taskDetails = await TasksCompletedCollector.getTaskDetails(taskId);
                            content = taskDetails.content || '';
                            await Utils.delay(CONFIG.DELAY_BETWEEN_REQUESTS);
                        }

                        results.push({
                            id: taskId,
                            title: titleSpan ? titleSpan.textContent.trim() : 'N/A',
                            content: content,
                            client: clientLink ? clientLink.textContent.trim() : 'Non associé',
                            clientId: clientLink ? (clientLink.href.match(/id=(\d+)/) || [])[1] : null,
                            assignedTo: connectedUser,
                            dueDate: dueDate,
                            daysOverdue: daysOverdue,
                            isPriority: !!row.querySelector('.fa-exclamation')
                        });

                        Utils.log(`Tâche en retard collectée: ${taskId} - ${daysOverdue}j`);
                    }
                }

                // Trier par retard décroissant
                results.sort((a, b) => b.daysOverdue - a.daysOverdue);
                Utils.log(`${results.length} tâches en retard trouvées`);
            } catch (error) {
                Utils.log('Erreur collecte tâches en retard:', error);
            }

            return results;
        },

        calculateDaysOverdue(dateStr) {
            if (!dateStr || dateStr === 'N/A') return 0;

            // Parser la date (format DD/MM/YYYY ou DD/MM/YYYY à HH:MM)
            const cleanDate = dateStr.split(' à ')[0].split(' ')[0].trim();
            const parts = cleanDate.split('/');
            if (parts.length < 3) return 0;

            const day = parseInt(parts[0], 10);
            const month = parseInt(parts[1], 10) - 1;
            const year = parseInt(parts[2], 10);

            if (isNaN(day) || isNaN(month) || isNaN(year)) return 0;

            const dueDate = new Date(year, month, day);

            const now=new Date();
            const diffDays=(Date.UTC(now.getFullYear(),now.getMonth(),now.getDate())-Date.UTC(year,month,day))/86400000;
            return diffDays > 0 ? diffDays : 0;
        }
    };

    // ============================================
    // COLLECTEUR DE JOURNALISATION (VULGARISÉ)
    // ============================================
    const LogsCollector = {
        // Collecter les logs pour une table spécifique AVEC PAGINATION
        // Lecture sémantique de la présentation 2027.1 et de la table historique.
        clean(node) {
            return String(node?.textContent || '').replace(/\s+/g,' ').trim();
        },
        fieldCode(cell, tableKey) {
            const field = cell.querySelector('.users_logs_field_label,span.high_margin_left');
            const label = this.clean(field || cell);
            const tech = [...cell.querySelectorAll('.users_logs_field_name,.users_logs_field_code,.users_logs_field_key,.users_logs_field_raw,code,.hidden')].map(e=>this.clean(e).replace(/^[\[(]|[\])]$/g,'')).find(s=>/^[a-z][a-z0-9_]*$/.test(s));
            if (tech) return tech;
            if (/^[a-z][a-z0-9_]*$/.test(label)) return label;
            const key = JournalEventDictionary.normalize(label);
            const aliases = {
                etat_du_devis:'status',statut_du_devis:'status',etat_du_contrat:'status',statut_du_contrat:'status',
                etat_du_sinistre:'status',referent_du_devis:'referent_user_id',referent_du_contrat:'referent_user_id',
                referent_du_sinistre:'referent_user_id',referent:'referent_user_id',type_de_devis:'product_type_id',
                type_de_contrat:'product_type_id',type_de_produit:'product_type_id',produit:'product_id',compagnie:'company_id',
                client:'client_id',devis:'estimate_id',contrat:'policy_id',sinistre:'claim_id',apporteur:'producer_id',
                contact:'contact_id',dossier:'folder_id',prime_totale:'total_amount',date_de_cloture:'closing_date',
                date_de_fin_de_tache:'closing_date',date_de_rappel:'recall_date',date_prevue:'recall_date',
                etat_de_la_tache:'task_state',type_d_entree:'event_type',type_d_evenement:'event_type',
                date_d_envoi:'sent_date',expediteur:'from',objet:'subject',action:'action',lu:'read',
                champ_personnalise:'custom_field_id',identifiant_du_champ_personnalise:'custom_field_id',
                valeur:'value',id_du_client:'client_id',id_du_devis:'estimate_id',id_du_contrat:'policy_id',
                derniere_mise_a_jour:'last_update',type_d_appartenance:'membership_type',groupe_parent:'parent_group_id',
                date_de_traitement:'closing_date',adresse:'address',code_postal:'zip_code',ville:'city',
                destinataire_des_communications_clients:'client_communications_recipient'
            };
            if(key==='client'&&tableKey==='clients')return 'client_id';
            if(key==='date_de_traitement'&&tableKey!=='tasks')return label;
            if (key==='date_d_echeance') return tableKey==='tasks'?'recall_date':'expiry_date';
            if (key==='etat'||key==='statut') return tableKey==='tasks'?'task_state':'status';
            if (key==='destinataire'&&/emails/.test(tableKey)) return 'to';
            if (key==='description'&&tableKey==='tasks') return 'notes';
            const reverse=Object.keys(TRANSLATIONS.fields).filter(k=>JournalEventDictionary.normalize(TRANSLATIONS.fields[k])===key);
            return aliases[key] || (reverse.length===1 ? reverse[0] : label);
        },

        parseJournal(doc, connectedUser, date) {
            const clean = node=>this.clean(node);
            const identity = Utils.resolveUserKey(connectedUser);
            if (!identity) throw new Error('Identité du journal non vérifiable');
            const tables = [...doc.querySelectorAll('table.users_logs_table,table.table_list')].filter(t=>t.matches('.users_logs_table')||t.querySelector('tr.color_grey_3.no_hover_background'));
            const empty = /aucun (?:résultat|enregistrement|élément|historique|événement)|aucune (?:donnée|entrée)/i.test(doc.body?.textContent || '');
            if (!tables.length && empty && doc.querySelector('[name="filters[user_id]"]')) return [];
            if (tables.length!==1) throw new Error('Structure du journal non reconnue');
            const table=tables[0];
            const logs=[];
            let current=null;
            for (const row of table.querySelectorAll('tr')) {
                if (row.closest('table')!==table) continue;
                const cells=[...row.children].filter(c=>c.tagName==='TD');
                const modern = row.matches('.users_logs_entry');
                const legacy = row.matches('.color_grey_3.no_hover_background')&&cells.length===6;
                if (modern || legacy) {
                    const rec=row.querySelector('.users_logs_entry_record');
                    const keys=rec?[...rec.querySelectorAll('.users_logs_entry_muted')].map(clean):[];
                    const user=clean(modern?row.querySelector('.users_logs_entry_header > .users_logs_entry_muted'):cells[0]);
                    const when=clean(modern?row.querySelector('.users_logs_entry_date'):cells[2]);
                    const actionRaw=clean(modern?row.querySelector('.status_badge_label'):cells[1]);
                    const tableRaw=modern?keys.find(v=>!/^#/.test(v)):clean(cells[3]);
                    const nid=modern?keys.find(v=>/^#/.test(v)):clean(cells[4]);
                    const entityId=(nid||'').replace(/^#\s*/,'').trim();
                    if (!tableRaw || !actionRaw || !user || !when) throw new Error('En-tête incomplet dans le journal');
                    if (Utils.resolveUserKey(user)!==identity || when.match(/\b\d{2}\/\d{2}\/\d{4}\b/)?.[0]!==date) {
                        throw new Error('Le journal a changé de personne ou de journée');
                    }
                    const key=JournalEventDictionary.normalize(tableRaw);
                    const tableKey=({devis:'estimates',contrats:'policies',sinistres:'claims',taches:'tasks',emails_envoyes:'sent_emails',valeurs_des_champs_personnalises:'custom_fields_values'})[key]||key;
                    current={user,actionRaw,action:this.translateAction(actionRaw),date:when,tableRaw,table:Utils.translateTable(tableRaw),
                        entityId,entityName:clean(modern?rec?.querySelector('.users_logs_entry_name'):cells[5]),
                        clientName:null,category:'general',tableKey,changes:[]};
                    logs.push(current);
                    continue;
                }
                if (!current || cells.length<2) continue;
                const before=row.querySelector('.background_light_red'),after=row.querySelector('.background_light_green');
                if (!before && !after) continue;
                const fieldRaw=this.fieldCode(cells[0],current.tableKey);
                if (!fieldRaw) continue;
                const value=el=>String(el?.textContent || '').trim()||'-';
                const oldValueRaw=value(before),newValueRaw=value(after);
                const display=v=>/^-?\d+(?:[.,]\d+)?$/.test(v)&&!['read','deleted','displayed_in_extranet'].includes(fieldRaw)?v:Utils.translateValue(v);
                current.changes.push({fieldRaw,field:clean(cells[0].querySelector('.users_logs_field_label'))||Utils.translateField(fieldRaw),
                    oldValueRaw,oldValue:display(oldValueRaw),newValueRaw,newValue:display(newValueRaw)});
            }
            if (!logs.length&&!empty) throw new Error('Aucun en-tête de journal reconnu');
            return logs;
        },
        async collect(userId,connectedUser,updateLoader) {
            const date=Utils.getTodayDate(), user=String(userId?.logValue||'');
            const meta=this.lastAuditMeta={fetchedEntries:0,uniqueEntries:0,duplicateEntries:0,paginationRepeated:false,paginationDiagnostic:'',paginationComplete:false,pagesFetched:0};
            const out=[], pages=new Set(), seen=new Map();
            const base='https://courtage.modulr.fr/fr/scripts/UsersLogs/UsersLogsList.php';
            if (!/^[1-9]\d*$/.test(user)||Utils.getUserData(connectedUser).logValue!==user) throw new Error('Compte du journal incohérent');
            const params=new URLSearchParams({'filters[user_id]':user,'filters[user_log_date_min]':date,'filters[user_log_date_max]':date,
                'filters[action]':'','filters[table]':'','filters[id]':'','filters[name|like]':''});
            let url=base;
            try {
                for(let n=1;n<=500;n++){
                    updateLoader?.('Journalisation · page '+n);
                    const html=n===1 ? await Utils.fetchPagePost(base,params.toString()) : await Utils.fetchPage(url);
                    const doc=Utils.parseHTML(html);
                    const batch=this.parseJournal(doc,connectedUser,date);
                    const keys=batch.map(e=>JSON.stringify([e.actionRaw,e.tableRaw,e.entityId,e.entityName,e.date,e.changes.map(c=>[c.fieldRaw,c.oldValueRaw,c.newValueRaw])]));
                    const stamp=JSON.stringify(keys);
                    if (pages.has(stamp)) {
                        meta.paginationRepeated=true;
                        throw new Error('Page du journal répétée');
                    }
                    pages.add(stamp);meta.pagesFetched++;meta.fetchedEntries+=batch.length;
                    const occurrences=new Map();
                    batch.forEach((row,i)=>{
                        // Des événements identiques à la même minute restent distincts sur leur page.
                        const k=keys[i],count=(occurrences.get(k)||0)+1;
                        occurrences.set(k,count);
                        if(count<=(seen.get(k)||0)){meta.duplicateEntries++;return;}
                        out.push(row);
                    });
                    for(const [k,count] of occurrences)seen.set(k,Math.max(count,seen.get(k)||0));
                    const next=[...doc.querySelectorAll('a[title="Page suivante"],a[aria-label="Page suivante"],a[rel="next"]')].find(a=>
                        !a.matches('.disabled,[aria-disabled="true"]')&&a.getAttribute('href')?.includes('UsersLogsList.php'));
                    if(!next) {
                        if(doc.querySelector('input[name="limit"][value="next"]'))throw new Error('Ancienne pagination du journal à vérifier');
                        meta.paginationComplete=true;break;
                    }
                    const dest=new URL(next.getAttribute('href'),base);
                    if(dest.origin!==location.origin||dest.pathname!==new URL(base).pathname||dest.searchParams.get('page')!==String(n+1))throw new Error('Lien de pagination inattendu');
                    url=dest.href;
                    await Utils.delay(150);
                }
            }catch(err){
                meta.paginationDiagnostic=err.message;
            }
            meta.uniqueEntries=out.length;
            return out;
        },

        category(logs,key,label){
            return logs.filter(log=>log.tableKey===key).map(log=>({...log,table:label,category:key,changes:log.changes.filter(c=>!['creation_date','creation_user_id','last_update','last_update_user_id','firm_id','office_id'].includes(c.fieldRaw))}));
        },


        keepUsefulUniqueLogs(results) {
            const alreadyReported = /(^|[^a-z])(tasks?|tâches?|emails?|sent_emails|estimates?|devis|polic(?:y|ies)|contrats?|claims?|sinistres?)([^a-z]|$)/i;
            const technicalFields = new Set([
                'last_update', 'last_update_user_id', 'creation_date', 'creation_user_id',
                'office_id', 'firm_id', 'blob_id', 'uid', 'eml_message_id',
                'tracking_data_algorithm', 'email_id', 'task_id', 'estimate_id',
                'policy_id', 'claim_id', 'bank_account_id'
            ]);
            const seen = new Set();
            const output = [];

            for (const source of results || []) {
                const table = `${source.tableRaw || ''} ${source.table || ''}`.toLowerCase();
                if (alreadyReported.test(table)) continue;

                const changes = (source.changes || [])
                    .filter(change => !technicalFields.has(change.fieldRaw))
                    .map(change => ({ ...change }));

                const isMeaningfulCreation = /insertion|création|insert/i.test(source.actionRaw || source.action || '');
                if (!isMeaningfulCreation && changes.length === 0) continue;

                const log = { ...source, changes };
                const key = [log.actionRaw, log.tableRaw, log.entityId, log.date,
                    changes.map(c => `${c.fieldRaw}:${c.oldValueRaw}:${c.newValueRaw}`).join('|')].join('::');
                if (seen.has(key)) continue;
                seen.add(key);
                output.push(log);
            }
            return output;
        },

        translateAction(action) {
            const translations = {
                'Insertion': '➕ Création',
                'Mise à jour': '✏️ Modification',
                'Suppression': '🗑️ Suppression',
                'Delete': '🗑️ Suppression',
                'Update': '✏️ Modification',
                'Insert': '➕ Création'
            };
            return translations[action] || action;
        }
    };

    // ============================================
    // RÉSOLVEUR DE CLIENTS (Correspondance Email <-> N° Client <-> Nom)
    // ============================================
    const ClientResolver = {
        // Index des clients : clé (email/id/nom) -> {id, name, email}
        clientIndex: new Map(),

        async resolve(data, updateLoader) {
            Utils.log('=== DÉBUT RÉSOLUTION DES CLIENTS ===');

            // 1. Extraire tous les identifiants à rechercher avec contexte
            const searchItems = [];

            // Depuis les emails envoyés - on a l'email du destinataire
            data.emailsSent.forEach(e => {
                if (e.toEmail && !this.isInternalEmail(e.toEmail)) {
                    searchItems.push({
                        type: 'email',
                        value: e.toEmail.toLowerCase(),
                        context: e.subject || '',
                        source: e
                    });
                }
            });

            // Depuis les emails affectés - on a l'email de l'expéditeur ET le nom du client affecté
            data.emailsAffected.forEach(e => {
                if(e.clientId){
                    searchItems.push({type:'id',value:e.clientId,source:e});
                    return;
                }
                // Le client auquel c'est affecté est dans affectedTo
                if (e.affectedTo && e.affectedTo !== 'N/A') {
                    searchItems.push({
                        type: 'name',
                        value: e.affectedTo,
                        context: e.subject || '',
                        source: e
                    });
                }
                // L'expéditeur peut aussi être un client
                if (e.fromEmail && !this.isInternalEmail(e.fromEmail)) {
                    searchItems.push({
                        type: 'email',
                        value: e.fromEmail.toLowerCase(),
                        context: e.subject || '',
                        source: e
                    });
                }
            });

            // Depuis les tâches - on a le nom du client et parfois l'ID
            data.tasksCompleted.forEach(t => {
                if (t.clientId) {
                    if(t.client&&t.client!=='Non associé'&&/^\d+$/.test(t.clientId)){
                        const known={id:String(t.clientId),name:t.client,email:null};
                        this.clientIndex.set(known.id,known);
                    }else searchItems.push({ type: 'id', value: t.clientId, source: t });
                } else if (t.client && t.client !== 'Non associé') {
                    searchItems.push({ type: 'name', value: t.client, source: t });
                }
            });
            data.tasksOverdue.forEach(t => {
                if (t.clientId) {
                    if(t.client&&t.client!=='Non associé'&&/^\d+$/.test(t.clientId)){
                        const known={id:String(t.clientId),name:t.client,email:null};
                        this.clientIndex.set(known.id,known);
                    }else searchItems.push({ type: 'id', value: t.clientId, source: t });
                } else if (t.client && t.client !== 'Non associé') {
                    searchItems.push({ type: 'name', value: t.client, source: t });
                }
            });

            // Depuis les logs : un identifiant de devis/contrat/sinistre n'est PAS
            // un identifiant client. On utilise uniquement client_id lorsqu'il est
            // réellement présent dans les changements du journal.
            [...data.estimates, ...data.policies, ...data.claims, ...data.logs, ...(data.auditLogs || [])].forEach(log => {
                const clientChange = (log.changes || []).find(change => change.fieldRaw === 'client_id');
                if (!clientChange) return;

                const candidate = [clientChange.newValueRaw, clientChange.oldValueRaw]
                    .find(value => value && value !== '-' && /^\d+$/.test(String(value).trim()));

                if (candidate) {
                    log.clientId = String(candidate).trim();
                    searchItems.push({ type: 'id', value: log.clientId, source: log });
                }
            });

            // 2. Dédupliquer les recherches
            const uniqueSearches = new Map();
            searchItems.forEach(item => {
                const key = `${item.type}:${item.value}`;
                if (!uniqueSearches.has(key)) {
                    uniqueSearches.set(key, item);
                }
            });

            Utils.log(`${uniqueSearches.size} recherches uniques à effectuer`);

            // 3. Effectuer les recherches
            let searchCount = 0;
            for(const [key,item] of uniqueSearches)if(item.type==='id'&&this.clientIndex.has(String(item.value)))uniqueSearches.delete(key);
            const totalSearches = uniqueSearches.size;

            for (const [key, item] of uniqueSearches) {
                // Vérifier si déjà dans l'index
                if (this.clientIndex.has(item.value.toString().toLowerCase())) {
                    continue;
                }

                searchCount++;
                updateLoader(`Résolution client ${searchCount}/${totalSearches}...`);

                try {
                    let clientInfo = null;

                    if (item.type === 'id') {
                        // Recherche directe par ID - va sur la fiche client
                        clientInfo = await this.fetchClientById(item.value);
                    } else {
                        // Recherche globale par email ou nom
                        clientInfo = await this.searchGlobal(item.value, item.context);
                    }

                    if (clientInfo) {
                        this.rememberClient(clientInfo);
                        Utils.log(`✓ Client trouvé: ${clientInfo.name} (N° ${clientInfo.id}) - ${clientInfo.email || 'pas d\'email'}`);
                    }
                } catch (searchError) {
                    Utils.log(`Erreur recherche pour ${item.value}:`, searchError.message || searchError);
                    // Continuer avec les autres recherches
                }

                await Utils.delay(150); // Éviter de surcharger le serveur
            }

            Utils.log(`Index clients: ${this.clientIndex.size} entrées`);

            // 4. Enrichir les données
            this.enrichData(data);

            Utils.log('=== FIN RÉSOLUTION DES CLIENTS ===');
            return data;
        },

        rememberClient(info) {
            if(!info?.id||!/^\d+$/.test(info.id)||!info.name)return;
            this.clientIndex.set(String(info.id),info);
            for(const label of [info.email,info.name]){
                if(!label||/^\d+$/.test(label))continue;
                const k=label.trim().toLowerCase(),prev=this.clientIndex.get(k);
                if(!this.clientIndex.has(k)||String(prev?.id)===String(info.id))this.clientIndex.set(k,info);
                else this.clientIndex.set(k,null);
            }
        },
        // Vérifier si c'est un email interne (LTOA, etc.)
        isInternalEmail(email) {
            if (!email) return true;
            const internal = ['ltoa.fr', 'ltoaassurances.fr', 'modulr.fr'];
            return internal.some(domain => email.toLowerCase().includes(domain));
        },

        // Recherche globale Modulr
        async searchGlobal(query, context = '') {
            try {
                Utils.log(`Recherche globale: "${query}"`);

                // Utiliser la recherche globale Modulr
                const searchUrl = `https://courtage.modulr.fr/fr/scripts/user_global_search.php?global_search=${encodeURIComponent(query)}`;

                const response = await fetch(searchUrl, {
                    method: 'GET',
                    credentials: 'include',
                    headers: { 'Accept': 'text/html' }
                });

                if (!response.ok) {
                    Utils.log(`  Erreur HTTP ${response.status} pour recherche "${query}"`);
                    return null;
                }

                const html = await response.text();
                const doc = Utils.parseHTML(html);

                // Vérifier si on est directement sur une fiche client (titre contient le nom)
                const pageTitle = doc.querySelector('title')?.textContent || '';
                if (pageTitle.includes(' - Modulr') && !pageTitle.includes('Recherche')) {
                    // On est sur une fiche client directe
                    const found=this.parseClientCard(doc,html);
                    const same=v=>Utils.normalizeUserName(v).split(' ').sort().join(' ');
                    return (found&&(query.includes('@')?found.email?.toLowerCase()===query.trim().toLowerCase():same(found.name)===same(query))) ? found : null;
                }

                // Sinon, on a une liste de résultats - chercher dans le tableau
                const clientRows = doc.querySelectorAll('tr[id^="global_search_goto_client_card_"]');

                if (clientRows.length === 0) {
                    Utils.log(`  Aucun résultat pour "${query}"`);
                    return null;
                }

                const norm=value=>Utils.normalizeUserName(value).split(' ').filter(Boolean).sort().join(' ');
                const exact=[...clientRows].map(row=>this.parseClientRow(row)).filter(info=>info&&(
                    query.includes('@') ? info.email?.toLowerCase()===query.trim().toLowerCase() : norm(query)===norm(info.name)));
                const unique=new Map(exact.map(info=>[info.id,info]));
                return unique.size===1 ? exact[0] : null;
            } catch (error) {
                Utils.log(`Erreur recherche globale "${query}":`, error);
                return null;
            }
        },

        // Parser une ligne de résultat de recherche
        parseClientRow(row) {
            try {
                // ID du client depuis l'id de la ligne: global_search_goto_client_card_3350_0
                const rowId = row.id || '';
                const idMatch = rowId.match(/client_card_(\d+)/);
                if (!idMatch) return null;

                const clientId = idMatch[1];

                // Nom - dans la 3ème colonne
                const nameCell = row.querySelector('td:nth-child(3) p');
                const clientName = nameCell ? nameCell.textContent.trim() : '';

                // Email - dans le tooltip (span.hidden)
                let clientEmail = '';
                const hiddenContent = row.querySelector('span.hidden');
                if (hiddenContent) {
                    const emailLink = hiddenContent.querySelector('a[href*="documents_send.php"]');
                    if (emailLink) {
                        clientEmail = emailLink.getAttribute('title') || emailLink.textContent.trim();
                    }
                }

                if (!clientId || !clientName) return null;

                return {
                    id: clientId,
                    name: clientName,
                    email: clientEmail || null
                };
            } catch (error) {
                Utils.log('Erreur parsing row:', error);
                return null;
            }
        },

        // Parser une fiche client complète
        parseClientCard(doc, html, expectedId) {
            try {
                const clientId=doc.querySelector('input[name="client_id_"], input#client_id_')?.value || expectedId;
                if(!clientId||!/^[1-9]\d*$/.test(clientId))return null;
                if(expectedId&&String(clientId)!==String(expectedId))return null;
                const clientName=(doc.querySelector('title')?.textContent||'').replace(/\s+-\s+Modulr\s*$/i,'').trim()
                    ||doc.querySelector('h1.page_title')?.textContent?.trim();
                if(!clientName||/^(?:Erreur|Recherche|Connexion|Accès refusé)/i.test(clientName))return null;
                // Email - dans la vcard
                let clientEmail = '';
                const emailLink = doc.querySelector('.vcard a[href*="documents_send.php"]');
                if (emailLink) {
                    clientEmail = emailLink.getAttribute('title') || emailLink.textContent.trim();
                }

                // Ou dans un input email
                if (!clientEmail) {
                    const emailInput = doc.querySelector('input[type="email"], input[name*="email"]');
                    if (emailInput && emailInput.value) {
                        clientEmail = emailInput.value;
                    }
                }

                return {
                    id: String(clientId),
                    name: clientName,
                    email: clientEmail || null
                };
            } catch (error) {
                Utils.log('Erreur parsing fiche client:', error);
                return null;
            }
        },

        // Récupérer un client par son ID directement
        async fetchClientById(clientId) {
            try {
                Utils.log(`Fetch client par ID: ${clientId}`);
                const url = `https://courtage.modulr.fr/fr/scripts/clients/clients_card.php?id=${clientId}`;

                const response = await fetch(url, {
                    method: 'GET',
                    credentials: 'include',
                    headers: { 'Accept': 'text/html' }
                });

                if (!response.ok) {
                    Utils.log(`  Erreur HTTP ${response.status} pour client ${clientId}`);
                    return null;
                }

                const html = await response.text();
                const doc = Utils.parseHTML(html);

                return this.parseClientCard(doc, html, clientId);
            } catch (error) {
                Utils.log(`Erreur fetch client ${clientId}:`, error.message || error);
                return null; // Ne pas propager l'erreur
            }
        },

        // Enrichir les données avec les correspondances trouvées
        enrichData(data) {
            Utils.log('Enrichissement des données...');

            // Emails envoyés
            data.emailsSent.forEach(e => {
                if (e.toEmail) {
                    const clientInfo = this.getClientInfo(e.toEmail);
                    if (clientInfo) {
                        e.clientId = clientInfo.id;
                        e.clientName = clientInfo.name;
                        e.clientEmail = clientInfo.email;
                        e.clientResolved = true;
                    }
                }
            });

            // Emails affectés - utiliser le nom de l'affectation
            data.emailsAffected.forEach(e => {
                if (e.clientId){
                    const info=this.getClientInfo(e.clientId);
                    if(info)Object.assign(e,{clientName:info.name,clientEmail:info.email,clientResolved:true});
                    return;
                }
                if (e.affectedTo) {
                    const clientInfo = this.getClientInfo(e.affectedTo);
                    if (clientInfo) {
                        e.clientId = clientInfo.id;
                        e.clientName = clientInfo.name;
                        e.clientEmail = clientInfo.email;
                        e.clientResolved = true;
                        return;
                    }
                }
                // Sinon essayer avec l'email de l'expéditeur
                if (e.fromEmail) {
                    const clientInfo = this.getClientInfo(e.fromEmail);
                    if (clientInfo) {
                        e.clientId = clientInfo.id;
                        e.clientName = clientInfo.name;
                        e.clientEmail = clientInfo.email;
                        e.clientResolved = true;
                    }
                }
            });

            // Tâches
            [...data.tasksCompleted, ...data.tasksOverdue].forEach(t => {
                if (t.clientId) {
                    const clientInfo = this.getClientInfo(t.clientId);
                    if (clientInfo) {
                        t.clientName = clientInfo.name;
                        t.clientEmail = clientInfo.email;
                        t.clientResolved = true;
                    }
                } else if (t.client) {
                    const clientInfo = this.getClientInfo(t.client);
                    if (clientInfo) {
                        t.clientId = clientInfo.id;
                        t.clientName = clientInfo.name;
                        t.clientEmail = clientInfo.email;
                        t.clientResolved = true;
                    }
                }
            });

            // Logs (devis, contrats, sinistres) : enrichir uniquement avec un
            // véritable client_id identifié dans le journal.
            [...data.estimates, ...data.policies, ...data.claims, ...data.logs, ...(data.auditLogs || [])].forEach(log => {
                if (log.clientId) {
                    const clientInfo = this.getClientInfo(log.clientId);
                    if (clientInfo) {
                        log.clientId = clientInfo.id;
                        log.clientName = clientInfo.name;
                        log.clientEmail = clientInfo.email;
                        log.clientResolved = true;
                    }
                }
            });
        },

        // Obtenir les infos client depuis l'index
        getClientInfo(identifier) {
            if (!identifier) return null;
            const key = identifier.toString().toLowerCase().trim();
            return this.clientIndex.get(key) || null;
        },

        // Réinitialiser l'index
        reset() {
            this.clientIndex.clear();
        }
    };

    // ============================================
    // DICTIONNAIRE MÉTIER DES ÉVÉNEMENTS
    // ============================================
    const ActivityDictionary = {
        classify(log) {
            const action = String(log?.actionRaw || log?.action || '').toLowerCase();
            const fields = (log?.changes || []).map(change => change.fieldRaw);

            if (/insertion|création|insert/.test(action)) {
                return { kind: 'creation', label: 'Création', subtype: 'creation' };
            }
            if (/suppression|delete/.test(action)) {
                return { kind: 'deletion', label: 'Suppression', subtype: 'suppression' };
            }

            const rules = [
                { subtype: 'etat', label: 'État', fields: ['status', 'estimate_status', 'policy_status'] },
                { subtype: 'apporteur', label: 'Apporteur', fields: ['producer_id', 'producer', 'business_introducer_id'] },
                { subtype: 'compagnie', label: 'Compagnie', fields: ['company_id', 'company'] },
                { subtype: 'referent', label: 'Référent', fields: ['referent_user_id', 'manager_user_id', 'user_id'] },
                { subtype: 'produit', label: 'Produit', fields: ['product_id', 'product_type_id'] },
                { subtype: 'tarif', label: 'Tarif / prime', fields: ['premium', 'total_amount', 'commission'] },
                { subtype: 'dates', label: 'Dates', fields: ['effective_date', 'start_date', 'end_date', 'renewal_date', 'expiration_date', 'validity_date', 'expiry_date'] },
                { subtype: 'client', label: 'Client', fields: ['client_id'] }
            ];

            for (const rule of rules) {
                if (fields.some(field => rule.fields.includes(field))) {
                    return { kind: 'update', label: rule.label, subtype: rule.subtype };
                }
            }

            return { kind: 'update', label: 'Autre modification', subtype: 'autre' };
        },

        summarize(log) {
            const classification = this.classify(log);
            const meaningful = (log?.changes || []).filter(change =>
                !['last_update', 'last_update_user_id', 'creation_date', 'creation_user_id'].includes(change.fieldRaw)
            );

            if (classification.kind === 'creation') return 'Nouveau dossier créé';
            if (classification.kind === 'deletion') return 'Dossier supprimé';
            if (!meaningful.length) return classification.label;

            const main = meaningful.find(change => {
                if (classification.subtype === 'etat') return change.fieldRaw === 'status';
                if (classification.subtype === 'compagnie') return change.fieldRaw === 'company_id';
                if (classification.subtype === 'apporteur') return /producer/.test(change.fieldRaw);
                if (classification.subtype === 'referent') return /referent|manager_user|^user_id$/.test(change.fieldRaw);
                return true;
            }) || meaningful[0];

            const before = Utils.translateValue(main.oldValueRaw || main.oldValue || '-');
            const after = Utils.translateValue(main.newValueRaw || main.newValue || '-');

            if (before && before !== '-' && after && after !== '-') {
                return `${classification.label} : ${before} → ${after}`;
            }
            if (after && after !== '-') return `${classification.label} → ${after}`;
            return classification.label;
        },

        counts(logs) {
            const result = { creation: 0, update: 0, deletion: 0, subtypes: {} };
            for (const log of logs || []) {
                const c = this.classify(log);
                result[c.kind] = (result[c.kind] || 0) + 1;
                if (c.kind === 'update') {
                    result.subtypes[c.subtype] = (result.subtypes[c.subtype] || 0) + 1;
                }
            }
            return result;
        }
    };


    // ============================================
    // BIBLIOTHÈQUE MÉTIER DE JOURNALISATION
    // La donnée brute n'est jamais supprimée. Cette couche ne fait que l'interpréter.
    // ============================================
    const CustomFieldDictionary = {
        version: '2026-10-21',
        fields: {"1":{"code":"cl.custom_0","label":"Régime","entity":"Client"},"2":{"code":"cl.custom_1","label":"Statut","entity":"Client"},"3":{"code":"es.custom_0","label":"Date d’effet souhaitée","entity":"Devis"},"4":{"code":"es.custom_1","label":"Offre santé actuelle","entity":"Devis"},"5":{"code":"es.custom_2","label":"Offre santé retenue","entity":"Devis"},"6":{"code":"es.custom_3","label":"Date de finalisation de l’offre","entity":"Devis"},"9":{"code":"es.custom_4","label":"Urgent","entity":"Devis"},"10":{"code":"es.custom_5","label":"Devis différé","entity":"Devis"},"11":{"code":"es.custom_6","label":"Contrat concurrent","entity":"Devis"},"12":{"code":"es.custom_7","label":"Assureur concurrent","entity":"Devis"},"13":{"code":"es.custom_8","label":"Cotisation contrat concurrent","entity":"Devis"},"14":{"code":"es.custom_9","label":"Date de mise en place du nouveau contrat","entity":"Devis"},"15":{"code":"es.custom_10","label":"En cours de souscription","entity":"Devis"},"16":{"code":"es.custom_11","label":"Contrat à remplacer (à utiliser que si un contrat est en cours chez nous)","entity":"Devis"},"18":{"code":"es.custom_12","label":"Binôme commercial","entity":"Devis"},"19":{"code":"es.custom_13","label":"Devis prêt","entity":"Devis"},"20":{"code":"es.custom_14","label":"Date de dernière relance ou envoi du devis","entity":"Devis"},"22":{"code":"cl.custom_2","label":"Opportunité commerciale - Qualité du Lead","entity":"Client"},"23":{"code":"cl.custom_3","label":"Opération commerciale","entity":"Client"},"24":{"code":"cl.custom_4","label":"Date dernier contact commercial","entity":"Client"},"25":{"code":"cl.custom_5","label":"Collaborateur ayant recontacté le prospect / client","entity":"Client"},"26":{"code":"cl.custom_6","label":"Nom cabinet","entity":"Client"},"27":{"code":"cl.custom_7","label":"Adresse mail","entity":"Client"},"28":{"code":"cl.custom_8","label":"Adresse postale","entity":"Client"},"29":{"code":"cl.custom_9","label":"Nom du contact","entity":"Client"},"30":{"code":"cl.custom_10","label":"Numéro de téléphone","entity":"Client"},"31":{"code":"cl.custom_11","label":"Notes et historiques Apporteur","entity":"Client"},"32":{"code":"es.custom_15","label":"Numéro de police concurrent","entity":"Devis"},"33":{"code":"es.custom_16","label":"Adresse assureur concurrent","entity":"Devis"},"34":{"code":"es.custom_17","label":"Code postal assureur concurrent","entity":"Devis"},"35":{"code":"es.custom_18","label":"Ville assureur concurrent","entity":"Devis"},"38":{"code":"es.custom_20","label":"Marque/Modèle du véhicule","entity":"Devis"},"40":{"code":"es.custom_22","label":"Date de première mise en circulation","entity":"Devis"},"41":{"code":"es.custom_23","label":"Kilométrage actuel","entity":"Devis"},"43":{"code":"es.custom_25","label":"Financement du véhicule","entity":"Devis"},"44":{"code":"es.custom_26","label":"Nombre de kilomètres par an","entity":"Devis"},"45":{"code":"es.custom_27","label":"Mode de stationnement","entity":"Devis"},"46":{"code":"es.custom_28","label":"Fréquence d'utilisation","entity":"Devis"},"48":{"code":"es.custom_30","label":"Date d'obtention du permis","entity":"Devis"},"50":{"code":"es.custom_32","label":"Conducteur principal - Nom","entity":"Devis"},"51":{"code":"es.custom_33","label":"Conducteur principal - Prénom","entity":"Devis"},"52":{"code":"es.custom_34","label":"Conducteur principal - Date de naissance","entity":"Devis"},"53":{"code":"es.custom_35","label":"Points perdus sur le permis","entity":"Devis"},"54":{"code":"es.custom_36","label":"Permis suspendu ou annulé","entity":"Devis"},"56":{"code":"es.custom_38","label":"Conduit un autre véhicule","entity":"Devis"},"57":{"code":"es.custom_39","label":"Conducteur secondaire","entity":"Devis"},"58":{"code":"es.custom_40","label":"Conducteur secondaire - Nom","entity":"Devis"},"59":{"code":"es.custom_41","label":"Conducteur secondaire - Prénom","entity":"Devis"},"60":{"code":"es.custom_42","label":"Type de couverture souhaitée","entity":"Devis"},"62":{"code":"es.custom_19","label":"Carte grise définitive (décocher si provisoire)","entity":"Devis"},"63":{"code":"es.custom_24","label":"Usage du véhicule","entity":"Devis"},"64":{"code":"es.custom_21","label":"Catégorie permis de conduire","entity":"Devis"},"65":{"code":"es.custom_29","label":"Date d'effet du contrat concurrent","entity":"Devis"},"66":{"code":"es.custom_31","label":"Nombre de véhicules au foyer, y compris celui-ci","entity":"Devis"},"67":{"code":"es.custom_43","label":"Origine du véhicule","entity":"Devis"},"68":{"code":"es.custom_44","label":"Sinistres déclarés sur les 3 dernières années ?","entity":"Devis"},"69":{"code":"es.custom_45","label":"Conformité du relevé d'information","entity":"Devis"},"70":{"code":"es.custom_37","label":"Type d'habitation","entity":"Devis"},"71":{"code":"es.custom_46","label":"Qualité de résidence","entity":"Devis"},"72":{"code":"es.custom_47","label":"Carte grise du véhicule à assurer","entity":"Devis"},"73":{"code":"es.custom_48","label":"Relevé d'informations conforme","entity":"Devis"},"74":{"code":"es.custom_49","label":"Permis de conduire","entity":"Devis"},"75":{"code":"es.custom_50","label":"CRM - Bonus/Malus","entity":"Devis"},"76":{"code":"es.custom_51","label":"RIB paiement des cotisations","entity":"Devis"},"77":{"code":"es.custom_52","label":"Pièce d'identité du souscripteur","entity":"Devis"},"78":{"code":"es.custom_53","label":"Mandat de résiliation signé","entity":"Devis"},"80":{"code":"es.custom_54","label":"Statut","entity":"Devis"},"81":{"code":"es.custom_55","label":"Composition familiale","entity":"Devis"},"83":{"code":"es.custom_57","label":"Hospitalisation","entity":"Devis"},"84":{"code":"es.custom_58","label":"Soins courants","entity":"Devis"},"85":{"code":"es.custom_59","label":"Dentaire","entity":"Devis"},"86":{"code":"es.custom_60","label":"Optique","entity":"Devis"},"87":{"code":"es.custom_61","label":"Prévention / Médecine douce","entity":"Devis"},"88":{"code":"es.custom_62","label":"Médicaments non remboursés","entity":"Devis"},"89":{"code":"es.custom_63","label":"Chambre particulière","entity":"Devis"},"90":{"code":"es.custom_64","label":"Dépassement d’honoraires","entity":"Devis"},"91":{"code":"es.custom_65","label":"Orthodontie non remboursée","entity":"Devis"},"92":{"code":"es.custom_66","label":"Orthodontie enfant -16 ans","entity":"Devis"},"93":{"code":"es.custom_67","label":"Forfait dentaire non remboursé (parodontologie, implant)","entity":"Devis"},"94":{"code":"es.custom_68","label":"Lentilles","entity":"Devis"},"95":{"code":"es.custom_69","label":"Optique complexe","entity":"Devis"},"96":{"code":"es.custom_70","label":"Cure thermale","entity":"Devis"},"97":{"code":"es.custom_56","label":"Attestation de droit","entity":"Devis"},"98":{"code":"es.custom_71","label":"Date de naissance des bénéficiaires","entity":"Devis"},"99":{"code":"es.custom_72","label":"RIB pour le remboursement des frais de santé","entity":"Devis"},"100":{"code":"es.custom_73","label":"Date d'acquisition","entity":"Devis"},"102":{"code":"cl.custom_12","label":"Numéro de sécurité sociale","entity":"Client"},"103":{"code":"es.custom_74","label":"Nombre de personnes résidant au foyer","entity":"Devis"},"104":{"code":"es.custom_75","label":"Nombre d'enfants à charge","entity":"Devis"},"105":{"code":"es.custom_76","label":"Personne Politiquement Exposée (PPE)","entity":"Devis"},"106":{"code":"es.custom_77","label":"Adresse du risque","entity":"Devis"},"107":{"code":"es.custom_78","label":"Code Postal du risque","entity":"Devis"},"108":{"code":"es.custom_79","label":"Ville du risque","entity":"Devis"},"109":{"code":"es.custom_80","label":"Statut d'occupation","entity":"Devis"},"110":{"code":"es.custom_81","label":"Type de résidence","entity":"Devis"},"111":{"code":"es.custom_82","label":"Si Appartement : Étage","entity":"Devis"},"112":{"code":"es.custom_83","label":"Superficie habitable (m²)","entity":"Devis"},"113":{"code":"es.custom_84","label":"Nombre de pièces","entity":"Devis"},"114":{"code":"es.custom_85","label":"Surface dépendances (m²)","entity":"Devis"},"115":{"code":"es.custom_86","label":"Garage","entity":"Devis"},"116":{"code":"es.custom_87","label":"Véranda","entity":"Devis"},"117":{"code":"es.custom_88","label":"Piscine","entity":"Devis"},"118":{"code":"es.custom_89","label":"Construction en bois","entity":"Devis"},"119":{"code":"es.custom_90","label":"Bâtiment classé monuments historiques","entity":"Devis"},"120":{"code":"es.custom_91","label":"Immeuble de grande hauteur (IGH)","entity":"Devis"},"121":{"code":"es.custom_92","label":"Installation chauffage bois (insert, poêle...)","entity":"Devis"},"122":{"code":"es.custom_93","label":"Système d'alarme vol","entity":"Devis"},"124":{"code":"es.custom_95","label":"Animaux domestiques (type et/ou nombre)","entity":"Devis"},"125":{"code":"es.custom_96","label":"Durée d'inhabitation (par an)","entity":"Devis"},"126":{"code":"es.custom_97","label":"Capital mobilier total","entity":"Devis"},"127":{"code":"es.custom_98","label":"Dont Objets de valeur / précieux","entity":"Devis"},"128":{"code":"es.custom_99","label":"Dont Objets sensibles","entity":"Devis"},"129":{"code":"es.custom_100","label":"Déjà assuré","entity":"Devis"},"130":{"code":"es.custom_101","label":"Assureur précédent","entity":"Devis"},"131":{"code":"es.custom_102","label":"Résilié par un assureur (24 mois)","entity":"Devis"},"132":{"code":"es.custom_103","label":"Sinistres (36 derniers mois)","entity":"Devis"},"133":{"code":"es.custom_104","label":"Nombre de sinistres (36 mois)","entity":"Devis"},"134":{"code":"es.custom_105","label":"Dégâts des eaux","entity":"Devis"},"135":{"code":"es.custom_106","label":"Incendie et événements clim.","entity":"Devis"},"136":{"code":"es.custom_107","label":"Vol et vandalisme","entity":"Devis"},"137":{"code":"es.custom_108","label":"Bris de glace","entity":"Devis"},"138":{"code":"es.custom_109","label":"Responsabilité civile vie privée","entity":"Devis"},"139":{"code":"es.custom_110","label":"Responsabilité civile occupant","entity":"Devis"},"140":{"code":"es.custom_111","label":"Protection juridique","entity":"Devis"},"141":{"code":"es.custom_112","label":"Montant Bris de glace Véranda","entity":"Devis"},"142":{"code":"es.custom_113","label":"Montant Piscine","entity":"Devis"},"143":{"code":"es.custom_114","label":"Montant Équipements extérieurs","entity":"Devis"},"144":{"code":"es.custom_115","label":"RC chambre d'hôtes","entity":"Devis"},"145":{"code":"es.custom_116","label":"RC assistante maternelle","entity":"Devis"},"146":{"code":"es.custom_117","label":"RC Accueil à domicile","entity":"Devis"},"147":{"code":"es.custom_118","label":"Assurance scolaire","entity":"Devis"},"148":{"code":"es.custom_119","label":"Nombre d'enfants (Ass. Scolaire)","entity":"Devis"},"149":{"code":"es.custom_120","label":"Date d'effet souhaitée","entity":"Devis"},"150":{"code":"es.custom_121","label":"Fractionnement souhaité","entity":"Devis"},"152":{"code":"es.custom_94","label":"Bail ou Titre de propriété","entity":"Devis"},"153":{"code":"es.custom_122","label":"Spécificité de la maison","entity":"Devis"},"154":{"code":"es.custom_123","label":"Résidence principale ou secondaire","entity":"Devis"},"155":{"code":"es.custom_124","label":"Nombre total d’étages de l’immeuble","entity":"Devis"},"156":{"code":"es.custom_125","label":"Combien d’étages fait la maison","entity":"Devis"}},
        listValues: {
            'cl.custom_0': {'131':'Alsace Moselle','112':'CPAM','113':'Local','115':'MSA Exploitant','116':'MSA Salarié','114':'RSI/SSI'},
            'cl.custom_2': {'148':'0 - Client / Prospect à catégoriser','149':'1 - Client sans opportunité commerciale','150':'2 - Client froid - Potentiel commercial peu probable','151':'3 - Client chaud - Potentiel commercial possible','152':'4 - Client très chaud - Potentiel commercial certain','155':'B - Bénéficiaire - Sans potentiel commercial'},
            'cl.custom_3': {'154':'Opération anciens clients ALLIANZ','153':'Opération santé APRIL'},
            'cl.custom_5': {'138':'Eddy','144':'Ghais','141':'Jake','217':'Louli','139':'Nadia','163':'Youness','140':'ZZZ_Faicel','142':'ZZZ_Inssaf','143':'ZZZ_Wesley'}
        },
        get(id) {
            return this.fields[String(id || '').trim()] || null;
        },
        decodeList(code, value) {
            const raw = String(value ?? '').trim();
            return this.listValues[code]?.[raw] || raw;
        },
        describe(id) {
            const item = this.get(id);
            return item ? `${item.label} (${item.code})` : `Champ personnalisé #${id || '?'}`;
        }
    };

    // ============================================
    // BIBLIOTHÈQUE MÉTIER DE JOURNALISATION
    // Mapping validé ensemble : le brut est conservé, l'interprétation est additive.
    // ============================================
    const JournalEventDictionary = {
        normalize(value) {
            return String(value || '')
                .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                .toLowerCase()
                .replace(/[^a-z0-9_$<>]+/g, '_')
                .replace(/^_+|_+$/g, '');
        },

        domain(log) {
            const table = this.normalize(`${log?.tableRaw || ''} ${log?.table || ''}`);
            if (/custom_fields_values|valeurs_des_champs_personnalises/.test(table)) return 'Champs personnalisés';
            if (/estimate|devis/.test(table)) return 'Devis';
            if (/polic|contrat/.test(table)) return 'Contrats';
            if (/claim|sinistre/.test(table)) return 'Sinistres';
            if (/task|tache/.test(table)) return 'Tâches';
            if (/email_reference/.test(table)) return 'Emails · références';
            if (/document|ged|blob|file/.test(table) && !/sent_emails_attachments/.test(table)) return 'GED / Documents';
            if (/email|sent_email/.test(table)) return 'Emails';
            if (/client/.test(table)) return 'Clients';
            if (/user|utilisateur/.test(table)) return 'Utilisateurs';
            return log?.table || log?.tableRaw || 'Autre';
        },

        change(log, ...names) {
            const wanted = names.map(name => this.normalize(name));
            return (log?.changes || []).find(c => wanted.includes(this.normalize(c.fieldRaw)));
        },

        newValue(log, ...names) {
            const c = this.change(log, ...names);
            return String(c?.newValueRaw ?? c?.newValue ?? '').trim();
        },

        classify(log) {
            const action = this.normalize(log?.actionRaw || log?.action);
            const domain = this.domain(log);
            const changes = log?.changes || [];
            const fields = changes.map(c => this.normalize(c.fieldRaw));
            const has = (...names) => fields.some(field => names.map(n=>this.normalize(n)).includes(field));
            const isInsert = /insertion|creation|insert/.test(action);
            const isDelete = /suppression|delete/.test(action);

            if (domain === 'Champs personnalisés') {
                const fieldId = this.newValue(log, 'custom_field_id') || this.change(log,'custom_field_id')?.oldValueRaw;
                const meta = CustomFieldDictionary.get(fieldId);
                const meaningful = changes.find(c => /^value(?:_|$)/i.test(c.fieldRaw || '') &&
                    !/custom_field_value_id/i.test(c.fieldRaw || '') &&
                    String(c.newValueRaw ?? c.newValue ?? '').trim() &&
                    String(c.newValueRaw ?? c.newValue ?? '').trim() !== '-');
                if (isInsert && !meaningful) {
                    return {known:true,technical:true,domain,label:`Initialisation technique · ${meta?.label || 'champ personnalisé'}`,subtype:'custom_init',confidence:'forte'};
                }
                return {known:!!meta,technical:false,domain,label:meaningful ? `Champ renseigné · ${meta?.label || ('#'+fieldId)}` : `Champ modifié · ${meta?.label || ('#'+fieldId)}`,subtype:'custom_value',confidence:meta?'forte':'à qualifier'};
            }

            if(domain==='Tâches'&&this.normalize(this.newValue(log,'status'))==='seen'&&
                this.normalize(this.change(log,'status')?.oldValueRaw)==='to_seen'&&fields.every(f=>['status','last_update','last_update_user_id'].includes(f)))
                return {known:true,technical:true,domain,label:'Tâche marquée comme vue',subtype:'task_seen',confidence:'forte'};
            if (domain === 'Tâches') {
                const eventType = this.newValue(log, 'event_type');
                const origin = this.normalize(this.newValue(log, 'origin'));
                if (eventType === '47' && origin === 'automatic') return {known:true,technical:true,domain,label:'Événement automatique · email reçu',subtype:'task_email_received',confidence:'forte'};
                if (eventType === '48' && origin === 'automatic') return {known:true,technical:true,domain,label:'Événement automatique · email envoyé',subtype:'task_email_sent',confidence:'forte'};
                if (eventType === '49') return {known:true,technical:true,domain,label:'Trace ModulR · appel entrant',subtype:'task_call_in',confidence:'forte'};
                if (eventType === '50') return {known:true,technical:true,domain,label:'Trace ModulR · appel sortant',subtype:'task_call_out',confidence:'forte'};
                const state = this.normalize(this.newValue(log,'task_state'));
                if (['cancelled','canceled','annule','annulee'].includes(state)) return {known:true,technical:false,domain,label:'Tâche annulée',subtype:'task_cancel',confidence:'forte'};
                const closed = this.change(log,'closing_date','completion_date','completed_date','closed_date','date_de_cloture');
                if (closed) {
                    const before=String(closed.oldValueRaw||'-').trim(), after=String(closed.newValueRaw||'-').trim();
                    if ((before==='-'||!before) && after && after!=='-') return {known:true,technical:false,domain,label:'Tâche clôturée',subtype:'task_close',confidence:'forte'};
                    if (before && before!=='-' && (!after||after==='-')) return {known:true,technical:false,domain,label:'Tâche rouverte',subtype:'task_reopen',confidence:'forte'};
                }
                if (has('recall_date','due_date')) return {known:true,technical:false,domain,label:'Tâche replanifiée',subtype:'task_reschedule',confidence:'forte'};
                if (has('notes','note','content','description')) return {known:true,technical:false,domain,label:'Note de suivi modifiée',subtype:'task_note',confidence:'forte'};
                if (has('task_recipient','recipient_user_id','user_id')) return {known:true,technical:false,domain,label:'Tâche réaffectée',subtype:'task_assign',confidence:'forte'};
                if (isInsert) return {known:true,technical:false,domain,label:'Tâche créée',subtype:'task_create',confidence:'forte'};
            }

            if (domain === 'Emails') {
                const actionCode=this.newValue(log,'action');
                const deleted=this.newValue(log,'deleted');
                const read=this.change(log,'read');
                const status=this.change(log,'status','statut');
                const target=changes.find(c => ['client_id','estimate_id','policy_id','claim_id','company_id','contact_id','folder_id'].includes(c.fieldRaw) &&
                    String(c.newValueRaw ?? '').trim() && String(c.newValueRaw).trim()!=='-');

                if (actionCode==='3' && deleted==='1') return {known:true,technical:false,domain,label:'Email supprimé',subtype:'email_delete',confidence:'forte'};
                if (log.tableKey==='emails' && actionCode==='1' && target) return {known:true,technical:false,domain,label:'Email classé / rattaché',subtype:'email_classified',confidence:'forte'};
                if (read) {
                    const before=String(read.oldValueRaw||'-').trim(), after=String(read.newValueRaw||'-').trim();
                    if (after==='1') return {known:true,technical:false,domain,label:'Email lu',subtype:'email_read',confidence:'forte'};
                    if (before==='1' && (!after||after==='-')) return {known:true,technical:false,domain,label:'Email remis non lu',subtype:'email_unread',confidence:'forte'};
                }
                if (status) {
                    const after=this.normalize(status.newValueRaw);
                    if (log.tableKey==='sent_emails' && ['sent','envoye','envoyee'].includes(after)) return {known:true,technical:false,domain,label:'Email envoyé',subtype:'email_sent',confidence:'forte'};
                    if (after.includes('email_in_queue') || after.includes('queue')) return {known:true,technical:true,domain,label:'Email mis en file d’envoi',subtype:'email_queue',confidence:'forte'};
                }
                if (has('assigned_to','assigned_by')) return {known:true,technical:false,domain,label:'Email attribué à un collaborateur',subtype:'email_assign',confidence:'forte'};
                // Les écritures intermédiaires de composition ne sont pas des actions métiers.
                if(log.tableKey==='sent_emails'&&has('blob_id')&&has('recipient_name','send_date')&&!has('status','action'))
                    return {known:true,technical:true,domain,label:'Mise à jour des données du message',subtype:'email_metadata',confidence:'forte'};
                const technicalEmailFields = new Set(['blob_id','last_update','last_update_user_id','send_date',
                    'origin','email_origin','from','sender','sender_id','to','recipient','subject',
                    'eml_message_id','uid','creation_date','creation_user_id']);
                if (changes.length && changes.every(c => technicalEmailFields.has(this.normalize(c.fieldRaw)))) {
                    return {known:true,technical:true,domain,label:'Préparation technique de l’email',subtype:'email_draft_metadata',confidence:'forte'};
                }
                if (isInsert && has('email_id','blob_id','uid')) return {known:true,technical:true,domain,label:'Email importé lors de la relève',subtype:'email_import',confidence:'forte'};
                if (isInsert && has('sent_email_id','send_date','to','subject')) return {known:true,technical:true,domain,label:'Préparation technique d’un email envoyé',subtype:'email_create',confidence:'forte'};
            }

            if (domain === 'GED / Documents') {
                if(!isInsert&&!isDelete&&fields.length&&fields.every(f=>['last_update','last_update_user_id','derniere_mise_a_jour'].includes(f)))
                    return {known:true,technical:true,domain,label:'Horodatage du document',subtype:'ged_timestamp',confidence:'forte'};
                if (has('last_consulting_date')) return {known:true,technical:false,domain,label:'Document consulté',subtype:'ged_consult',confidence:'forte'};
                if (this.newValue(log,'deleted')==='1' || isDelete) return {known:true,technical:false,domain,label:'Document supprimé',subtype:'ged_delete',confidence:'forte'};
                if (has('filename','title') && !isInsert) return {known:true,technical:false,domain,label:'Document renommé',subtype:'ged_rename',confidence:'forte'};
                if (isInsert) return {known:true,technical:false,domain,label:'Document créé dans ModulR',subtype:'ged_insert',confidence:'forte'};
            }

            if (domain === 'Emails · références') return {known:true,technical:true,domain,label:'Référence technique de conversation email',subtype:'email_reference',confidence:'forte'};
            if (domain === 'Utilisateurs' && has('email_filter')) return {known:true,technical:true,domain,label:'Filtre de boîte email modifié',subtype:'email_filter',confidence:'forte'};
            if (domain === 'Utilisateurs' && has('session_id')) return {known:true,technical:true,domain,label:'Session utilisateur mise à jour',subtype:'user_session',confidence:'forte'};

            if (['Devis','Contrats','Sinistres'].includes(domain)) {
                const c=ActivityDictionary.classify(log);
                return {known:c.subtype!=='autre'||c.kind!=='update',technical:false,domain,label:c.label,subtype:`${domain.toLowerCase()}_${c.subtype||c.kind}`,confidence:c.subtype==='autre'?'à qualifier':'forte'};
            }

            if(domain==='Utilisateurs'&&has('modulrsys_news_configuration_ended')&&fields.length===1)
                return {known:true,technical:true,domain,label:'Configuration des actualités ModulR',subtype:'news_preferences',confidence:'forte'};
            if(this.normalize(domain)==='etiquettes'&&isInsert&&has('tag_id'))
                return {known:true,technical:false,domain,label:'Création d’une étiquette',subtype:'tag_create',confidence:'forte'};
            if(domain==='Clients'&&!isDelete){
                if(isInsert)return {known:true,technical:false,domain,label:'Création de la fiche client',subtype:'client_create',confidence:'forte'};
                if(has('type_d_appartenance','groupe_parent','parent_group_id','group_type','group_id','membership_type'))return {known:true,technical:false,domain,label:'Lien de groupe modifié',subtype:'client_group',confidence:'forte'};
                if(has('address','adresse','zip_code','postcode','postal_code','city','ville','code_postal','phone','telephone','mobile','email'))return {known:true,technical:false,domain,label:'Coordonnées client modifiées',subtype:'client_address',confidence:'forte'};
            }
            if (domain === 'Clients' && has('important_note')) return {known:true,technical:false,domain,label:'Note importante client modifiée',subtype:'client_important_note',confidence:'forte'};
            if (isDelete) return {known:true,technical:false,domain,label:'Suppression',subtype:'delete',confidence:'moyenne'};
            if (isInsert) return {known:false,technical:false,domain,label:'Création à classifier',subtype:'unknown_creation',confidence:'à qualifier'};
            return {known:false,technical:false,domain,label:'À classifier',subtype:'unknown',confidence:'à qualifier'};
        },

        rawDetails(log, limit=12) {
            const changes=log?.changes||[];
            if(!changes.length) return 'Aucun champ détaillé exposé par ModulR';
            const parts=changes.slice(0,limit).map(change=>{
                let field=change.field||change.fieldRaw||'Champ';
                if(change.fieldRaw==='custom_field_id'){
                    const meta=CustomFieldDictionary.get(change.newValueRaw||change.oldValueRaw);
                    if(meta) field=`Champ personnalisé · ${meta.label} (${meta.code})`;
                }
                const before=String(change.oldValueRaw ?? change.oldValue ?? '-').trim()||'-';
                const after=String(change.newValueRaw ?? change.newValue ?? '-').trim()||'-';
                return `${field}: ${before} → ${after}`;
            });
            if(changes.length>limit) parts.push(`+${changes.length-limit} autre(s) champ(s)`);
            return parts.join(' · ');
        },

        stats(logs) {
            const stats={total:0,known:0,unknown:0,technical:0};
            for(const log of logs||[]){
                const c=this.classify(log);
                stats.total++;
                if(c.technical) stats.technical++;
                if(c.known) stats.known++; else stats.unknown++;
            }
            return stats;
        }
    };

    // ============================================
    // CROISEMENT MÉTIER DES SOURCES
    // N'ajoute jamais silencieusement un doublon : la source principale reste prioritaire.
    // ============================================
    const JournalIntelligence = {
        normalize(value){ return JournalEventDictionary.normalize(value); },
        time(log){ const m=String(log?.date||'').match(/(\d{1,2}:\d{2})/); return m?m[1].padStart(5,'0'):''; },
        change(log,name){ return JournalEventDictionary.change(log,name); },
        newValue(log,name){ return JournalEventDictionary.newValue(log,name); },
        clientId(log){
            if(log?.clientId) return String(log.clientId);
            const c=this.change(log,'client_id');
            const v=String(c?.newValueRaw||c?.oldValueRaw||'').trim();
            if(/^\d+$/.test(v)) return v;
            const table=this.normalize(`${log?.tableRaw||''} ${log?.table||''}`);
            if(/(^|_)clients?(_|$)/.test(table) && /^\d+$/.test(String(log?.entityId||''))) return String(log.entityId);
            return null;
        },
        entityValue(log,name){
            const c=this.change(log,name);
            const v=String(c?.newValueRaw||c?.oldValueRaw||'').trim();
            return v && v!=='-' ? v : '';
        },
        addedText(before,after){
            const a=Utils.cleanRichText(before||''), b=Utils.cleanRichText(after||'');
            if(!b) return '';
            if(a && b.startsWith(a)) return b.slice(a.length).replace(/^\s*[-–—:;,.]*\s*/,'').trim() || b;
            return b;
        },
        // Les listes dépendent des filtres et de la pagination. Le journal personnel
        // valide les actions, même si le message n'est plus visible dans la boîte.
        reconcileMail(data, user, date) {
            const owner=Utils.resolveUserKey(user);
            if(!owner) return;
            const groups=new Map();
            for(const log of data.auditLogs || []){
                const id=String(log.entityId||'');
                if(!['emails','sent_emails'].includes(log.tableKey) || !/^[1-9]\d*$/.test(id)) continue;
                if(Utils.resolveUserKey(log.user)!==owner || String(log.date).match(/\b\d{2}\/\d{2}\/\d{4}\b/)?.[0]!==date) continue;
                const key=log.tableKey+':'+id;
                if(!groups.has(key)) groups.set(key,[]);
                groups.get(key).push(log);
            }
            for(const sent of [true,false]){
                const field=sent?'emailsSent':'emailsAffected';
                const byId=new Map(data[field].map(mail=>[String(mail.id),mail]));
                for(const logs of groups.values()){
                    if((logs[0].tableKey==='sent_emails')!==sent) continue;
                    const id=String(logs[0].entityId);
                    const proof=logs.find(log=>JournalEventDictionary.classify(log).subtype===(sent?'email_sent':'email_classified'));
                    if(!proof){
                        if(sent && logs.some(log=>this.newValue(log,'status')==='email_send_failure')) byId.delete(id);
                        continue;
                    }
                    if(byId.has(id)) continue;
                    const value=name=>logs.map(log=>this.entityValue(log,name)).find(Boolean)||'';
                    const clients=new Set(logs.map(log=>this.clientId(log)).filter(Boolean));
                    const mail={id,date,time:this.time(proof),source:'journal',body:'',
                        subject:value('subject')||'Email n° '+id,
                        clientId:clients.size===1?[...clients][0]:null,
                        clientName:clients.size===1?(logs.find(log=>log.clientName)?.clientName||''):''};
                    if(sent) mail.toEmail=value('to');
                    else Object.assign(mail,{from:value('from'),fromEmail:value('from'),affectedTo:''});
                    byId.set(id,mail);
                }
                data[field]=[...byId.values()];
            }
        },
        analyze({auditLogs=[],tasksCompleted=[],emailsSent=[],emailsAffected=[],aircallCalls=[],auditMeta={}}={}){
            const events=[];
            const uniqueById=(items,idFn)=>{ const map=new Map(); for(const item of items){const id=idFn(item); if(id&&!map.has(id)) map.set(id,item);} return map; };
            const logGroups=new Map();
            for(const log of auditLogs){
                const key=`${this.normalize(log.tableRaw||log.table)}:${log.entityId||''}`;
                if(!logGroups.has(key)) logGroups.set(key,[]);
                logGroups.get(key).push(log);
            }

            // --- Tâches : clôtures croisées, annulations exclues.
            const taskGroups=new Map();
            for(const log of auditLogs){
                if(JournalEventDictionary.domain(log)!=='Tâches' || !log.entityId) continue;
                const id=String(log.entityId);
                if(!taskGroups.has(id)) taskGroups.set(id,[]);
                taskGroups.get(id).push(log);
            }
            const journalClosed=[];
            for(const [id,group] of taskGroups){
                // La liste est triée du plus récent au plus ancien. Une réouverture ou
                // annulation postérieure invalide la clôture précédente du même dossier.
                const lastState=group.find(log=>['task_close','task_reopen','task_cancel'].includes(JournalEventDictionary.classify(log).subtype));
                if (lastState && JournalEventDictionary.classify(lastState).subtype==='task_close'){
                    const c=this.change(lastState,'closing_date')||this.change(lastState,'completion_date')||this.change(lastState,'completed_date')||this.change(lastState,'closed_date');
                    const closing=String(c?.newValueRaw||'').trim();
                    const date=closing.match(/\b\d{2}\/\d{2}\/\d{4}\b/)?.[0]||closing.replace(/^(\d{4})-(\d\d)-(\d\d).*$/,'$3/$2/$1');
                    if(!/^\d\d\/\d\d\/\d{4}$/.test(date)||date===Utils.getTodayDate())journalClosed.push({id,log:lastState});
                }
                for(const log of group){
                    const note=this.change(log,'notes');
                    if(note){
                        const delta=this.addedText(note.oldValueRaw,note.newValueRaw);
                        if(delta) events.push({category:'tasks',subtype:'task_note',source:'Journalisation',time:this.time(log),title:'Note de suivi ajoutée',clientId:this.clientId(log),clientName:log.clientName||'',entityId:id,detail:`Tâche n° ${id}`,summary:delta});
                    }
                    const recall=this.change(log,'recall_date');
                    if(recall) events.push({category:'tasks',subtype:'task_reschedule',source:'Journalisation',time:this.time(log),title:'Tâche replanifiée',clientId:this.clientId(log),clientName:log.clientName||'',entityId:id,detail:`${recall.oldValueRaw||'-'} → ${recall.newValueRaw||'-'}`,summary:''});
                }
            }
            const engineTaskMap=uniqueById(tasksCompleted,t=>String(t.id||''));
            const journalTaskMap=new Map(journalClosed.map(x=>[String(x.id),x]));
            for(const [id,t] of engineTaskMap){
                const row=journalTaskMap.get(id)?.log;
                t.closedBy=row?.user||'';
                t.closedTime=row?this.time(row):'';
                t.time=t.closedTime;
            }
            const taskJournalOnly=[...journalTaskMap.keys()].filter(id=>!engineTaskMap.has(id)).map(id=>journalTaskMap.get(id));
            const taskEngineOnly=[...engineTaskMap.keys()].filter(id=>!journalTaskMap.has(id)).map(id=>engineTaskMap.get(id));
            for(const extra of taskJournalOnly){
                const log=extra.log;
                events.push({category:'tasks',subtype:'task_close_journal_only',source:'Journalisation',time:this.time(log),title:'Tâche clôturée · Journalisation uniquement',clientId:this.clientId(log),clientName:log.clientName||'',entityId:extra.id,detail:`Tâche n° ${extra.id}`,summary:''});
            }

            // --- Emails : métadonnées et contrôle des envois.
            const emailMeta=new Map();
            for(const log of auditLogs){
                if(JournalEventDictionary.domain(log)!=='Emails' || !log.entityId) continue;
                const id=log.tableKey+':'+log.entityId;
                const meta=emailMeta.get(id)||{id,clientId:null,clientName:'',subject:'',from:'',to:''};
                meta.clientId=meta.clientId||this.clientId(log);
                meta.clientName=meta.clientName||log.clientName||'';
                for(const field of ['subject','from','to']){
                    const v=this.entityValue(log,field);
                    if(v) meta[field]=v;
                }
                emailMeta.set(id,meta);
            }
            const journalSent=[];
            for(const log of auditLogs){
                const c=JournalEventDictionary.classify(log);
                if(c.subtype==='email_sent' && log.entityId) journalSent.push({id:String(log.entityId),log});
            }
            const engineEmailMap=uniqueById(emailsSent.filter(e=>e.source!=='journal'),e=>String(e.id||''));
            const journalEmailMap=new Map(journalSent.map(x=>[x.id,x]));
            const sentJournalOnly=[...journalEmailMap.keys()].filter(id=>!engineEmailMap.has(id)).map(id=>journalEmailMap.get(id));
            const sentEngineOnly=[...engineEmailMap.keys()].filter(id=>!journalEmailMap.has(id)).map(id=>engineEmailMap.get(id));
            const recoveredSent=new Set(emailsSent.filter(e=>e.source==='journal').map(e=>String(e.id)));
            for(const extra of sentJournalOnly){
                if(recoveredSent.has(extra.id)) continue;
                const meta=emailMeta.get('sent_emails:'+extra.id)||{};
                events.push({category:'emails',subtype:'email_sent_journal_only',source:'Journalisation',time:this.time(extra.log),title:meta.subject||`Email envoyé n° ${extra.id}`,clientId:meta.clientId,clientName:meta.clientName||'',entityId:extra.id,detail:meta.to?`À ${meta.to}`:'Détecté uniquement dans la journalisation',summary:''});
            }

            // Contexte automatique event_type 47 : il peut porter le devis/contrat/sinistre.
            const auto47=auditLogs.filter(log=>JournalEventDictionary.domain(log)==='Tâches' && this.newValue(log,'event_type')==='47');
            const existingAffected=new Set(emailsAffected.map(e=>String(e.id||'')));
            for(const log of auditLogs){
                if(JournalEventDictionary.domain(log)!=='Emails' || !log.entityId) continue;
                const id=String(log.entityId), meta=emailMeta.get(log.tableKey+':'+id)||{};
                const classification=JournalEventDictionary.classify(log);
                if(classification.subtype==='email_classified'){
                    const targetFields=['client_id','estimate_id','policy_id','claim_id','company_id','contact_id','folder_id'];
                    const targetNames={client_id:'Client',estimate_id:'Devis',policy_id:'Contrat',claim_id:'Sinistre',company_id:'Compagnie',contact_id:'Contact',folder_id:'Dossier'};
                    const targets=[];
                    for(const field of targetFields){
                        const value=this.entityValue(log,field);
                        if(value) targets.push(`${targetNames[field]} ${value}`);
                    }
                    const minute=this.time(log), clientId=this.clientId(log);
                    const candidates=auto47.filter(t=>this.time(t)===minute && (!clientId || this.clientId(t)===clientId));
                    if(candidates.length===1){
                        const auto=candidates[0];
                        for(const field of ['estimate_id','policy_id','claim_id','company_id','contact_id','folder_id']){
                            const value=this.entityValue(auto,field);
                            const label=targetNames[field];
                            if(value && !targets.includes(`${label} ${value}`)) targets.push(`${label} ${value}`);
                        }
                    }
                    events.push({category:'emails',subtype:'email_classified',source:'Journalisation',time:minute,title:meta.subject||`Email n° ${id}`,clientId:clientId||meta.clientId,clientName:log.clientName||meta.clientName||'',entityId:id,detail:`Classé / rattaché · ${targets.join(' · ')||'cible non résolue'}`,summary:meta.from?`De ${meta.from}`:'',alreadyCollected:existingAffected.has(id)});
                } else if(classification.subtype==='email_read' || classification.subtype==='email_unread'){
                    events.push({category:'emails',subtype:classification.subtype,source:'Journalisation',time:this.time(log),title:meta.subject||`Email n° ${id}`,clientId:this.clientId(log)||meta.clientId,clientName:log.clientName||meta.clientName||'',entityId:id,detail:classification.label,summary:meta.from?`De ${meta.from}`:''});
                } else if(classification.subtype==='email_delete'){
                    events.push({category:'emails',subtype:'email_delete',source:'Journalisation',time:this.time(log),title:meta.subject||`Email n° ${id}`,clientId:this.clientId(log)||meta.clientId,clientName:log.clientName||meta.clientName||'',entityId:id,detail:'Supprimé via la corbeille ModulR',summary:meta.from?`De ${meta.from}`:''});
                } else if(classification.subtype==='email_assign'){
                    const by=this.entityValue(log,'assigned_by'), to=this.entityValue(log,'assigned_to');
                    events.push({category:'emails',subtype:'email_assign',source:'Journalisation',time:this.time(log),title:meta.subject||`Email n° ${id}`,clientId:this.clientId(log)||meta.clientId,clientName:log.clientName||meta.clientName||'',entityId:id,detail:`Affectation collaborateur${by?` · par ID ${by}`:''}${to?` → ID ${to}`:''}`,summary:meta.from?`De ${meta.from}`:''});
                }
            }

            const journalClassifiedMap=new Map();
            for(const event of events){
                if(event.subtype==='email_classified' && event.entityId && !journalClassifiedMap.has(String(event.entityId))){
                    journalClassifiedMap.set(String(event.entityId),event);
                }
            }
            const engineClassifiedMap=uniqueById(emailsAffected.filter(e=>e.source!=='journal'),e=>String(e.id||''));
            const classifiedJournalOnly=[...journalClassifiedMap.keys()].filter(id=>!engineClassifiedMap.has(id)).map(id=>({id,event:journalClassifiedMap.get(id)}));
            const classifiedEngineOnly=[...engineClassifiedMap.keys()].filter(id=>!journalClassifiedMap.has(id)).map(id=>engineClassifiedMap.get(id));

            // --- GED : regrouper insertion + renommage. Les PJ d'emails ne sont pas comptées comme classement GED.
            const attachmentDocumentIds=new Set();
            for(const log of auditLogs){
                const table=this.normalize(`${log.tableRaw||''} ${log.table||''}`);
                if(!/sent_emails_attachments|pieces_jointes_des_emails_envoyes/.test(table)) continue;
                const docId=this.entityValue(log,'document_id');
                if(docId) attachmentDocumentIds.add(docId);
            }
            const docGroups=new Map();
            for(const log of auditLogs){
                if(JournalEventDictionary.domain(log)!=='GED / Documents' || !log.entityId) continue;
                const id=String(log.entityId);
                if(!docGroups.has(id)) docGroups.set(id,[]);
                docGroups.get(id).push(log);
            }
            for(const [id,group] of docGroups){
                group.sort((a,b)=>String(a.date||'').localeCompare(String(b.date||'')));
                for(const log of group){
                    const consult=this.change(log,'last_consulting_date');
                    if(consult){
                        events.push({category:'ged_consult',subtype:'ged_consult',source:'Journalisation',time:this.time(log),title:`Document n° ${id}`,clientId:this.clientId(log),clientName:log.clientName||'',entityId:id,detail:`Consultation · ${consult.oldValueRaw||'-'} → ${consult.newValueRaw||'-'}`,summary:''});
                    }
                }
                if(attachmentDocumentIds.has(id)) continue;
                const insert=group.find(log=>/insertion|creation|insert/i.test(log.actionRaw||log.action||''));
                const renamed=group.filter(log=>this.change(log,'filename')||this.change(log,'title'));
                const deleted=group.find(log=>this.newValue(log,'deleted')==='1' || /suppression|delete/i.test(log.actionRaw||log.action||''));
                if(!insert && !renamed.length && !deleted) continue;
                const related=auditLogs.filter(log=>this.entityValue(log,'document_id')===id);
                const contextPool=[...group,...related];
                const contextLog=contextPool.find(log=>this.clientId(log))||group[0];
                const firstName=this.entityValue(insert||group[0],'filename')||this.entityValue(insert||group[0],'title');
                let finalName=firstName;
                for(const log of renamed){
                    finalName=this.entityValue(log,'filename')||this.entityValue(log,'title')||finalName;
                }
                const context=[];
                for(const field of ['estimate_id','policy_id','claim_id']){
                    const found=contextPool.map(log=>this.entityValue(log,field)).find(Boolean);
                    if(found) context.push(`${field==='estimate_id'?'Devis':field==='policy_id'?'Contrat':'Sinistre'} ${found}`);
                }
                const label=deleted?'Document supprimé':insert?'Document ajouté / classé':'Document renommé';
                const renameDetail=firstName&&finalName&&firstName!==finalName?`${firstName} → ${finalName}`:(finalName||`Document n° ${id}`);
                events.push({category:'ged',subtype:deleted?'ged_delete':insert?'ged_add':'ged_rename',source:'Journalisation',time:this.time(insert||renamed[0]||deleted),title:label,clientId:this.clientId(contextLog),clientName:contextLog?.clientName||'',entityId:id,detail:[renameDetail,...context].filter(Boolean).join(' · '),summary:''});
            }

            // --- Champs personnalisés : ignorer l'initialisation vide, exploiter une vraie valeur/modification.
            for(const log of auditLogs){
                if(JournalEventDictionary.domain(log)!=='Champs personnalisés') continue;
                const fieldId=this.entityValue(log,'custom_field_id');
                const meta=CustomFieldDictionary.get(fieldId);
                if(!meta) continue;
                const valueChange=(log.changes||[]).find(c=>/^value(?:_|$)/i.test(c.fieldRaw||'') && !/custom_field_value_id/i.test(c.fieldRaw||''));
                const after=String(valueChange?.newValueRaw ?? valueChange?.newValue ?? '').trim();
                const before=String(valueChange?.oldValueRaw ?? valueChange?.oldValue ?? '').trim();
                const isInsert=/insertion|creation|insert/i.test(log.actionRaw||log.action||'');
                if(isInsert && (!after || after==='-')) continue;
                if(!valueChange) continue;
                const decoded=CustomFieldDictionary.decodeList(meta.code,after);
                const beforeDecoded=CustomFieldDictionary.decodeList(meta.code,before);
                const detail=before && before!=='-' ? `${meta.label} : ${beforeDecoded||before} → ${decoded||after}` : `${meta.label} → ${decoded||after}`;
                events.push({category:meta.entity==='Client'?'client':'estimates',subtype:'custom_field',source:'Journalisation',time:this.time(log),title:`${meta.entity} · champ personnalisé`,clientId:this.clientId(log),clientName:log.clientName||'',entityId:log.entityId||'',detail,summary:`${meta.code} · ID interne ${fieldId}`});
            }

            // --- Aircall : vérifier que l'appel a créé sa note/event ModulR.
            const callJournal=auditLogs.filter(log=>{
                if(JournalEventDictionary.domain(log)!=='Tâches') return false;
                const eventType=this.newValue(log,'event_type');
                return eventType==='49'||eventType==='50';
            });
            const enrichedCalls=(aircallCalls||[]).map(call=>{
                const callId=String(call.id||'');
                let match=callJournal.find(log=>String(this.entityValue(log,'call_id'))===callId);
                if(!match){
                    const typeWanted=call.type==='sortant'?'50':'49';
                    const minute=String(call.time||'').slice(0,5);
                    const candidates=callJournal.filter(log=>this.newValue(log,'event_type')===typeWanted && this.time(log)===minute);
                    if(candidates.length===1) match=candidates[0];
                }
                if(match){
                    const notes=this.entityValue(match,'notes')||this.entityValue(match,'content');
                    return {...call,modulrNoteStatus:'ok',modulrTaskId:String(match.entityId||''),modulrClientId:this.clientId(match),modulrNote:notes};
                }
                return {...call,modulrNoteStatus:'missing'};
            });

            return {
                events,
                aircallCalls: enrichedCalls,
                crossChecks:{
                    tasks:{engineCount:engineTaskMap.size,journalCount:journalTaskMap.size,journalOnly:taskJournalOnly,engineOnly:taskEngineOnly,paginationIncomplete:!auditMeta.paginationComplete},
                    emailsSent:{engineCount:engineEmailMap.size,journalCount:journalEmailMap.size,journalOnly:sentJournalOnly,engineOnly:sentEngineOnly,paginationIncomplete:!auditMeta.paginationComplete},
                    emailsClassified:{engineCount:engineClassifiedMap.size,journalCount:journalClassifiedMap.size,journalOnly:classifiedJournalOnly,engineOnly:classifiedEngineOnly,paginationIncomplete:!auditMeta.paginationComplete}
                }
            };
        }
    };

    // ============================================
    // GÉNÉRATEUR DE RAPPORT (UI)
    // ============================================
    const ReportGenerator = {
        data: {
            emailsSent: [],
            emailsAffected: [],
            aircallCalls: [],
            tasksCompleted: [],
            tasksOverdue: [],
            pendingTasks: [],
            logs: [],
            auditLogs: [],
            auditMeta: {},
            journalEvents: [],
            crossChecks: {},
            estimates: [],
            policies: [],
            claims: [],
            user: '',
            date: ''
        },

        generateHTML() {
            const {
                emailsSent = [], emailsAffected = [], pendingEmailsCount = null,
                aircallCalls = [], tasksCompleted = [], tasksOverdue = [], pendingTasks = [],
                logs = [], auditLogs = [], auditMeta = {}, journalEvents = [], crossChecks = {}, estimates = [], policies = [], claims = [],
                assignedEstimates = { total: null, statuses: [], unavailable:true },
                user, date, notes, aircallStatus
            } = this.data;
        
            const realToday = Utils.getRealTodayDate();
            const isPastDate = date !== realToday;
            const estimateCounts = ActivityDictionary.counts(estimates);
            const policyCounts = ActivityDictionary.counts(policies);
            const claimCounts = ActivityDictionary.counts(claims);
            const overduePendingTasks = pendingTasks.filter(task => task.isOverdue).length;
            const normalPendingTasks = Math.max(0, pendingTasks.length - overduePendingTasks);
            const estimatesKnown = Number.isSafeInteger(assignedEstimates.total);
            const closedKnown=!(this.data.gaps||[]).includes('Tâches terminées indisponibles');
            const journalClosures=auditMeta.paginationComplete&&Number.isSafeInteger(crossChecks.tasks?.journalCount)?crossChecks.tasks.journalCount:'—';
            const closedAssigned=closedKnown?tasksCompleted.length:'—';
            const tasksKnown=!(this.data.gaps||[]).includes('Tâches à traiter indisponibles');
            const emailsKnown=Number.isSafeInteger(pendingEmailsCount);
            const totalPending = estimatesKnown && emailsKnown && tasksKnown ? assignedEstimates.total + pendingEmailsCount + pendingTasks.length : '—';
        
            const subtypeLabels = {
                apporteur: 'Apporteur',
                compagnie: 'Compagnie',
                etat: 'État',
                referent: 'Référent',
                produit: 'Produit',
                tarif: 'Tarif / prime',
                dates: 'Dates',
                client: 'Client',
                autre: 'Autre modification'
            };
        
            const contractTypeLabel = log => {
                const entityName = Utils.cleanRichText(log?.entityName || '');

                const cleanType = value => {
                    let type = String(value || '').trim();

                    // Modulr peut ajouter la compagnie après le type :
                    // "Rapatriement (GRC), - HEOMI"
                    // Dans ce cas HEOMI est la compagnie, pas la typologie.
                    type = type.split(/\s*,\s*-\s*/)[0].trim();

                    // Nettoyage des séparateurs résiduels éventuels.
                    type = type.replace(/[\s,;-]+$/g, '').trim();
                    return type || '—';
                };

                // Le journal fournit le type dans "Nom de la fiche" :
                // "n° 4291 du 30/09/2026 - Automobile"
                if (entityName) {
                    const match = entityName.match(/^\s*n[°ºo]?\s*\d+\s+du\s+\d{1,2}\/\d{1,2}\/\d{4}\s*-\s*(.+?)\s*$/i);
                    if (match && match[1]) return cleanType(match[1]);

                    // Fallback si le préfixe varie légèrement.
                    const prefix = entityName.match(/^.*?\d{1,2}\/\d{1,2}\/\d{4}\s*-\s*(.+)$/);
                    if (prefix && prefix[1]) return cleanType(prefix[1]);
                }

                // Fallback uniquement quand le journal ne fournit vraiment pas le libellé.
                const changes = log?.changes || [];
                const productChange = changes.find(change => change.fieldRaw === 'product_type_id')
                    || changes.find(change => change.fieldRaw === 'product_id');
                if (!productChange) return '—';

                const value = productChange.newValue || productChange.newValueRaw || productChange.oldValue || productChange.oldValueRaw || '';
                return value && value !== '-' ? cleanType(Utils.translateValue(value)) : '—';
            };
        
            const renderLogRows = items => (items || []).map(log => {
                const classification = ActivityDictionary.classify(log);
                const client = log.clientName || (log.clientId ? `Client n° ${log.clientId}` : '—');

                return `
                    <tr data-kind="${classification.kind}" data-subtype="${classification.subtype || ''}">
                        <td class="ltoa-time">${Utils.escapeHtml(log.date || '')}</td>
                        <td><span class="ltoa-tag ltoa-${classification.kind}">${Utils.escapeHtml(classification.label)}</span></td>
                        <td class="ltoa-client">${Utils.escapeHtml(client)}</td>
                        <td class="ltoa-contract-type">${Utils.escapeHtml(contractTypeLabel(log))}</td>
                        <td>${Utils.escapeHtml(ActivityDictionary.summarize(log))}</td>
                    </tr>`;
            }).join('');
        
            const renderMetricButtons = (scope, counts, total, title) => {
                const parts = [];
                if (counts.creation) parts.push(`<button type="button" class="ltoa-metric-btn" data-section="${scope}" data-kind="creation" data-detail-title="${Utils.escapeHtml(title)} · ${counts.creation} création${counts.creation > 1 ? 's' : ''}"><b>${counts.creation}</b> création${counts.creation > 1 ? 's' : ''}</button>`);
                if (counts.update) parts.push(`<button type="button" class="ltoa-metric-btn" data-section="${scope}" data-kind="update" data-detail-title="${Utils.escapeHtml(title)} · ${counts.update} modification${counts.update > 1 ? 's' : ''}"><b>${counts.update}</b> modification${counts.update > 1 ? 's' : ''}</button>`);
                if (counts.deletion) parts.push(`<button type="button" class="ltoa-metric-btn" data-section="${scope}" data-kind="deletion" data-detail-title="${Utils.escapeHtml(title)} · ${counts.deletion} suppression${counts.deletion > 1 ? 's' : ''}"><b>${counts.deletion}</b> suppression${counts.deletion > 1 ? 's' : ''}</button>`);
                return parts.length ? parts.join('') : `<span class="ltoa-muted">Aucune action</span>`;
            };
        
            const renderSubtypeButtons = (scope, counts, title) => {
                const items = Object.entries(counts.subtypes || {}).filter(([, count]) => count > 0);
                if (!items.length) return '';
                return `
                    <div class="ltoa-breakdown">
                        <div class="ltoa-breakdown-label">Détail des modifications</div>
                        <div class="ltoa-breakdown-grid">
                            ${items.map(([key, count]) => `
                                <button type="button" class="ltoa-subtype-btn" data-section="${scope}" data-kind="update" data-subtype="${key}" data-detail-title="${Utils.escapeHtml(title)} · ${count} ${Utils.escapeHtml(subtypeLabels[key] || key)}">
                                    <b>${count}</b>
                                    <span>${Utils.escapeHtml(subtypeLabels[key] || key)}</span>
                                    <small>Voir les dossiers</small>
                                </button>
                            `).join('')}
                        </div>
                    </div>`;
            };


            function renderActionFilters(scope, counts) {
                const total = (counts.creation || 0) + (counts.update || 0) + (counts.deletion || 0);
                return `
                    <div class="ltoa-inline-filters" data-filter-group="${scope}">
                        <span class="ltoa-inline-filter-label">Filtrer par action</span>
                        <button type="button" class="ltoa-inline-filter active" data-filter-kind="">Tous <b>${total}</b></button>
                        ${counts.creation ? `<button type="button" class="ltoa-inline-filter" data-filter-kind="creation">Créations <b>${counts.creation}</b></button>` : ''}
                        ${counts.update ? `<button type="button" class="ltoa-inline-filter" data-filter-kind="update">Modifications <b>${counts.update}</b></button>` : ''}
                        ${counts.deletion ? `<button type="button" class="ltoa-inline-filter" data-filter-kind="deletion">Suppressions <b>${counts.deletion}</b></button>` : ''}
                    </div>`;
            }
        
            const renderTaskCards = items => (items || []).map(task => {
                const text = Utils.cleanRichText(task.content || '');
                return `
                    <div class="ltoa-row-card">
                        <div class="ltoa-row-main">
                            <strong>${Utils.escapeHtml(task.title || 'Tâche')}</strong>
                            <span>${Utils.escapeHtml(task.clientName || task.client || 'Sans client')}</span>
                        </div>
                        <div class="ltoa-row-meta">${Utils.escapeHtml(task.closedTime || task.time || '')}</div>
                        ${text ? `<div class="ltoa-note-text">${Utils.escapeHtml(text)}</div>` : ''}
                    </div>`;
            }).join('');

            const renderSourceCrossCheck = (label, check, itemLabel) => {
                if (!check || check.paginationIncomplete) return '';
                const journalOnly = check.journalOnly || [];
                const engineOnly = check.engineOnly || [];
                if (!journalOnly.length && !engineOnly.length) return '';
                const sourceHint = check.paginationIncomplete ? ' · pagination journalisation incomplète détectée' : '';
                const rows = [];
                for (const item of journalOnly) {
                    const log = item.log || item.event || item;
                    rows.push(`<div class="ltoa-cross-row is-journal"><b>Journalisation uniquement</b><span>${Utils.escapeHtml(itemLabel)} ${Utils.escapeHtml(item.id || log.entityId || '—')} · ${Utils.escapeHtml(log.date || log.time || '')}</span></div>`);
                }
                for (const item of engineOnly) {
                    rows.push(`<div class="ltoa-cross-row is-engine"><b>Liste ModulR uniquement</b><span>${Utils.escapeHtml(itemLabel)} ${Utils.escapeHtml(item.id || '—')} · ${Utils.escapeHtml(item.closedTime || item.time || item.date || '')}</span></div>`);
                }
                return `
                    <div class="ltoa-cross-check">
                        <div class="ltoa-cross-head"><strong>Contrôle croisé · ${Utils.escapeHtml(label)}</strong><span>Liste ${check.engineCount} · Journal personnel ${check.journalCount}${Utils.escapeHtml(sourceHint)}</span></div>
                        ${rows.join('')}
                    </div>`;
            };

            const taskCrossHtml = (crossChecks.tasks?.engineOnly?.length||crossChecks.tasks?.journalOnly?.length ?
                '<p class="ltoa-muted">La liste compte les tâches attribuées et terminées. Le journal compte les clôtures enregistrées par ce compte. Une autre personne peut intervenir sur une tâche attribuée.</p>' : '') + renderSourceCrossCheck('Tâches clôturées', crossChecks.tasks, 'Tâche n°');
            const emailCrossHtml = renderSourceCrossCheck('Emails envoyés', crossChecks.emailsSent, 'Email n°');
            const emailClassifiedCrossHtml = renderSourceCrossCheck('Emails classés', crossChecks.emailsClassified, 'Email n°');

            const extraEmailEvents = journalEvents.filter(event => event.category === 'emails' && (
                event.subtype !== 'email_classified' || !event.alreadyCollected
            ));
            const journalEmailRows = extraEmailEvents.map(event => `
                <tr class="ltoa-journal-row">
                    <td class="ltoa-time">${Utils.escapeHtml(event.time || '')}</td>
                    <td><span class="ltoa-tag ltoa-update">${Utils.escapeHtml(event.detail || event.title || 'Journalisation')}</span><div class="ltoa-row-meta">Source : Journalisation</div></td>
                    <td class="ltoa-client">${Utils.escapeHtml(event.clientName || (event.clientId ? 'Client n° ' + event.clientId : '—'))}</td>
                    <td>${Utils.escapeHtml(event.entityId ? 'Email n° ' + event.entityId : '—')}</td>
                    <td>${Utils.escapeHtml(event.title || '')}${event.summary ? `<div class="ltoa-row-meta">${Utils.escapeHtml(event.summary)}</div>` : ''}</td>
                </tr>`).join('');

            const gedEvents = journalEvents.filter(event => event.category === 'ged');
            const gedConsultEvents = journalEvents.filter(event => event.category === 'ged_consult');
            const customFieldEvents = journalEvents.filter(event => event.subtype === 'custom_field');
            const journalEventRows = items => items.map(event => `
                <tr>
                    <td class="ltoa-time">${Utils.escapeHtml(event.time || '')}</td>
                    <td>${Utils.escapeHtml(event.title || '')}<div class="ltoa-row-meta">Source : Journalisation</div></td>
                    <td class="ltoa-client">${Utils.escapeHtml(event.clientName || (event.clientId ? 'Client n° ' + event.clientId : '—'))}</td>
                    <td>${Utils.escapeHtml(event.detail || '')}</td>
                    <td>${Utils.escapeHtml(event.summary || '')}</td>
                </tr>`).join('');
        
            const section = (id, title, count, summary, body) => `
                <details class="ltoa-section ltoa-section-${id}" id="ltoa-section-${id}">
                    <summary>
                        <div class="ltoa-section-name"><strong>${title}</strong><span class="ltoa-badge">${count}</span></div>
                        <div class="ltoa-section-summary">${summary}</div>
                        <span class="ltoa-chevron">⌄</span>
                    </summary>
                    <div class="ltoa-section-body">${body}</div>
                </details>`;
        
            const table = (headers, rows, emptyText) => rows ? `
                <div class="ltoa-table-wrap">
                    <table class="ltoa-table">
                        <thead><tr>${headers.map(h => `<th>${h}</th>`).join('')}</tr></thead>
                        <tbody>${rows}</tbody>
                    </table>
                </div>` : `<div class="ltoa-empty">${emptyText}</div>`;
        
            const emailRows = [
                ...emailsSent.map(email => `
                    <tr data-kind="sent">
                        <td class="ltoa-time">${Utils.escapeHtml(email.time || email.date || '')}</td>
                        <td><span class="ltoa-tag ltoa-creation">Envoyé${email.source==='journal'?' · Journal':''}</span></td>
                        <td class="ltoa-client">${Utils.escapeHtml(email.clientName || email.toEmail || '—')}</td>
                        <td class="ltoa-ref">Email n° ${Utils.escapeHtml(email.id || '—')}</td>
                        <td>${Utils.escapeHtml(email.subject || 'Sans objet')}</td>
                    </tr>`),
                ...emailsAffected.map(email => `
                    <tr data-kind="affected">
                        <td class="ltoa-time">${Utils.escapeHtml(email.time || email.date || '')}</td>
                        <td><span class="ltoa-tag ltoa-update">Classé${email.source==='journal'?' · Journal':''}</span></td>
                        <td class="ltoa-client">${Utils.escapeHtml(email.clientName || email.fromEmail || email.from || '—')}</td>
                        <td class="ltoa-ref">Email n° ${Utils.escapeHtml(email.id || '—')}</td>
                        <td>${Utils.escapeHtml(email.subject || 'Sans objet')}</td>
                    </tr>`)
            ].join('');
        
            function renderCallCards() {
                if (!aircallCalls.length) return '<div class="ltoa-empty">Aucun appel</div>';

                const moodMeta = call => {
                    if (call.answered === false || call.missedReason) return { icon: '📵', label: 'Manqué', cls: 'missed' };
                    const mood = String(call.mood || '').toLowerCase();
                    if (mood.includes('posit')) return { icon: '😊', label: 'Positif', cls: 'positive' };
                    if (mood.includes('nég') || mood.includes('neg')) return { icon: '😟', label: 'Négatif', cls: 'negative' };
                    if (mood.includes('neut')) return { icon: '😐', label: 'Neutre', cls: 'neutral' };
                    return { icon: '📞', label: 'Répondu', cls: 'answered' };
                };

                return `
                    <div class="ltoa-call-list">
                        ${aircallCalls.map(call => {
                            const mood = moodMeta(call);
                            const topics = (call.topics || []).map(topic =>
                                typeof topic === 'string' ? topic : (topic?.name || topic?.content || '')
                            ).filter(Boolean);
                            const actions = (call.actionItems || []).filter(Boolean);
                            const kind = call.type === 'entrant' ? 'inbound' : 'outbound';

                            return `
                                <article class="ltoa-call-card ltoa-call-${kind}" data-kind="${kind}">
                                    <div class="ltoa-call-top">
                                        <div>
                                            <div class="ltoa-call-title">
                                                <span class="ltoa-call-direction">${call.type === 'entrant' ? '↙ Entrant' : '↗ Sortant'}</span>
                                                <strong>${Utils.escapeHtml(call.contact || call.phone || 'Contact inconnu')}</strong>
                                            </div>
                                            <div class="ltoa-call-meta">${Utils.escapeHtml(call.time || '')} · ${Utils.escapeHtml(call.duration || '0s')}${call.phone ? ` · ${Utils.escapeHtml(call.phone)}` : ''}</div>
                                        </div>
                                        <div class="ltoa-call-quality ${mood.cls}">
                                            <span>${mood.icon}</span>
                                            <div><small>Qualité / ressenti</small><strong>${Utils.escapeHtml(mood.label)}</strong></div>
                                        </div>
                                    </div>

                                    ${call.summary ? `<div class="ltoa-call-summary"><b>Résumé</b><div>${Utils.escapeHtml(call.summary)}</div></div>` : ''}
                                    <div class="ltoa-call-detail-block">
                                        <b>Enrichissement ModulR</b>
                                        <div>${call.modulrNoteStatus === 'ok'
                                            ? `✓ Note créée sur ModulR${call.modulrTaskId ? ' · événement/tâche n° ' + Utils.escapeHtml(call.modulrTaskId) : ''}`
                                            : (auditMeta.paginationComplete ? 'Aucune note ModulR correspondante identifiée' : 'Correspondance non vérifiable : journalisation incomplète')}</div>
                                        ${call.modulrNote ? `<div class="ltoa-row-meta">${Utils.escapeHtml(Utils.cleanRichText(call.modulrNote))}</div>` : ''}
                                    </div>

                                    ${topics.length ? `
                                        <div class="ltoa-call-detail-block">
                                            <b>Sujets clés</b>
                                            <div class="ltoa-call-pills">${topics.map(topic => `<span>${Utils.escapeHtml(topic)}</span>`).join('')}</div>
                                        </div>` : ''}

                                    ${actions.length ? `
                                        <div class="ltoa-call-detail-block">
                                            <b>Actions à suivre</b>
                                            <div class="ltoa-call-actions">${actions.map(action => `<div>• ${Utils.escapeHtml(action)}</div>`).join('')}</div>
                                        </div>` : ''}

                                    ${call.transcript ? `
                                        <details class="ltoa-call-transcript">
                                            <summary>Voir la transcription${call.transcriptLanguage ? ` · ${Utils.escapeHtml(call.transcriptLanguage)}` : ''}</summary>
                                            <div>${Utils.escapeHtml(call.transcript)}</div>
                                        </details>` : ''}
                                </article>`;
                        }).join('')}
                    </div>`;
            }
        
            const otherRows = logs.map(log => `
                <tr>
                    <td class="ltoa-time">${Utils.escapeHtml(log.date || '')}</td>
                    <td>${Utils.escapeHtml(log.table || log.tableRaw || '')}</td>
                    <td>${Utils.escapeHtml(log.entityName || '')}</td>
                    <td>${Utils.escapeHtml(ActivityDictionary.summarize(log))}</td>
                </tr>`).join('');

            const auditStats = JournalEventDictionary.stats(auditLogs);
            const auditRows = auditLogs.map(log => {
                const classification = JournalEventDictionary.classify(log);
                const status = classification.known ? (classification.technical ? 'Technique connue' : 'Reconnue') : 'À classifier';
                return `
                    <tr data-audit-status="${classification.known ? (classification.technical ? 'technical' : 'known') : 'unknown'}">
                        <td class="ltoa-time">${Utils.escapeHtml(log.date || '')}</td>
                        <td>${Utils.escapeHtml(classification.domain)}</td>
                        <td><span class="ltoa-tag ${classification.known ? 'ltoa-update' : 'ltoa-delete'}">${Utils.escapeHtml(classification.label)}</span><div class="ltoa-row-meta">${Utils.escapeHtml(status)} · confiance ${Utils.escapeHtml(classification.confidence || '')}</div></td>
                        <td>${Utils.escapeHtml(log.clientName || (log.clientId ? 'Client n° ' + log.clientId : (log.entityName || log.entityId || '—')))}</td>
                        <td>${Utils.escapeHtml(JournalEventDictionary.rawDetails(log))}</td>
                    </tr>`;
            }).join('');

            const auditWarning = auditMeta?.paginationRepeated
                ? `<div class="ltoa-warning">Journalisation : ModulR a renvoyé deux fois la même page. ${auditStats.total} action(s) unique(s) ont été conservées, mais la pagination complète n’est pas confirmée. Aucune donnée récupérée n’a été supprimée.</div>`
                : '';
        
            const estimateStatusClass = label => {
                const value = String(label || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
                if (value.includes('transform')) return 'is-transformed';
                if (value.includes('perdu') || value.includes('refus')) return 'is-lost';
                if (value.includes('tarification')) return 'is-pricing';
                if (value.includes('souscription')) return 'is-subscription';
                if (value.includes('attente') && value.includes('piece')) return 'is-waiting-docs';
                if (value.includes('attente') && value.includes('appro')) return 'is-waiting-approval';
                if (value.includes('remis') || value.includes('transmis')) return 'is-delivered';
                if (value.includes('diff')) return 'is-deferred';
                if (value.includes('cours')) return 'is-current';
                return 'is-default';
            };

            const assignedStatuses = (assignedEstimates.statuses || []).map(item => `
                <span class="ltoa-work-status ltoa-estimate-status ${estimateStatusClass(item.label)}"><b>${item.count}</b><small>${Utils.escapeHtml(item.label)}</small></span>
            `).join('');
        
            const dayCaption=date===Utils.getRealTodayDate()?'aujourd’hui':'le '+Utils.escapeHtml(date);
            const emailSummary = `
                <button type="button" class="ltoa-metric-btn" data-section="emails" data-kind="sent" data-detail-title="Emails · ${emailsSent.length} envoyés ${dayCaption}"><b>${emailsSent.length}</b> envoyés ${dayCaption}</button>
                <button type="button" class="ltoa-metric-btn" data-section="emails" data-kind="affected" data-detail-title="Emails · ${emailsAffected.length} classés ${dayCaption}"><b>${emailsAffected.length}</b> classés ${dayCaption}</button>
                <span class="ltoa-metric-btn" style="cursor:default"><b>${emailsKnown ? pendingEmailsCount : '—'}</b> à traiter</span>`;
        
            const callInbound = aircallCalls.filter(call => call.type === 'entrant').length;
            const callOutbound = aircallCalls.filter(call => call.type === 'sortant').length;
            const callSummary = `
                <button type="button" class="ltoa-metric-btn" data-section="calls" data-kind="inbound" data-detail-title="Appels · ${callInbound} entrants"><b>${callInbound}</b> entrants</button>
                <button type="button" class="ltoa-metric-btn" data-section="calls" data-kind="outbound" data-detail-title="Appels · ${callOutbound} sortants"><b>${callOutbound}</b> sortants</button>`;
        
            return `
                <div id="ltoa-report-modal">
                    <style>
                        #ltoa-report-modal{position:fixed;inset:0;z-index:2147483647;background:radial-gradient(circle at top left,rgba(37,99,235,.07),transparent 27%),#f5f7fb;color:#101828;font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;font-size:14px;overflow:auto}
                        #ltoa-report-modal *{box-sizing:border-box}
                        .ltoa-shell{min-height:100vh;display:grid;grid-template-columns:minmax(0,1fr)}
                        .ltoa-sidebar{position:sticky;top:0;height:100vh;padding:22px 16px;border-right:1px solid #e7ebf0;background:rgba(255,255,255,.72);backdrop-filter:blur(16px)}
                        .ltoa-brand{display:flex;align-items:center;gap:11px;padding:8px 10px 20px}.ltoa-logo{width:36px;height:36px;border-radius:11px;background:linear-gradient(135deg,#2563eb,#78a8ff);color:#fff;display:grid;place-items:center;font-weight:800;box-shadow:0 10px 22px rgba(37,99,235,.22)}.ltoa-brand strong{font-size:20px}.ltoa-brand small{display:block;color:#7b8795;margin-top:2px}
                        .ltoa-nav{background:rgba(255,255,255,.9);border:1px solid #edf0f4;border-radius:18px;padding:9px;box-shadow:0 12px 30px rgba(15,23,42,.04)}.ltoa-nav-label{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:#98a2b3;padding:8px 10px}.ltoa-nav-btn{width:100%;border:0;background:transparent;border-radius:12px;padding:10px 11px;text-align:left;cursor:pointer;color:#344054;font-size:12px;margin:2px 0}.ltoa-nav-btn:hover{background:#f5f7fb}.ltoa-nav-btn.active{background:#f7faff;box-shadow:inset 0 0 0 1px #dfe9ff;color:#1d4ed8}
                        .ltoa-content{min-width:0}.ltoa-topbar{position:sticky;top:0;z-index:5;min-height:74px;background:rgba(248,250,253,.88);backdrop-filter:blur(16px);border-bottom:1px solid rgba(228,231,235,.78);display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;padding:13px 24px}
                        .ltoa-title{min-width:220px;flex:1 1 auto}.ltoa-title h1{font-size:29px;margin:0 0 3px;font-weight:760;letter-spacing:-.03em}.ltoa-title span{font-size:13px;color:#7a8695}.ltoa-actions{display:flex;align-items:center;justify-content:flex-end;gap:8px;flex-wrap:wrap;flex:0 1 auto}.ltoa-user-pill{border:1px solid #e5e9ef;background:#fff;border-radius:999px;padding:9px 12px;font-size:13px;font-weight:700;color:#344054}.ltoa-btn{border:1px solid #e1e6ec;background:#fff;border-radius:999px;padding:9px 12px;font-size:13px;cursor:pointer;color:#344150}.ltoa-btn:hover{background:#f7f9fb}.ltoa-close{font-size:18px;line-height:1;padding:7px 10px}
                        .ltoa-main{max-width:1500px;margin:0 auto;padding:22px 24px 42px}
                        .ltoa-warning{background:#fff1f1;border:1px solid #f0c7c7;color:#9b2c2c;border-radius:12px;padding:11px 14px;margin-bottom:14px;font-size:12px}.ltoa-cross-check{border:1px solid #fed7aa;background:#fffaf4;border-radius:12px;padding:10px 12px;margin:0 0 10px}.ltoa-cross-head{display:flex;justify-content:space-between;gap:10px;align-items:center;margin-bottom:7px}.ltoa-cross-head strong{font-size:11px;color:#9a3412}.ltoa-cross-head span{font-size:9px;color:#9a6b4a}.ltoa-cross-row{display:flex;justify-content:space-between;gap:10px;border-top:1px solid #ffedd5;padding:6px 0;font-size:10px}.ltoa-cross-row b{color:#c2410c}.ltoa-cross-row span{color:#7c4a2d}.ltoa-journal-row{background:#fffaf0}.ltoa-section-ged{--accent:#0f766e;--accent-rgb:15,118,110;--accent-soft:#f0fdfa}.ltoa-section-ged_consult{--accent:#64748b;--accent-rgb:100,116,139;--accent-soft:#f8fafc}.ltoa-section-custom_fields{--accent:#9333ea;--accent-rgb:147,51,234;--accent-soft:#faf5ff}
                .ltoa-report-note{background:linear-gradient(180deg,rgba(255,255,255,.98),rgba(255,255,255,.9));border:1px solid #e4e8ed;border-radius:16px;padding:14px 16px;margin-bottom:14px;box-shadow:0 8px 24px rgba(15,23,42,.025)}.ltoa-report-note strong{display:block;font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:#98a2b3;margin-bottom:6px}.ltoa-report-note div{font-size:13px;line-height:1.55;color:#344054;white-space:pre-wrap}
                        .ltoa-workload{width:100%;background:linear-gradient(180deg,rgba(255,255,255,.96),rgba(255,255,255,.82));border:1px solid rgba(228,231,235,.92);border-radius:24px;padding:20px;box-shadow:0 18px 50px rgba(15,23,42,.06);margin-bottom:24px}
                        .ltoa-work-head{display:flex;justify-content:space-between;align-items:flex-end;gap:20px;margin-bottom:16px}.ltoa-kicker{font-size:11px;color:#98a2b3;text-transform:uppercase;letter-spacing:.09em;margin-bottom:5px}.ltoa-work-head h2,.ltoa-activity-head h2{font-size:23px;margin:0;letter-spacing:-.02em}.ltoa-work-head p,.ltoa-activity-head p{font-size:13px;color:#748091;margin:4px 0 0}.ltoa-work-total{text-align:right}.ltoa-work-total strong{font-size:31px;line-height:1}.ltoa-work-total span{display:block;font-size:10px;color:#7a8695;margin-top:4px}
                        .ltoa-work-grid{display:grid;grid-template-columns:1.45fr .8fr .8fr;gap:10px}.ltoa-work-card{border:1px solid #e7ebf0;background:rgba(255,255,255,.9);border-radius:18px;padding:15px;min-height:126px}.ltoa-work-card.main{border-color:#dbe7ff;background:linear-gradient(180deg,#f8fbff,#fff)}.ltoa-work-card-head{display:flex;justify-content:space-between;gap:12px;align-items:flex-start}.ltoa-work-card-head span{font-size:13px;font-weight:700;color:#344054}.ltoa-work-card-head strong{font-size:28px;line-height:1}.ltoa-work-card p{font-size:11px;color:#7a8695;margin:4px 0 12px}.ltoa-work-statuses{display:flex;flex-wrap:wrap;gap:7px}.ltoa-work-status{display:flex;flex-direction:column;min-width:86px;background:#f7f9fc;border:1px solid #edf0f3;border-radius:12px;padding:8px}.ltoa-work-status b{font-size:15px}.ltoa-work-status small{font-size:10px;color:#748091;margin-top:2px;line-height:1.25}
                        .ltoa-activity-head{margin:4px 0 12px}
                        .ltoa-section{background:transparent;border:0;border-top:1px solid #d7dfe8;border-bottom:1px solid #d7dfe8;border-radius:0;margin:8px 0;overflow:hidden;box-shadow:0 1px 0 rgba(15,23,42,.018)}
                        .ltoa-section{--accent:#64748b;--accent-rgb:100,116,139;--accent-soft:#f1f5f9}.ltoa-section-estimates{--accent:#2563eb;--accent-rgb:37,99,235;--accent-soft:#eff6ff}.ltoa-section-policies{--accent:#7c3aed;--accent-rgb:124,58,237;--accent-soft:#f5f3ff}.ltoa-section-emails{--accent:#0891b2;--accent-rgb:8,145,178;--accent-soft:#ecfeff}.ltoa-section-tasks{--accent:#d97706;--accent-rgb:217,119,6;--accent-soft:#fffbeb}.ltoa-section-calls{--accent:#ea580c;--accent-rgb:234,88,12;--accent-soft:#fff7ed}.ltoa-section-claims{--accent:#dc2626;--accent-rgb:220,38,38;--accent-soft:#fef2f2}.ltoa-section-other{--accent:#475569;--accent-rgb:71,85,105;--accent-soft:#f8fafc}.ltoa-section-audit{--accent:#0f766e;--accent-rgb:15,118,110;--accent-soft:#f0fdfa}
                        .ltoa-section>summary{border-left:0;background:linear-gradient(90deg,rgba(var(--accent-rgb),.11) 0,rgba(var(--accent-rgb),.065) 145px,rgba(var(--accent-rgb),.025) 245px,transparent 360px)}.ltoa-section-name strong{color:var(--accent)}.ltoa-section .ltoa-badge{background:transparent;color:var(--accent);padding:0;font-weight:700}.ltoa-section .ltoa-metric-btn{border-color:#e2e7ec;background:transparent;color:#667085}.ltoa-section .ltoa-metric-btn b{color:var(--accent)}
                        .ltoa-estimate-status.is-current{background:#eff6ff;border-color:#bfdbfe}.ltoa-estimate-status.is-current b{color:#1d4ed8}.ltoa-estimate-status.is-pricing{background:#f5f3ff;border-color:#ddd6fe}.ltoa-estimate-status.is-pricing b{color:#7c3aed}.ltoa-estimate-status.is-delivered{background:#ecfeff;border-color:#a5f3fc}.ltoa-estimate-status.is-delivered b{color:#0e7490}.ltoa-estimate-status.is-waiting-docs{background:#fffbeb;border-color:#fde68a}.ltoa-estimate-status.is-waiting-docs b{color:#b45309}.ltoa-estimate-status.is-waiting-approval{background:#fff7ed;border-color:#fed7aa}.ltoa-estimate-status.is-waiting-approval b{color:#c2410c}.ltoa-estimate-status.is-deferred{background:#f8fafc;border-color:#cbd5e1}.ltoa-estimate-status.is-deferred b{color:#475569}.ltoa-estimate-status.is-lost{background:#fef2f2;border-color:#fecaca}.ltoa-estimate-status.is-lost b{color:#b91c1c}.ltoa-estimate-status.is-transformed{background:#f0fdf4;border-color:#bbf7d0}.ltoa-estimate-status.is-transformed b{color:#15803d}.ltoa-estimate-status.is-subscription{background:#eef2ff;border-color:#c7d2fe}.ltoa-estimate-status.is-subscription b{color:#4338ca}
                        .ltoa-task-status.is-todo{background:#eff6ff;border-color:#bfdbfe}.ltoa-task-status.is-todo b{color:#1d4ed8}.ltoa-task-status.is-overdue{background:#fef2f2;border-color:#fecaca}.ltoa-task-status.is-overdue b{color:#b91c1c}.ltoa-task-status.is-done{background:#f0fdf4;border-color:#bbf7d0}.ltoa-task-status.is-done b{color:#15803d}
                        .ltoa-inline-filters{display:flex;align-items:center;gap:7px;flex-wrap:wrap;margin-bottom:11px}.ltoa-inline-filter-label{font-size:10px;color:#98a2b3;text-transform:uppercase;letter-spacing:.07em;margin-right:2px}.ltoa-inline-filter{border:1px solid #e5e9ef;background:#fff;border-radius:999px;padding:6px 10px;font-size:12px;color:#596579;cursor:pointer}.ltoa-inline-filter b{margin-left:3px}.ltoa-inline-filter.active{background:var(--accent-soft);border-color:var(--accent);color:var(--accent)}
                        .ltoa-call-list{display:block}.ltoa-call-card{border:0;border-bottom:1px solid #e7ebef;background:transparent;border-radius:0;padding:14px 0}.ltoa-call-card:first-child{padding-top:2px}.ltoa-call-card:last-child{border-bottom:0;padding-bottom:2px}.ltoa-call-card.ltoa-call-inbound,.ltoa-call-card.ltoa-call-outbound{border-left:0}.ltoa-call-top{display:flex;align-items:flex-start;justify-content:space-between;gap:14px}.ltoa-call-title{display:flex;align-items:center;gap:8px;flex-wrap:wrap}.ltoa-call-title strong{font-size:15px}.ltoa-call-direction{font-size:11px;font-weight:800;padding:0;background:transparent;color:#475569}.ltoa-call-inbound .ltoa-call-direction{background:transparent;color:#15803d}.ltoa-call-outbound .ltoa-call-direction{background:transparent;color:#1d4ed8}.ltoa-call-meta{font-size:12px;color:#7a8695;margin-top:4px}.ltoa-call-quality{display:flex;align-items:center;gap:6px;border:0;border-radius:0;padding:0;background:transparent;min-width:0}.ltoa-call-quality>span{font-size:18px}.ltoa-call-quality small{display:block;font-size:8px;text-transform:uppercase;color:#98a2b3;letter-spacing:.04em}.ltoa-call-quality strong{display:block;font-size:11px}.ltoa-call-quality.positive,.ltoa-call-quality.negative,.ltoa-call-quality.missed,.ltoa-call-quality.neutral,.ltoa-call-quality.answered{background:transparent;border-color:transparent}.ltoa-call-summary,.ltoa-call-detail-block{margin-top:9px;background:transparent;border-radius:0;padding:0;font-size:13px;line-height:1.55;color:#475569}.ltoa-call-summary b,.ltoa-call-detail-block>b{display:block;font-size:9px;text-transform:uppercase;letter-spacing:.05em;color:#7a8695;margin-bottom:4px}.ltoa-call-pills{display:flex;flex-wrap:wrap;gap:5px}.ltoa-call-pills span{background:transparent;border:0;border-right:1px solid #dfe4ea;border-radius:0;padding:0 8px 0 0;margin-right:2px;font-size:11px}.ltoa-call-pills span:last-child{border-right:0}.ltoa-call-actions div{margin-top:2px}.ltoa-call-transcript{margin-top:9px;border-top:1px solid #edf0f3;padding-top:8px}.ltoa-call-transcript summary{cursor:pointer;color:#c2410c;font-size:10px;font-weight:700}.ltoa-call-transcript div{white-space:pre-wrap;background:transparent;border-left:2px solid #dfe4ea;border-radius:0;padding:5px 0 5px 11px;margin-top:7px;font-size:13px;line-height:1.58;color:#445160}

                        .ltoa-section>summary{list-style:none;cursor:pointer;display:grid;grid-template-columns:minmax(180px,1fr) auto 20px;align-items:center;gap:16px;padding:17px 14px;min-height:62px}.ltoa-section>summary::-webkit-details-marker{display:none}.ltoa-section-name{display:flex;align-items:center;gap:8px}.ltoa-section-name strong{font-size:18px;letter-spacing:-.01em}.ltoa-badge{background:#f0f3f6;border-radius:999px;padding:3px 8px;font-size:11px;color:#536170}.ltoa-section-summary{display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap}.ltoa-chevron{color:#98a2b3;transition:.18s}.ltoa-section[open] .ltoa-chevron{transform:rotate(180deg)}.ltoa-section[open]>summary{border-bottom:1px solid #edf0f3}.ltoa-section-body{padding:15px 14px 18px}
                        .ltoa-metric-btn{border:1px solid #e5e9ee;background:#fff;border-radius:999px;padding:6px 10px;font-size:12px;color:#5b6674;cursor:pointer}.ltoa-metric-btn:hover{border-color:#cddbf6;background:#f7faff;color:#2456a6}.ltoa-metric-btn b{color:#111827;margin-right:3px}
                        .ltoa-breakdown{background:transparent;border:0;border-top:1px solid #e7ebef;border-bottom:1px solid #e7ebef;border-radius:0;padding:10px 0;margin:10px 0 12px}.ltoa-breakdown-label{font-size:10px;color:#7a8695;text-transform:uppercase;letter-spacing:.06em;margin-bottom:7px}.ltoa-breakdown-grid{display:flex;flex-wrap:wrap;gap:6px}.ltoa-subtype-btn{border:0;border-right:1px solid #e7ebef;background:transparent;border-radius:0;padding:3px 12px 3px 0;margin-right:6px;text-align:left;cursor:pointer;min-width:0}.ltoa-subtype-btn:last-child{border-right:0}.ltoa-subtype-btn:hover{color:var(--accent)}.ltoa-subtype-btn b{display:inline;font-size:13px;margin-right:5px}.ltoa-subtype-btn span{display:inline;font-size:11px;color:#475467;margin:0}.ltoa-subtype-btn small{display:block;font-size:9px;color:#8a94a3;margin-top:2px}
                        .ltoa-table-wrap{overflow:auto;border:1px solid #e5e9ee;border-radius:6px}.ltoa-table{width:100%;border-collapse:collapse;font-size:13px;background:#fff;min-width:760px}.ltoa-table th{background:#f8f9fb;text-align:left;font-weight:700;color:#687584;padding:11px 12px;border-bottom:1px solid #e7ebef;white-space:nowrap;text-transform:uppercase;font-size:11px;letter-spacing:.035em}.ltoa-table td{padding:12px;border-bottom:1px solid #eef1f3;vertical-align:top}.ltoa-table tr:last-child td{border-bottom:0}.ltoa-time{white-space:nowrap;color:#6d7986}.ltoa-client{font-weight:700}.ltoa-contract-type{font-weight:650;color:#344054}.ltoa-tag{display:inline-block;border-radius:999px;padding:3px 7px;font-size:10px;font-weight:700}.ltoa-creation{background:#eaf7ef;color:#267344}.ltoa-update{background:#eef3ff;color:#315ea8}.ltoa-deletion{background:#fff0ef;color:#ae3b32}
                        .ltoa-row-card{border-bottom:1px solid #edf0f2;padding:11px 0}.ltoa-row-card:first-child{padding-top:0}.ltoa-row-card:last-child{border-bottom:0;padding-bottom:0}.ltoa-row-main{display:flex;gap:8px;align-items:baseline;flex-wrap:wrap}.ltoa-row-main strong{font-size:14px}.ltoa-row-main span{font-size:12px;color:#6e7a87}.ltoa-row-meta{font-size:11px;color:#89939d;margin-top:3px}.ltoa-note-text{margin-top:7px;background:#f7f8fa;border-radius:7px;padding:10px 11px;white-space:pre-wrap;line-height:1.5;font-size:12px;color:#3e4954}.ltoa-empty,.ltoa-muted{font-size:12px;color:#8a949e}
                        .ltoa-detail-backdrop{display:none;position:fixed;inset:0;z-index:2147483647;background:rgba(15,23,42,.28);backdrop-filter:blur(6px);align-items:center;justify-content:center;padding:24px}.ltoa-detail-backdrop.show{display:flex}.ltoa-detail-card{width:min(1080px,96vw);max-height:84vh;overflow:auto;background:#fff;border-radius:10px;padding:18px;box-shadow:0 18px 50px rgba(15,23,42,.16)}.ltoa-detail-head{display:flex;align-items:center;justify-content:space-between;gap:14px;margin-bottom:14px}.ltoa-detail-head h3{margin:0;font-size:18px}.ltoa-detail-close{border:0;background:#f1f4f7;border-radius:999px;width:34px;height:34px;cursor:pointer;font-size:18px}
                        @media(max-width:1050px){.ltoa-shell{grid-template-columns:1fr}.ltoa-sidebar{display:none}.ltoa-work-grid{grid-template-columns:1fr}.ltoa-breakdown-grid{grid-template-columns:1fr 1fr}.ltoa-main{padding:16px}.ltoa-topbar{padding:12px 16px;align-items:flex-start}.ltoa-actions{width:100%;justify-content:flex-start}.ltoa-user-pill{order:-1}.ltoa-section-summary{justify-content:flex-start}.ltoa-section>summary{grid-template-columns:1fr 20px}.ltoa-section-summary{display:none}}
                    </style>
        
                    <div class="ltoa-shell">
                        <div class="ltoa-content">
                            <header class="ltoa-topbar" id="ltoa-report-top">
                                <div class="ltoa-title">
                                    <h1>Rapport d’activité</h1>
                                    <span>${Utils.escapeHtml(date || '')}${isPastDate ? ' · rétrospectif' : ''}</span>
                                </div>
                                <div class="ltoa-actions">
                                    <span class="ltoa-user-pill">${Utils.escapeHtml(user || '')}</span>
                                    <button type="button" id="ltoa-view-by-client" class="ltoa-btn">Vue par client</button>
                                    <button type="button" id="ltoa-view-chrono" class="ltoa-btn">Chronologie</button>
                                    <button id="ltoa-export-html" class="ltoa-btn">Exporter</button>
                                    <button id="ltoa-close-report" class="ltoa-btn ltoa-close">×</button>
                                </div>
                            </header>
        
                            <main class="ltoa-main">
                                <div class="ltoa-source-health" style="font-size:12px;color:#42566a;margin:5px 0 12px" role="status">
                                    ${auditMeta.paginationComplete?'Journal vérifié':'Journal à vérifier'} · ${auditLogs.length} événements · ${auditMeta.pagesFetched||0} pages · ${aircallStatus?.state==='complete'?'Aircall disponible':'Aircall à vérifier'}
                                    ${auditMeta.duplicateEntries?' · '+auditMeta.duplicateEntries+' doublons écartés':''}
                                </div>
                                ${(this.data.gaps||[]).length?'<div class="ltoa-warning"><b>Rapport partiel</b> · '+this.data.gaps.map(Utils.escapeHtml).join(' · ')+'</div>':''}
                                ${aircallStatus?.state === 'error' ? `<div class="ltoa-warning">${Utils.escapeHtml(aircallStatus.message || 'Erreur Aircall')}</div>` : ''}
                                ${notes ? `<div class="ltoa-report-note"><strong>Note</strong><div>${Utils.escapeHtml(notes)}</div></div>` : ''}
        
                                <section class="ltoa-workload">
                                    <div class="ltoa-work-head">
                                        <div>
                                            <div class="ltoa-kicker">Travail à faire</div>
                                            <h2>Charge actuelle</h2>
                                            <p>Les éléments actuellement affectés à ${Utils.escapeHtml(user || 'ce collaborateur')} et encore à traiter.</p>
                                        </div>
                                        <div class="ltoa-work-total"><strong>${totalPending}</strong><span>éléments à traiter</span></div>
                                    </div>
                                    <div class="ltoa-work-grid">
                                        <div class="ltoa-work-card main">
                                            <div class="ltoa-work-card-head"><span>Devis à traiter</span><strong>${estimatesKnown ? assignedEstimates.total : '—'}</strong></div>
                                            <p>Devis actuellement assignés</p>
                                            <div class="ltoa-work-statuses">${assignedStatuses || '<span class="ltoa-muted">' + (estimatesKnown ? 'Aucun devis assigné' : 'Comptage indisponible. Relancez depuis le tableau de bord chargé.') + '</span>'}</div>
                                        </div>
                                        <div class="ltoa-work-card">
                                            <div class="ltoa-work-card-head"><span>Emails à traiter</span><strong>${emailsKnown ? pendingEmailsCount : '—'}</strong></div>
                                            <p>Boîte personnelle${this.data.stockTime?' · relevée à '+Utils.escapeHtml(this.data.stockTime):''}</p>
                                        </div>
                                        <div class="ltoa-work-card">
                                            <div class="ltoa-work-card-head"><span>Tâches à traiter</span><strong>${tasksKnown ? pendingTasks.length : '—'}</strong></div>
                                            <p>Attribution individuelle${tasksKnown && Number.isInteger(this.data.extraTasks) ? ' · Mes tâches '+(pendingTasks.length+this.data.extraTasks)+' dont '+this.data.extraTasks+' autres' : ''}</p>
                                            <div class="ltoa-work-statuses">
                                                <span class="ltoa-work-status ltoa-task-status is-todo"><b>${tasksKnown ? normalPendingTasks : '—'}</b><small>À faire</small></span>
                                                <span class="ltoa-work-status ltoa-task-status is-overdue"><b>${tasksKnown ? overduePendingTasks : '—'}</b><small>En retard</small></span>
                                                <span class="ltoa-work-status ltoa-task-status is-done"><b>${journalClosures}</b><small>Clôtures du journal</small></span>
                                            </div>
                                        </div>
                                    </div>
                                </section>
        
                                <div class="ltoa-activity-head">
                                    <div class="ltoa-kicker">Travail effectué</div>
                                    <h2>Activité du jour</h2>
                                    <p>Tous les modules sont repliés. Cliquez sur un volume pour afficher uniquement les dossiers correspondants.</p>
                                </div>
        
                                ${section(
                                    'estimates',
                                    'Devis',
                                    estimates.length,
                                    renderMetricButtons('estimates', estimateCounts, estimates.length, 'Devis'),
                                    `
                                        ${renderActionFilters('estimates', estimateCounts)}
                                        ${renderSubtypeButtons('estimates', estimateCounts, 'Devis')}
                                        ${table(['Date','Action','Client','Type de contrat','Détail'], renderLogRows(estimates), 'Aucune action sur les devis')}
                                    `
                                )}
        
                                ${section(
                                    'policies',
                                    'Contrats',
                                    policies.length,
                                    renderMetricButtons('policies', policyCounts, policies.length, 'Contrats'),
                                    `
                                        ${renderActionFilters('policies', policyCounts)}
                                        ${renderSubtypeButtons('policies', policyCounts, 'Contrats')}
                                        ${table(['Date','Action','Client','Type de contrat','Détail'], renderLogRows(policies), 'Aucune action sur les contrats')}
                                    `
                                )}
        
                                ${section(
                                    'emails',
                                    'Emails',
                                    emailsSent.length + emailsAffected.length,
                                    emailSummary,
                                    `${emailCrossHtml}${emailClassifiedCrossHtml}${table(['Heure','Action','Client / interlocuteur','Référence','Objet'], emailRows + journalEmailRows, 'Aucune activité email')}`
                                )}
        
                                ${section(
                                    'tasks',
                                    'Tâches',
                                    closedAssigned,
                                    `<span class="ltoa-metric-btn" style="cursor:default"><b>${closedAssigned}</b> attribuées et terminées</span><span class="ltoa-metric-btn" style="cursor:default"><b>${journalClosures}</b> clôtures du journal personnel</span>`,
                                    `${taskCrossHtml}${tasksCompleted.length ? renderTaskCards(tasksCompleted) : (closedKnown?'<div class="ltoa-empty">Aucune tâche attribuée terminée sur la période</div>':'<div class="ltoa-empty">Liste des tâches terminées indisponible</div>')}`
                                )}
        
                                ${section(
                                    'calls',
                                    'Appels',
                                    aircallCalls.length,
                                    callSummary,
                                    renderCallCards()
                                )}
        
                                ${gedEvents.length ? section(
                                    'ged',
                                    'GED / Documents',
                                    gedEvents.length,
                                    `<span class="ltoa-muted"><b>${gedEvents.length}</b> action(s) documentaire(s) détectée(s)</span>`,
                                    table(['Heure','Action','Client','Document / contexte','Détail'], journalEventRows(gedEvents), 'Aucune action GED')
                                ) : ''}

                                ${gedConsultEvents.length ? section(
                                    'ged_consult',
                                    'Consultations GED',
                                    gedConsultEvents.length,
                                    `<span class="ltoa-muted"><b>${gedConsultEvents.length}</b> consultation(s) · chronologie complémentaire</span>`,
                                    table(['Heure','Action','Client','Document','Détail'], journalEventRows(gedConsultEvents), 'Aucune consultation GED')
                                ) : ''}

                                ${customFieldEvents.length ? section(
                                    'custom_fields',
                                    'Fiches & champs personnalisés',
                                    customFieldEvents.length,
                                    `<span class="ltoa-muted"><b>${customFieldEvents.length}</b> valeur(s) réellement renseignée(s) ou modifiée(s)</span>`,
                                    table(['Heure','Entité','Client','Modification','Code'], journalEventRows(customFieldEvents), 'Aucun champ personnalisé modifié')
                                ) : ''}

                                ${section(
                                    'claims',
                                    'Sinistres',
                                    claims.length,
                                    renderMetricButtons('claims', claimCounts, claims.length, 'Sinistres'),
                                    `
                                        ${renderSubtypeButtons('claims', claimCounts, 'Sinistres')}
                                        ${table(['Date','Action','Client','Type','Détail'], renderLogRows(claims), 'Aucune action sur les sinistres')}
                                    `
                                )}
        
                                ${logs.length ? section(
                                    'other',
                                    'Autres actions',
                                    logs.length,
                                    `<span class="ltoa-muted">${logs.length} action${logs.length > 1 ? 's' : ''} complémentaire${logs.length > 1 ? 's' : ''}</span>`,
                                    table(['Date','Rubrique','Élément','Détail'], otherRows, 'Aucune autre action utile')
                                ) : ''}
                                ${auditLogs.length ? section(
                                    'audit',
                                    'Journalisation complète',
                                    auditLogs.length,
                                    `<span class="ltoa-muted"><b>${auditStats.known}</b> reconnue(s) · <b>${auditStats.unknown}</b> à classifier · <b>${auditStats.technical}</b> technique(s)</span>`,
                                    `${auditWarning}
                                    <div class="ltoa-inline-filters ltoa-audit-filters">
                                        <span class="ltoa-inline-filter-label">Bibliothèque</span>
                                        <button type="button" class="ltoa-inline-filter active" data-audit-filter="">Toutes <b>${auditStats.total}</b></button>
                                        <button type="button" class="ltoa-inline-filter" data-audit-filter="known">Reconnues <b>${auditStats.known - auditStats.technical}</b></button>
                                        <button type="button" class="ltoa-inline-filter" data-audit-filter="unknown">À classifier <b>${auditStats.unknown}</b></button>
                                        <button type="button" class="ltoa-inline-filter" data-audit-filter="technical">Techniques <b>${auditStats.technical}</b></button>
                                    </div>
                                    ${table(['Date','Domaine','Interprétation','Fiche / élément','Données brutes'], auditRows, 'Aucune action de journalisation')}`
                                ) : ''}
                            </main>
                        </div>
                    </div>
        
                    <div class="ltoa-detail-backdrop" id="ltoa-detail-backdrop">
                        <div class="ltoa-detail-card">
                            <div class="ltoa-detail-head">
                                <h3 id="ltoa-detail-title">Détail</h3>
                                <button type="button" class="ltoa-detail-close" id="ltoa-detail-close">×</button>
                            </div>
                            <div id="ltoa-detail-content"></div>
                        </div>
                    </div>
                </div>`;
        },

        show() {
            const existing = document.getElementById('ltoa-report-modal');
            if (existing) existing.remove();
        
            document.body.insertAdjacentHTML('beforeend', this.generateHTML());
            const modal = document.getElementById('ltoa-report-modal');
            const detailBackdrop = document.getElementById('ltoa-detail-backdrop');
            const detailTitle = document.getElementById('ltoa-detail-title');
            const detailContent = document.getElementById('ltoa-detail-content');
        
            document.getElementById('ltoa-close-report').addEventListener('click', () => modal.remove());
            document.getElementById('ltoa-view-by-client').addEventListener('click', () => this.showByClientView());
            document.getElementById('ltoa-export-html').addEventListener('click', () => this.exportHTML());
            document.getElementById('ltoa-view-chrono').addEventListener('click', () => this.showChronoView());
        
            const closeDetail = () => detailBackdrop.classList.remove('show');
            document.getElementById('ltoa-detail-close').addEventListener('click', closeDetail);
            detailBackdrop.addEventListener('click', event => {
                if (event.target === detailBackdrop) closeDetail();
            });
        
            const openMetricDetail = button => {
                const sectionId = button.dataset.section;
                const kind = button.dataset.kind || '';
                const subtype = button.dataset.subtype || '';
                const sectionEl = document.getElementById(`ltoa-section-${sectionId}`);
                const sourceTable = sectionEl?.querySelector('.ltoa-table');
                const sourceCalls = sectionEl?.querySelector('.ltoa-call-list');
                if (!sourceTable && !sourceCalls) return;

                detailTitle.textContent = button.dataset.detailTitle || 'Détail';
                detailContent.innerHTML = '';

                if (sourceTable) {
                    const clone = sourceTable.cloneNode(true);
                    const rows = Array.from(clone.querySelectorAll('tbody tr'));
                    rows.forEach(row => {
                        const matchesKind = !kind || row.dataset.kind === kind;
                        const matchesSubtype = !subtype || row.dataset.subtype === subtype;
                        if (!matchesKind || !matchesSubtype) row.remove();
                    });
                    const wrap = document.createElement('div');
                    wrap.className = 'ltoa-table-wrap';
                    wrap.appendChild(clone);
                    detailContent.appendChild(wrap);
                } else if (sourceCalls) {
                    const clone = sourceCalls.cloneNode(true);
                    clone.querySelectorAll('.ltoa-call-card').forEach(card => {
                        if (kind && card.dataset.kind !== kind) card.remove();
                    });
                    detailContent.appendChild(clone);
                }

                detailBackdrop.classList.add('show');
            };
        
            modal.querySelectorAll('.ltoa-metric-btn[data-section], .ltoa-subtype-btn[data-section]').forEach(button => {
                button.addEventListener('click', event => {
                    event.preventDefault();
                    event.stopPropagation();
                    openMetricDetail(button);
                });
            });
        
            // Filtres Devis / Contrats / Sinistres.
            // Délégation au niveau du rapport pour rester fonctionnelle même si
            // le contenu d'une section est reconstruit ou réinjecté.
            modal.addEventListener('click', event => {
                const button = event.target.closest('.ltoa-inline-filter');
                if (!button || !modal.contains(button)) return;

                event.preventDefault();
                event.stopPropagation();

                const group = button.closest('.ltoa-inline-filters');
                const sectionEl = button.closest('.ltoa-section');
                if (!group || !sectionEl) return;

                group.querySelectorAll('.ltoa-inline-filter').forEach(item => item.classList.remove('active'));
                button.classList.add('active');

                if (button.hasAttribute('data-audit-filter')) {
                    const auditStatus = button.dataset.auditFilter || '';
                    sectionEl.querySelectorAll('.ltoa-table tbody tr').forEach(row => {
                        const rowStatus = row.getAttribute('data-audit-status') || '';
                        row.hidden = !!auditStatus && rowStatus !== auditStatus;
                        row.style.display = row.hidden ? 'none' : '';
                    });
                    return;
                }

                const kind = button.dataset.filterKind || '';
                sectionEl.querySelectorAll('.ltoa-table tbody tr').forEach(row => {
                    const rowKind = row.getAttribute('data-kind') || '';
                    row.hidden = !!kind && rowKind !== kind;
                    row.style.display = row.hidden ? 'none' : '';
                });
            });
        
            document.addEventListener('keydown', event => {
                if (event.key === 'Escape') {
                    if (detailBackdrop?.classList.contains('show')) {
                        closeDetail();
                    } else {
                        const current = document.getElementById('ltoa-report-modal');
                        if (current) current.remove();
                    }
                }
            }, { once: false });
        },

        // ============================================
        // VUE PAR CLIENT
        // ============================================
        showByClientView() {
    try {
        const {
            emailsSent = [], emailsAffected = [], aircallCalls = [],
            tasksCompleted = [], tasksOverdue = [], logs = [], journalEvents = [], auditMeta = {},
            estimates = [], policies = [], claims = [],
            user = '', date = ''
        } = this.data;

        const existing = document.getElementById('ltoa-client-view-modal');
        if (existing) existing.remove();

        const normalize = value => String(value || '')
            .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
            .toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

        const clientsMap = new Map();

        const addToClient = (clientName, clientId, clientEmail, type, item) => {
            const cleanName = clientName && !['N/A', 'Non associé', 'Non associe'].includes(clientName)
                ? String(clientName).trim()
                : '';
            const key = clientId ? `id_${clientId}` : (cleanName ? `name_${normalize(cleanName)}` : 'unresolved');

            if (!clientsMap.has(key)) {
                clientsMap.set(key, {
                    name: cleanName || 'Sans client associé',
                    id: clientId || null,
                    email: clientEmail || null,
                    emailsSent: [],
                    emailsAffected: [],
                    aircallCalls: [],
                    tasksCompleted: [],
                    tasksOverdue: [],
                    estimates: [],
                    policies: [],
                    claims: [],
                    logs: [],
                    journalEvents: []
                });
            }

            const client = clientsMap.get(key);
            if (cleanName && client.name === 'Sans client associé') client.name = cleanName;
            if (clientId && !client.id) client.id = clientId;
            if (clientEmail && !client.email) client.email = clientEmail;
            if (client[type]) client[type].push(item);
        };

        emailsSent.forEach(item => addToClient(
            item.clientName || item.recipientName || item.to || item.toEmail,
            item.clientId,
            item.clientEmail || item.toEmail,
            'emailsSent',
            item
        ));

        emailsAffected.forEach(item => addToClient(
            item.clientName || item.fromName || item.from || item.fromEmail,
            item.clientId,
            item.clientEmail || item.fromEmail,
            'emailsAffected',
            item
        ));

        tasksCompleted.forEach(item => addToClient(
            item.clientName || item.client,
            item.clientId,
            item.clientEmail,
            'tasksCompleted',
            item
        ));

        tasksOverdue.forEach(item => addToClient(
            item.clientName || item.client,
            item.clientId,
            item.clientEmail,
            'tasksOverdue',
            item
        ));

        estimates.forEach(item => addToClient(
            item.clientName || item.entityName,
            item.clientId,
            item.clientEmail,
            'estimates',
            item
        ));

        policies.forEach(item => addToClient(
            item.clientName || item.entityName,
            item.clientId,
            item.clientEmail,
            'policies',
            item
        ));

        claims.forEach(item => addToClient(
            item.clientName || item.entityName,
            item.clientId,
            item.clientEmail,
            'claims',
            item
        ));

        journalEvents.forEach(item => {
            if (item.subtype === 'email_classified' && item.alreadyCollected) return;
            if (!item.clientId && !item.clientName) return;
            addToClient(item.clientName, item.clientId, null, 'journalEvents', item);
        });

        logs.forEach(item => {
            const table = normalize(`${item.tableRaw || ''} ${item.table || ''}`);
            if (/utilisateur|user|collaborateur|employe/.test(table)) return;

            let clientId = item.clientId || null;
            let clientName = item.clientName || null;

            if (!clientId && /\bclient/.test(table) && /^\d+$/.test(String(item.entityId || ''))) {
                clientId = String(item.entityId);
                clientName = item.entityName || clientName;
            }

            if (!clientId && Array.isArray(item.changes)) {
                const change = item.changes.find(c => c.fieldRaw === 'client_id');
                const candidate = change
                    ? [change.newValueRaw, change.oldValueRaw].find(value => /^\d+$/.test(String(value || '').trim()))
                    : null;
                if (candidate) clientId = String(candidate).trim();
            }

            if (clientId || clientName) {
                addToClient(clientName || item.entityName, clientId, item.clientEmail, 'logs', item);
            }
        });

        // Les appels Aircall n'ont pas toujours d'identifiant Modulr.
        // On les rattache seulement lorsqu'un nom correspond suffisamment,
        // sinon ils restent dans une fiche "contact" séparée.
        aircallCalls.forEach(call => {
            const contactName = call.clientName || call.contact || call.phone || 'Contact inconnu';
            const contactNorm = normalize(contactName);
            const contactParts = contactNorm.split(' ').filter(part => part.length > 2);
            let best = null;
            let bestScore = 0;

            clientsMap.forEach(client => {
                if (!client.name || client.name === 'Sans client associé') return;
                const clientNorm = normalize(client.name);
                if (!clientNorm) return;

                if (clientNorm === contactNorm) {
                    best = client;
                    bestScore = 100;
                    return;
                }

                const clientParts = clientNorm.split(' ').filter(part => part.length > 2);
                const score = contactParts.filter(part =>
                    clientParts.some(other => other === part || other.includes(part) || part.includes(other))
                ).length;

                if (score > bestScore) {
                    best = client;
                    bestScore = score;
                }
            });

            if (best && (bestScore >= 2 || (contactParts.length === 1 && bestScore === 1))) {
                best.aircallCalls.push(call);
            } else {
                addToClient(contactName, call.clientId, null, 'aircallCalls', call);
            }
        });

        const mergeById = new Map();
        clientsMap.forEach(client => {
            const key = client.id ? `id_${client.id}` : `name_${normalize(client.name) || 'unresolved'}`;
            if (!mergeById.has(key)) {
                mergeById.set(key, client);
                return;
            }
            const target = mergeById.get(key);
            for (const field of ['emailsSent','emailsAffected','aircallCalls','tasksCompleted','tasksOverdue','estimates','policies','claims','logs','journalEvents']) {
                target[field].push(...client[field]);
            }
            if (!target.email && client.email) target.email = client.email;
            if ((!target.name || target.name === 'Sans client associé') && client.name) target.name = client.name;
        });

        const activityCount = client =>
            client.emailsSent.length + client.emailsAffected.length + client.aircallCalls.length +
            client.tasksCompleted.length + client.estimates.length + client.policies.length +
            client.claims.length + client.logs.length + client.journalEvents.length;

        const activeClients = Array.from(mergeById.values())
            .filter(client => activityCount(client) > 0)
            .sort((a, b) => activityCount(b) - activityCount(a) || String(a.name).localeCompare(String(b.name), 'fr'));

        const renderText = text => {
            const clean = Utils.cleanRichText(text || '');
            if (!clean) return '';
            if (clean.length <= 220) return `<div class="ltoa-sub-text">${Utils.escapeHtml(clean)}</div>`;
            return `
                <details class="ltoa-more">
                    <summary>Voir le contenu complet</summary>
                    <div class="ltoa-sub-text">${Utils.escapeHtml(clean)}</div>
                </details>`;
        };

        const renderGroup = (title, count, body) => {
            if (!count) return '';
            return `
                <section class="ltoa-client-group">
                    <div class="ltoa-client-group-head">
                        <strong>${Utils.escapeHtml(title)}</strong>
                        <span>${count}</span>
                    </div>
                    <div class="ltoa-client-group-body">${body}</div>
                </section>`;
        };

        const renderDocument = (item, type) => {
            const classification = ActivityDictionary.classify(item);
            return `
                <div class="ltoa-sub-row">
                    <div>
                        <strong>${Utils.escapeHtml(type)} n° ${Utils.escapeHtml(item.entityId || '—')}</strong>
                        <small>${Utils.escapeHtml(classification.label)}</small>
                    </div>
                    <div class="ltoa-sub-row-detail">${Utils.escapeHtml(ActivityDictionary.summarize(item))}</div>
                </div>`;
        };

        const cards = activeClients.map((client, index) => {
            const total = activityCount(client);
            const clientLink = client.id
                ? `https://courtage.modulr.fr/fr/scripts/clients/clients_card.php?id=${encodeURIComponent(client.id)}`
                : '';
            const search = normalize(`${client.name} ${client.email || ''} ${client.id || ''}`);

            const sent = client.emailsSent.map(email => `
                <div class="ltoa-sub-row">
                    <div>
                        <strong>${Utils.escapeHtml(email.subject || 'Sans objet')}</strong>
                        <small>${Utils.escapeHtml(email.time || email.date || '')} · À ${Utils.escapeHtml(email.toEmail || email.to || '—')}</small>
                    </div>
                    ${renderText(email.body)}
                </div>`).join('');

            const received = client.emailsAffected.map(email => `
                <div class="ltoa-sub-row">
                    <div>
                        <strong>${Utils.escapeHtml(email.subject || 'Sans objet')}</strong>
                        <small>${Utils.escapeHtml(email.time || email.date || '')} · De ${Utils.escapeHtml(email.from || email.fromEmail || '—')}</small>
                    </div>
                    ${email.affectedTo ? `<div class="ltoa-sub-row-detail">Affecté à ${Utils.escapeHtml(email.affectedTo)}</div>` : ''}
                    ${renderText(email.body)}
                </div>`).join('');

            const calls = client.aircallCalls.map(call => `
                <div class="ltoa-sub-row">
                    <div class="ltoa-call-head">
                        <div>
                            <strong>${call.type === 'sortant' ? 'Appel sortant' : 'Appel entrant'} · ${Utils.escapeHtml(call.contact || call.phone || '—')}</strong>
                            <small>${Utils.escapeHtml(call.time || '')} · ${Utils.escapeHtml(call.duration || '0s')}${call.mood ? ` · ${Utils.escapeHtml(call.mood)}` : ''}</small>
                            <small>${call.modulrNoteStatus === 'ok' ? 'Note ModulR retrouvée' : (auditMeta.paginationComplete ? 'Aucune note correspondante identifiée' : 'Correspondance non vérifiable : données incomplètes')}</small>
                        </div>
                    </div>
                    ${call.summary ? `<div class="ltoa-sub-text"><b>Résumé</b><br>${Utils.escapeHtml(call.summary)}</div>` : ''}
                    ${call.topics?.length ? `<div class="ltoa-mini-pills">${call.topics.map(topic => `<span>${Utils.escapeHtml(typeof topic === 'string' ? topic : (topic?.name || topic?.content || ''))}</span>`).join('')}</div>` : ''}
                    ${call.actionItems?.length ? `
                        <div class="ltoa-sub-text"><b>Actions à suivre</b><br>${call.actionItems.map(item => `• ${Utils.escapeHtml(item)}`).join('<br>')}</div>` : ''}
                    ${call.transcript ? `
                        <details class="ltoa-more">
                            <summary>Voir la transcription</summary>
                            <div class="ltoa-sub-text">${Utils.escapeHtml(call.transcript)}</div>
                        </details>` : ''}
                </div>`).join('');

            const completedTasks = client.tasksCompleted.map(task => `
                <div class="ltoa-sub-row">
                    <div>
                        <strong>${Utils.escapeHtml(task.title || 'Tâche')}</strong>
                        <small>${Utils.escapeHtml(task.closedTime || task.time || task.completedDate || '')}${task.closedBy ? ` · clôturée par ${Utils.escapeHtml(task.closedBy)}` : ''}</small>
                    </div>
                    ${renderText(task.content)}
                </div>`).join('');

            const overdueTasks = client.tasksOverdue.map(task => `
                <div class="ltoa-sub-row">
                    <div>
                        <strong>${Utils.escapeHtml(task.title || 'Tâche')}</strong>
                        <small>${Utils.escapeHtml(task.dueDate || '')}${task.daysOverdue ? ` · ${task.daysOverdue} j de retard` : ''}</small>
                    </div>
                    ${renderText(task.content)}
                </div>`).join('');

            const documents = [
                ...client.estimates.map(item => renderDocument(item, 'Devis')),
                ...client.policies.map(item => renderDocument(item, 'Contrat')),
                ...client.claims.map(item => renderDocument(item, 'Sinistre'))
            ].join('');

            const clientLogs = client.logs.map(log => `
                <div class="ltoa-sub-row">
                    <div>
                        <strong>${Utils.escapeHtml(log.table || log.tableRaw || 'Modification')}</strong>
                        <small>${Utils.escapeHtml(log.date || '')} · ${Utils.escapeHtml(log.action || log.actionRaw || '')}</small>
                    </div>
                    <div class="ltoa-sub-row-detail">${Utils.escapeHtml(ActivityDictionary.summarize(log))}</div>
                </div>`).join('');

            const journalClientRows = client.journalEvents.map(event => `
                <div class="ltoa-sub-row">
                    <div>
                        <strong>${Utils.escapeHtml(event.title || event.label || 'Journalisation')}</strong>
                        <small>${Utils.escapeHtml(event.time || '')} · Source Journalisation</small>
                    </div>
                    <div class="ltoa-sub-row-detail">${Utils.escapeHtml(event.detail || '')}</div>
                    ${event.summary ? renderText(event.summary) : ''}
                </div>`).join('');

            return `
                <details class="ltoa-client-card" data-search="${Utils.escapeHtml(search)}" ${index < 3 ? 'open' : ''}>
                    <summary>
                        <div class="ltoa-client-ident">
                            <strong>${Utils.escapeHtml(client.name || 'Sans client associé')}</strong>
                            <span>${client.id ? `Client n° ${Utils.escapeHtml(client.id)}` : 'Contact non relié à une fiche Modulr'}${client.email ? ` · ${Utils.escapeHtml(client.email)}` : ''}</span>
                        </div>
                        <div class="ltoa-client-counts">
                            ${client.emailsSent.length ? `<span>${client.emailsSent.length} envoyés</span>` : ''}
                            ${client.emailsAffected.length ? `<span>${client.emailsAffected.length} reçus</span>` : ''}
                            ${client.aircallCalls.length ? `<span>${client.aircallCalls.length} appels</span>` : ''}
                            ${client.tasksCompleted.length ? `<span>${client.tasksCompleted.length} tâches</span>` : ''}
                            ${(client.estimates.length + client.policies.length + client.claims.length) ? `<span>${client.estimates.length + client.policies.length + client.claims.length} dossiers</span>` : ''}
                            <b>${total}</b>
                        </div>
                    </summary>
                    <div class="ltoa-client-body">
                        ${clientLink ? `<a class="ltoa-client-link" href="${clientLink}" target="_blank" rel="noopener">Ouvrir la fiche client dans Modulr ↗</a>` : ''}
                        ${renderGroup('Emails envoyés', client.emailsSent.length, sent)}
                        ${renderGroup('Emails classés', client.emailsAffected.length, received)}
                        ${renderGroup('Appels', client.aircallCalls.length, calls)}
                        ${renderGroup('Tâches terminées', client.tasksCompleted.length, completedTasks)}
                        ${renderGroup('Tâches en retard', client.tasksOverdue.length, overdueTasks)}
                        ${renderGroup('Devis, contrats et sinistres', client.estimates.length + client.policies.length + client.claims.length, documents)}
                        ${renderGroup('Journalisation enrichie', client.journalEvents.length, journalClientRows)}
                        ${renderGroup('Autres modifications de la fiche', client.logs.length, clientLogs)}
                    </div>
                </details>`;
        }).join('');

        const totalActions = activeClients.reduce((sum, client) => sum + activityCount(client), 0);

        const html = `
            <div id="ltoa-client-view-modal" class="ltoa-secondary-modal">
                <style>
                    #ltoa-client-view-modal{position:fixed;inset:0;z-index:2147483647;background:#f5f7fb;color:#101828;font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;overflow:auto}
                    #ltoa-client-view-modal *{box-sizing:border-box}
                    .ltoa-secondary-top{position:sticky;top:0;z-index:10;background:rgba(248,250,253,.92);backdrop-filter:blur(16px);border-bottom:1px solid #e5e9ef;padding:13px 22px;display:flex;align-items:center;justify-content:space-between;gap:16px}
                    .ltoa-secondary-title h2{margin:0;font-size:25px;letter-spacing:-.03em}.ltoa-secondary-title p{margin:4px 0 0;color:#7a8695;font-size:12px}
                    .ltoa-secondary-actions{display:flex;align-items:center;gap:8px}.ltoa-secondary-btn{border:1px solid #dfe4ea;background:#fff;border-radius:999px;padding:9px 12px;font-size:12px;color:#344054;cursor:pointer}.ltoa-secondary-btn:hover{background:#f7f9fb}
                    .ltoa-secondary-main{max-width:1280px;margin:0 auto;padding:22px 24px 44px}
                    .ltoa-secondary-summary{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px;margin-bottom:14px}.ltoa-summary-card{background:#fff;border:1px solid #e4e8ed;border-radius:17px;padding:14px 16px}.ltoa-summary-card strong{display:block;font-size:24px}.ltoa-summary-card span{font-size:10px;color:#7a8695}
                    .ltoa-client-tools{display:flex;gap:8px;align-items:center;margin:0 0 14px}.ltoa-client-search{flex:1;border:1px solid #dfe4ea;background:#fff;border-radius:14px;padding:11px 13px;font:inherit;font-size:12px;outline:none}.ltoa-client-search:focus{border-color:#a9c0f7;box-shadow:0 0 0 4px rgba(37,99,235,.07)}
                    .ltoa-client-card{background:#fff;border:1px solid #e4e8ed;border-radius:18px;margin-bottom:10px;overflow:hidden;box-shadow:0 8px 24px rgba(15,23,42,.025)}.ltoa-client-card>summary{list-style:none;cursor:pointer;padding:15px 16px;display:grid;grid-template-columns:minmax(0,1fr) auto;gap:14px;align-items:center}.ltoa-client-card>summary::-webkit-details-marker{display:none}.ltoa-client-card[open]>summary{border-bottom:1px solid #edf0f3;background:#fbfcfe}
                    .ltoa-client-ident strong{display:block;font-size:14px}.ltoa-client-ident span{display:block;color:#7a8695;font-size:10px;margin-top:3px}.ltoa-client-counts{display:flex;gap:6px;align-items:center;justify-content:flex-end;flex-wrap:wrap}.ltoa-client-counts span{font-size:9px;border:1px solid #e6eaf0;background:#f8fafc;border-radius:999px;padding:5px 8px;color:#596579}.ltoa-client-counts b{min-width:31px;text-align:center;border-radius:999px;background:#eef3ff;color:#315ea8;padding:6px 8px;font-size:11px}
                    .ltoa-client-body{padding:14px 16px 17px}.ltoa-client-link{display:inline-block;margin-bottom:12px;color:#2259da;text-decoration:none;font-size:11px;font-weight:700}.ltoa-client-group{border-top:1px solid #edf0f3;padding:13px 0}.ltoa-client-group:first-of-type{border-top:0}.ltoa-client-group-head{display:flex;justify-content:space-between;align-items:center;margin-bottom:7px}.ltoa-client-group-head strong{font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:#315ea8}.ltoa-client-group:nth-of-type(2) .ltoa-client-group-head strong{color:#0891b2}.ltoa-client-group:nth-of-type(3) .ltoa-client-group-head strong{color:#ea580c}.ltoa-client-group:nth-of-type(4) .ltoa-client-group-head strong{color:#d97706}.ltoa-client-group:nth-of-type(5) .ltoa-client-group-head strong{color:#dc2626}.ltoa-client-group:nth-of-type(6) .ltoa-client-group-head strong{color:#7c3aed}.ltoa-client-group-head span{font-size:10px;background:#f1f4f7;border-radius:999px;padding:3px 7px;color:#667085}
                    .ltoa-client-group-body{display:grid;gap:7px}.ltoa-sub-row{border:1px solid #edf0f3;background:#fcfdff;border-radius:13px;padding:10px 11px}.ltoa-sub-row strong{font-size:11px}.ltoa-sub-row small{display:block;margin-top:3px;font-size:9px;color:#84909f}.ltoa-sub-row-detail{font-size:10px;color:#526071;margin-top:6px}.ltoa-sub-text{white-space:pre-wrap;background:#f5f7fa;border-radius:9px;padding:8px 9px;margin-top:7px;font-size:10px;line-height:1.45;color:#445160}.ltoa-more{margin-top:7px}.ltoa-more summary{cursor:pointer;color:#315ea8;font-size:10px;font-weight:700}.ltoa-mini-pills{display:flex;gap:5px;flex-wrap:wrap;margin-top:7px}.ltoa-mini-pills span{font-size:9px;border:1px solid #e6eaf0;border-radius:999px;padding:4px 7px;background:#fff;color:#667085}
                    .ltoa-empty-secondary{background:#fff;border:1px solid #e4e8ed;border-radius:18px;padding:42px;text-align:center;color:#7a8695;font-size:12px}
                    @media(max-width:760px){.ltoa-secondary-top{align-items:flex-start}.ltoa-secondary-actions{flex-wrap:wrap;justify-content:flex-end}.ltoa-secondary-main{padding:14px}.ltoa-secondary-summary{grid-template-columns:1fr}.ltoa-client-tools{flex-wrap:wrap}.ltoa-client-search{flex-basis:100%}.ltoa-client-card>summary{grid-template-columns:1fr}.ltoa-client-counts{justify-content:flex-start}}
                </style>
                <header class="ltoa-secondary-top">
                    <div class="ltoa-secondary-title">
                        <h2>Vue par client</h2>
                        <p>${Utils.escapeHtml(user)} · ${Utils.escapeHtml(date)} · même activité, regroupée dossier par dossier</p>
                    </div>
                    <div class="ltoa-secondary-actions">
                        <button type="button" class="ltoa-secondary-btn" id="ltoa-client-expand">Tout ouvrir</button>
                        <button type="button" class="ltoa-secondary-btn" id="ltoa-client-collapse">Tout replier</button>
                        <button type="button" class="ltoa-secondary-btn" id="ltoa-close-client-view">Fermer</button>
                    </div>
                </header>
                <main class="ltoa-secondary-main">
                    <div class="ltoa-secondary-summary">
                        <div class="ltoa-summary-card"><strong>${activeClients.length}</strong><span>clients / contacts concernés</span></div>
                        <div class="ltoa-summary-card"><strong>${totalActions}</strong><span>actions rattachées à un client</span></div>
                        <div class="ltoa-summary-card"><strong>${tasksCompleted.length}</strong><span>tâches attribuées et terminées</span></div>
                    </div>
                    <div class="ltoa-client-tools">
                        <input id="ltoa-client-search" class="ltoa-client-search" type="search" placeholder="Rechercher un client, un email ou un numéro de fiche…">
                    </div>
                    <div id="ltoa-client-list">
                        ${cards || '<div class="ltoa-empty-secondary">Aucun client ou contact concerné par l’activité de cette journée.</div>'}
                    </div>
                </main>
            </div>`;

        document.body.insertAdjacentHTML('beforeend', html);
        const modal = document.getElementById('ltoa-client-view-modal');
        const close = () => modal?.remove();

        document.getElementById('ltoa-close-client-view')?.addEventListener('click', close);
        document.getElementById('ltoa-client-expand')?.addEventListener('click', () => {
            modal.querySelectorAll('.ltoa-client-card').forEach(card => card.open = true);
        });
        document.getElementById('ltoa-client-collapse')?.addEventListener('click', () => {
            modal.querySelectorAll('.ltoa-client-card').forEach(card => card.open = false);
        });
        document.getElementById('ltoa-client-search')?.addEventListener('input', event => {
            const query = normalize(event.target.value);
            modal.querySelectorAll('.ltoa-client-card').forEach(card => {
                const match = !query || String(card.dataset.search || '').includes(query);
                card.style.display = match ? '' : 'none';
                if (query && match) card.open = true;
            });
        });

        const escHandler = event => {
            if (event.key === 'Escape' && document.getElementById('ltoa-client-view-modal')) {
                close();
                document.removeEventListener('keydown', escHandler);
            }
        };
        document.addEventListener('keydown', escHandler);
    } catch (error) {
        console.error('[LTOA-Report] Erreur Vue par Client:', error);
        alert('Erreur lors de la génération de la vue par client. Consultez la console F12.');
    }
},

        // ============================================
        // VUE CHRONOLOGIQUE
        // ============================================
        showChronoView() {
    try {
        const {
            emailsSent = [], emailsAffected = [], aircallCalls = [],
            tasksCompleted = [], logs = [], journalEvents = [], auditMeta = {}, estimates = [],
            policies = [], claims = [], user = '', date = ''
        } = this.data;

        const existing = document.getElementById('ltoa-chrono-modal');
        if (existing) existing.remove();

        const parseTime = value => {
            const match = String(value || '').match(/(\d{1,2}):(\d{2})(?::(\d{2}))?/);
            if (!match) return null;
            const hours = parseInt(match[1], 10);
            const minutes = parseInt(match[2], 10);
            const seconds = parseInt(match[3] || '0', 10);
            return hours * 3600 + minutes * 60 + seconds;
        };

        const extractTime = (...values) => {
            for (const value of values) {
                const match = String(value || '').match(/(\d{1,2}):(\d{2})/);
                if (match) return `${match[1].padStart(2, '0')}:${match[2]}`;
            }
            return '';
        };

        const formatDuration = seconds => {
            if (!Number.isFinite(seconds) || seconds < 0) return '';
            if (seconds < 60) return `${seconds}s`;
            if (seconds < 3600) {
                const minutes = Math.floor(seconds / 60);
                const rest = seconds % 60;
                return rest ? `${minutes}min ${rest}s` : `${minutes}min`;
            }
            const hours = Math.floor(seconds / 3600);
            const minutes = Math.floor((seconds % 3600) / 60);
            return minutes ? `${hours}h ${minutes}min` : `${hours}h`;
        };

        const actions = [];
        const push = action => {
            const time = action.time || '';
            const seconds = parseTime(time);
            if (!time || seconds === null) return;
            actions.push({ ...action, timeSeconds: seconds });
        };

        emailsSent.forEach(item => push({
            category: 'emails',
            label: 'Email envoyé',
            time: extractTime(item.time, item.date),
            title: item.subject || 'Sans objet',
            client: item.clientName || item.recipientName || item.toEmail || item.to || '',
            detail: `À ${item.toEmail || item.to || '—'}`,
            summary: item.body || ''
        }));

        emailsAffected.forEach(item => push({
            category: 'emails',
            label: 'Email classé',
            time: extractTime(item.time, item.date),
            title: item.subject || 'Sans objet',
            client: item.clientName || item.fromName || item.from || item.fromEmail || '',
            detail: `De ${item.from || item.fromEmail || '—'}${item.affectedTo ? ` · affecté à ${item.affectedTo}` : ''}`,
            summary: item.body || ''
        }));

        aircallCalls.forEach(item => push({
            category: 'calls',
            label: item.type === 'sortant' ? 'Appel sortant' : 'Appel entrant',
            time: extractTime(item.time),
            title: item.contact || item.phone || 'Contact inconnu',
            client: item.clientName || item.contact || '',
            detail: `${item.duration || '0s'}${item.mood ? ` · ${item.mood}` : ''} · ${item.modulrNoteStatus === 'ok' ? 'Note ModulR retrouvée' : (auditMeta.paginationComplete ? 'Aucune note correspondante identifiée' : 'Correspondance non vérifiable : données incomplètes')}`,
            summary: item.summary || '',
            extra: [
                item.topics?.length ? `Sujets : ${item.topics.map(topic => typeof topic === 'string' ? topic : (topic?.name || topic?.content || '')).filter(Boolean).join(', ')}` : '',
                item.actionItems?.length ? `Actions : ${item.actionItems.join(' · ')}` : ''
            ].filter(Boolean).join('\n')
        }));

        tasksCompleted.forEach(item => push({
            category: 'tasks',
            label: 'Tâche terminée',
            time: extractTime(item.closedTime, item.time, item.completedDate),
            title: item.title || 'Tâche',
            client: item.clientName || item.client || '',
            detail: item.closedBy ? `Clôturée par ${item.closedBy}` : 'Tâche attribuée et terminée · auteur non confirmé',
            summary: item.content || ''
        }));

        estimates.forEach(item => {
            const classification = ActivityDictionary.classify(item);
            push({
                category: 'estimates',
                label: `Devis · ${classification.label}`,
                time: extractTime(item.date),
                title: `Devis n° ${item.entityId || '—'}`,
                client: item.clientName || item.entityName || '',
                detail: ActivityDictionary.summarize(item),
                summary: ''
            });
        });

        policies.forEach(item => {
            const classification = ActivityDictionary.classify(item);
            push({
                category: 'policies',
                label: `Contrat · ${classification.label}`,
                time: extractTime(item.date),
                title: `Contrat n° ${item.entityId || '—'}`,
                client: item.clientName || item.entityName || '',
                detail: ActivityDictionary.summarize(item),
                summary: ''
            });
        });

        claims.forEach(item => {
            const classification = ActivityDictionary.classify(item);
            push({
                category: 'claims',
                label: `Sinistre · ${classification.label}`,
                time: extractTime(item.date),
                title: `Sinistre n° ${item.entityId || '—'}`,
                client: item.clientName || item.entityName || '',
                detail: ActivityDictionary.summarize(item),
                summary: ''
            });
        });

        logs.forEach(item => push({
            category: 'other',
            label: item.table || item.tableRaw || 'Autre action',
            time: extractTime(item.date),
            title: item.entityName || item.action || item.actionRaw || 'Action',
            client: item.clientName || '',
            detail: ActivityDictionary.summarize(item),
            summary: ''
        }));

        journalEvents.forEach(event => {
            // Ne pas doubler les emails envoyés déjà couverts par le moteur principal.
            if (event.subtype === 'email_sent_journal_only') {
                push({category:'emails',label:'Email envoyé · Journalisation',time:event.time,title:event.title,client:event.clientName || (event.clientId ? 'Client n° ' + event.clientId : ''),detail:event.detail,summary:event.summary || ''});
                return;
            }
            if (event.subtype === 'task_close_journal_only') {
                push({category:'tasks',label:'Tâche clôturée · Journalisation',time:event.time,title:event.title,client:event.clientName || (event.clientId ? 'Client n° ' + event.clientId : ''),detail:event.detail,summary:event.summary || ''});
                return;
            }
            if (event.category === 'emails') {
                if (event.subtype === 'email_classified' && event.alreadyCollected) return;
                push({category:'emails',label:event.detail || 'Email · Journalisation',time:event.time,title:event.title,client:event.clientName || (event.clientId ? 'Client n° ' + event.clientId : ''),detail:'Source : Journalisation',summary:event.summary || ''});
                return;
            }
            if (event.category === 'tasks') {
                push({category:'tasks',label:event.title || 'Tâche · Journalisation',time:event.time,title:event.detail || event.title,client:event.clientName || (event.clientId ? 'Client n° ' + event.clientId : ''),detail:'Source : Journalisation',summary:event.summary || ''});
                return;
            }
            if (event.category === 'ged' || event.category === 'ged_consult') {
                push({category:'ged',label:event.category === 'ged_consult' ? 'Consultation GED' : (event.title || 'GED'),time:event.time,title:event.detail || ('Document n° ' + (event.entityId || '—')),client:event.clientName || (event.clientId ? 'Client n° ' + event.clientId : ''),detail:'Source : Journalisation',summary:event.summary || ''});
                return;
            }
            if (event.subtype === 'custom_field') {
                push({category:'client',label:'Fiche · champ personnalisé',time:event.time,title:event.detail,client:event.clientName || (event.clientId ? 'Client n° ' + event.clientId : ''),detail:event.summary || 'Source : Journalisation',summary:''});
            }
        });

                actions.sort((a, b) => a.timeSeconds - b.timeSeconds);

        const counts = actions.reduce((acc, action) => {
            acc[action.category] = (acc[action.category] || 0) + 1;
            return acc;
        }, {});

        const categoryLabels = {
            emails: 'Emails',
            calls: 'Appels',
            tasks: 'Tâches',
            estimates: 'Devis',
            policies: 'Contrats',
            claims: 'Sinistres',
            ged: 'GED',
            client: 'Fiches client',
            other: 'Autres'
        };

        const first = actions[0] || null;
        const last = actions[actions.length - 1] || null;
        const spanSeconds = first && last ? Math.max(0, last.timeSeconds - first.timeSeconds) : 0;

        const actionRows = actions.map((action, index) => {
            const previous = index > 0 ? actions[index - 1] : null;
            const elapsed = previous ? action.timeSeconds - previous.timeSeconds : 0;
            const search = String(`${action.title} ${action.client} ${action.detail} ${action.label}`).toLowerCase();

            return `
                <article class="ltoa-time-row" data-category="${action.category}" data-search="${Utils.escapeHtml(search)}">
                    <div class="ltoa-time-col">
                        <strong>${Utils.escapeHtml(action.time)}</strong>
                        ${elapsed > 60 ? `<span>+${Utils.escapeHtml(formatDuration(elapsed))}</span>` : ''}
                    </div>
                    <div class="ltoa-time-line"><i></i></div>
                    <div class="ltoa-time-card">
                        <div class="ltoa-time-card-head">
                            <span class="ltoa-time-tag">${Utils.escapeHtml(action.label)}</span>
                            ${action.client ? `<span class="ltoa-time-client">${Utils.escapeHtml(action.client)}</span>` : ''}
                        </div>
                        <strong class="ltoa-time-title">${Utils.escapeHtml(action.title)}</strong>
                        ${action.detail ? `<div class="ltoa-time-detail">${Utils.escapeHtml(action.detail)}</div>` : ''}
                        ${action.summary || action.extra ? `
                            <details class="ltoa-time-more">
                                <summary>Voir le détail</summary>
                                ${action.summary ? `<div>${Utils.escapeHtml(Utils.cleanRichText(action.summary))}</div>` : ''}
                                ${action.extra ? `<div>${Utils.escapeHtml(action.extra)}</div>` : ''}
                            </details>` : ''}
                    </div>
                </article>`;
        }).join('');

        const filterButtons = Object.entries(categoryLabels)
            .filter(([key]) => counts[key])
            .map(([key, label]) => `<button type="button" class="ltoa-chrono-filter" data-filter="${key}">${label}<b>${counts[key]}</b></button>`)
            .join('');

        const html = `
            <div id="ltoa-chrono-modal">
                <style>
                    #ltoa-chrono-modal{position:fixed;inset:0;z-index:2147483647;background:#f5f7fb;color:#101828;font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;overflow:auto}
                    #ltoa-chrono-modal *{box-sizing:border-box}
                    .ltoa-chrono-top{position:sticky;top:0;z-index:10;background:rgba(248,250,253,.92);backdrop-filter:blur(16px);border-bottom:1px solid #e5e9ef;padding:13px 22px;display:flex;align-items:center;justify-content:space-between;gap:16px}.ltoa-chrono-title h2{margin:0;font-size:25px;letter-spacing:-.03em}.ltoa-chrono-title p{margin:4px 0 0;color:#7a8695;font-size:12px}.ltoa-chrono-close{border:1px solid #dfe4ea;background:#fff;border-radius:999px;padding:9px 12px;font-size:12px;color:#344054;cursor:pointer}
                    .ltoa-chrono-main{max-width:1050px;margin:0 auto;padding:22px 24px 44px}.ltoa-chrono-summary{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px;margin-bottom:13px}.ltoa-chrono-stat{background:#fff;border:1px solid #e4e8ed;border-radius:17px;padding:14px 16px}.ltoa-chrono-stat strong{display:block;font-size:22px}.ltoa-chrono-stat span{font-size:10px;color:#7a8695}
                    .ltoa-chrono-tools{display:flex;gap:7px;align-items:center;flex-wrap:wrap;background:#fff;border:1px solid #e4e8ed;border-radius:17px;padding:10px;margin-bottom:16px}.ltoa-chrono-search{flex:1;min-width:220px;border:0;background:#f6f8fb;border-radius:11px;padding:10px 11px;font:inherit;font-size:11px;outline:none}.ltoa-chrono-filter{border:1px solid #e4e8ed;background:#fff;border-radius:999px;padding:7px 9px;font-size:10px;color:#526071;cursor:pointer}.ltoa-chrono-filter b{margin-left:5px}.ltoa-chrono-filter.active{background:#eef3ff;border-color:#d5e0ff;color:#315ea8}
                    .ltoa-timeline{position:relative}.ltoa-time-row{display:grid;grid-template-columns:72px 20px minmax(0,1fr);gap:8px;align-items:stretch;margin-bottom:8px}.ltoa-time-col{text-align:right;padding-top:11px}.ltoa-time-col strong{display:block;font-size:11px}.ltoa-time-col span{display:block;font-size:8px;color:#98a2b3;margin-top:3px}.ltoa-time-line{position:relative}.ltoa-time-line:before{content:"";position:absolute;left:9px;top:0;bottom:-9px;width:1px;background:#dfe5ec}.ltoa-time-line i{position:absolute;left:5px;top:14px;width:9px;height:9px;border-radius:50%;background:#5d7fd8;box-shadow:0 0 0 4px #edf3ff}
                    .ltoa-time-card{background:#fff;border:1px solid #e4e8ed;border-radius:15px;padding:11px 12px;box-shadow:0 7px 22px rgba(15,23,42,.025)}.ltoa-time-card-head{display:flex;justify-content:space-between;gap:9px;align-items:center;margin-bottom:5px}.ltoa-time-tag{font-size:9px;background:#f1f4f8;border-radius:999px;padding:4px 7px;color:#596579;font-weight:700}.ltoa-time-row[data-category="emails"] .ltoa-time-tag{background:#ecfeff;color:#0e7490}.ltoa-time-row[data-category="calls"] .ltoa-time-tag{background:#fff7ed;color:#c2410c}.ltoa-time-row[data-category="tasks"] .ltoa-time-tag{background:#fffbeb;color:#b45309}.ltoa-time-row[data-category="estimates"] .ltoa-time-tag{background:#eff6ff;color:#1d4ed8}.ltoa-time-row[data-category="policies"] .ltoa-time-tag{background:#f5f3ff;color:#7c3aed}.ltoa-time-row[data-category="claims"] .ltoa-time-tag{background:#fef2f2;color:#b91c1c}.ltoa-time-row[data-category="ged"] .ltoa-time-tag{background:#f0fdfa;color:#0f766e}.ltoa-time-row[data-category="client"] .ltoa-time-tag{background:#faf5ff;color:#7e22ce}.ltoa-time-client{font-size:9px;color:#667085}.ltoa-time-title{display:block;font-size:12px}.ltoa-time-detail{font-size:10px;color:#667085;margin-top:4px}.ltoa-time-more{margin-top:8px;border-top:1px solid #edf0f3;padding-top:7px}.ltoa-time-more summary{cursor:pointer;color:#315ea8;font-size:9px;font-weight:700}.ltoa-time-more div{white-space:pre-wrap;font-size:10px;color:#4d5968;line-height:1.5;margin-top:7px;background:#f7f9fb;border-radius:9px;padding:8px}
                    .ltoa-chrono-empty{background:#fff;border:1px solid #e4e8ed;border-radius:18px;padding:42px;text-align:center;color:#7a8695;font-size:12px}
                    @media(max-width:760px){.ltoa-chrono-main{padding:14px}.ltoa-chrono-summary{grid-template-columns:1fr 1fr}.ltoa-time-row{grid-template-columns:48px 16px minmax(0,1fr)}.ltoa-time-col strong{font-size:10px}.ltoa-time-line:before{left:7px}.ltoa-time-line i{left:3px}.ltoa-time-card-head{align-items:flex-start;flex-direction:column}.ltoa-chrono-top{align-items:flex-start}}
                </style>
                <header class="ltoa-chrono-top">
                    <div class="ltoa-chrono-title">
                        <h2>Chronologie</h2>
                        <p>${Utils.escapeHtml(user)} · ${Utils.escapeHtml(date)} · ordre réel des actions horodatées</p>
                    </div>
                    <button type="button" id="ltoa-close-chrono" class="ltoa-chrono-close">Fermer</button>
                </header>
                <main class="ltoa-chrono-main">
                    <div class="ltoa-chrono-summary">
                        <div class="ltoa-chrono-stat"><strong>${actions.length}</strong><span>actions horodatées</span></div>
                        <div class="ltoa-chrono-stat"><strong>${first ? Utils.escapeHtml(first.time) : '—'}</strong><span>première action</span></div>
                        <div class="ltoa-chrono-stat"><strong>${last ? Utils.escapeHtml(last.time) : '—'}</strong><span>dernière action</span></div>
                        <div class="ltoa-chrono-stat"><strong>${actions.length > 1 ? Utils.escapeHtml(formatDuration(spanSeconds)) : '—'}</strong><span>plage entre première et dernière</span></div>
                    </div>
                    <div class="ltoa-chrono-tools">
                        <input id="ltoa-chrono-search" class="ltoa-chrono-search" type="search" placeholder="Rechercher une action ou un client…">
                        <button type="button" class="ltoa-chrono-filter active" data-filter="all">Tout<b>${actions.length}</b></button>
                        ${filterButtons}
                    </div>
                    <div id="ltoa-timeline" class="ltoa-timeline">
                        ${actionRows || '<div class="ltoa-chrono-empty">Aucune action horodatée disponible pour cette journée.</div>'}
                    </div>
                </main>
            </div>`;

        document.body.insertAdjacentHTML('beforeend', html);
        const modal = document.getElementById('ltoa-chrono-modal');
        const searchInput = document.getElementById('ltoa-chrono-search');
        let currentFilter = 'all';

        const applyFilters = () => {
            const query = String(searchInput?.value || '').toLowerCase().trim();
            modal.querySelectorAll('.ltoa-time-row').forEach(row => {
                const categoryOk = currentFilter === 'all' || row.dataset.category === currentFilter;
                const searchOk = !query || String(row.dataset.search || '').includes(query);
                row.style.display = categoryOk && searchOk ? '' : 'none';
            });
        };

        modal.querySelectorAll('.ltoa-chrono-filter').forEach(button => {
            button.addEventListener('click', () => {
                currentFilter = button.dataset.filter || 'all';
                modal.querySelectorAll('.ltoa-chrono-filter').forEach(item => item.classList.remove('active'));
                button.classList.add('active');
                applyFilters();
            });
        });

        searchInput?.addEventListener('input', applyFilters);

        const close = () => modal?.remove();
        document.getElementById('ltoa-close-chrono')?.addEventListener('click', close);

        const escHandler = event => {
            if (event.key === 'Escape' && document.getElementById('ltoa-chrono-modal')) {
                close();
                document.removeEventListener('keydown', escHandler);
            }
        };
        document.addEventListener('keydown', escHandler);
    } catch (error) {
        console.error('[LTOA-Report] Erreur Vue Chronologique:', error);
        alert('Erreur lors de la génération de la vue chronologique. Consultez la console F12.');
    }
},

        exportHTML() {
            try {
                const source = document.getElementById('ltoa-report-modal');
                if (!source) {
                    alert('Le rapport doit être ouvert avant de pouvoir être exporté.');
                    return;
                }

                // Le fichier téléchargé est le livrable final du rapport.
                // Il embarque donc la vue principale + Vue par client + Chronologie,
                // ainsi que les interactions utiles, sans dépendre de ModulR.
                const mainClone = source.cloneNode(true);

                // Générer les deux vues secondaires avec la même donnée déjà collectée,
                // puis les cloner dans l'export autonome.
                this.showByClientView();
                const liveClientView = document.getElementById('ltoa-client-view-modal');
                const clientClone = liveClientView ? liveClientView.cloneNode(true) : null;
                liveClientView?.remove();

                this.showChronoView();
                const liveChronoView = document.getElementById('ltoa-chrono-modal');
                const chronoClone = liveChronoView ? liveChronoView.cloneNode(true) : null;
                liveChronoView?.remove();

                // Le fichier final n'a plus besoin de se fermer ni de se réexporter.
                mainClone.querySelector('#ltoa-export-html')?.remove();
                mainClone.querySelector('#ltoa-close-report')?.remove();

                // Toutes les grandes catégories démarrent repliées, mais restent
                // ouvrables grâce au comportement natif details/summary.
                mainClone.querySelectorAll('.ltoa-section').forEach(details => {
                    details.removeAttribute('open');
                });

                // Les vues secondaires deviennent des panneaux de la page exportée.
                if (clientClone) {
                    clientClone.querySelector('#ltoa-close-client-view')?.setAttribute('data-export-nav', 'main');
                    const back = clientClone.querySelector('#ltoa-close-client-view');
                    if (back) back.textContent = 'Retour au rapport';
                }
                if (chronoClone) {
                    chronoClone.querySelector('#ltoa-close-chrono')?.setAttribute('data-export-nav', 'main');
                    const back = chronoClone.querySelector('#ltoa-close-chrono');
                    if (back) back.textContent = 'Retour au rapport';
                }

                mainClone.querySelector('#ltoa-view-by-client')?.setAttribute('data-export-nav', 'client');
                mainClone.querySelector('#ltoa-view-chrono')?.setAttribute('data-export-nav', 'chrono');

                const exportOverrides = `
                    html,body{margin:0;padding:0;background:#f5f7fb!important}
                    body{min-height:100vh}
                    .ltoa-export-view{display:none}
                    .ltoa-export-view.is-active{display:block}
                    #ltoa-report-modal,
                    #ltoa-client-view-modal,
                    #ltoa-chrono-modal{
                        position:static!important;
                        inset:auto!important;
                        width:100%!important;
                        min-height:100vh!important;
                        height:auto!important;
                        overflow:visible!important;
                        background:#f5f7fb!important;
                    }
                    .ltoa-topbar,.ltoa-secondary-top,.ltoa-chrono-top{position:sticky!important;top:0}
                    .ltoa-main{max-width:1500px!important}
                    @media print{
                        .ltoa-export-view{display:none!important}
                        .ltoa-export-view.is-active{display:block!important}
                        #ltoa-report-modal,#ltoa-client-view-modal,#ltoa-chrono-modal{background:#fff!important}
                        .ltoa-topbar,.ltoa-secondary-top,.ltoa-chrono-top{position:static!important}
                        .ltoa-section{break-inside:avoid}
                    }
                `;

                const mainHTML = `<div class="ltoa-export-view is-active" data-export-view="main">${mainClone.outerHTML}</div>`;
                const clientHTML = clientClone
                    ? `<div class="ltoa-export-view" data-export-view="client">${clientClone.outerHTML}</div>`
                    : '';
                const chronoHTML = chronoClone
                    ? `<div class="ltoa-export-view" data-export-view="chrono">${chronoClone.outerHTML}</div>`
                    : '';

                // JavaScript local et autonome : aucune requête vers ModulR.
                const exportScript = `
(function(){
    const root = document;

    function normalize(value){
        return String(value || '')
            .normalize('NFD').replace(/[\\u0300-\\u036f]/g,'')
            .toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
    }

    function showView(name){
        root.querySelectorAll('.ltoa-export-view').forEach(view => {
            view.classList.toggle('is-active', view.dataset.exportView === name);
        });
        window.scrollTo({top:0,behavior:'smooth'});
    }

    root.addEventListener('click', function(event){
        const nav = event.target.closest('[data-export-nav]');
        if(nav){
            event.preventDefault();
            showView(nav.dataset.exportNav || 'main');
            return;
        }

        // Filtres Tous / Créations / Modifications / Suppressions.
        const filter = event.target.closest('.ltoa-inline-filter');
        if(filter){
            event.preventDefault();
            event.stopPropagation();
            const group = filter.closest('.ltoa-inline-filters');
            const section = filter.closest('.ltoa-section');
            if(!group || !section) return;
            group.querySelectorAll('.ltoa-inline-filter').forEach(btn => btn.classList.remove('active'));
            filter.classList.add('active');

            if(filter.hasAttribute('data-audit-filter')){
                const status = filter.dataset.auditFilter || '';
                section.querySelectorAll('.ltoa-table tbody tr').forEach(row => {
                    const show = !status || (row.getAttribute('data-audit-status') || '') === status;
                    row.hidden = !show;
                    row.style.display = show ? '' : 'none';
                });
                return;
            }

            const kind = filter.dataset.filterKind || '';
            section.querySelectorAll('.ltoa-table tbody tr').forEach(row => {
                const show = !kind || (row.getAttribute('data-kind') || '') === kind;
                row.hidden = !show;
                row.style.display = show ? '' : 'none';
            });
            return;
        }

        // Volumes cliquables et détail des modifications.
        const metric = event.target.closest('.ltoa-metric-btn[data-section], .ltoa-subtype-btn[data-section]');
        if(metric){
            event.preventDefault();
            event.stopPropagation();
            const main = root.querySelector('[data-export-view="main"]');
            const section = main?.querySelector('#ltoa-section-' + metric.dataset.section);
            const backdrop = main?.querySelector('#ltoa-detail-backdrop');
            const title = main?.querySelector('#ltoa-detail-title');
            const content = main?.querySelector('#ltoa-detail-content');
            const sourceTable = section?.querySelector('.ltoa-table');
            const sourceCalls = section?.querySelector('.ltoa-call-list');
            if(!backdrop || !title || !content || (!sourceTable && !sourceCalls)) return;

            title.textContent = metric.dataset.detailTitle || 'Détail';
            content.innerHTML = '';

            const kind = metric.dataset.kind || '';
            const subtype = metric.dataset.subtype || '';

            if(sourceTable){
                const clone = sourceTable.cloneNode(true);
                clone.querySelectorAll('tbody tr').forEach(row => {
                    const matchesKind = !kind || row.dataset.kind === kind;
                    const matchesSubtype = !subtype || row.dataset.subtype === subtype;
                    if(!matchesKind || !matchesSubtype) row.remove();
                });
                const wrap = document.createElement('div');
                wrap.className = 'ltoa-table-wrap';
                wrap.appendChild(clone);
                content.appendChild(wrap);
            } else {
                const clone = sourceCalls.cloneNode(true);
                clone.querySelectorAll('.ltoa-call-card').forEach(card => {
                    if(kind && card.dataset.kind !== kind) card.remove();
                });
                content.appendChild(clone);
            }
            backdrop.classList.add('show');
            return;
        }

        const closeDetail = event.target.closest('#ltoa-detail-close');
        if(closeDetail){
            event.preventDefault();
            closeDetail.closest('.ltoa-detail-backdrop')?.classList.remove('show');
            return;
        }

        const backdrop = event.target.classList?.contains('ltoa-detail-backdrop') ? event.target : null;
        if(backdrop){
            backdrop.classList.remove('show');
            return;
        }

        // Vue par client.
        if(event.target.closest('#ltoa-client-expand')){
            root.querySelectorAll('[data-export-view="client"] .ltoa-client-card').forEach(card => card.open = true);
            return;
        }
        if(event.target.closest('#ltoa-client-collapse')){
            root.querySelectorAll('[data-export-view="client"] .ltoa-client-card').forEach(card => card.open = false);
            return;
        }

        // Filtres Chronologie.
        const chronoFilter = event.target.closest('.ltoa-chrono-filter');
        if(chronoFilter){
            const chrono = chronoFilter.closest('#ltoa-chrono-modal');
            if(!chrono) return;
            chrono.querySelectorAll('.ltoa-chrono-filter').forEach(btn => btn.classList.remove('active'));
            chronoFilter.classList.add('active');
            applyChronoFilters(chrono);
        }
    });

    function applyChronoFilters(chrono){
        if(!chrono) return;
        const active = chrono.querySelector('.ltoa-chrono-filter.active');
        const currentFilter = active?.dataset.filter || 'all';
        const query = String(chrono.querySelector('#ltoa-chrono-search')?.value || '').toLowerCase().trim();
        chrono.querySelectorAll('.ltoa-time-row').forEach(row => {
            const categoryOk = currentFilter === 'all' || row.dataset.category === currentFilter;
            const searchOk = !query || String(row.dataset.search || '').includes(query);
            row.style.display = categoryOk && searchOk ? '' : 'none';
        });
    }

    root.addEventListener('input', function(event){
        if(event.target.matches('#ltoa-client-search')){
            const query = normalize(event.target.value);
            root.querySelectorAll('[data-export-view="client"] .ltoa-client-card').forEach(card => {
                const match = !query || String(card.dataset.search || '').includes(query);
                card.style.display = match ? '' : 'none';
                if(query && match) card.open = true;
            });
        }

        if(event.target.matches('#ltoa-chrono-search')){
            applyChronoFilters(event.target.closest('#ltoa-chrono-modal'));
        }
    });

    root.addEventListener('keydown', function(event){
        if(event.key !== 'Escape') return;
        const detail = root.querySelector('[data-export-view="main"] .ltoa-detail-backdrop.show');
        if(detail){
            detail.classList.remove('show');
            return;
        }
        showView('main');
    });
})();
                `;

                const htmlContent = `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Rapport d'activité - ${Utils.escapeHtml(this.data.user || '')} - ${Utils.escapeHtml(this.data.date || '')}</title>
    <meta name="generator" content="LTOA Modulr Rapport ${(typeof GM_info !== 'undefined' && GM_info.script && GM_info.script.version) ? GM_info.script.version : 'inconnue'}">
    <style>${exportOverrides}</style>
</head>
<body>
${mainHTML}
${clientHTML}
${chronoHTML}
<script type="application/json" id="ltoa-audit-data">${JSON.stringify({
    schema: 'ltoa-journal-audit-v1',
    user: this.data.user || '',
    date: this.data.date || '',
    meta: this.data.auditMeta || {},
    crossChecks: this.data.crossChecks || {},
    journalEvents: this.data.journalEvents || [],
    customFieldDictionaryVersion: CustomFieldDictionary.version,
    customFields: CustomFieldDictionary.fields,
    logs: this.data.auditLogs || []
}).replace(/</g, '\\u003c')}<\/script>
<script>${exportScript}<\/script>
</body>
</html>`;

                const blob = new Blob([htmlContent], { type: 'text/html;charset=utf-8' });
                const url = URL.createObjectURL(blob);
                const link = document.createElement('a');
                link.href = url;
                const safeUser = String(this.data.user || 'Utilisateur').trim().replace(/\s+/g, '_');
                const safeDate = String(this.data.date || '').split('/').join('-');
                link.download = `Rapport_${safeUser}_${safeDate}.html`;
                document.body.appendChild(link);
                link.click();
                link.remove();
                URL.revokeObjectURL(url);
            } catch (error) {
                console.error('[LTOA-Report] Erreur export HTML:', error);
                alert('Erreur lors de l’export HTML. Consultez la console F12.');
            }
        },

        // Générer le HTML de la vue chronologique pour l'export
        generateChronoViewHTML() {
            const { emailsSent, emailsAffected, aircallCalls, tasksCompleted, tasksOverdue, estimates, policies, claims, logs, user, date } = this.data;

            // Fonctions utilitaires
            const parseTime = (timeStr) => {
                if (!timeStr) return null;
                const parts = timeStr.split(':');
                if (parts.length >= 2) {
                    const hours = parseInt(parts[0], 10);
                    const minutes = parseInt(parts[1], 10);
                    const seconds = parts[2] ? parseInt(parts[2], 10) : 0;
                    return hours * 3600 + minutes * 60 + seconds;
                }
                return null;
            };

            const extractTime = (dateStr) => {
                if (!dateStr) return null;
                const match = dateStr.match(/(\d{1,2}):(\d{2})/);
                if (match) {
                    return `${match[1].padStart(2, '0')}:${match[2]}`;
                }
                return null;
            };

            const formatDuration = (seconds) => {
                const h = Math.floor(seconds / 3600);
                const m = Math.floor((seconds % 3600) / 60);
                if (h > 0) return `${h}h ${m}min`;
                return `${m}min`;
            };

            // Collecter toutes les actions
            const allActions = [];

            // Emails envoyés
            emailsSent.forEach(e => {
                const time = e.time || extractTime(e.date);
                if (time) {
                    allActions.push({
                        type: 'email_sent',
                        icon: '📤',
                        color: '#1976d2',
                        label: 'Email envoyé',
                        time: time,
                        timeSeconds: parseTime(time),
                        title: e.subject || 'Sans objet',
                        detail: `À: ${e.to || e.toEmail || e.clientName || 'N/A'}`,
                        summary: e.body
                    });
                }
            });

            // Emails affectés
            emailsAffected.forEach(e => {
                const time = e.time || extractTime(e.date);
                if (time) {
                    allActions.push({
                        type: 'email_affected',
                        icon: '📥',
                        color: '#388e3c',
                        label: 'Email classé',
                        time: time,
                        timeSeconds: parseTime(time),
                        title: e.subject || 'Sans objet',
                        detail: `De: ${e.from || 'N/A'} → ${e.affectedTo || 'N/A'}`
                    });
                }
            });

            // Appels Aircall
            (aircallCalls || []).forEach(c => {
                const time = c.time;
                if (time) {
                    allActions.push({
                        type: 'call',
                        icon: c.type === 'sortant' ? '📞↗' : '📞↙',
                        color: '#ff8f00',
                        label: c.type === 'sortant' ? 'Appel sortant' : 'Appel entrant',
                        time: time,
                        timeSeconds: parseTime(time),
                        title: c.contact || 'Inconnu',
                        detail: `Durée: ${c.duration || '0s'}${c.mood ? ' | ' + c.mood : ''}`,
                        summary: c.summary
                    });
                }
            });

            // Tâches terminées
            tasksCompleted.forEach(t => {
                const time = t.closedTime || extractTime(t.completedDate);
                if (time) {
                    allActions.push({
                        type: 'task',
                        icon: '✅',
                        color: '#f57c00',
                        label: 'Tâche terminée',
                        time: time,
                        timeSeconds: parseTime(time),
                        title: t.title || 'Sans titre',
                        detail: `Client: ${t.client || 'N/A'}`,
                        summary: t.content
                    });
                }
            });

            // Trier par heure
            allActions.sort((a, b) => {
                if (a.timeSeconds === null) return 1;
                if (b.timeSeconds === null) return -1;
                return a.timeSeconds - b.timeSeconds;
            });

            if (allActions.length === 0) {
                return '<p style="text-align: center; color: #999; padding: 40px;">Aucune activité avec heure à afficher</p>';
            }

            // Générer le bandeau temps de travail
            let totalWorkTimeHTML = '';
            if (allActions.length >= 2) {
                const first = allActions[0];
                const last = allActions[allActions.length - 1];
                if (first.timeSeconds !== null && last.timeSeconds !== null) {
                    const total = last.timeSeconds - first.timeSeconds;
                    totalWorkTimeHTML = `
                    <div style="
                        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                        color: white;
                        padding: 15px 20px;
                        border-radius: 10px;
                        margin-bottom: 20px;
                        display: flex;
                        justify-content: space-between;
                        align-items: center;
                    ">
                        <div>
                            <div style="font-size: 12px; opacity: 0.9;">Plage horaire de travail</div>
                            <div style="font-size: 18px; font-weight: bold;">${first.time} → ${last.time}</div>
                        </div>
                        <div style="text-align: right;">
                            <div style="font-size: 12px; opacity: 0.9;">Durée totale</div>
                            <div style="font-size: 18px; font-weight: bold;">${formatDuration(total)}</div>
                        </div>
                    </div>`;
                }
            }

            // Générer la timeline
            let timelineHTML = totalWorkTimeHTML;
            let prevAction = null;

            for (const action of allActions) {
                // Calculer temps écoulé depuis l'action précédente
                let elapsedHTML = '';
                if (prevAction && prevAction.timeSeconds !== null && action.timeSeconds !== null) {
                    const elapsed = action.timeSeconds - prevAction.timeSeconds;
                    if (elapsed > 60) {
                        elapsedHTML = `
                            <div style="text-align: center; padding: 8px 0; color: #999; font-size: 11px;">
                                ⏱️ +${formatDuration(elapsed)}
                            </div>`;
                    }
                }
                prevAction = action;

                timelineHTML += `
                    ${elapsedHTML}
                    <div style="display: flex; align-items: flex-start; padding: 10px 0;">
                        <div style="
                            width: 38px;
                            height: 38px;
                            border-radius: 50%;
                            background: ${action.color};
                            display: flex;
                            align-items: center;
                            justify-content: center;
                            font-size: 16px;
                            flex-shrink: 0;
                            box-shadow: 0 2px 8px ${action.color}40;
                        ">${action.icon}</div>
                        <div style="
                            flex: 1;
                            margin-left: 15px;
                            background: white;
                            border: 1px solid #e0e0e0;
                            border-radius: 8px;
                            padding: 12px 15px;
                            box-shadow: 0 1px 3px rgba(0,0,0,0.05);
                        ">
                            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 5px;">
                                <span style="
                                    background: ${action.color}20;
                                    color: ${action.color};
                                    padding: 2px 8px;
                                    border-radius: 4px;
                                    font-size: 11px;
                                    font-weight: bold;
                                ">${action.label}</span>
                                <span style="font-size: 13px; color: #333; font-weight: bold;">🕐 ${action.time}</span>
                            </div>
                            <div style="font-size: 14px; font-weight: 600; color: #333; margin-bottom: 3px;">
                                ${Utils.escapeHtml(action.title)}
                            </div>
                            <div style="font-size: 12px; color: #666;">
                                ${Utils.escapeHtml(action.detail)}
                            </div>
                            ${action.summary ? `
                                <div style="
                                    margin-top: 8px;
                                    padding: 8px;
                                    background: #f9f9f9;
                                    border-radius: 4px;
                                    font-size: 11px;
                                    color: #555;
                                    border-left: 3px solid ${action.color};
                                ">
                                    ✨ ${Utils.escapeHtml(Utils.truncate(action.summary, 200))}
                                </div>
                            ` : ''}
                        </div>
                    </div>`;
            }

            return `<div style="background: #fafafa; padding: 15px; border-radius: 10px;">${timelineHTML}</div>`;
        },

        // Générer le HTML de la vue par client pour l'export
        generateClientViewHTML() {
            const { emailsSent, emailsAffected, aircallCalls, tasksCompleted, tasksOverdue, estimates, policies, claims, logs, clientIndex } = this.data;

            // Grouper par client (même logique que la modale)
            const clientsMap = new Map();

            const addToClient = (clientKey, clientName, clientId, clientEmail, category, item) => {
                if (!clientKey || clientKey === 'unknown' || clientKey === 'non_associé') {
                    clientKey = 'non_associé';
                    clientName = 'Non associé / Non résolu';
                }

                if (!clientsMap.has(clientKey)) {
                    clientsMap.set(clientKey, {
                        name: clientName || clientKey,
                        id: clientId || null,
                        email: clientEmail || null,
                        emailsSent: [],
                        emailsAffected: [],
                        aircallCalls: [],
                        tasksCompleted: [],
                        tasksOverdue: [],
                        estimates: [],
                        policies: [],
                        claims: [],
                        logs: []
                    });
                }

                const client = clientsMap.get(clientKey);
                if (clientName && clientName !== client.name) client.name = clientName;
                if (clientId && !client.id) client.id = clientId;
                if (clientEmail && !client.email) client.email = clientEmail;

                if (client[category]) {
                    client[category].push(item);
                }
            };

            // Grouper les données
            emailsSent.forEach(e => {
                const key = e.clientId || e.toEmail?.toLowerCase() || 'unknown';
                addToClient(key, e.clientName, e.clientId, e.toEmail, 'emailsSent', e);
            });

            emailsAffected.forEach(e => {
                const key = e.clientId || e.affectedTo?.toLowerCase() || 'unknown';
                addToClient(key, e.clientName || e.affectedTo, e.clientId, e.clientEmail, 'emailsAffected', e);
            });

            (aircallCalls || []).forEach(c => {
                const key = c.clientId || c.contact?.toLowerCase() || 'unknown';
                addToClient(key, c.contact, c.clientId, null, 'aircallCalls', c);
            });

            tasksCompleted.forEach(t => {
                const key = t.clientId || t.client?.toLowerCase() || 'unknown';
                addToClient(key, t.clientName || t.client, t.clientId, t.clientEmail, 'tasksCompleted', t);
            });

            tasksOverdue.forEach(t => {
                const key = t.clientId || t.client?.toLowerCase() || 'unknown';
                addToClient(key, t.clientName || t.client, t.clientId, t.clientEmail, 'tasksOverdue', t);
            });

            estimates.forEach(e => {
                const key = e.clientId || 'unknown';
                addToClient(key, e.clientName, e.clientId, e.clientEmail, 'estimates', e);
            });

            policies.forEach(p => {
                const key = p.clientId || 'unknown';
                addToClient(key, p.clientName, p.clientId, p.clientEmail, 'policies', p);
            });

            claims.forEach(c => {
                const key = c.clientId || 'unknown';
                addToClient(key, c.clientName, c.clientId, c.clientEmail, 'claims', c);
            });

            // Trier
            const sortedClients = Array.from(clientsMap.values()).sort((a, b) => {
                if (a.name === 'Non associé / Non résolu') return 1;
                if (b.name === 'Non associé / Non résolu') return -1;
                if (a.id && !b.id) return -1;
                if (!a.id && b.id) return 1;
                return (a.name || '').localeCompare(b.name || '');
            }).filter(c =>
                c.emailsSent.length + c.emailsAffected.length + c.aircallCalls.length +
                c.tasksCompleted.length + c.tasksOverdue.length + c.estimates.length +
                c.policies.length + c.claims.length > 0
            );

            if (sortedClients.length === 0) {
                return '<p style="text-align: center; color: #999; padding: 40px;">Aucun client trouvé</p>';
            }

            // Générer le HTML identique à la modale
            let html = '<div style="background: #f5f5f5; padding: 15px; border-radius: 10px;">';

            sortedClients.forEach((client, clientIdx) => {
                const clientLink = client.id ?
                    `https://courtage.modulr.fr/fr/scripts/clients/clients_card.php?id=${client.id}` : '#';
                const cuid = 'exp_' + clientIdx;

                html += `
                <div style="background: white; border-radius: 12px; margin-bottom: 20px; overflow: hidden; box-shadow: 0 2px 10px rgba(0,0,0,0.08);">
                    <!-- En-tête client avec gradient -->
                    <div style="background: linear-gradient(135deg, #1565c0 0%, #0d47a1 100%); color: white; padding: 18px 22px;">
                        <div style="display: flex; justify-content: space-between; align-items: flex-start;">
                            <div>
                                <a href="${clientLink}" target="_blank" style="color: white; text-decoration: none; font-size: 18px; font-weight: 600;">
                                    👤 ${Utils.escapeHtml(client.name)}
                                </a>
                                ${client.id ? `<span style="background: rgba(255,255,255,0.2); padding: 3px 10px; border-radius: 12px; font-size: 11px; margin-left: 10px;">N° ${client.id}</span>` : ''}
                                ${client.email ? `<div style="opacity: 0.8; font-size: 12px; margin-top: 5px;">📧 ${Utils.escapeHtml(client.email)}</div>` : ''}
                            </div>
                            <div style="display: flex; gap: 6px; flex-wrap: wrap;">
                                ${client.emailsSent.length > 0 ? `<span style="background: #2196f3; padding: 4px 12px; border-radius: 15px; font-size: 11px; font-weight: 500;">📤 ${client.emailsSent.length}</span>` : ''}
                                ${client.emailsAffected.length > 0 ? `<span style="background: #4caf50; padding: 4px 12px; border-radius: 15px; font-size: 11px; font-weight: 500;">📥 ${client.emailsAffected.length}</span>` : ''}
                                ${client.aircallCalls.length > 0 ? `<span style="background: #ff9800; padding: 4px 12px; border-radius: 15px; font-size: 11px; font-weight: 500;">📞 ${client.aircallCalls.length}</span>` : ''}
                                ${client.tasksCompleted.length > 0 ? `<span style="background: #ff5722; padding: 4px 12px; border-radius: 15px; font-size: 11px; font-weight: 500;">✅ ${client.tasksCompleted.length}</span>` : ''}
                            </div>
                        </div>
                    </div>

                    <!-- Contenu avec cartes colorées -->
                    <div style="padding: 18px; display: grid; gap: 12px;">

                        ${client.emailsSent.length > 0 ? `
                        <div style="background: linear-gradient(135deg, #e3f2fd 0%, #bbdefb 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #1976d2;">
                            <div style="font-weight: 600; color: #1565c0; margin-bottom: 10px; font-size: 14px;">📤 Emails envoyés (${client.emailsSent.length})</div>
                            ${client.emailsSent.map((e, eIdx) => `
                                <div style="background: white; border-radius: 6px; padding: 10px; margin-bottom: 6px;">
                                    <div style="display: flex; justify-content: space-between;">
                                        <strong style="color: #333; font-size: 13px;">${Utils.escapeHtml(e.subject || 'Sans objet')}</strong>
                                        <span style="color: #1976d2; font-size: 11px; font-weight: 500;">${e.time || ''}</span>
                                    </div>
                                    ${e.body ? `
                                        <div id="email_short_${cuid}_${eIdx}" style="color: #666; font-size: 12px; margin-top: 6px; line-height: 1.4;">${Utils.escapeHtml(Utils.truncate(e.body, 150))}</div>
                                        ${e.body.length > 150 ? `
                                            <div id="email_full_${cuid}_${eIdx}" style="display: none; color: #666; font-size: 12px; margin-top: 6px; line-height: 1.4; white-space: pre-wrap;">${Utils.escapeHtml(e.body)}</div>
                                            <button onclick="var s=document.getElementById('email_short_${cuid}_${eIdx}');var f=document.getElementById('email_full_${cuid}_${eIdx}');if(f.style.display==='none'){f.style.display='block';s.style.display='none';this.textContent='▲ Réduire';}else{f.style.display='none';s.style.display='block';this.textContent='▼ Voir plus';}" style="background: #1976d2; color: white; border: none; padding: 4px 10px; border-radius: 4px; font-size: 11px; cursor: pointer; margin-top: 6px;">▼ Voir plus</button>
                                        ` : ''}
                                    ` : ''}
                                </div>
                            `).join('')}
                        </div>
                        ` : ''}

                        ${client.emailsAffected.length > 0 ? `
                        <div style="background: linear-gradient(135deg, #e8f5e9 0%, #c8e6c9 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #388e3c;">
                            <div style="font-weight: 600; color: #2e7d32; margin-bottom: 10px; font-size: 14px;">📥 Emails reçus/affectés (${client.emailsAffected.length})</div>
                            ${client.emailsAffected.map(e => `
                                <div style="background: white; border-radius: 6px; padding: 10px; margin-bottom: 6px;">
                                    <strong style="color: #333; font-size: 13px;">${Utils.escapeHtml(e.subject || 'Sans objet')}</strong>
                                    <div style="color: #666; font-size: 11px; margin-top: 4px;">De: ${Utils.escapeHtml(e.from || '')} → ${Utils.escapeHtml(e.affectedTo || '')}</div>
                                </div>
                            `).join('')}
                        </div>
                        ` : ''}

                        ${client.aircallCalls.length > 0 ? `
                        <div style="background: linear-gradient(135deg, #fff3e0 0%, #ffe0b2 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #f57c00;">
                            <div style="font-weight: 600; color: #e65100; margin-bottom: 10px; font-size: 14px;">📞 Appels téléphoniques (${client.aircallCalls.length})</div>
                            ${client.aircallCalls.map(call => {
                                const bgColor = call.type === 'sortant' ? '#fff8e1' : '#e8f5e9';
                                const borderColor = call.type === 'sortant' ? '#ffb300' : '#66bb6a';
                                const moodIcon = call.mood === 'Positif' ? '😊' : (call.mood === 'Négatif' ? '😟' : (call.mood === 'Neutre' ? '😐' : ''));
                                return `
                                <div style="background: ${bgColor}; border-radius: 8px; padding: 12px; margin-bottom: 8px; border-left: 3px solid ${borderColor};">
                                    <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px;">
                                        <span style="font-weight: 600; color: #333;">
                                            ${call.type === 'sortant' ? '📤 Sortant' : '📥 Entrant'}
                                            <span style="font-weight: normal; color: #666;">• ${call.duration || ''}</span>
                                            ${moodIcon ? `<span style="margin-left: 8px;">${moodIcon}</span>` : ''}
                                        </span>
                                        <span style="color: #888; font-size: 11px;">${call.time || ''}</span>
                                    </div>
                                    ${call.summary ? `
                                    <div style="background: white; border-radius: 6px; padding: 10px; font-size: 12px; color: #555; line-height: 1.5;">
                                        <div style="color: #ff8f00; font-size: 10px; font-weight: 600; margin-bottom: 4px;">💬 RÉSUMÉ IA</div>
                                        ${Utils.escapeHtml(call.summary)}
                                    </div>
                                    ` : ''}
                                </div>
                                `;
                            }).join('')}
                        </div>
                        ` : ''}

                        ${client.tasksCompleted.length > 0 ? `
                        <div style="background: linear-gradient(135deg, #fff8e1 0%, #ffecb3 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #ff8f00;">
                            <div style="font-weight: 600; color: #e65100; margin-bottom: 10px; font-size: 14px;">✅ Tâches terminées (${client.tasksCompleted.length})</div>
                            ${client.tasksCompleted.map((t, tIdx) => `
                                <div style="background: white; border-radius: 6px; padding: 10px; margin-bottom: 6px;">
                                    <div style="display: flex; justify-content: space-between; align-items: flex-start;">
                                        <strong style="color: #333; font-size: 13px;">${Utils.escapeHtml(t.title)}</strong>
                                        ${t.closedTime ? `<span style="background: #ff8f00; color: white; padding: 2px 8px; border-radius: 10px; font-size: 10px;">⏰ ${t.closedTime}</span>` : ''}
                                    </div>
                                    ${t.content ? `
                                        <div id="task_short_${cuid}_${tIdx}" style="color: #666; font-size: 12px; margin-top: 6px; line-height: 1.4;">${Utils.escapeHtml(Utils.truncate(t.content, 120))}</div>
                                        ${t.content.length > 120 ? `
                                            <div id="task_full_${cuid}_${tIdx}" style="display: none; color: #666; font-size: 12px; margin-top: 6px; line-height: 1.4; white-space: pre-wrap;">${Utils.escapeHtml(t.content)}</div>
                                            <button onclick="var s=document.getElementById('task_short_${cuid}_${tIdx}');var f=document.getElementById('task_full_${cuid}_${tIdx}');if(f.style.display==='none'){f.style.display='block';s.style.display='none';this.textContent='▲ Réduire';}else{f.style.display='none';s.style.display='block';this.textContent='▼ Voir plus';}" style="background: #ff8f00; color: white; border: none; padding: 4px 10px; border-radius: 4px; font-size: 11px; cursor: pointer; margin-top: 6px;">▼ Voir plus</button>
                                        ` : ''}
                                    ` : ''}
                                </div>
                            `).join('')}
                        </div>
                        ` : ''}

                        ${client.tasksOverdue.length > 0 ? `
                        <div style="background: linear-gradient(135deg, #ffebee 0%, #ffcdd2 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #d32f2f;">
                            <div style="font-weight: 600; color: #c62828; margin-bottom: 10px; font-size: 14px;">⚠️ Tâches en retard (${client.tasksOverdue.length})</div>
                            ${client.tasksOverdue.map(t => `
                                <div style="background: white; border-radius: 6px; padding: 10px; margin-bottom: 6px;">
                                    <strong style="color: #333; font-size: 13px;">${Utils.escapeHtml(t.title)}</strong>
                                    <div style="color: #d32f2f; font-size: 11px; margin-top: 4px;">${t.daysOverdue}j de retard • → ${Utils.escapeHtml(t.assignedTo || 'N/A')}</div>
                                </div>
                            `).join('')}
                        </div>
                        ` : ''}

                        ${(client.estimates.length > 0 || client.policies.length > 0 || client.claims.length > 0) ? `
                        <div style="background: linear-gradient(135deg, #f3e5f5 0%, #e1bee7 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #7b1fa2;">
                            <div style="font-weight: 600; color: #6a1b9a; margin-bottom: 10px; font-size: 14px;">📄 Documents (${client.estimates.length + client.policies.length + client.claims.length})</div>
                            <div style="display: flex; flex-wrap: wrap; gap: 8px;">
                                ${client.estimates.map(e => `<span style="background: white; color: #7b1fa2; padding: 6px 12px; border-radius: 6px; font-size: 12px;">📋 Devis ${e.entityId || ''}</span>`).join('')}
                                ${client.policies.map(p => `<span style="background: white; color: #00796b; padding: 6px 12px; border-radius: 6px; font-size: 12px;">📄 Contrat ${p.entityId || ''}</span>`).join('')}
                                ${client.claims.map(c => `<span style="background: white; color: #c62828; padding: 6px 12px; border-radius: 6px; font-size: 12px;">🚨 Sinistre ${c.entityId || ''}</span>`).join('')}
                            </div>
                        </div>
                        ` : ''}
                    </div>
                </div>
                `;
            });

            html += '</div>';
            return html;
        },

        // Générer les détails d'un client pour l'export HTML
        generateClientDetailsHTML(client, clientIdx) {
            let html = '<div style="display: grid; gap: 12px;">';
            const cuid = 'exp_' + clientIdx;

            if (client.emailsSent.length > 0) {
                html += `<div style="background: linear-gradient(135deg, #e3f2fd 0%, #bbdefb 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #1976d2;">
                    <div style="font-weight: 600; color: #1565c0; margin-bottom: 10px; font-size: 14px;">📤 Emails envoyés (${client.emailsSent.length})</div>
                    ${client.emailsSent.map((e, eIdx) => `
                        <div style="background: white; border-radius: 6px; padding: 10px; margin-bottom: 6px;">
                            <div style="display: flex; justify-content: space-between;">
                                <strong style="color: #333; font-size: 13px;">${Utils.escapeHtml(e.subject || 'Sans objet')}</strong>
                                <span style="color: #1976d2; font-size: 11px; font-weight: 500;">${e.time || ''}</span>
                            </div>
                            ${e.body ? `
                                <div id="email_short_${cuid}_${eIdx}" style="color: #666; font-size: 12px; margin-top: 6px; line-height: 1.4;">${Utils.escapeHtml(Utils.truncate(e.body, 150))}</div>
                                ${e.body.length > 150 ? `
                                    <div id="email_full_${cuid}_${eIdx}" style="display: none; color: #666; font-size: 12px; margin-top: 6px; line-height: 1.4; white-space: pre-wrap;">${Utils.escapeHtml(e.body)}</div>
                                    <button onclick="var s=document.getElementById('email_short_${cuid}_${eIdx}');var f=document.getElementById('email_full_${cuid}_${eIdx}');if(f.style.display==='none'){f.style.display='block';s.style.display='none';this.textContent='▲ Réduire';}else{f.style.display='none';s.style.display='block';this.textContent='▼ Voir plus';}" style="background: #1976d2; color: white; border: none; padding: 4px 10px; border-radius: 4px; font-size: 11px; cursor: pointer; margin-top: 6px;">▼ Voir plus</button>
                                ` : ''}
                            ` : ''}
                        </div>
                    `).join('')}
                </div>`;
            }

            if (client.emailsAffected.length > 0) {
                html += `<div style="background: linear-gradient(135deg, #e8f5e9 0%, #c8e6c9 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #388e3c;">
                    <div style="font-weight: 600; color: #2e7d32; margin-bottom: 10px; font-size: 14px;">📥 Emails reçus/affectés (${client.emailsAffected.length})</div>
                    ${client.emailsAffected.map(e => `
                        <div style="background: white; border-radius: 6px; padding: 10px; margin-bottom: 6px;">
                            <strong style="color: #333; font-size: 13px;">${Utils.escapeHtml(e.subject || 'Sans objet')}</strong>
                            <div style="color: #666; font-size: 11px; margin-top: 4px;">De: ${Utils.escapeHtml(e.from || '')} → ${Utils.escapeHtml(e.affectedTo || '')}</div>
                        </div>
                    `).join('')}
                </div>`;
            }

            if (client.aircallCalls && client.aircallCalls.length > 0) {
                html += `<div style="background: linear-gradient(135deg, #fff3e0 0%, #ffe0b2 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #f57c00;">
                    <div style="font-weight: 600; color: #e65100; margin-bottom: 10px; font-size: 14px;">📞 Appels téléphoniques (${client.aircallCalls.length})</div>
                    ${client.aircallCalls.map(call => {
                        const bgColor = call.type === 'sortant' ? '#fff8e1' : '#e8f5e9';
                        const borderColor = call.type === 'sortant' ? '#ffb300' : '#66bb6a';
                        const moodIcon = call.mood === 'Positif' ? '😊' : (call.mood === 'Négatif' ? '😟' : (call.mood === 'Neutre' ? '😐' : ''));
                        return `
                        <div style="background: ${bgColor}; border-radius: 8px; padding: 12px; margin-bottom: 8px; border-left: 3px solid ${borderColor};">
                            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px;">
                                <span style="font-weight: 600; color: #333;">
                                    ${call.type === 'sortant' ? '📤 Sortant' : '📥 Entrant'}
                                    <span style="font-weight: normal; color: #666;">• ${call.duration || ''}</span>
                                    ${moodIcon ? `<span style="margin-left: 8px;">${moodIcon}</span>` : ''}
                                </span>
                                <span style="color: #888; font-size: 11px;">${call.time || ''}</span>
                            </div>
                            ${call.summary ? `
                            <div style="background: white; border-radius: 6px; padding: 10px; font-size: 12px; color: #555; line-height: 1.5;">
                                <div style="color: #ff8f00; font-size: 10px; font-weight: 600; margin-bottom: 4px;">💬 RÉSUMÉ IA</div>
                                ${Utils.escapeHtml(call.summary)}
                            </div>
                            ` : ''}
                        </div>
                        `;
                    }).join('')}
                </div>`;
            }

            if (client.tasksCompleted.length > 0) {
                html += `<div style="background: linear-gradient(135deg, #fff8e1 0%, #ffecb3 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #ff8f00;">
                    <div style="font-weight: 600; color: #e65100; margin-bottom: 10px; font-size: 14px;">✅ Tâches terminées (${client.tasksCompleted.length})</div>
                    ${client.tasksCompleted.map((t, tIdx) => `
                        <div style="background: white; border-radius: 6px; padding: 10px; margin-bottom: 6px;">
                            <div style="display: flex; justify-content: space-between; align-items: flex-start;">
                                <strong style="color: #333; font-size: 13px;">${Utils.escapeHtml(t.title)}</strong>
                                ${t.closedTime ? `<span style="background: #ff8f00; color: white; padding: 2px 8px; border-radius: 10px; font-size: 10px;">⏰ ${t.closedTime}</span>` : ''}
                            </div>
                            ${t.content ? `
                                <div id="task_short_${cuid}_${tIdx}" style="color: #666; font-size: 12px; margin-top: 6px; line-height: 1.4;">${Utils.escapeHtml(Utils.truncate(t.content, 120))}</div>
                                ${t.content.length > 120 ? `
                                    <div id="task_full_${cuid}_${tIdx}" style="display: none; color: #666; font-size: 12px; margin-top: 6px; line-height: 1.4; white-space: pre-wrap;">${Utils.escapeHtml(t.content)}</div>
                                    <button onclick="var s=document.getElementById('task_short_${cuid}_${tIdx}');var f=document.getElementById('task_full_${cuid}_${tIdx}');if(f.style.display==='none'){f.style.display='block';s.style.display='none';this.textContent='▲ Réduire';}else{f.style.display='none';s.style.display='block';this.textContent='▼ Voir plus';}" style="background: #ff8f00; color: white; border: none; padding: 4px 10px; border-radius: 4px; font-size: 11px; cursor: pointer; margin-top: 6px;">▼ Voir plus</button>
                                ` : ''}
                            ` : ''}
                        </div>
                    `).join('')}
                </div>`;
            }

            if (client.tasksOverdue.length > 0) {
                html += `<div style="background: linear-gradient(135deg, #ffebee 0%, #ffcdd2 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #d32f2f;">
                    <div style="font-weight: 600; color: #c62828; margin-bottom: 10px; font-size: 14px;">⚠️ Tâches en retard (${client.tasksOverdue.length})</div>
                    ${client.tasksOverdue.map(t => `
                        <div style="background: white; border-radius: 6px; padding: 10px; margin-bottom: 6px;">
                            <strong style="color: #333; font-size: 13px;">${Utils.escapeHtml(t.title)}</strong>
                            <div style="color: #d32f2f; font-size: 11px; margin-top: 4px;">${t.daysOverdue}j de retard • → ${Utils.escapeHtml(t.assignedTo || 'N/A')}</div>
                        </div>
                    `).join('')}
                </div>`;
            }

            if (client.estimates.length > 0 || client.policies.length > 0 || client.claims.length > 0) {
                html += `<div style="background: linear-gradient(135deg, #f3e5f5 0%, #e1bee7 100%); border-radius: 10px; padding: 15px; border-left: 4px solid #7b1fa2;">
                    <div style="font-weight: 600; color: #6a1b9a; margin-bottom: 10px; font-size: 14px;">📄 Documents (${client.estimates.length + client.policies.length + client.claims.length})</div>
                    <div style="display: flex; flex-wrap: wrap; gap: 8px;">
                        ${client.estimates.map(e => `<span style="background: white; color: #7b1fa2; padding: 6px 12px; border-radius: 6px; font-size: 12px;">📋 Devis ${e.entityId || ''}</span>`).join('')}
                        ${client.policies.map(p => `<span style="background: white; color: #00796b; padding: 6px 12px; border-radius: 6px; font-size: 12px;">📄 Contrat ${p.entityId || ''}</span>`).join('')}
                        ${client.claims.map(c => `<span style="background: white; color: #c62828; padding: 6px 12px; border-radius: 6px; font-size: 12px;">🚨 Sinistre ${c.entityId || ''}</span>`).join('')}
                    </div>
                </div>`;
            }

            html += '</div>';
            return html || '<p style="color: #999;">Aucune action</p>';
        }
    };

    // ============================================
    // LOADER UI
    // ============================================
    function showLoader() {
        const loader=document.createElement('div');
        loader.id='ltoa-loader';loader.setAttribute('role','dialog');loader.setAttribute('aria-modal','true');
        loader.setAttribute('aria-label','Préparation du rapport');
        loader.style.cssText='position:fixed;inset:0;display:grid;place-items:center;z-index:999999;background:rgba(16,35,53,.42);backdrop-filter:blur(2px);padding:16px';
        loader.innerHTML=`<section style="font:inherit;color:#1b2b3a;background:white;box-shadow:0 12px 44px #122b4330;border:1px solid #dfe7ed;border-radius:16px;padding:24px;width:min(410px,92vw);box-sizing:border-box">
            <div style="font-size:12px;font-weight:600;letter-spacing:.03em;color:#527085">RAPPORT D’ACTIVITÉ · ${Utils.escapeHtml(Utils.getTodayDate())}</div>
            <h2 style="margin:9px 0 15px;font-size:20px;line-height:1.35;color:#142e40">Préparation du rapport</h2>
            <div style="height:6px;border-radius:6px;overflow:hidden;background:#e6edf2"><div class="ltoa-bar" style="height:100%;width:0;background:#246283;transition:width .25s ease"></div></div>
            <div style="display:flex;justify-content:space-between;font-size:13px;margin-top:12px;color:#42596b;gap:12px"><span role="status"></span><strong class="ltoa-step"></strong></div>
            <p style="font-size:12px;color:#607488;margin:16px 0 0">Laisse cet onglet ouvert. Tu peux continuer à travailler dans un autre onglet.</p></section>`;
        document.body.appendChild(loader);
        const status=loader.querySelector('[role=status]'),step=loader.querySelector('.ltoa-step'),bar=loader.querySelector('.ltoa-bar');
        return {
            update:(n,p,s)=>{step.textContent=n+'/9';status.textContent=s;bar.style.width=p+'%';},
            updateStatus:s=>{status.textContent=s;},
            complete:()=>{bar.style.width='100%';step.textContent='9/9';status.textContent=gaps.size?'Vérifications à consulter':'Rapport prêt';},
            remove:()=>loader.remove()
        };
    }

    let reportBusy = false;
    const gaps=new Set();
    function warnReport(key) { gaps.add(key); }
    async function generateReport() {
        if(reportBusy)return;
        reportBusy=true;
        gaps.clear();
        const trigger=document.getElementById('ltoa-daily-report-v4-btn');
        trigger?.setAttribute('aria-busy','true');
        const loader = showLoader();

        try {
            // Un nouveau collaborateur doit correspondre à un unique nom complet de la liste de tâches.
            const active=document.querySelector('.connectedUser .app_header_user_name')?.textContent?.trim();
            if(active && !Utils.resolveUserKey(active)){
                const key=v=>Utils.normalizeUserName(v).split(' ').filter(Boolean).sort().join(' ');
                if(!key(active).includes(' ')) throw new Error('Nom complet du compte non reconnu');
                const form=Utils.parseHTML(await Utils.fetchPage(TaskListUtils.baseUrl));
                const options=[...form.querySelectorAll('select[name="tasks_filters[task_recipient]"] option')];
                const matches=options.filter(o=>/^user_id:[1-9]\d*$/.test(o.value)&&key(o.textContent)===key(active));
                if(matches.length!==1)throw new Error('Compte introuvable ou homonyme dans les tâches');
                const logValue=matches[0].value.split(':')[1];
                if(Object.values(USER_MAP).some(u=>u.logValue===logValue))throw new Error('Identifiant déjà attribué à un autre compte');
                USER_MAP[active]={taskValue:matches[0].value,logValue,emailFilter:active};
            }
            const connectedUser = Utils.getConnectedUser();
            const userId = Utils.getUserData(connectedUser);
            Utils.log('Utilisateur détecté:', connectedUser, userId);

            // Étape 1: Emails envoyés
            loader.update(1, 5, 'Collecte des emails envoyés...');
            const emailsSent = await EmailsSentCollector.collect(connectedUser, loader.updateStatus);
            await Utils.delay(CONFIG.DELAY_BETWEEN_REQUESTS);

            loader.update(2, 18, 'Lecture du journal personnel…');
            const journalUrl='https://courtage.modulr.fr/fr/scripts/UsersLogs/UsersLogsList.php';
            let previousJournal;
            try{previousJournal=await Utils.rememberFilter(journalUrl,'select[name="filters[user_id]"]',/^filters\[/);}
            catch{warnReport('Filtre initial du journal non identifié');}
            const auditLogs=await LogsCollector.collect(userId,connectedUser,loader.updateStatus);
            if(previousJournal)try{await Utils.fetchPagePost(journalUrl,previousJournal.toString());}
            catch{warnReport('Vérifier le filtre du journal');}
            const auditMeta={...LogsCollector.lastAuditMeta};
            if(!auditMeta.paginationComplete) warnReport('Journal incomplet · '+(auditMeta.paginationDiagnostic||'pagination à contrôler'));
            // Étape 2b: Emails classés/rattachés à une fiche aujourd'hui.
            loader.update(3, 32, 'Recherche des classements…');
            const classifiedIds=auditMeta.paginationComplete ? new Set(auditLogs.filter(log=>log.entityId&&JournalEventDictionary.classify(log).subtype==='email_classified').map(log=>String(log.entityId))) : null;
            const emailsAffected = await EmailsAffectedCollector.collect(connectedUser, loader.updateStatus, classifiedIds);
            for(const mail of emailsAffected){
                const matches=auditLogs.filter(log=>String(log.entityId)===String(mail.id)&&JournalEventDictionary.classify(log).subtype==='email_classified');
                const ids=new Set(matches.map(log=>JournalIntelligence.clientId(log)).filter(Boolean));
                if(ids.size===1)mail.clientId=[...ids][0];
                if(matches.length)mail.time=JournalIntelligence.time(matches[0])||mail.time;
            }
            await Utils.delay(CONFIG.DELAY_BETWEEN_REQUESTS);

            // Charge actuelle : toutes les tâches ouvertes affectées au collaborateur
            loader.update(4, 45, 'Lecture des tâches ouvertes…');
            let previousTasks;
            try{
                previousTasks=await Utils.rememberFilter(TaskListUtils.baseUrl,'select[name="tasks_filters[task_recipient]"]',/^tasks_filters\[/);
            }catch{warnReport('Filtre de tâches initial non identifié');}
            const pendingTasks = await PendingTasksCollector.collect(userId, connectedUser, loader.updateStatus);
            let extraTasks=null;
            try{
                const mine=await TaskListUtils.fetchAll(new URLSearchParams({'tasks_filters[task_recipient]':'mine','tasks_filters[task_status]':'not_finished'}),loader.updateStatus,'Vue Mes tâches');
                const ids=new Set(mine.flatMap(p=>p.rows.map(r=>TaskListUtils.taskId(r))));
                if(pendingTasks.every(t=>ids.has(t.id))) extraTasks=ids.size-pendingTasks.length;
            }catch{warnReport('Vue Mes tâches non rapprochée');}
            await Utils.delay(CONFIG.DELAY_BETWEEN_REQUESTS);

            loader.update(5, 58, 'Comptage des devis…');
            // Charge actuelle en devis depuis le tableau de bord
            const assignedEstimates = await EstimatesAssignmentCollector.collect(userId, loader.updateStatus);
            if(!Number.isSafeInteger(assignedEstimates.total))warnReport('Devis non vérifiés'+(assignedEstimates.reason?' · '+assignedEstimates.reason:'')+'. Sélectionnez Mes devis dans le tableau de bord.');
            await Utils.delay(CONFIG.DELAY_BETWEEN_REQUESTS);

            // Étape 3: Appels Aircall
            loader.update(6, 70, 'Collecte des appels Aircall...');
            let aircallCalls = [];
            if (CONFIG.AIRCALL_ENABLED) {
                try {
                    aircallCalls = await AircallCollector.collect(connectedUser, Utils.getTodayDate(), loader.updateStatus);
                    Utils.log(`${aircallCalls.length} appels Aircall collectés`);
                } catch (e) {
                    Utils.log('Erreur collecte Aircall (non bloquante):', e);
                }
            }
            await Utils.delay(CONFIG.DELAY_BETWEEN_REQUESTS);

            // Étape 4: Tâches terminées
            loader.update(7, 78, 'Collecte des tâches terminées...');
            const tasksCompleted = await TasksCompletedCollector.collect(userId, connectedUser, loader.updateStatus);
            if(previousTasks)try{
                previousTasks.set('action','filter');
                const prior=Utils.parseHTML(await Utils.fetchPagePost(TaskListUtils.baseUrl,previousTasks.toString()));
                for(const name of ['tasks_filters[task_recipient]','tasks_filters[task_status]']){
                    if(prior.querySelector('select[name="'+name+'"]')?.value!==previousTasks.get(name))throw new Error('Filtres différents');
                }
            }
            catch{warnReport('Vérifier les filtres de la liste de tâches');}
            await Utils.delay(CONFIG.DELAY_BETWEEN_REQUESTS);

            // Étape 5: Tâches en retard
            // On dérive ce compteur de la liste exhaustive des tâches ouvertes afin
            // d'éviter deux collectes différentes qui donnaient des totaux incohérents.
            loader.update(7, 81, 'Classement des tâches en retard...');
            const tasksOverdue = pendingTasks
                .filter(task => task.isOverdue)
                .sort((a, b) => (b.daysOverdue || 0) - (a.daysOverdue || 0));

            loader.update(7,84,'Rapprochement du journal et des dossiers…');
            const estimates=LogsCollector.category(auditLogs,'estimates','Devis');
            const policies=LogsCollector.category(auditLogs,'policies','Contrats');
            const claims=LogsCollector.category(auditLogs,'claims','Sinistres');
            const logs=LogsCollector.keepUsefulUniqueLogs(auditLogs);
            loader.update(7,86,'Devis, contrats et sinistres…');

            // Étape 10: Résolution des clients (correspondance email <-> N° client <-> nom)
            loader.update(8, 88, 'Résolution des clients...');
            ClientResolver.reset(); // Réinitialiser pour un nouveau rapport
            const resolvedData = await ClientResolver.resolve({
                emailsSent,
                emailsAffected,
                tasksCompleted,
                tasksOverdue,
                logs,
                estimates,
                policies,
                claims,
                auditLogs
            }, loader.updateStatus);

            loader.update(9, 96, 'Vérification des compteurs…');
            const pendingEmailsCount=await PendingEmailsCollector.collect(connectedUser,loader.updateStatus);
            const stockTime=new Date().toLocaleTimeString('fr-FR',{hour:'2-digit',minute:'2-digit'});
            if(!Number.isSafeInteger(pendingEmailsCount))warnReport('Compteur des mails à traiter indisponible');
            JournalIntelligence.reconcileMail(resolvedData, connectedUser, Utils.getTodayDate());
            const intelligence = JournalIntelligence.analyze({
                auditLogs: resolvedData.auditLogs || auditLogs,
                tasksCompleted: resolvedData.tasksCompleted,
                emailsSent: resolvedData.emailsSent,
                emailsAffected: resolvedData.emailsAffected,
                aircallCalls,
                auditMeta
            });

            // Finalisation
            loader.complete();
            await Utils.delay(800);

            ReportGenerator.data = {
                emailsSent: resolvedData.emailsSent,
                emailsAffected: resolvedData.emailsAffected,
                pendingEmailsCount: pendingEmailsCount,stockTime, // Nombre d'emails en attente
                assignedEstimates: assignedEstimates, // Devis actuellement assignés + répartition par état
                aircallCalls: intelligence.aircallCalls, // Appels enrichis par contrôle journalisation
                tasksCompleted: resolvedData.tasksCompleted,
                tasksOverdue: resolvedData.tasksOverdue,
                pendingTasks: pendingTasks, extraTasks,
                logs: resolvedData.logs,
                auditLogs: resolvedData.auditLogs || auditLogs,
                auditMeta: auditMeta, gaps:[...gaps],
                journalEvents: intelligence.events,
                crossChecks: intelligence.crossChecks,
                estimates: resolvedData.estimates,
                policies: resolvedData.policies,
                claims: resolvedData.claims,
                notes: REPORT_NOTES,
                aircallStatus: AircallCollector.lastStatus,
                user: connectedUser,
                date: Utils.getTodayDate(),
                clientIndex: ClientResolver.clientIndex // Garder l'index pour la vue par client
            };

            loader.remove();
            ReportGenerator.show();

        } catch (error) {
            Utils.log('Erreur génération rapport:', error);
            loader.remove();
            alert(`❌ Erreur lors de la génération:\n${error.message}\n\nVoir console pour détails.`);
        } finally {
            reportBusy=false;
            trigger?.removeAttribute('aria-busy');
        }
    }

    // ============================================
    // BOUTON PRINCIPAL
    // ============================================
    let reportGenerated = false;

    // Afficher le sélecteur de date
    function showDatePicker() {
        return new Promise((resolve) => {
            const existing = document.getElementById('ltoa-date-picker-modal');
            if (existing) existing.remove();

            const today = new Date();
            const formatDate = (d) => {
                const day = String(d.getDate()).padStart(2, '0');
                const month = String(d.getMonth() + 1).padStart(2, '0');
                const year = d.getFullYear();
                return `${day}/${month}/${year}`;
            };
            const formatDateInput = (d) => {
                const day = String(d.getDate()).padStart(2, '0');
                const month = String(d.getMonth() + 1).padStart(2, '0');
                const year = d.getFullYear();
                return `${year}-${month}-${day}`;
            };

            const yesterday = new Date(today);
            yesterday.setDate(yesterday.getDate() - 1);
            const twoDaysAgo = new Date(today);
            twoDaysAgo.setDate(twoDaysAgo.getDate() - 2);

            const modal = document.createElement('div');
            modal.id = 'ltoa-date-picker-modal';
            modal.innerHTML = `
                <style>
                    #ltoa-date-picker-modal *{box-sizing:border-box}
                    .ltoa-picker-backdrop{
                        position:fixed;inset:0;z-index:2147483646;
                        display:flex;align-items:center;justify-content:center;padding:24px;
                        background:rgba(15,23,42,.28);backdrop-filter:blur(8px);
                        font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;
                    }
                    .ltoa-picker-card{
                        width:min(620px,96vw);
                        background:linear-gradient(180deg,rgba(255,255,255,.98),rgba(250,252,255,.96));
                        border:1px solid rgba(255,255,255,.86);
                        border-radius:26px;padding:24px;
                        box-shadow:0 30px 90px rgba(15,23,42,.20);
                        color:#101828;
                    }
                    .ltoa-picker-head{display:flex;align-items:flex-start;justify-content:space-between;gap:16px;margin-bottom:22px}
                    .ltoa-picker-kicker{font-size:10px;text-transform:uppercase;letter-spacing:.09em;color:#98a2b3;margin-bottom:5px}
                    .ltoa-picker-head h3{margin:0;font-size:24px;letter-spacing:-.03em;font-weight:760}
                    .ltoa-picker-head p{margin:5px 0 0;font-size:12px;color:#748091}
                    .ltoa-picker-close{border:0;background:#f1f4f7;width:36px;height:36px;border-radius:999px;cursor:pointer;color:#667085;font-size:18px}
                    .ltoa-picker-label{display:block;font-size:11px;font-weight:700;color:#475467;margin:0 0 8px}
                    .ltoa-picker-input,.ltoa-picker-note{
                        width:100%;border:1px solid #dfe4ea;background:#fff;border-radius:14px;
                        padding:12px 13px;font:inherit;color:#101828;outline:none;
                        transition:border-color .16s,box-shadow .16s;
                    }
                    .ltoa-picker-input:focus,.ltoa-picker-note:focus{
                        border-color:#9ab8ff;box-shadow:0 0 0 4px rgba(37,99,235,.08)
                    }
                    .ltoa-picker-note{min-height:108px;resize:vertical;line-height:1.5}
                    .ltoa-picker-field{margin-bottom:18px}
                    .ltoa-quick-dates{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-top:9px}
                    .ltoa-quick-date{
                        border:1px solid #e3e8ef;background:#fff;border-radius:13px;padding:10px 12px;
                        cursor:pointer;color:#475467;text-align:left;font:inherit;transition:.16s ease
                    }
                    .ltoa-quick-date:hover{transform:translateY(-1px);border-color:#cbd8f5;box-shadow:0 8px 20px rgba(37,99,235,.06)}
                    .ltoa-quick-date.active{background:#f3f7ff;border-color:#cddcff;color:#1d4ed8}
                    .ltoa-quick-date strong{display:block;font-size:12px;margin-bottom:3px}
                    .ltoa-quick-date small{font-size:10px;color:#8b96a5}
                    .ltoa-picker-hint{font-size:10px;color:#98a2b3;margin-top:7px}
                    .ltoa-picker-actions{display:flex;justify-content:flex-end;gap:9px;margin-top:22px}
                    .ltoa-picker-btn{border:1px solid #dfe4ea;background:#fff;color:#475467;border-radius:999px;padding:10px 15px;font:inherit;font-size:12px;font-weight:650;cursor:pointer}
                    .ltoa-picker-btn.primary{border-color:transparent;background:linear-gradient(180deg,#2c6bff,#2259da);color:#fff;box-shadow:0 14px 30px rgba(37,99,235,.22)}
                    @media(max-width:620px){.ltoa-quick-dates{grid-template-columns:1fr}.ltoa-picker-card{padding:18px}.ltoa-picker-actions{flex-direction:column-reverse}.ltoa-picker-btn{width:100%}}
                    #ltoa-date-picker-modal .ltoa-picker-backdrop{font-family:inherit;padding:12px}
                    #ltoa-date-picker-modal .ltoa-picker-card{max-height:92vh;overflow:auto;overscroll-behavior:contain;border-radius:var(--mdr-radius-lg,12px);background:var(--mdr-color-surface,#fff);color:var(--mdr-color-text,#131f2e);border:1px solid var(--mdr-color-border,#d2dae0);box-shadow:0 12px 36px #131f2e24}
                    #ltoa-date-picker-modal :is(.ltoa-picker-btn,.ltoa-picker-input,.ltoa-picker-note,.ltoa-quick-date){font-family:inherit;border-radius:var(--mdr-radius-sm,6px);min-height:var(--button-height,33px);padding:6px 12px}
                    #ltoa-date-picker-modal .ltoa-picker-btn.primary{background:var(--mdr-color-primary,#688396);color:var(--mdr-color-on-primary,#fff);box-shadow:none}
                    #ltoa-date-picker-modal .ltoa-quick-date.active{border-color:var(--mdr-color-primary,#688396);background:var(--mdr-color-surface-page,#f5f6f7);color:var(--mdr-color-text,#131f2e)}
                </style>
                <div class="ltoa-picker-backdrop">
                    <div class="ltoa-picker-card" role="dialog" aria-modal="true" aria-labelledby="ltoa-picker-title">
                        <div class="ltoa-picker-head">
                            <div>
                                <div class="ltoa-picker-kicker">Rapport d’activité</div>
                                <h3 id="ltoa-picker-title">Générer le rapport</h3>
                                <p>Choisissez la journée à analyser et ajoutez une note si nécessaire.</p>
                            </div>
                            <button type="button" class="ltoa-picker-close" id="ltoa-picker-close" aria-label="Fermer">×</button>
                        </div>

                        <div class="ltoa-picker-field">
                            <label class="ltoa-picker-label" for="ltoa-date-input">Date du rapport</label>
                            <input class="ltoa-picker-input" type="date" id="ltoa-date-input" value="${formatDateInput(today)}" max="${formatDateInput(today)}">
                            <div class="ltoa-quick-dates">
                                <button type="button" class="ltoa-quick-date active" data-date="${formatDate(today)}"><strong>Aujourd’hui</strong><small>${formatDate(today)}</small></button>
                                <button type="button" class="ltoa-quick-date" data-date="${formatDate(yesterday)}"><strong>Hier</strong><small>${formatDate(yesterday)}</small></button>
                                <button type="button" class="ltoa-quick-date" data-date="${formatDate(twoDaysAgo)}"><strong>Avant-hier</strong><small>${formatDate(twoDaysAgo)}</small></button>
                            </div>
                        </div>

                        <div class="ltoa-picker-field">
                            <label class="ltoa-picker-label" for="ltoa-report-notes">Note ou précision complémentaire <span style="font-weight:500;color:#98a2b3">· facultatif</span></label>
                            <textarea class="ltoa-picker-note" id="ltoa-report-notes" placeholder="Ex. rendez-vous extérieur, travail de fond, incident technique, précision sur un dossier…">${Utils.escapeHtml(REPORT_NOTES)}</textarea>
                            <div class="ltoa-picker-hint">La note apparaîtra en haut du rapport uniquement si elle est renseignée.</div>
                        </div>

                        <div class="ltoa-picker-actions">
                            <button type="button" id="ltoa-date-cancel" class="ltoa-picker-btn">Annuler</button>
                            <button type="button" id="ltoa-date-confirm" class="ltoa-picker-btn primary">Générer le rapport</button>
                        </div>
                    </div>
                </div>
            `;

            document.body.appendChild(modal);

            const dateInput = document.getElementById('ltoa-date-input');
            const noteInput = document.getElementById('ltoa-report-notes');
            dateInput.focus();

            const cancel = () => {
                modal.remove();
                resolve(null);
            };

            modal.querySelectorAll('.ltoa-quick-date').forEach(btn => {
                btn.addEventListener('click', () => {
                    const parts = btn.dataset.date.split('/');
                    dateInput.value = `${parts[2]}-${parts[1]}-${parts[0]}`;
                    modal.querySelectorAll('.ltoa-quick-date').forEach(item => item.classList.remove('active'));
                    btn.classList.add('active');
                });
            });

            dateInput.addEventListener('change', () => {
                modal.querySelectorAll('.ltoa-quick-date').forEach(item => {
                    const parts = item.dataset.date.split('/');
                    const inputValue = `${parts[2]}-${parts[1]}-${parts[0]}`;
                    item.classList.toggle('active', inputValue === dateInput.value);
                });
            });

            document.getElementById('ltoa-date-cancel').addEventListener('click', cancel);
            document.getElementById('ltoa-picker-close').addEventListener('click', cancel);

            document.getElementById('ltoa-date-confirm').addEventListener('click', () => {
                const inputValue = dateInput.value;
                if (!inputValue||inputValue>formatDateInput(today)||!dateInput.checkValidity()) { dateInput.reportValidity();return; }
                REPORT_NOTES = noteInput?.value.trim() || '';
                const parts = inputValue.split('-');
                const formattedDate = `${parts[2]}/${parts[1]}/${parts[0]}`;
                modal.remove();
                resolve(formattedDate);
            });

            modal.querySelector('.ltoa-picker-backdrop').addEventListener('click', (e) => {
                if (e.target === e.currentTarget) cancel();
            });

            modal.addEventListener('keydown', (e) => {
                if (e.key === 'Escape') cancel();
                if (e.key === 'Enter' && e.target === dateInput) { e.preventDefault();
                    document.getElementById('ltoa-date-confirm').click();
                }
            });
        });
    }

    async function handleReportClick() {
        if (reportBusy || document.getElementById('ltoa-date-picker-modal')) return;
        const existingModal = document.getElementById('ltoa-report-modal');

        if (existingModal) {
            if (existingModal.style.display === 'none') {
                existingModal.style.display = 'block';
            } else {
                const action = confirm('📊 Le rapport est déjà ouvert.\n\nOK = Générer un NOUVEAU rapport\nAnnuler = Fermer le rapport actuel');
                if (action) {
                    existingModal.remove();
                    reportGenerated = false;
                    // Afficher le sélecteur de date
                    const selectedDate = await showDatePicker();
                    if (selectedDate) {
                        SELECTED_REPORT_DATE = selectedDate;
                        Utils.log('Date sélectionnée pour le rapport:', SELECTED_REPORT_DATE);
                        generateReport();
                    }
                } else {
                    existingModal.style.display = 'none';
                }
            }
        } else {
            // Afficher le sélecteur de date
            const selectedDate = await showDatePicker();
            if (selectedDate) {
                SELECTED_REPORT_DATE = selectedDate;
                Utils.log('Date sélectionnée pour le rapport:', SELECTED_REPORT_DATE);
                generateReport();
            }
        }
    }

    function addReportButton() {
        if (window.self!==window.top || location.hostname!=='courtage.modulr.fr') return;
        const header=document.querySelector('#main-header-nav.app_header_shortcuts');
        const legacy=document.querySelector('#main-header-nav .content .left');
        const target=header||legacy;
        if(!target) return;
        const prev=document.getElementById('ltoa-daily-report-v4-btn');
        if(prev && target.contains(prev))return;
        if(prev) (prev.closest('.ltoa-report-host')||prev).remove();
        if(!document.getElementById('ltoa-report-nav-css')){
            const style=document.createElement('style'); style.id='ltoa-report-nav-css';
            style.textContent=[
                '#main-header-nav .ltoa-report-host{display:inline-flex;align-items:center;margin-inline-start:8px;flex:0 0 auto;width:max-content!important;min-width:max-content;white-space:nowrap}',
                '#main-header-nav #ltoa-daily-report-v4-btn{box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center;gap:7px;min-width:100px!important;width:max-content!important;flex:0 0 auto;height:32px;line-height:1;padding:0 10px;color:inherit;background:rgba(255,255,255,.115);border:1px solid rgba(255,255,255,.33);border-radius:8px;font-family:inherit;font-weight:600;font-size:13px;text-decoration:none;transition:background .15s}',
                '#main-header-nav #ltoa-daily-report-v4-btn svg{width:16px;height:16px;flex:none}',
                '#main-header-nav #ltoa-daily-report-v4-btn:is(:hover,:focus-visible){background:rgba(255,255,255,.24);outline:2px solid currentColor;outline-offset:1px}',
                '#main-header-nav #ltoa-daily-report-v4-btn[aria-busy=true]{opacity:.64;cursor:progress}',
                '@media(max-width:1130px){#main-header-nav #ltoa-daily-report-v4-btn{width:32px!important;min-width:32px!important;padding:0 7px}#ltoa-daily-report-v4-btn .ltoa-report-text{display:none}}'
            ].join('');
            document.head.append(style);
        }
        const host=document.createElement('span');
        host.className='app_header_shortcut ltoa-report-host';
        const button=document.createElement('a');
        button.id='ltoa-daily-report-v4-btn';button.href='#';
        button.title='Rapport d’activité · 5.10.3';
        button.setAttribute('aria-label','Rapport d’activité');
        button.className=header?'ui_icon_button banner_icon':'left banner_icon';
        button.innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 3v17h18M8 15v-4m5 4V5m5 10V8"/></svg><span class="ltoa-report-text">Rapport</span>';
        button.addEventListener('click',event=>{event.preventDefault();if(button.getAttribute('aria-busy')!=='true')handleReportClick();});
        host.append(button);target.append(host);
    }


    // ============================================
    // INITIALISATION
    // ============================================
    function init() {
        if (window.self!==window.top) return;
        console.info(`Script LTOA Rapport ${typeof GM_info !== 'undefined' && GM_info.script?.version ? 'v' + GM_info.script.version : ''} chargé`);

        // Attendre que le DOM soit prêt
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', () => {
                setTimeout(addReportButton, 1000);
            });
        } else {
            setTimeout(addReportButton, 1000);
        }

        // Observer pour ré-ajouter le bouton si supprimé
        const observer = new MutationObserver(() => {
            if (!document.getElementById('ltoa-daily-report-v4-btn')) {
                addReportButton();
            }
        });

        setTimeout(() => {
            observer.observe(document.body, { childList: true, subtree: true });
        }, 2000);
    }

    init();

})();
