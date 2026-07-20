import base64
import datetime
import io
import logging
from markupsafe import Markup
from odoo import api, fields, models
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

_logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Préfixes de comptes SYSCOHADA (classe 5 - TRÉSORERIE) : SOURCE DE VÉRITÉ
# UNIQUE, réutilisée par le bilan (N et N-1) ET le tableau des flux, afin de
# ne jamais oublier un sous-compte. C'est l'oubli de la classe 58 (« régies
# d'avances et virements internes », compte 585 « Transfert de liquidités »)
# qui provoquait un écart de bilan.
#   50 : titres de placement                     -> BQ
#   51 : valeurs à encaisser                     -> BR
#   52 : banques                                 -> BS
#   53 : établissements financiers et assimilés  -> BS
#   54 : instruments de trésorerie               -> BS
#   57 : caisse                                  -> BS
#   58 : régies d'avances, accréditifs, virements internes -> BS
#   (56 = banques, crédits de trésorerie/escompte = trésorerie-PASSIF,
#    traité séparément en DQ/DR ; il ne doit donc PAS figurer ici.)
# ---------------------------------------------------------------------------
TRESO_PLACEMENT = ['50']
TRESO_ENCAISSER = ['51']
TRESO_BANQUE    = ['52', '53', '54', '57', '58']
TRESO_ACTIF_ALL = TRESO_PLACEMENT + TRESO_ENCAISSER + TRESO_BANQUE


class LiceliEtatsFinanciers(models.TransientModel):
    _name = 'liceli.etats.financiers'
    _description = 'Etats Financiers SYSCOHADA - LICELI'

    company_id = fields.Many2one(
        'res.company', string='Societe', required=True,
        default=lambda self: self.env.company,
    )
    date_debut = fields.Date(string='Date debut', required=True)
    date_fin   = fields.Date(string='Date fin', required=True, default=fields.Date.today)
    exercice_n  = fields.Char(string='Exercice N',   compute='_compute_exercice')
    exercice_n1 = fields.Char(string='Exercice N-1', compute='_compute_exercice')

    @api.depends('date_fin')
    def _compute_exercice(self):
        for rec in self:
            if rec.date_fin:
                rec.exercice_n  = str(rec.date_fin.year)
                rec.exercice_n1 = str(rec.date_fin.year - 1)
            else:
                rec.exercice_n = rec.exercice_n1 = ''

    # -------------------------------------------------------
    # HELPER ENCODAGE : génère un Markup avec entités HTML
    # pour éviter les problèmes wkhtmltopdf avec UTF-8
    # -------------------------------------------------------
    def _lbl(self, text):
        """Retourne le texte en Markup HTML-safe (UTF-8 direct, échappe &, <, >)."""
        result = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        return Markup(result)

    # -------------------------------------------------------
    # HELPERS CALCUL COMPTABLE
    # -------------------------------------------------------
    def _actif(self, prefixes, date_fin, cid):
        """Solde ACTIF cumulatif (debit - credit), depuis l'origine jusqu'à date_fin."""
        if isinstance(prefixes, str):
            prefixes = [prefixes]
        total = 0.0
        for p in prefixes:
            lines = self.env['account.move.line'].search([
                ('account_id.code', '=like', p + '%'),
                ('date', '<=', date_fin),
                ('company_id', '=', cid),
                ('parent_state', '=', 'posted'),
                ('display_type', 'not in', ['line_section', 'line_note']),
            ])
            total += sum(l.debit - l.credit for l in lines)
        return total

    def _passif(self, prefixes, date_fin, cid):
        """Solde PASSIF cumulatif (credit - debit), depuis l'origine jusqu'à date_fin."""
        return -self._actif(prefixes, date_fin, cid)

    def _debit(self, prefixes, date_fin, cid):
        """Somme des débits cumulatifs (valeur brute)."""
        if isinstance(prefixes, str):
            prefixes = [prefixes]
        total = 0.0
        for p in prefixes:
            lines = self.env['account.move.line'].search([
                ('account_id.code', '=like', p + '%'),
                ('date', '<=', date_fin),
                ('company_id', '=', cid),
                ('parent_state', '=', 'posted'),
                ('display_type', 'not in', ['line_section', 'line_note']),
            ])
            total += sum(l.debit for l in lines)
        return total

    def _periode(self, prefixes, df, dt, cid, sign=1):
        """Solde sur une période (pour compte de résultat et flux).
        sign=1 → produit (credit-debit), sign=-1 → charge (debit-credit)."""
        if isinstance(prefixes, str):
            prefixes = [prefixes]
        total = 0.0
        for p in prefixes:
            lines = self.env['account.move.line'].search([
                ('account_id.code', '=like', p + '%'),
                ('date', '>=', df), ('date', '<=', dt),
                ('company_id', '=', cid),
                ('parent_state', '=', 'posted'),
                ('display_type', 'not in', ['line_section', 'line_note']),
            ])
            if sign == 1:
                total += sum(l.credit - l.debit for l in lines)
            else:
                total += sum(l.debit - l.credit for l in lines)
        return total

    def _treso_split(self, prefixes, date_fin, cid):
        """
        Sépare les comptes de trésorerie compte par compte (SYSCOHADA) :
        - solde débiteur  → actif  (BS)
        - solde créditeur → passif (DR)
        Retourne (total_actif, total_passif).
        """
        if isinstance(prefixes, str):
            prefixes = [prefixes]
        by_account = {}
        for p in prefixes:
            lines = self.env['account.move.line'].search([
                ('account_id.code', '=like', p + '%'),
                ('date', '<=', date_fin),
                ('company_id', '=', cid),
                ('parent_state', '=', 'posted'),
                ('display_type', 'not in', ['line_section', 'line_note']),
            ])
            for l in lines:
                aid = l.account_id.id
                by_account[aid] = by_account.get(aid, 0.0) + l.debit - l.credit
        total_actif  = sum(v for v in by_account.values() if v > 0)
        total_passif = sum(-v for v in by_account.values() if v < 0)
        return total_actif, total_passif

    # Préfixes (classes 1 à 5) effectivement repris par une ligne du bilan.
    # Sert UNIQUEMENT au diagnostic : localiser les comptes « orphelins »
    # lorsqu'un écart est détecté. Le vrai garde-fou reste l'égalité
    # Actif = Passif, indépendante de cette liste.
    _PREFIXES_BILAN = (
        '10', '11', '12', '13', '14', '15', '16', '17', '19',            # cl.1
        '20', '21', '22', '23', '24', '25', '26', '27', '28', '29',      # cl.2
        '31', '32', '33', '34', '35', '36', '37', '38',                  # cl.3
        '40', '41', '42', '43', '44', '45', '46', '47', '48', '49',      # cl.4
        '50', '51', '52', '53', '54', '56', '57', '58',                  # cl.5
    )

    def _controle_equilibre(self, dt, cid, total_actif, total_passif):
        """Garde-fou d'équilibre du bilan.

        Vérifie l'égalité fondamentale Total Actif = Total Passif. En cas
        d'écart, journalise une alerte et tente d'identifier les comptes
        (classes 1 à 5) qui portent un solde mais ne sont rattachés à aucune
        ligne du bilan. Retourne un dict consommé par le template pour
        afficher un bloc de contrôle visible sur le PDF. Ne lève jamais
        d'exception : le diagnostic ne doit pas empêcher l'édition du bilan.
        """
        ecart = round(total_actif - total_passif)
        equilibre = abs(ecart) < 1
        orphelins = []
        if not equilibre:
            try:
                groups = self.env['account.move.line']._read_group(
                    [('company_id', '=', cid), ('parent_state', '=', 'posted'),
                     ('date', '<=', dt),
                     ('display_type', 'not in', ['line_section', 'line_note'])],
                    groupby=['account_id'], aggregates=['balance:sum'])
                for account, solde in groups:
                    code = account.with_company(cid).code or ''
                    if not code or code[0] not in '12345' or round(solde) == 0:
                        continue
                    if not code.startswith(self._PREFIXES_BILAN):
                        orphelins.append((code, account.name, round(solde)))
                orphelins.sort(key=lambda o: -abs(o[2]))
            except Exception:            # noqa: BLE001 - diagnostic best-effort
                _logger.exception("Contrôle bilan : diagnostic des orphelins impossible")
            _logger.warning(
                "BILAN NON ÉQUILIBRÉ (société %s au %s) : écart de %s. "
                "Comptes non rattachés : %s",
                cid, dt, ecart,
                ', '.join('%s (%s)' % (o[0], o[2]) for o in orphelins) or 'aucun identifié',
            )
        return {
            'actif': round(total_actif),
            'passif': round(total_passif),
            'ecart': ecart,
            'equilibre': equilibre,
            'orphelins': orphelins,
        }

    # -------------------------------------------------------
    # BILAN SYSCOHADA - SYSTÈME NORMAL
    # -------------------------------------------------------
    def get_bilan_data(self):
        cid = self.company_id.id
        dt  = self.date_fin
        dt1 = datetime.date(dt.year - 1, 12, 31)
        dt2 = datetime.date(dt.year - 2, 12, 31)
        df_fiscal  = datetime.date(dt.year, 1, 1)      # 1er jan exercice N
        df1_fiscal = datetime.date(dt.year - 1, 1, 1)  # 1er jan exercice N-1

        def a(p, d=None):   return self._actif(p,  d or dt,  cid)
        def a1(p):          return self._actif(p,  dt1, cid)
        def pa(p, d=None):  return self._passif(p, d or dt,  cid)
        def pa1(p):         return self._passif(p, dt1, cid)
        def br(p, d=None):  return self._debit(p,  d or dt,  cid)
        def br1(p):         return self._debit(p,  dt1, cid)
        def per(p, d1, d2): return self._periode(p, d1, d2, cid, 1)
        def per_c(p, d1, d2): return self._periode(p, d1, d2, cid, -1)

        # ── ACTIF IMMOBILISÉ ─────────────────────────────────
        # Brut = somme des débits; Amort = valeur absolue du solde créditeur de 28X
        ad_brut = br(['201', '202', '203', '21'])
        ad_amort = max(-a(['2801', '2802', '2803', '281']), 0)
        ad_net   = ad_brut - ad_amort

        ae_brut  = br(['201', '202', '203']); ae_amort = max(-a(['2801', '2802', '2803']), 0)
        af_brut  = br(['211', '212']);        af_amort = max(-a(['2811', '2812']), 0)
        ag_brut  = br(['213', '214']);        ag_amort = max(-a(['2813', '2814']), 0)
        ah_brut  = br(['215', '216', '217', '218', '219']); ah_amort = max(-a(['2815', '2816', '2817', '2818', '2819']), 0)

        ai_brut  = br(['22', '23', '24'])
        ai_amort = max(-a(['282', '283', '284']), 0)
        ai_net   = ai_brut - ai_amort

        aj_brut  = br(['221', '222']); aj_amort = max(-a(['2821', '2822']), 0)
        ak_brut  = br(['231', '232']); ak_amort = max(-a(['2831', '2832']), 0)
        al_brut  = br(['233', '234', '235']); al_amort = max(-a(['2833', '2834', '2835']), 0)
        am_brut  = br(['241', '242', '243', '244', '245', '246', '247', '248']); am_amort = max(-a(['2841', '2842', '2843', '2844', '2845', '2846', '2847', '2848']), 0)
        an_brut  = br(['249']); an_amort = max(-a(['2849']), 0)

        ap_brut  = br(['25']); ap_amort = 0; ap_net = ap_brut

        aq_brut  = br(['26', '27']); aq_amort = max(-a(['291', '292', '27']), 0)
        aq_net   = aq_brut - aq_amort
        ar_brut  = br(['261', '262', '263', '264', '265'])
        as_brut  = br(['271', '272', '273', '274', '275', '276', '277', '278'])

        az_net   = ad_net + ai_net + ap_net + aq_net

        # N-1
        ad_brut1 = br1(['201', '202', '203', '21']); ad_amort1 = max(-a1(['2801', '2802', '2803', '281']), 0)
        ai_brut1 = br1(['22', '23', '24']);           ai_amort1 = max(-a1(['282', '283', '284']), 0)
        aq_brut1 = br1(['26', '27']);                  aq_amort1 = max(-a1(['291', '292']), 0)
        az_net1  = (ad_brut1 - ad_amort1) + (ai_brut1 - ai_amort1) + br1(['25']) + (aq_brut1 - aq_amort1)

        # ── ACTIF CIRCULANT ──────────────────────────────────
        ba = max(a(['485']), 0)                          # HAO
        bb = max(a(['31', '32', '33', '34', '35', '36', '37', '38']), 0)
        bh = max(a(['409']), 0)                          # Fournisseurs avances
        bi = max(a(['411', '412', '413', '414', '415']), 0)  # Clients
        bj = max(a(['42', '43', '44', '45', '46', '47', '481', '482', '483', '484', '486', '488']), 0)
        bg = bh + bi + bj                                # Total créances
        bk = ba + bb + bg

        ba1 = max(a1(['485']), 0)
        bb1 = max(a1(['31', '32', '33', '34', '35', '36', '37', '38']), 0)
        bg1 = max(a1(['409', '411', '412', '413', '414', '415', '42', '43', '44', '45', '46', '47']), 0)
        bk1 = ba1 + bb1 + bg1

        # ── TRÉSORERIE ACTIF / PASSIF (tri compte par compte) ────
        bq = max(a(TRESO_PLACEMENT), 0)
        br_ = max(a(TRESO_ENCAISSER), 0)
        bs, bs_credit = self._treso_split(TRESO_BANQUE, dt, cid)
        bt = bq + br_ + bs

        bt1_raw = self._actif(TRESO_ACTIF_ALL, dt1, cid)
        bt1 = max(bt1_raw, 0)

        bz = az_net + bk + bt
        bz1 = az_net1 + bk1 + bt1

        # ── PASSIF : CAPITAUX PROPRES ─────────────────────────
        ca  = pa(['1011', '1012', '1013', '1014'])       # Capital libéré
        cb  = -max(a(['1091', '1092']), 0)               # Capital non appelé (négatif)
        cd  = pa(['104'])                                  # Primes
        ce  = pa(['105'])                                  # Ecarts rééval
        cf  = pa(['111', '112'])                           # Réserves indisponibles
        cg  = pa(['113', '114', '115', '116', '117', '118'])  # Réserves libres

        # CH = report à nouveau
        # = solde explicite 12x + résidu 6/7/8 des exercices antérieurs (si non clôturés)
        ch_explicit = pa(['12'])
        ch_prod_prior = -a(['7'], dt1)   # = sum credits 7xx cumulatif N-1
        ch_chg_prior  =  a(['6'], dt1)   # = sum debits 6xx cumulatif N-1
        ch_is_prior   =  a(['8'], dt1)   # = sum debits 8xx cumulatif N-1
        ch = ch_explicit + ch_prod_prior - ch_chg_prior - ch_is_prior

        # CJ = résultat net de l'exercice N
        # = produits 7xx - charges 6xx - IS 8xx de l'exercice en cours
        # + solde explicite 13x (si clôture déjà passée)
        cj_prod = per(['7'], df_fiscal, dt)
        cj_chg  = per_c(['6'], df_fiscal, dt)
        cj_is   = per_c(['8'], df_fiscal, dt)
        cj = cj_prod - cj_chg - cj_is + pa(['131', '132', '133'])

        cl  = pa(['14'])                                   # Subventions
        cm  = pa(['15'])                                   # Provisions réglementées
        cp  = ca + cb + cd + ce + cf + cg + ch + cj + cl + cm

        ca1 = pa1(['1011', '1012', '1013', '1014'])

        # CH N-1
        ch1_explicit = pa1(['12'])
        ch1_prod_prior = -a(['7'], dt2)
        ch1_chg_prior  =  a(['6'], dt2)
        ch1_is_prior   =  a(['8'], dt2)
        ch1 = ch1_explicit + ch1_prod_prior - ch1_chg_prior - ch1_is_prior

        # CJ N-1
        cj1_prod = per(['7'], df1_fiscal, dt1)
        cj1_chg  = per_c(['6'], df1_fiscal, dt1)
        cj1_is   = per_c(['8'], df1_fiscal, dt1)
        cj1 = cj1_prod - cj1_chg - cj1_is + pa1(['131', '132', '133'])

        cp1 = ca1 + ch1 + cj1 + pa1(['104', '111', '112', '113', '114', '115', '116', '117', '118', '14', '15'])

        # ── DETTES FINANCIÈRES ────────────────────────────────
        da  = pa(['161', '162', '163', '164', '165', '166', '167', '168'])
        db  = pa(['17'])
        dc  = pa(['191', '192', '193', '194', '195', '196', '197', '198', '199'])
        dd  = da + db + dc
        df  = cp + dd

        da1 = pa1(['161', '162', '163', '164', '165', '166', '167', '168'])
        dd1 = da1 + pa1(['17', '191', '192', '193', '194', '195', '196', '197', '198', '199'])
        df1 = cp1 + dd1

        # ── PASSIF CIRCULANT ──────────────────────────────────
        dh  = max(pa(['481', '483']), 0)                  # HAO
        di  = max(pa(['419']), 0)                          # Clients avances
        dj  = max(pa(['401', '402', '403', '404', '408']), 0)  # Fournisseurs
        dk  = max(pa(['42', '431', '432', '433', '434', '437', '441', '442', '443', '444', '445', '447']), 0)  # Personnel + fiscales/sociales
        dm  = max(pa(['46', '471', '472', '473', '474', '475', '476', '477', '478', '486', '488']), 0)
        dn  = max(pa(['499']), 0)
        dp  = dh + di + dj + dk + dm + dn

        dj1 = max(pa1(['401', '402', '403', '404', '408']), 0)
        dk1 = max(pa1(['42', '431', '432', '433', '434', '437', '441', '442', '443', '444', '445', '447']), 0)
        dp1 = dj1 + dk1

        # ── TRÉSORERIE PASSIF ─────────────────────────────────
        dq  = max(pa(['564']), 0)
        # DR : crédits de trésorerie (565/566) + soldes créditeurs des comptes banque (521/52x)
        dr  = max(pa(['565', '566']), 0) + bs_credit
        dt_ = dq + dr

        dt1_raw = -self._actif(TRESO_ACTIF_ALL, dt1, cid)
        dt1 = max(dt1_raw, 0)

        dz  = df + dp + dt_
        dz1 = df1 + dp1 + dt1

        # ── GARDE-FOU : contrôle d'équilibre Actif = Passif ───
        controle = self._controle_equilibre(dt, cid, bz, dz)

        # ── LABELS (encodage garanti via Markup) ──────────────
        L = self._lbl
        return {
            '_controle': controle,
            '_lbl': {
                'titre':        L('BILAN SYSCOHADA - SYSTÈME NORMAL'),
                'denomination': L('Dénomination : '),
                'adresse':      L('Adresse : '),
                'exercice':     L('Exercice clos le : '),
                'duree':        L('Durée : '),
                'act_immo':     L('ACTIF IMMOBILISÉ'),
                'cap_prop':     L('CAPITAUX PROPRES ET RESSOURCES ASSIMILÉES'),
                'act_circ':     L('ACTIF CIRCULANT'),
                'det_fin':      L('DETTES FINANCIÈRES ET RESSOURCES ASSIMILÉES'),
                'tres_act':     L('TRÉSORERIE - ACTIF'),
                'pass_circ':    L('PASSIF CIRCULANT'),
                'tres_pass':    L('TRÉSORERIE - PASSIF'),
                'ad': L('IMMOBILISATIONS INCORPORELLES'),
                'ae': L('Frais de développement et de prospection'),
                'af': L('Brevets, licences, logiciels'),
                'ag': L('Fonds commercial et droit au bail'),
                'ah': L('Autres immobilisations incorporelles'),
                'ai': L('IMMOBILISATIONS CORPORELLES'),
                'aj': L('Terrains'),
                'ak': L('Bâtiments'),
                'al': L('Aménagements, agencements et installations'),
                'am': L('Matériel, mobilier et actifs biologiques'),
                'an': L('Matériel de transport'),
                'ap': L('Avances et acomptes versés sur immobilisations'),
                'aq': L('IMMOBILISATIONS FINANCIÈRES'),
                'ar': L('Titres de participation'),
                'as': L('Autres immobilisations financières'),
                'az': L('TOTAL ACTIF IMMOBILISÉ'),
                'ba': L('Actif circulant HAO'),
                'bb': L('STOCKS ET ENCOURS'),
                'bg': L('CRÉANCES ET EMPLOIS ASSIMILÉS'),
                'bh': L('Fournisseurs, avances versées'),
                'bi': L('Clients'),
                'bj': L('Autres créances'),
                'bk': L('TOTAL ACTIF CIRCULANT'),
                'bq': L('Titres de placement'),
                'br': L('Valeurs à encaisser'),
                'bs': L('Banques, chèques postaux, caisse'),
                'bt': L('TOTAL TRÉSORERIE-ACTIF'),
                'bz': L('TOTAL GÉNÉRAL'),
                'ca': L('Capital'),
                'cb': L('Apporteurs, capital non appelé (-)'),
                'cd': L('Primes liées au capital social'),
                'ce': L('Écarts de réévaluation'),
                'cf': L('Réserves indisponibles'),
                'cg': L('Réserves libres'),
                'ch': L('Report à nouveau (+ ou -)'),
                'cj': L("Résultat net de l'exercice"),
                'cl': L("Subventions d'investissement"),
                'cm': L('Provisions réglementées'),
                'cp': L('TOTAL CAPITAUX PROPRES ET RESSOURCES ASSIMILÉES'),
                'da': L('Emprunts et dettes financières diverses'),
                'db': L('Dettes de location-acquisition'),
                'dc': L('Provisions pour risques et charges'),
                'dd': L('TOTAL DETTES FINANCIÈRES ET RESSOURCES ASSIMILÉES'),
                'df': L('TOTAL RESSOURCES STABLES'),
                'dh': L('Dettes circulantes HAO'),
                'di': L('Clients, avances reçues'),
                'dj': L("Fournisseurs d'exploitation"),
                'dk': L('Dettes fiscales et sociales'),
                'dm': L('Autres dettes'),
                'dn': L('Provisions pour risques et charges CT'),
                'dp': L('TOTAL PASSIF CIRCULANT'),
                'dq': L("Banques, crédits d'escompte"),
                'dr': L('Banques, établissements financiers et crédits de trésorerie'),
                'dt': L('TOTAL TRÉSORERIE-PASSIF'),
                'dz': L('TOTAL GÉNÉRAL'),
            },
            # ACTIF IMMOBILISÉ
            'AD': {'brut': ad_brut, 'amort': -ad_amort, 'n': ad_net,  'n1': ad_brut1 - ad_amort1},
            'AE': {'brut': ae_brut, 'amort': -ae_amort, 'n': ae_brut - ae_amort,  'n1': 0},
            'AF': {'brut': af_brut, 'amort': -af_amort, 'n': af_brut - af_amort,  'n1': 0},
            'AG': {'brut': ag_brut, 'amort': -ag_amort, 'n': ag_brut - ag_amort,  'n1': 0},
            'AH': {'brut': ah_brut, 'amort': -ah_amort, 'n': ah_brut - ah_amort,  'n1': 0},
            'AI': {'brut': ai_brut, 'amort': -ai_amort, 'n': ai_net,  'n1': ai_brut1 - ai_amort1},
            'AJ': {'brut': aj_brut, 'amort': -aj_amort, 'n': aj_brut - aj_amort,  'n1': 0},
            'AK': {'brut': ak_brut, 'amort': -ak_amort, 'n': ak_brut - ak_amort,  'n1': 0},
            'AL': {'brut': al_brut, 'amort': -al_amort, 'n': al_brut - al_amort,  'n1': 0},
            'AM': {'brut': am_brut, 'amort': -am_amort, 'n': am_brut - am_amort,  'n1': 0},
            'AN': {'brut': an_brut, 'amort': -an_amort, 'n': an_brut - an_amort,  'n1': 0},
            'AP': {'brut': ap_brut, 'amort': 0,          'n': ap_net,   'n1': 0},
            'AQ': {'brut': aq_brut, 'amort': -aq_amort, 'n': aq_net,  'n1': aq_brut1 - aq_amort1},
            'AR': {'brut': ar_brut, 'amort': 0,          'n': ar_brut,  'n1': 0},
            'AS': {'brut': as_brut, 'amort': 0,          'n': as_brut,  'n1': 0},
            'AZ': {'n': az_net, 'n1': az_net1},
            # ACTIF CIRCULANT
            'BA': {'brut': ba, 'amort': 0, 'n': ba,  'n1': ba1},
            'BB': {'brut': bb, 'amort': 0, 'n': bb,  'n1': bb1},
            'BG': {'brut': bg, 'amort': 0, 'n': bg,  'n1': bg1},
            'BH': {'brut': bh, 'amort': 0, 'n': bh,  'n1': 0},
            'BI': {'brut': bi, 'amort': 0, 'n': bi,  'n1': 0},
            'BJ': {'brut': bj, 'amort': 0, 'n': bj,  'n1': 0},
            'BK': {'n': bk, 'n1': bk1},
            # TRÉSORERIE ACTIF
            'BQ': {'brut': bq,  'amort': 0, 'n': bq,  'n1': 0},
            'BR': {'brut': br_, 'amort': 0, 'n': br_, 'n1': 0},
            'BS': {'brut': bs,  'amort': 0, 'n': bs,  'n1': 0},
            'BT': {'n': bt, 'n1': bt1},
            'BZ': {'n': bz, 'n1': bz1},
            # PASSIF
            'CA': {'n': ca,  'n1': ca1},
            'CB': {'n': cb,  'n1': 0},
            'CD': {'n': cd,  'n1': 0},
            'CE': {'n': ce,  'n1': 0},
            'CF': {'n': cf,  'n1': 0},
            'CG': {'n': cg,  'n1': 0},
            'CH': {'n': ch,  'n1': ch1},
            'CJ': {'n': cj,  'n1': cj1},
            'CL': {'n': cl,  'n1': 0},
            'CM': {'n': cm,  'n1': 0},
            'CP': {'n': cp,  'n1': cp1},
            'DA': {'n': da,  'n1': da1},
            'DB': {'n': db,  'n1': 0},
            'DC': {'n': dc,  'n1': 0},
            'DD': {'n': dd,  'n1': dd1},
            'DF': {'n': df,  'n1': df1},
            'DH': {'n': dh,  'n1': 0},
            'DI': {'n': di,  'n1': 0},
            'DJ': {'n': dj,  'n1': dj1},
            'DK': {'n': dk,  'n1': dk1},
            'DM': {'n': dm,  'n1': 0},
            'DN': {'n': dn,  'n1': 0},
            'DP': {'n': dp,  'n1': dp1},
            'DQ': {'n': dq,  'n1': 0},
            'DR': {'n': dr,  'n1': 0},
            'DT': {'n': dt_, 'n1': dt1},
            'DZ': {'n': dz,  'n1': dz1},
        }

    # -------------------------------------------------------
    # COMPTE DE RÉSULTAT SYSCOHADA - SYSTÈME NORMAL
    # -------------------------------------------------------
    def get_compte_resultat_data(self):
        cid = self.company_id.id
        df  = self.date_debut
        dt  = self.date_fin
        df1 = datetime.date(dt.year - 1, 1, 1)
        dt1 = datetime.date(dt.year - 1, 12, 31)

        def p(pr):  return self._periode(pr, df,  dt,  cid,  1)
        def c(pr):  return self._periode(pr, df,  dt,  cid, -1)
        def p1(pr): return self._periode(pr, df1, dt1, cid,  1)
        def c1(pr): return self._periode(pr, df1, dt1, cid, -1)

        ta = p(['701', '702', '703', '704', '705'])
        ra = c(['601', '6011', '6012', '6013', '6014', '6015'])
        rb = p(['6031', '6032']) - c(['6031', '6032'])
        xa = ta - ra + rb

        tb = p(['711', '712', '713', '714', '715'])
        tc = p(['706', '707', '708'])
        td = p(['709'])
        xb = ta + tb + tc + td

        te = p(['73'])
        tf = p(['72'])
        tg = p(['74'])
        th = p(['75', '78'])
        ti = p(['791', '792', '793', '794', '795', '796', '797', '798'])
        rc = c(['602'])
        rd = p(['6033']) - c(['6033'])
        re = c(['604', '605', '608'])
        rf = p(['6034']) - c(['6034'])
        rg = c(['61'])
        rh = c(['62'])
        ri = c(['63'])
        rj = c(['64', '65'])
        xc = xb + te + tf + tg + th + ti - ra + rb - rc + rd - re + rf - rg - rh - ri - rj

        rk = c(['66'])
        xd = xc - rk

        tj = p(['79'])
        rl = c(['68', '69'])
        xe = xd + tj - rl

        tk = p(['77'])
        tl = p(['796', '797', '798'])
        tm = p(['799'])
        rm = c(['67'])
        rn = c(['697', '698', '699'])
        xf = tk + tl + tm - rm - rn
        xg = xe + xf

        tn = p(['82'])
        to = p(['83', '84', '85'])
        ro = c(['81'])
        rp = c(['86', '87'])
        xh = tn + to - ro - rp

        rq = c(['88'])
        rs = c(['891', '892', '893', '894', '895'])
        xi = xg + xh - rq - rs

        # N-1
        ta1 = p1(['701', '702', '703', '704', '705'])
        tc1 = p1(['706', '707', '708'])
        xb1 = ta1 + p1(['711', '712', '713', '714', '715']) + tc1 + p1(['709'])
        ra1 = c1(['601']); rb1 = 0; xa1 = ta1 - ra1
        rg1 = c1(['61']); rh1 = c1(['62']); ri1 = c1(['63']); rj1 = c1(['64', '65'])
        xc1 = xb1 - ra1 + rb1 - rg1 - rh1 - ri1 - rj1
        rk1 = c1(['66']); xd1 = xc1 - rk1
        rl1 = c1(['68', '69']); xe1 = xd1 + p1(['79']) - rl1
        tk1 = p1(['77']); rm1 = c1(['67']); xg1 = xe1 + tk1 - rm1
        rs1 = c1(['891', '892', '893', '894', '895'])
        xi1 = xg1 - rs1

        L = self._lbl
        return {
            '_lbl': {
                'titre':  L('COMPTE DE RÉSULTAT SYSCOHADA - SYSTÈME NORMAL'),
                'ta': L('Ventes de marchandises'),
                'ra': L('Achats de marchandises'),
                'rb': L('Variation de stocks de marchandises'),
                'xa': L('MARGE COMMERCIALE (TA+RA+RB)'),
                'tb': L('Ventes de produits fabriqués'),
                'tc': L('Travaux, services vendus'),
                'td': L('Produits accessoires'),
                'xb': L("CHIFFRE D'AFFAIRES (A+B+C+D)"),
                'te': L('Production stockée (ou déstockage)'),
                'tf': L('Production immobilisée'),
                'tg': L("Subventions d'exploitation"),
                'th': L('Autres produits'),
                'ti': L("Transferts de charges d'exploitation"),
                'rc': L('Achats de matières premières et fournitures liées'),
                'rd': L('Variation de stocks de matières premières'),
                're': L('Autres achats'),
                'rf': L("Variation de stocks d'autres approvisionnements"),
                'rg': L('Transports'),
                'rh': L('Services extérieurs'),
                'ri': L('Impôts et taxes'),
                'rj': L('Autres charges'),
                'xc': L('VALEUR AJOUTÉE (XB+RA+RB+somme TE à RJ)'),
                'rk': L('Charges de personnel'),
                'xd': L("EXCÉDENT BRUT D'EXPLOITATION (XC+RK)"),
                'tj': L("Reprises d'amortissements, provisions et dépréciations"),
                'rl': L('Dotations aux amortissements, provisions et dépréciations'),
                'xe': L("RÉSULTAT D'EXPLOITATION (XD+TJ+RL)"),
                'tk': L('Revenus financiers et assimilés'),
                'rm': L('Frais financiers et charges assimilées'),
                'xf': L('RÉSULTAT FINANCIER'),
                'xg': L('RÉSULTAT DES ACTIVITÉS ORDINAIRES (XE+XF)'),
                'tn': L("Produits des cessions d'immobilisations"),
                'to': L('Autres Produits HAO'),
                'ro': L("Valeurs comptables des cessions d'immobilisations"),
                'rp': L('Autres Charges HAO'),
                'xh': L('RÉSULTAT HORS ACTIVITÉS ORDINAIRES'),
                'rq': L('Participation des travailleurs'),
                'rs': L('Impôts sur le résultat'),
                'xi': L('RÉSULTAT NET (XG+XH-RQ-RS)'),
            },
            'TA': {'n': ta,  'n1': ta1},
            'RA': {'n': ra,  'n1': ra1},
            'RB': {'n': rb,  'n1': rb1},
            'XA': {'n': xa,  'n1': xa1},
            'TB': {'n': tb,  'n1': 0},
            'TC': {'n': tc,  'n1': tc1},
            'TD': {'n': td,  'n1': 0},
            'XB': {'n': xb,  'n1': xb1},
            'TE': {'n': te,  'n1': 0},
            'TF': {'n': tf,  'n1': 0},
            'TG': {'n': tg,  'n1': 0},
            'TH': {'n': th,  'n1': 0},
            'TI': {'n': ti,  'n1': 0},
            'RC': {'n': rc,  'n1': 0},
            'RD': {'n': rd,  'n1': 0},
            'RE': {'n': re,  'n1': 0},
            'RF': {'n': rf,  'n1': 0},
            'RG': {'n': rg,  'n1': rg1},
            'RH': {'n': rh,  'n1': rh1},
            'RI': {'n': ri,  'n1': ri1},
            'RJ': {'n': rj,  'n1': rj1},
            'XC': {'n': xc,  'n1': xc1},
            'RK': {'n': rk,  'n1': rk1},
            'XD': {'n': xd,  'n1': xd1},
            'TJ': {'n': tj,  'n1': 0},
            'RL': {'n': rl,  'n1': rl1},
            'XE': {'n': xe,  'n1': xe1},
            'TK': {'n': tk,  'n1': tk1},
            'TL': {'n': tl,  'n1': 0},
            'TM': {'n': tm,  'n1': 0},
            'RM': {'n': rm,  'n1': rm1},
            'RN': {'n': rn,  'n1': 0},
            'XF': {'n': xf,  'n1': 0},
            'XG': {'n': xg,  'n1': xg1},
            'TN': {'n': tn,  'n1': 0},
            'TO': {'n': to,  'n1': 0},
            'RO': {'n': ro,  'n1': 0},
            'RP': {'n': rp,  'n1': 0},
            'XH': {'n': xh,  'n1': 0},
            'RQ': {'n': rq,  'n1': 0},
            'RS': {'n': rs,  'n1': rs1},
            'XI': {'n': xi,  'n1': xi1},
        }

    # -------------------------------------------------------
    # TABLEAU DES FLUX DE TRÉSORERIE SYSCOHADA
    # -------------------------------------------------------
    def get_flux_tresorerie_data(self):
        cid  = self.company_id.id
        df   = self.date_debut
        dt   = self.date_fin
        dt1  = datetime.date(dt.year - 1, 12, 31)

        def p(pr): return self._periode(pr, df, dt, cid,  1)
        def c(pr): return self._periode(pr, df, dt, cid, -1)

        za = self._actif(TRESO_ACTIF_ALL, dt1, cid)

        # CAFG
        resultat = p(['7']) - c(['6'])
        dotations = c(['68', '69'])
        reprises  = p(['78', '79'])
        fa = resultat + dotations - reprises

        fb = 0  # Variation actif HAO (simplifié)

        s_n  = lambda pr: self._actif(pr, dt,  cid)
        s_n1 = lambda pr: self._actif(pr, dt1, cid)

        fc = -(s_n(['31','32','33','34','35','36','37','38']) - s_n1(['31','32','33','34','35','36','37','38']))
        fd = -(max(s_n(['411','412','413','42','43','44','46','47']), 0) - max(s_n1(['411','412','413','42','43','44','46','47']), 0))
        fe =  (max(-s_n(['401','402','403','404','431','432','433','441','442','443']), 0) - max(-s_n1(['401','402','403','404','431','432','433','441','442','443']), 0))
        zb = fa + fb + fc + fd + fe

        ff = -c(['201','202','203','21'])
        fg = -c(['22','23','24'])
        fh = -c(['26','27'])
        fi =  p(['82'])
        fj =  p(['83'])
        zc = ff + fg + fh + fi + fj

        fk_n = self._passif(['1011','1012','1013'], dt,  cid)
        fk_n1= self._passif(['1011','1012','1013'], dt1, cid)
        fk   = max(fk_n - fk_n1, 0)
        fl   = p(['14'])
        fm   = -max(fk_n1 - fk_n, 0)
        fn   = -c(['461','462','463'])
        zd   = fk + fl + fm + fn

        fo_n = self._passif(['161','162','163','164'], dt,  cid)
        fo_n1= self._passif(['161','162','163','164'], dt1, cid)
        fo   = max(fo_n - fo_n1, 0)
        fp   = p(['17'])
        fq   = -max(fo_n1 - fo_n, 0)
        ze   = fo + fp + fq

        zf = zd + ze
        zg = zb + zc + zf
        zh = za + zg

        za1 = self._actif(TRESO_ACTIF_ALL, datetime.date(dt.year - 2, 12, 31), cid)

        L = self._lbl
        return {
            '_lbl': {
                'titre':  L('TABLEAU DES FLUX DE TRÉSORERIE SYSCOHADA - SYSTÈME NORMAL'),
                'za': L('Trésorerie nette au 1er janvier (Trésorerie actif N-1 - Trésorerie passif N-1)'),
                'ops': L('Flux de trésorerie provenant des activités opérationnelles'),
                'fa': L("Capacité d'Autofinancement Globale (CAFG)"),
                'fb': L("Variation d'actif circulant HAO"),
                'fc': L('Variation des stocks'),
                'fd': L('Variation des créances'),
                'fe': L('Variation du passif circulant'),
                'zb': L('Flux de trésorerie provenant des activités opérationnelles (FA à FE)'),
                'inv': L("Flux de trésorerie provenant des activités d'investissements"),
                'ff': L("Décaissements liés aux acquisitions d'immobilisations incorporelles"),
                'fg': L("Décaissements liés aux acquisitions d'immobilisations corporelles"),
                'fh': L("Décaissements liés aux acquisitions d'immobilisations financières"),
                'fi': L("Encaissements liés aux cessions d'immobilisations incorporelles et corporelles"),
                'fj': L("Encaissements liés aux cessions d'immobilisations financières"),
                'zc': L("Flux de trésorerie provenant des activités d'investissement (FF à FJ)"),
                'fin': L('Flux de trésorerie provenant des activités de financement'),
                'kp':  L('Flux de trésorerie provenant du financement par les capitaux propres'),
                'fk': L('Augmentations de capital par apports nouveaux'),
                'fl': L("Subventions d'investissement reçues"),
                'fm': L('Prélèvements sur le capital'),
                'fn': L('Dividendes versés'),
                'zd': L('Flux de trésorerie provenant des capitaux propres (FK à FN)'),
                'ke': L('Flux de trésorerie provenant du financement par les capitaux étrangers'),
                'fo': L('Emprunts'),
                'fp': L('Autres dettes financières diverses'),
                'fq': L('Remboursements des emprunts et autres dettes financières'),
                'ze': L('Flux de trésorerie provenant des capitaux étrangers (FO à FQ)'),
                'zf': L('Flux de trésorerie provenant des activités de financement (ZD+ZE)'),
                'zg': L('VARIATION DE LA TRÉSORERIE NETTE DE LA PÉRIODE (ZB+ZC+ZF)'),
                'zh': L('Trésorerie nette au 31 Décembre (ZA+ZG)'),
            },
            'ZA': {'n': za,  'n1': za1},
            'FA': {'n': fa,  'n1': 0},
            'FB': {'n': fb,  'n1': 0},
            'FC': {'n': fc,  'n1': 0},
            'FD': {'n': fd,  'n1': 0},
            'FE': {'n': fe,  'n1': 0},
            'ZB': {'n': zb,  'n1': 0},
            'FF': {'n': ff,  'n1': 0},
            'FG': {'n': fg,  'n1': 0},
            'FH': {'n': fh,  'n1': 0},
            'FI': {'n': fi,  'n1': 0},
            'FJ': {'n': fj,  'n1': 0},
            'ZC': {'n': zc,  'n1': 0},
            'FK': {'n': fk,  'n1': 0},
            'FL': {'n': fl,  'n1': 0},
            'FM': {'n': fm,  'n1': 0},
            'FN': {'n': fn,  'n1': 0},
            'ZD': {'n': zd,  'n1': 0},
            'FO': {'n': fo,  'n1': 0},
            'FP': {'n': fp,  'n1': 0},
            'FQ': {'n': fq,  'n1': 0},
            'ZE': {'n': ze,  'n1': 0},
            'ZF': {'n': zf,  'n1': 0},
            'ZG': {'n': zg,  'n1': 0},
            'ZH': {'n': zh,  'n1': 0},
        }

    # -------------------------------------------------------
    # HELPERS EXCEL
    # -------------------------------------------------------
    def _excel_download(self, wb, filename):
        """Sauvegarde le workbook en pièce jointe et retourne l'action de téléchargement."""
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        attachment = self.env['ir.attachment'].create({
            'name': filename,
            'type': 'binary',
            'datas': base64.b64encode(buf.read()),
            'mimetype': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        })
        return {
            'type': 'ir.actions.act_url',
            'url': '/web/content/%d?download=true' % attachment.id,
            'target': 'self',
        }

    def _xl_entete(self, ws, nb_cols, titre_box, titre_centre):
        """
        Génère l'en-tête société identique au PDF (4 lignes infos + séparateur + titre).
        nb_cols     : nombre total de colonnes du tableau (ex: 12 pour le bilan)
        titre_box   : texte du cadre en haut à droite (ex: 'BILAN SYSTEME NORMAL\nPAGE 1/1')
        titre_centre: titre centré sous l'en-tête (ex: 'BILAN')
        Retourne le numéro de la prochaine ligne disponible.
        """
        co = self.company_id
        thin_b = Side(style='thin', color='000000')
        box_border = Border(left=thin_b, right=thin_b, top=thin_b, bottom=thin_b)

        def hc(r, c, v='', bold=False, end_col=None):
            ec = end_col if (end_col and end_col > c) else c
            if ec > c:
                ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=ec)
            cl = ws.cell(row=r, column=c, value=v)
            cl.font = Font(bold=bold, size=9)
            cl.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
            return cl

        # ── Cadre droit : 3 dernières colonnes, lignes 1-2 ────────
        box_start = nb_cols - 2
        ws.merge_cells(start_row=1, start_column=box_start, end_row=2, end_column=nb_cols)
        box_cell = ws.cell(row=1, column=box_start, value=titre_box)
        box_cell.font = Font(bold=True, size=10)
        box_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        for rr in range(1, 3):
            for cc in range(box_start, nb_cols + 1):
                ws.cell(row=rr, column=cc).border = box_border

        content_end = box_start - 1  # dernière colonne de contenu

        if nb_cols >= 10:
            # Layout complet pour nb_cols=12 : miroir exact du PDF
            # Ligne 1 : label (cols 1-3) | Nom société (cols 4-content_end)
            hc(1, 1, "Dénomination sociale de l'entité :", bold=True, end_col=3)
            hc(1, 4, co.name, bold=True, end_col=content_end)

            # Ligne 2 : Adresse (1-2) | Rue (3-6) | Sigle usuel (7) | Nom sigle (8-content_end)
            hc(2, 1, 'Adresse :', bold=True, end_col=2)
            hc(2, 3, co.street or '', end_col=6)
            hc(2, 7, 'Sigle usuel :', bold=True)
            hc(2, 8, co.name, bold=True, end_col=content_end)

            # Ligne 3 : IFU (1-2) | VAT (3-4) | Exercice (5-6) | Date (7) | Durée+val (8-content_end)
            hc(3, 1, 'N° IFU du contribuable :', bold=True, end_col=2)
            hc(3, 3, co.vat or '', bold=True, end_col=4)
            hc(3, 5, 'Exercice clos le :', bold=True, end_col=6)
            hc(3, 7, self.date_fin.strftime('%d/%m/%Y'), bold=True)
            hc(3, 8, 'Durée (en mois) : 12', bold=True, end_col=content_end)

            # Ligne 4 : NES label (1-2) | Registre (3-content_end)
            hc(4, 1, 'N° de télédéclarant (NES) :', bold=True, end_col=2)
            hc(4, 3, co.company_registry or '', end_col=content_end)
        else:
            # Layout simplifié pour tableaux étroits (nb_cols 4-5)
            hc(1, 1, "Dénomination : " + co.name, bold=True, end_col=content_end)
            hc(2, 1, 'Adresse : ' + (co.street or ''), end_col=content_end)
            hc(3, 1, 'N° IFU : ' + (co.vat or '') + '   Exercice : ' + self.date_fin.strftime('%d/%m/%Y'), bold=True, end_col=content_end)
            hc(4, 1, 'N° NES : ' + (co.company_registry or ''), end_col=content_end)

        # ── Ligne 5 : séparateur vide ──────────────────────────────
        ws.row_dimensions[5].height = 5

        # ── Ligne 6 : Titre centré ─────────────────────────────────
        ws.merge_cells(start_row=6, start_column=1, end_row=6, end_column=nb_cols)
        title = ws.cell(row=6, column=1, value=titre_centre)
        title.font = Font(bold=True, size=13, color='006600')
        title.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[6].height = 20

        for r in range(1, 5):
            ws.row_dimensions[r].height = 18

        return 7  # prochaine ligne disponible

    # -------------------------------------------------------
    # EXPORT EXCEL BILAN
    # -------------------------------------------------------
    def action_exporter_bilan_excel(self):
        b = self.get_bilan_data()
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Bilan'

        thin = Side(style='thin', color='AAAAAA')
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        num_fmt = '#,##0'

        def hdr_fill():  return PatternFill('solid', fgColor='DAE3F3')
        def sec_fill():  return PatternFill('solid', fgColor='E7E6E6')
        def tot_fill():  return PatternFill('solid', fgColor='D9D9D9')

        def cell(r, c, v='', bold=False, fill=None, align='left', num=False):
            cl = ws.cell(row=r, column=c, value=v)
            cl.font = Font(bold=bold, size=9)
            cl.border = border
            if fill:
                cl.fill = fill
            if num:
                cl.alignment = Alignment(horizontal='right', vertical='center')
                if v not in (None, '', 0):
                    cl.number_format = num_fmt
            else:
                cl.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
            return cl

        def n(key, field='n'):
            v = b.get(key, {}).get(field, 0)
            return v if v else None

        # ── Largeurs colonnes ──────────────────────────────────
        ws.column_dimensions['A'].width = 5
        ws.column_dimensions['B'].width = 38
        ws.column_dimensions['C'].width = 5
        ws.column_dimensions['D'].width = 14
        ws.column_dimensions['E'].width = 14
        ws.column_dimensions['F'].width = 14
        ws.column_dimensions['G'].width = 14
        ws.column_dimensions['H'].width = 5
        ws.column_dimensions['I'].width = 38
        ws.column_dimensions['J'].width = 5
        ws.column_dimensions['K'].width = 14
        ws.column_dimensions['L'].width = 14

        # ── En-tête société (style PDF) ────────────────────────
        r = self._xl_entete(ws, 12, 'BILAN SYSTEME NORMAL\nPAGE 1/1', 'BILAN')

        # ── En-têtes colonnes (3 lignes comme dans le PDF) ────────
        fill_h = hdr_fill()

        # Appliquer fill + border sur les 3 lignes d'en-tête
        for ri in range(r, r + 3):
            for ci in range(1, 13):
                cell(ri, ci, '', bold=True, fill=fill_h, align='center')

        def mhdr(r1, c1, r2, c2, txt):
            """Merge + écrire le texte centré avec style en-tête."""
            if r1 != r2 or c1 != c2:
                ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
            cl = ws.cell(row=r1, column=c1, value=txt)
            cl.font = Font(bold=True, size=9)
            cl.fill = fill_h
            cl.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        # Cols REF/ACTIF/NOTE/REF/PASSIF/NOTE : rowspan 3
        for ci, txt in [(1,'REF'),(2,'ACTIF'),(3,'NOTE'),(8,'REF'),(9,'PASSIF'),(10,'NOTE')]:
            mhdr(r, ci, r+2, ci, txt)

        # "EXERCICE au 31/12/ N" : colspan 3, rowspan 2 (cols 4-6)
        mhdr(r, 4, r+1, 6, 'EXERCICE au 31/12/ N')

        # "EXERCICE AU 31/12/N-1" actif : rowspan 2 (col 7)
        mhdr(r, 7, r+1, 7, 'EXERCICE AU\n31/12/N-1')

        # Passif : "EXERCICE AU 31/12/N" rowspan 2 (col 11)
        mhdr(r, 11, r+1, 11, 'EXERCICE AU\n31/12/N')

        # Passif : "EXERCICE AU 31/12/N-1" rowspan 2 (col 12)
        mhdr(r, 12, r+1, 12, 'EXERCICE AU\n31/12/N-1')

        # Ligne 3 : sous-en-têtes BRUT / AMORT et DEPREC. / NET / NET
        for ci, txt in [(4,'BRUT'),(5,'AMORT et\nDEPREC.'),(6,'NET'),(7,'NET'),(11,'NET'),(12,'NET')]:
            cl = ws.cell(row=r+2, column=ci, value=txt)
            cl.font = Font(bold=True, size=9)
            cl.fill = fill_h
            cl.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        ws.row_dimensions[r].height   = 25
        ws.row_dimensions[r+1].height = 10
        ws.row_dimensions[r+2].height = 25

        # ── Données (ACTIF gauche / PASSIF droite) ─────────────
        # Chaque tuple : (ref_a, lib_a, note_a, brut_a, amort_a, ref_p, lib_p, note_p, style)
        # style: 'nor','sec','tot'
        ROWS = [
            ('AD','IMMOBILISATIONS INCORPORELLES',          '3',  'AD',True,  'CA','Capital',                                          '13', 'sec'),
            ('AE','  Frais de développement et de prosp.',  '',   'AE',False, 'CB','Apporteurs, capital non appelé (-)',               '13', 'nor'),
            ('AF','  Brevets, licences, logiciels',         '',   'AF',False, 'CD','Primes liées au capital social',                   '14', 'nor'),
            ('AG','  Fonds commercial et droit au bail',    '',   'AG',False, 'CE','Écarts de réévaluation',                          '3e', 'nor'),
            ('AH','  Autres immobilisations incorporelles', '',   'AH',False, 'CF','Réserves indisponibles',                          '14', 'nor'),
            ('AI','IMMOBILISATIONS CORPORELLES',            '3',  'AI',True,  'CG','Réserves libres',                                 '14', 'sec'),
            ('AJ','  Terrains',                             '',   'AJ',False, 'CH','Report à nouveau (+ ou -)',                       '14', 'nor'),
            ('AK','  Bâtiments',                            '',   'AK',False, 'CJ',"Résultat net de l'exercice",                      '',   'nor'),
            ('AL','  Aménagements, agencements et install.','',   'AL',False, 'CL',"Subventions d'investissement",                   '15', 'nor'),
            ('AM','  Matériel, mobilier et actifs biol.',   '',   'AM',False, 'CM','Provisions réglementées',                         '15', 'nor'),
            ('AN','  Matériel de transport',                '',   'AN',False, 'CP','TOTAL CAPITAUX PROPRES ET RESSOURCES ASSIM.',     '',   'tot'),
            ('AP','Avances et acomptes versés sur immo.',   '3',  'AP',False, 'DA','Emprunts et dettes financières diverses',         '16', 'nor'),
            ('AQ','IMMOBILISATIONS FINANCIÈRES',            '4',  'AQ',True,  'DB','Dettes de location-acquisition',                  '16', 'sec'),
            ('AR','  Titres de participation',              '',   'AR',False, 'DC','Provisions pour risques et charges',              '16', 'nor'),
            ('AS','  Autres immobilisations financières',   '',   'AS',False, 'DD','TOTAL DETTES FINANCIÈRES ET RESS. ASSIM.',        '',   'tot'),
            ('AZ','TOTAL ACTIF IMMOBILISÉ',                 '',   'AZ',False, 'DF','TOTAL RESSOURCES STABLES',                        '',   'tot'),
            ('BA','Actif circulant HAO',                    '5',  'BA',False, 'DH','Dettes circulantes HAO',                          '5',  'nor'),
            ('BB','STOCKS ET ENCOURS',                      '6',  'BB',False, 'DI','Clients, avances reçues',                        '7',  'sec'),
            ('BG','CRÉANCES ET EMPLOIS ASSIMILÉS',          '',   'BG',False, 'DJ',"Fournisseurs d'exploitation",                    '17', 'sec'),
            ('BH','  Fournisseurs, avances versées',        '17', 'BH',False, 'DK','Dettes fiscales et sociales',                    '18', 'nor'),
            ('BI','  Clients',                              '7',  'BI',False, 'DM','Autres dettes',                                   '19', 'nor'),
            ('BJ','  Autres créances',                     '8',  'BJ',False, 'DN','Provisions pour risques et charges CT',           '19', 'nor'),
            ('BK','TOTAL ACTIF CIRCULANT',                  '',   'BK',False, 'DP','TOTAL PASSIF CIRCULANT',                          '',   'tot'),
            ('BQ','Titres de placement',                    '9',  'BQ',False, None, '',                                               '',   'nor'),
            ('BR','Valeurs à encaisser',                   '10', 'BR',False, 'DQ',"Banques, crédits d'escompte",                    '20', 'nor'),
            ('BS','Banques, chèques postaux, caisse',       '11', 'BS',False, 'DR','Banques, établissements fin. et crédits trés.',  '20', 'nor'),
            ('BT','TOTAL TRÉSORERIE-ACTIF',                '',   'BT',False, 'DT','TOTAL TRÉSORERIE-PASSIF',                         '',   'tot'),
            ('BU','Écart de conversion-Actif',             '12', None,False, 'DV','Écart de conversion-Passif',                    '12', 'nor'),
            ('BZ','TOTAL GÉNÉRAL',                          '',   'BZ',False, 'DZ','TOTAL GÉNÉRAL',                                   '',   'tot'),
        ]

        r += 3  # ligne de données après les 3 lignes d'en-tête colonnes
        for row_def in ROWS:
            ref_a, lib_a, note_a, key_a, has_amort, ref_p, lib_p, note_p, sty = row_def
            fill = sec_fill() if sty == 'sec' else (tot_fill() if sty == 'tot' else None)
            bold = sty in ('sec', 'tot')

            # Actif
            cell(r, 1, ref_a,  bold=bold, fill=fill, align='center')
            cell(r, 2, lib_a,  bold=bold, fill=fill)
            cell(r, 3, note_a, bold=bold, fill=fill, align='center')
            if key_a and key_a in ('AZ', 'BK', 'BT', 'BZ'):
                cell(r, 4, None, fill=fill, num=True)
                cell(r, 5, None, fill=fill, num=True)
            elif key_a:
                brut_v = b.get(key_a, {}).get('brut', None)
                cell(r, 4, brut_v if brut_v else None, bold=bold, fill=fill, num=True)
                if has_amort:
                    amort_v = b.get(key_a, {}).get('amort', 0)
                    cell(r, 5, (-amort_v) if amort_v else None, bold=bold, fill=fill, num=True)
                else:
                    cell(r, 5, None, bold=bold, fill=fill, num=True)
            else:
                cell(r, 4, None, fill=fill, num=True)
                cell(r, 5, None, fill=fill, num=True)
            cell(r, 6, n(key_a) if key_a else None, bold=bold, fill=fill, num=True)
            cell(r, 7, n(key_a, 'n1') if key_a else None, bold=bold, fill=fill, num=True)

            # Passif
            cell(r, 8,  ref_p or '',  bold=bold, fill=fill, align='center')
            cell(r, 9,  lib_p,        bold=bold, fill=fill)
            cell(r, 10, note_p,       bold=bold, fill=fill, align='center')
            cell(r, 11, n(ref_p) if ref_p else None, bold=bold, fill=fill, num=True)
            cell(r, 12, n(ref_p, 'n1') if ref_p else None, bold=bold, fill=fill, num=True)

            ws.row_dimensions[r].height = 15
            r += 1

        filename = 'Bilan_{}_{}.xlsx'.format(
            self.company_id.name.replace(' ', '_'), self.date_fin.strftime('%Y%m%d'))
        return self._excel_download(wb, filename)

    # -------------------------------------------------------
    # EXPORT EXCEL COMPTE DE RÉSULTAT
    # -------------------------------------------------------
    def action_exporter_compte_resultat_excel(self):
        cr = self.get_compte_resultat_data()
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Compte de Résultat'

        thin = Side(style='thin', color='AAAAAA')
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        num_fmt = '#,##0'

        def hdr_fill(): return PatternFill('solid', fgColor='DAE3F3')
        def tot_fill(): return PatternFill('solid', fgColor='D9D9D9')

        def cell(r, c, v='', bold=False, fill=None, align='left', num=False):
            cl = ws.cell(row=r, column=c, value=v)
            cl.font = Font(bold=bold, size=9)
            cl.border = border
            if fill:
                cl.fill = fill
            if num:
                cl.alignment = Alignment(horizontal='right', vertical='center')
                if v not in (None, '', 0):
                    cl.number_format = num_fmt
            else:
                cl.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
            return cl

        def n(key, field='n'):
            v = cr.get(key, {}).get(field, 0)
            return v if v else None

        ws.column_dimensions['A'].width = 5
        ws.column_dimensions['B'].width = 55
        ws.column_dimensions['C'].width = 6
        ws.column_dimensions['D'].width = 18
        ws.column_dimensions['E'].width = 18

        # ── En-tête société (style PDF) ────────────────────────
        r = self._xl_entete(ws, 5, 'COMPTE DE RÉSULTAT\nSYSTEME NORMAL\nPAGE 1/1', 'COMPTE DE RÉSULTAT')

        # ── En-têtes colonnes (2 lignes comme dans le PDF) ────────
        fill_h = hdr_fill()

        # Appliquer fill + border sur les 2 lignes d'en-tête
        for ri in range(r, r + 2):
            for ci in range(1, 6):
                cell(ri, ci, '', bold=True, fill=fill_h, align='center')

        def mhdr(r1, c1, r2, c2, txt):
            if r1 != r2 or c1 != c2:
                ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
            cl = ws.cell(row=r1, column=c1, value=txt)
            cl.font = Font(bold=True, size=9)
            cl.fill = fill_h
            cl.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        # REF, LIBELLÉ, NOTE : rowspan=2
        for ci, txt in [(1,'REF'), (2,'LIBELLÉS'), (3,'NOTE')]:
            mhdr(r, ci, r+1, ci, txt)

        # EXERCICE AU 31/12/N et EXERCICE AU 31/12/N-1 : ligne 1 seulement
        mhdr(r, 4, r, 4, 'EXERCICE AU\n31/12/N')
        mhdr(r, 5, r, 5, 'EXERCICE AU\n31/12/N-1')

        # Ligne 2 : NET sous chaque exercice
        for ci in [4, 5]:
            cl = ws.cell(row=r+1, column=ci, value='NET')
            cl.font = Font(bold=True, size=9)
            cl.fill = fill_h
            cl.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)

        ws.row_dimensions[r].height   = 25
        ws.row_dimensions[r+1].height = 15

        ROWS = [
            ('TA','Ventes de marchandises',                                    '','nor'),
            ('RA','Achats de marchandises',                                    '','nor'),
            ('RB','Variation de stocks de marchandises',                       '','nor'),
            ('XA','MARGE COMMERCIALE (TA+RA+RB)',                              '','tot'),
            ('TB','Ventes de produits fabriqués',                              '','nor'),
            ('TC','Travaux, services vendus',                                  '','nor'),
            ('TD','Produits accessoires',                                      '','nor'),
            ('XB',"CHIFFRE D'AFFAIRES (A+B+C+D)",                            '','tot'),
            ('TE','Production stockée (ou déstockage)',                       '','nor'),
            ('TF','Production immobilisée',                                    '','nor'),
            ('TG',"Subventions d'exploitation",                               '','nor'),
            ('TH','Autres produits',                                           '','nor'),
            ('TI',"Transferts de charges d'exploitation",                     '','nor'),
            ('RC','Achats de matières premières et fournitures liées',         '','nor'),
            ('RD','Variation de stocks de matières premières',                 '','nor'),
            ('RE','Autres achats',                                             '','nor'),
            ('RF',"Variation de stocks d'autres approvisionnements",          '','nor'),
            ('RG','Transports',                                                '','nor'),
            ('RH','Services extérieurs',                                      '','nor'),
            ('RI','Impôts et taxes',                                           '','nor'),
            ('RJ','Autres charges',                                            '','nor'),
            ('XC','VALEUR AJOUTÉE (XB+RA+RB+somme TE à RJ)',                  '','tot'),
            ('RK','Charges de personnel',                                      '','nor'),
            ('XD',"EXCÉDENT BRUT D'EXPLOITATION (XC+RK)",                    '','tot'),
            ('TJ',"Reprises d'amortissements, provisions et dépréciations",  '','nor'),
            ('RL','Dotations aux amortissements, provisions et dépréciations','','nor'),
            ('XE',"RÉSULTAT D'EXPLOITATION (XD+TJ+RL)",                      '','tot'),
            ('TK','Revenus financiers et assimilés',                                    '','nor'),
            ('TL','Reprises de provisions et dépréciations financières',              '','nor'),
            ('TM','Transferts de charges financières',                                '','nor'),
            ('RM','Frais financiers et charges assimilées',                           '','nor'),
            ('RN','Dotations aux provisions et dépréciations financières',            '','nor'),
            ('XF','RÉSULTAT FINANCIER',                                               '','tot'),
            ('XG','RÉSULTAT DES ACTIVITÉS ORDINAIRES (XE+XF)',                '','tot'),
            ('TN',"Produits des cessions d'immobilisations",                 '','nor'),
            ('TO','Autres Produits HAO',                                       '','nor'),
            ('RO',"Valeurs comptables des cessions d'immobilisations",        '','nor'),
            ('RP','Autres Charges HAO',                                        '','nor'),
            ('XH','RÉSULTAT HORS ACTIVITÉS ORDINAIRES',                       '','tot'),
            ('RQ','Participation des travailleurs',                            '','nor'),
            ('RS','Impôts sur le résultat',                                    '','nor'),
            ('XI','RÉSULTAT NET (XG+XH-RQ-RS)',                               '','tot'),
        ]

        r += 2  # ligne de données après les 2 lignes d'en-tête colonnes
        for ref, lib, note, sty in ROWS:
            fill = tot_fill() if sty == 'tot' else None
            bold = sty == 'tot'
            cell(r, 1, ref,     bold=bold, fill=fill, align='center')
            cell(r, 2, lib,     bold=bold, fill=fill)
            cell(r, 3, note,    bold=bold, fill=fill, align='center')
            cell(r, 4, n(ref),  bold=bold, fill=fill, num=True)
            cell(r, 5, n(ref, 'n1'), bold=bold, fill=fill, num=True)
            ws.row_dimensions[r].height = 15
            r += 1

        filename = 'CompteResultat_{}_{}.xlsx'.format(
            self.company_id.name.replace(' ', '_'), self.date_fin.strftime('%Y%m%d'))
        return self._excel_download(wb, filename)

    # -------------------------------------------------------
    # EXPORT EXCEL FLUX DE TRÉSORERIE
    # -------------------------------------------------------
    def action_exporter_flux_tresorerie_excel(self):
        flux = self.get_flux_tresorerie_data()
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Flux de Trésorerie'

        thin = Side(style='thin', color='AAAAAA')
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        num_fmt = '#,##0'

        def hdr_fill():  return PatternFill('solid', fgColor='DAE3F3')
        def sec_fill():  return PatternFill('solid', fgColor='E7E6E6')
        def tot_fill():  return PatternFill('solid', fgColor='D9D9D9')

        def cell(r, c, v='', bold=False, fill=None, align='left', num=False):
            cl = ws.cell(row=r, column=c, value=v)
            cl.font = Font(bold=bold, size=9)
            cl.border = border
            if fill:
                cl.fill = fill
            if num:
                cl.alignment = Alignment(horizontal='right', vertical='center')
                if v not in (None, '', 0):
                    cl.number_format = num_fmt
            else:
                cl.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
            return cl

        def n(key):
            v = flux.get(key, {}).get('n', 0)
            return v if v else None

        ws.column_dimensions['A'].width = 5
        ws.column_dimensions['B'].width = 60
        ws.column_dimensions['C'].width = 5
        ws.column_dimensions['D'].width = 8
        ws.column_dimensions['E'].width = 18
        ws.column_dimensions['F'].width = 18

        # ── En-tête société (style PDF) ────────────────────────
        r = self._xl_entete(ws, 6, 'FLUX DE TRÉSORERIE\nSYSTEME NORMAL\nPAGE 1/1', 'TABLEAU DES FLUX DE TRÉSORERIE')

        # ── En-têtes colonnes (2 lignes comme dans le PDF) ────────
        fill_h = hdr_fill()
        for ri in range(r, r + 2):
            for ci in range(1, 7):
                cell(ri, ci, '', bold=True, fill=fill_h, align='center')

        def mhdr(r1, c1, r2, c2, txt):
            if r1 != r2 or c1 != c2:
                ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
            cl = ws.cell(row=r1, column=c1, value=txt)
            cl.font = Font(bold=True, size=9)
            cl.fill = fill_h
            cl.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        # REF, LIBELLÉS, lettre, NOTE : rowspan=2
        for ci, txt in [(1,'REF'), (2,'LIBELLÉS'), (3,''), (4,'NOTE')]:
            mhdr(r, ci, r+1, ci, txt)

        # EXERCICE N et EXERCICE N-1 : ligne 1
        mhdr(r, 5, r, 5, 'EXERCICE')
        mhdr(r, 6, r, 6, 'EXERCICE')

        # Ligne 2 : N et N-1
        for ci, txt in [(5, 'N'), (6, 'N-1')]:
            cl = ws.cell(row=r+1, column=ci, value=txt)
            cl.font = Font(bold=True, size=9)
            cl.fill = fill_h
            cl.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)

        ws.row_dimensions[r].height   = 25
        ws.row_dimensions[r+1].height = 15

        # (ref, libellé, lettre_section, style)
        ROWS = [
            ('ZA', "Trésorerie nette au 1er janvier",                                          'A',  'tot'),
            (None, "Flux de trésorerie des activités opérationnelles",                         '',   'sec'),
            ('FA', "Capacité d'Autofinancement Globale (CAFG)",                                '',   'nor'),
            ('FB', "Variation d'actif circulant HAO",                                          '',   'nor'),
            ('FC', 'Variation des stocks',                                                      '',   'nor'),
            ('FD', 'Variation des créances',                                                   '',   'nor'),
            ('FE', 'Variation du passif circulant',                                             '',   'nor'),
            ('ZB', 'Flux de trésorerie des activités opérationnelles (FA à FE)',               'B',  'tot'),
            (None, "Flux de trésorerie des activités d'investissements",                       '',   'sec'),
            ('FF', "Décaissements liés aux acquisitions d'immo. incorporelles",               '',   'nor'),
            ('FG', "Décaissements liés aux acquisitions d'immo. corporelles",                 '',   'nor'),
            ('FH', "Décaissements liés aux acquisitions d'immo. financières",                 '',   'nor'),
            ('FI', "Encaissements liés aux cessions d'immo. incorporelles et corporelles",    '',   'nor'),
            ('FJ', "Encaissements liés aux cessions d'immo. financières",                     '',   'nor'),
            ('ZC', "Flux de trésorerie des activités d'investissement (FF à FJ)",             'C',  'tot'),
            (None, 'Flux de trésorerie des activités de financement',                          '',   'sec'),
            (None, 'Financement par les capitaux propres',                                     '',   'nor'),
            ('FK', 'Augmentations de capital par apports nouveaux',                            '',   'nor'),
            ('FL', "Subventions d'investissement reçues",                                     '',   'nor'),
            ('FM', 'Prélèvements sur le capital',                                              '',   'nor'),
            ('FN', 'Dividendes versés',                                                        '',   'nor'),
            ('ZD', 'Flux de trésorerie des capitaux propres (FK à FN)',                       'D',  'tot'),
            (None, 'Financement par les capitaux étrangers',                                   '',   'nor'),
            ('FO', 'Emprunts',                                                                  '',   'nor'),
            ('FP', 'Autres dettes financières diverses',                                       '',   'nor'),
            ('FQ', 'Remboursements des emprunts et autres dettes financières',                 '',   'nor'),
            ('ZE', 'Flux de trésorerie des capitaux étrangers (FO à FQ)',                     'E',  'tot'),
            ('ZF', 'Flux de trésorerie des activités de financement (ZD+ZE)',                 'F',  'tot'),
            ('ZG', 'VARIATION DE LA TRÉSORERIE NETTE DE LA PÉRIODE (ZB+ZC+ZF)',              'G',  'tot'),
            ('ZH', 'Trésorerie nette au 31 Décembre (ZA+ZG)',                                 'ZH', 'tot'),
        ]

        r += 2  # ligne de données après les 2 lignes d'en-tête
        for ref, lib, lettre, sty in ROWS:
            fill = sec_fill() if sty == 'sec' else (tot_fill() if sty == 'tot' else None)
            bold = sty in ('sec', 'tot')
            if sty == 'sec' or (ref is None and sty == 'nor'):
                # Ligne section/sous-section : merge toutes les colonnes
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
                cell(r, 1, lib, bold=bold, fill=fill)
                for ci in range(2, 7):
                    cl = ws.cell(row=r, column=ci)
                    cl.border = border
                    if fill:
                        cl.fill = fill
            else:
                cell(r, 1, ref or '',   bold=bold, fill=fill, align='center')
                cell(r, 2, lib,         bold=bold, fill=fill)
                cell(r, 3, lettre,      bold=bold, fill=fill, align='center')
                cell(r, 4, '',          bold=bold, fill=fill, align='center')
                cell(r, 5, n(ref) if ref else None,                        bold=bold, fill=fill, num=True)
                cell(r, 6, flux.get(ref, {}).get('n1') if ref else None,   bold=bold, fill=fill, num=True)
            ws.row_dimensions[r].height = 15
            r += 1

        filename = 'FluxTresorerie_{}_{}.xlsx'.format(
            self.company_id.name.replace(' ', '_'), self.date_fin.strftime('%Y%m%d'))
        return self._excel_download(wb, filename)

    def action_imprimer_bilan(self):
        return self.env.ref('liceli_etats_financiers.action_report_liceli_bilan').report_action(self)

    def action_imprimer_compte_resultat(self):
        return self.env.ref('liceli_etats_financiers.action_report_liceli_compte_resultat').report_action(self)

    def action_imprimer_flux_tresorerie(self):
        return self.env.ref('liceli_etats_financiers.action_report_liceli_flux_tresorerie').report_action(self)
