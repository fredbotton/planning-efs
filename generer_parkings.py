#!/usr/bin/env python3
"""
Génère le planning des parkings (MTY) à partir d'un planning cycle (.xlsm / .xlsx).

Usage :
    python generer_parkings.py CYCLE.xlsm [SORTIE.xlsx] [--du AAAA-MM-JJ] [--au AAAA-MM-JJ]

Par défaut : tout le cycle, sortie « parkings_<nom du cycle>.xlsx » à côté du fichier source.
Le classeur source doit contenir les onglets « ERD-CHAUFFEURS » et « IDE-MRC-SPV ».
Dépendance : openpyxl  (pip install openpyxl)

Onglets produits :
  - Parkings : un bloc par jour (MDD matin, MDD apmidi, collectes mobiles), répartition par parking.
  - Détail   : qui est compté où ; départs d'ASSE (collectes, formations) sur fond bleu clair.
  - Règles   : rappel des règles appliquées.
Les règles (capacités, personnes exclues, couleurs…) sont en tête de la partie « PARKINGS » ci-dessous.
"""
import argparse, os, sys, re, datetime as dt, itertools
from collections import defaultdict, OrderedDict
import openpyxl

ap = argparse.ArgumentParser(description="Planning parkings MTY depuis un cycle")
ap.add_argument('cycle', help='fichier planning cycle (.xlsm/.xlsx)')
ap.add_argument('sortie', nargs='?', help='fichier Excel à produire')
ap.add_argument('--du', help='date de début AAAA-MM-JJ (défaut : début du cycle)')
ap.add_argument('--au', help='date de fin AAAA-MM-JJ (défaut : fin du cycle)')
ARGS = ap.parse_args()
SRC = ARGS.cycle
POUT = ARGS.sortie or os.path.join(os.path.dirname(os.path.abspath(SRC)),
                                   'parkings_' + os.path.splitext(os.path.basename(SRC))[0] + '.xlsx')

# =====================================================================
#  LECTURE DU CYCLE
# =====================================================================
from openpyxl.utils import column_index_from_string as CI, get_column_letter as GL
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = openpyxl.load_workbook(SRC, data_only=True)

CFG = {
    'ERD-CHAUFFEURS': dict(lieu='E', local='F', h1='G', h2='H', first='L'),
    'IDE-MRC-SPV':    dict(lieu='D', local='E', h1='F', h2='G', first='K'),
}
ABS = ['RTP', 'RTT', 'RH', 'CP', 'FERIE', 'FÉRIÉ', 'INDISPO', 'TT', 'JNT', 'JRC', 'RCV',
       'RCVCA', 'JOUR CONGE DECES', 'ST', 'DISPO']
POSTES = ['SEC', 'COLLATION', 'EPD', 'SPV', 'TMC', 'MRC', 'PA', 'M4', 'IDE', 'MED TMC',
          'TMC SOIR', 'BUREAU', 'CHAUFFEUR', 'CHAUFF', 'SPV/EPD']
IGNORE = ['DOIT TRAVAILLER']
JOURS = ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi', 'Dimanche']


def as_time(v):
    if isinstance(v, dt.datetime):
        v = v.time()
    if isinstance(v, dt.time):
        return None if (v.hour == 0 and v.minute == 0) else v
    return None


def norm(s):
    return re.sub(r'\s+', ' ', str(s)).strip()


def classify(s):
    u = norm(s).upper().rstrip('+ ').strip()
    if u in IGNORE or u in ('X', '30MIN', '30 MIN', 'JC', ':', ''):
        return 'skip', u
    for a in ABS:
        if u == a or (u.startswith(a + ' ') and a not in ('ST', 'TT', 'DISPO')) or \
           (a in ('TT',) and u.startswith('TT ')) or u.startswith(a + '+'):
            return 'abs', norm(s)
    if u in POSTES:
        return 'poste', norm(s).upper()
    return 'rem', norm(s)


def f(t):
    return t.strftime('%H:%M')


def day_starts(ws):
    st = []
    for r in range(4, 430):
        a = ws.cell(r, 1).value
        if a is None:
            continue
        if isinstance(a, dt.datetime):
            d = a.date(); note = None
        else:
            m = re.match(r'\s*(\d{2})/(\d{2})/(\d{4})(.*)', str(a), re.S)
            if not m:
                continue
            d = dt.date(int(m[3]), int(m[2]), int(m[1])); note = norm(m[4]).strip('/ ') or None
        st.append((r, d, note))
    return st


people = []


def fill_class(cell):
    fl = cell.fill
    if not fl or fl.fill_type != 'solid':
        return None
    fc = fl.fgColor
    if fc.type == 'rgb' and str(fc.rgb).upper().endswith('CCECFF'):
        return 'MTY'
    if fc.type == 'theme' and fc.theme == 9:
        return 'ASSE'
    return None


def site_bases(ws, first):
    cols = []
    c = first
    while True:
        n = ws.cell(3, c).value
        hn = norm(n or '').lower()
        if n and hn.startswith(('(', 'équipe prévue')):
            break
        if not n and not ws.cell(3, c + 4).value:
            break
        if n and not hn.startswith('motifs') and not hn.startswith('renfort région'):
            cols.append((c, fill_class(ws.cell(3, c))))
        c += 4
    res = {}
    for i, (c, k) in enumerate(cols):
        if k:
            res[c] = (k, '')
            continue
        left = [x for _, x in cols[:i] if x]
        right = [x for _, x in cols[i + 1:] if x]
        if 'MTY' in left:
            res[c] = ('MTY', '')
        elif right and right[0] == 'ASSE':
            res[c] = ('ASSE', '')
        elif left and right:
            res[c] = (left[-1], 'déduit (fond blanc entre ASSE et MTY)')
        else:
            res[c] = ((left or right or ['?'])[-1], 'déduit')
    return res


def deplacement(a, base, others=()):
    L = a['lab'].upper(); loc = a['local'].upper().strip()
    if not a['lab']:
        t = a['place'].lower()
        if 'trajet' in t:
            pos = {k: m.start() for k in ('asse', 'mty') for m in [re.search(r'\b' + k + r'\b', t)] if m}
            if len(pos) == 2:
                o, d = (x.upper() for x in sorted(pos, key=pos.get))
                if len(a['segs']) == 2:
                    return f'{o} -> {d} (aller) / {d} -> {o} (retour)'
                if others and a['segs'][0][0] > min(others):
                    return f'{d} -> {o} (retour)'
                return f'{o} -> {d}'
            if len(pos) == 1:
                return f'{list(pos)[0].upper()} -> collecte mobile'
        return f'{base} -> {base}'
    if L.startswith('ACCUEIL SITE FIXE'):
        return f'{base} -> ASSE'
    if L == 'SITE FIXE':
        return f'{base} -> MTY'
    if 'BUREAU' in L or 'PHONING' in L:
        return f'{base} -> {base}'
    if loc in ('ASSE', 'MTY'):
        return f'{base} -> {loc}'
    if L.startswith(('REUNION', 'MISE EN SITUATION')) or 'ASSE ET MTY' in loc:
        return f'{base} -> {base}'
    return f'{base} -> collecte mobile'
hdr = norm(wb['ERD-CHAUFFEURS']['C1'].value or '')
m = re.search(r'Du\s*(\S+)\s*au\s*(\S+)', hdr)
PER = f'du {m[1]} au {m[2]}' if m else ''
import os  # (sheet, header, days)
for sn, cfg in CFG.items():
    ws = wb[sn]
    starts = day_starts(ws)
    blocks = []
    for i, (r, d, note) in enumerate(starts):
        end = starts[i + 1][0] if i + 1 < len(starts) else 428
        rows = []
        rr = r
        while rr < end and ws.cell(rr, 1).value != 'TOTAUX':
            rows.append(rr); rr += 1
        rows = rows[:-1]  # dernière ligne = total du jour (ignoré)
        blocks.append((d, note, rows))
    BASE = site_bases(ws, CI(cfg['first']))
    c = CI(cfg['first'])
    while True:
        name = ws.cell(3, c).value
        hn = norm(name or '').lower()
        if not name or hn.startswith('(') or hn.startswith('motifs') or hn.startswith('équipe prévue'):
            if not name and not ws.cell(3, c + 4).value:
                break
            if name and hn.startswith(('(', 'équipe prévue')):
                break
            c += 4; continue
        has = any(isinstance(ws.cell(r, c + k).value, str) or as_time(ws.cell(r, c + k).value)
                  for d, note, rows in blocks for r in rows for k in range(4))
        if has:
            days = []
            for d, note, rows in blocks:
                acts, absn, rems, pause, postes_day = [], [], [], None, []
                free_rem = {}
                for rr in rows:
                    lieu = ws[f"{cfg['lieu']}{rr}"].value
                    local = ws[f"{cfg['local']}{rr}"].value
                    vals = [ws.cell(rr, c + k).value for k in range(4)]
                    lab = norm(lieu) if lieu else ''
                    if lab.upper() == 'PAUSES':
                        ts = [as_time(v) for v in vals]
                        txt = ' '.join(norm(v) for v in vals if isinstance(v, str)).upper()
                        mode = ' (journée continue)' if 'JC' in txt else (' (déduite)' if 'X' in txt.split() or '30' in txt else '')
                        if ts[0] and ts[1]:
                            pause = f'{f(ts[0])}–{f(ts[1])}{mode}'
                        elif ts[1] and ts[2]:
                            pause = f'{f(ts[1])}–{f(ts[2])}{mode}'
                        elif '30' in txt:
                            pause = '30 min' + mode
                        for v in vals:
                            if isinstance(v, str):
                                k, s = classify(v)
                                if k in ('abs', 'rem'):
                                    (absn if k == 'abs' else rems).append(s)
                        continue
                    ts = [as_time(v) for v in vals]
                    segs = []
                    for a, b in ((0, 1), (2, 3)):
                        if ts[a] and ts[b]:
                            segs.append([ts[a], ts[b]])
                        elif ts[a] or ts[b]:
                            segs.append([ts[a] or ts[b], None])
                    if len(segs) == 2 and segs[0][1] and segs[0][1] == segs[1][0]:
                        segs = [[segs[0][0], segs[1][1]]]
                    poste = []
                    rowrem = []
                    for v in vals:
                        if isinstance(v, str):
                            k, s = classify(v)
                            if k == 'abs': absn.append(s)
                            elif k == 'poste': poste.append(s)
                            elif k == 'rem': rowrem.append(s)
                    if segs:
                        place = lab
                        if local and norm(local) and norm(local).upper() != lab.upper():
                            place = f'{lab} — {norm(local)}' if lab else norm(local)
                        h1 = as_time(ws[f"{cfg['h1']}{rr}"].value); h2 = as_time(ws[f"{cfg['h2']}{rr}"].value)
                        coll = f'{f(h1)}–{f(h2)}' if (h1 and h2 and lab.upper() not in ('SITE FIXE',) and 'BUREAU' not in lab.upper()) else ''
                        acts.append(dict(row=rr, lab=lab, local=norm(local) if local else '', place=place, coll=coll, segs=segs,
                                         poste=' / '.join(dict.fromkeys(poste)), rem=rowrem))
                    else:
                        if poste:
                            postes_day += poste
                        if rowrem:
                            if not lab:
                                free_rem[rr] = rowrem
                            rems.extend(rowrem)
                # activités sur une ligne libre : libellé = commentaire voisin
                for a in acts:
                    if not a['place']:
                        lbl = None
                        for dd in (1, -1, 2, -2):
                            for txt in free_rem.get(a['row'] + dd, []):
                                if 'trajet' in txt.lower():
                                    lbl = txt; break
                            if lbl: break
                        a['place'] = lbl or 'Autre activité (voir remarques)'
                    rems.extend(a['rem'])
                acts.sort(key=lambda a: a['segs'][0][0])
                if postes_day and acts and not any(a['poste'] for a in acts):
                    acts[0]['poste'] = ' / '.join(dict.fromkeys(postes_day))
                elif postes_day and not acts:
                    rems = list(dict.fromkeys(postes_day)) + rems
                days.append(dict(date=d, acts=acts, abs=list(dict.fromkeys(absn)),
                                 rems=list(dict.fromkeys(rems)), pause=pause))
            people.append((sn, norm(name), days, BASE.get(c, ('?', ''))))
        c += 4


# bornes par défaut : dates du cycle
_all = [d for _, d, _ in day_starts(wb['IDE-MRC-SPV'])]
D0 = ARGS.du or str(min(_all))
D1 = ARGS.au or str(max(_all))

# =====================================================================
#  PARKINGS
# =====================================================================
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import column_index_from_string as CI

CAP = OrderedDict([('CDG74 orange', 5), ('Terractem jaune', 5), ('Terractem vert', 8)])
MDD = 'MDD'
FILL = {'CDG74 orange': 'FFFFC000', 'Terractem jaune': 'FFFFFF00', 'Terractem vert': 'FF92D050'}
PREF = {'MDDmatin': 'CDG74 orange', 'MDDapmidi': 'Terractem jaune'}   # collectes -> vert
EXCLUS = ['dequidt', 'reinert laurence', 'monastiri', 'arnaud cathy']
FORCE_BASE = {'kasmi': 'ASSE', 'ngolo': 'ASSE'}
CATS = ['ERD', 'ERDcohér', 'Coll', 'SPV', 'EPD', 'IDE', 'Autre']
SOIGNANTS = {'MDD': {'SPV', 'MRC', 'EPD', 'IDE'}, 'COLL': {'EPD', 'IDE'}}

# --- chauffeurs : colonnes avant "EMPLOYES RELATION DONNEURS" (ligne 2) ---
wsE = wb['ERD-CHAUFFEURS']
erd_start = [c.column for c in wsE[2] if c.value and 'EMPLOYES RELATION' in str(c.value).upper()][0]
CHAUFFEURS = {norm(wsE.cell(3, c).value) for c in range(CI('L'), erd_start) if wsE.cell(3, c).value}

# --- collectes du jour + équipe prévue (onglet IDE) ---
wsI = wb['IDE-MRC-SPV']
eq_col = [c.column for c in wsI[3] if c.value and norm(c.value).lower().startswith('équipe prévue')]
eq_col = eq_col[0] if eq_col else None
COLLECTES = defaultdict(list)          # date -> [(lab, prevu)]
NUM = {(sn_, r_) for sn_ in ('ERD-CHAUFFEURS', 'IDE-MRC-SPV') for r_ in range(4, 430) if wb[sn_].cell(r_, 2).value not in (None, '')}
st = day_starts(wsI)
for i, (r, d, note) in enumerate(st):
    end = st[i + 1][0] if i + 1 < len(st) else 428
    for rr in range(r, min(r + 5, end)):
        lab = norm(wsI.cell(rr, 4).value or '')
        if not lab or lab.upper() in ('SITE FIXE', 'PAUSES') or 'BUREAU' in lab.upper():
            continue
        if wsI.cell(rr, 2).value in (None, ''):
            continue                      # pas de numéro de collecte : on ignore
        prev = ''
        if eq_col:
            m = re.search(r'(\d+)\s*med\D*(\d+)\s*ide', str(wsI.cell(rr, eq_col).value or ''), re.I)
            if m: prev = f'{m[1]}+{m[2]}'
        COLLECTES[d].append((lab + '|' + norm(wsI.cell(rr, 5).value or ''), prev))


def nice(lab):
    return ' '.join(w.capitalize() if len(w) > 2 else w.lower() for w in lab.split())


def target(a, base):
    dep = deplacement(a, base)
    return dep.split('->', 1)[1].strip() if '->' in dep else ''


def cat_of(sn, poste):
    P = (poste or '').upper()
    if sn.startswith('ERD'):
        if 'SEC' in P: return 'ERDcohér'
        if 'COLLATION' in P: return 'Coll'
        return 'ERD'
    if 'MRC' in P: return 'MRC'                 # traité comme un SPV, affiché MRC
    if 'SPV' in P: return 'SPV'
    if 'EPD' in P: return 'EPD'
    return 'IDE'



import unicodedata


def _n(x):
    x = unicodedata.normalize('NFD', str(x).lower())
    x = ''.join(ch for ch in x if unicodedata.category(ch) != 'Mn')
    return re.sub(r'[^a-z0-9]+', ' ', x).strip()


def trajet_target(d, colls):
    """« trajets mty X » : X désigne la collecte de la personne."""
    for rem in d['rems'] + [a['place'] for a in d['acts']]:
        m = re.search(r'trajets?\s+(?:mty|asse)\s+(.+)', _n(rem))
        if not m:
            continue
        toks = [('saint' if t == 'st' else 'sainte' if t == 'ste' else t) for t in m[1].split()]
        toks = [t for t in toks if t not in ('et', 'pause', 'pr', 'de', 'le', 'la', 'les')] or m[1].split()
        best, bs = None, 0
        seen = set()
        for a in colls:
            key = (a['lab'], a['local'])
            if key in seen: continue
            seen.add(key)
            words = _n(a['lab'] + ' ' + a['local']).split()
            sc = 0
            for i, t in enumerate(toks):
                if any(w.startswith(t) for w in words):
                    sc += 3 if i == 0 else 1
                elif i == 0:
                    break
            if sc > bs:
                best, bs = a, sc
        if best is not None:
            return best
    return None

_ECOL = {norm(wsE.cell(3, c).value): c for c in range(CI('L'), wsE.max_column) if wsE.cell(3, c).value}
_EST = day_starts(wsE)
_EBLK = {}
for _i, (_r, _d, _n2) in enumerate(_EST):
    _EBLK[_d] = (_r, _EST[_i + 1][0] if _i + 1 < len(_EST) else 428)


def sec_colour(name, date):
    """Couleur de la case « sec » dans le cycle : rose = ERDcohér, vert pâle = ERD."""
    c = _ECOL.get(name); blk = _EBLK.get(date)
    if not c or not blk:
        return None
    for rr in range(*blk):
        for k in range(4):
            cel = wsE.cell(rr, c + k)
            if isinstance(cel.value, str) and re.search(r'\bsec', cel.value, re.I) and cel.fill.fill_type == 'solid':
                fc = cel.fill.fgColor
                if fc.type == 'rgb' and str(fc.rgb).upper().endswith('FF6699'): return 'ERDcohér'
                if fc.type == 'theme' and fc.theme == 6: return 'ERD'
    return None



# ---------------------------------------------------------------------
#  TÂCHES ANNEXES (colonne Remarque de l'onglet Détail)
# ---------------------------------------------------------------------
_NOISE_PATS = [
    r'^\d+\s*min$', 'doit travailler', 'indispo', r'\bferie', '^dispo', r'\brtp', r'\brtt', r'\brcv', r'\btpt', 'repos',
    'travaille', r'cong[eé]', '^a w ', '^a eu', r'\d+\s*med\s*\d+\s*ide', r'^\d+\s*ide', 'trajet', 'pause', 'covoit',
    'confirm', 'modifi', 'corrig', 'valid', 'demande', r'[eé]change', r'fait (mail|sms)', 'a conf', 'à conf', 'motif',
    '^si ', 'faire dct', '^dct', 'outlook', r'direct\s*mty', 'ne pas modifier', 'part avec', 'prend tablette',
    '^va ', 'rentre', 'ceth', '^ouverte', '^finir', 'planning à compter', 'penser', 'pr les bonlieu', '^aide ',
    r'départ \d+ min', 'tps trajet', 'min instal', r'min en \+', '^ok ', 'propo', 'tt en rempla', 'vori', r'd[ée]plac',
    r'pr[ée]pa camion', '^instal', r'^\(', '^gab ', '^paire$', '^med tmc', '^tmc', r'^sec \+ coll$', '^sec$', '^epdi?$',
    'chauff', 'deuxi', 'troisi', 'toisi', 'semi aut', 'tutorée', 'stage', '^ide$', '^spv$', '^bureau$',
]
NOISE = re.compile('|'.join(_NOISE_PATS), re.I)
_TCFG = {'ERD-CHAUFFEURS': ('L', 5), 'IDE-MRC-SPV': ('K', 4)}
_TCOL, _TBLK = {}, {}
for _sn, (_first, _lc) in _TCFG.items():
    _ws = wb[_sn]
    _TCOL[_sn] = {norm(_ws.cell(3, c).value): c for c in range(CI(_first), _ws.max_column) if _ws.cell(3, c).value}
    _st = day_starts(_ws)
    for _i, (_r, _d, _x) in enumerate(_st):
        _e = _st[_i + 1][0] if _i + 1 < len(_st) else 428
        _rows = []
        for _rr in range(_r, _e):
            if _ws.cell(_rr, 1).value == 'TOTAUX': break
            _rows.append(_rr)
        _TBLK[(_sn, _d)] = _rows[:-1]          # sans la ligne total


def _hm(t):
    return f'{t.hour}h{t.minute:02d}'


def _txt_start(t):
    m = re.search(r'(\d{1,2})\s*[h:]\s*(\d{2})?\s*(?:à|a|-|/)\s*\d{1,2}\s*[h:]', t, re.I)
    if m and int(m[1]) < 24:
        return dt.time(int(m[1]), int(m[2] or 0))
    return None


def tasks(sn, name, date):
    """-> (liste de remarques, heure de début la plus tôt parmi les tâches horodatées)"""
    c = _TCOL.get(sn, {}).get(name); rows = _TBLK.get((sn, date))
    if not c or not rows:
        return [], None
    ws_ = wb[sn]; lc = _TCFG[sn][1]
    texts, trows = [], {}
    for rr in rows:
        lab = norm(ws_.cell(rr, lc).value or '').upper()
        if lab == 'PAUSES':
            continue
        vals = [ws_.cell(rr, c + k).value for k in range(4)]
        ts = [as_time(v) for v in vals]
        segs = [(ts[a], ts[b]) for a, b in ((0, 1), (2, 3)) if ts[a] and ts[b]]
        numbered = ws_.cell(rr, 2).value not in (None, '')
        if segs and not (lab in ('SITE FIXE',) or numbered):
            trows[rr] = segs
        for v in vals:
            if isinstance(v, str) and len(v.strip()) > 2:
                t = norm(v)
                k_, _ = classify(t)
                if k_ in ('abs', 'poste', 'skip') or is_formation(t):
                    continue
                texts.append((rr, t, not NOISE.search(_n(t)) and not NOISE.search(t.lower())))
    # appariement texte -> ligne d'horaires voisine (à 2 lignes max), textes les moins ambigus d'abord
    cand = {i: sorted((abs(tr - rr), tr) for tr in trows if abs(tr - rr) <= 2 and tr != rr or (tr == rr))
            for i, (rr, t, ok) in enumerate(texts)}
    for i in cand:
        cand[i] = [x for x in cand[i] if abs(x[1] - texts[i][0]) <= 2]
    used, pair = set(), {}
    for i in sorted(cand, key=lambda i: (len(cand[i]) or 99, cand[i][0][0] if cand[i] else 9)):
        for dd, tr in cand[i]:
            if tr not in used:
                used.add(tr); pair[i] = tr; break
    main, extra, start = [], [], None
    for i, (rr, t, ok) in enumerate(texts):
        if not ok:
            continue
        low = _n(t)
        if low.startswith('dont '):
            extra.append('+gédéon' if 'gedeon' in low else '+' + t[5:].strip())
            st = _txt_start(t)
        else:
            st = _txt_start(t)
            if i in pair and not st and not re.search(r'\d{1,2}\s*h', t, re.I):
                sg = []
                for a_, b_ in trows[pair[i]]:
                    if sg and sg[-1][1] == a_: sg[-1] = (sg[-1][0], b_)
                    else: sg.append((a_, b_))
                t = t + ' ' + ' et '.join(f'de {_hm(a)} à {_hm(b)}' for a, b in sg)
                st = sg[0][0]
            main.append(t)
        if st and (start is None or st < start):
            start = st
    out = list(dict.fromkeys(main))
    if extra:
        if out:
            out[-1] = out[-1] + ' ' + ' '.join(dict.fromkeys(extra))
        else:
            out = [' '.join(dict.fromkeys(extra)).lstrip('+')]
    return out, start


NAME_SHEET = {}


def asse_departs(ds, d, sn, name, typ, chauff):
    forms = [x for x in d['rems'] if is_formation(x)]
    if forms:
        ASSED[ds].append(dict(groupe='Formation', name=name, cat=typ, t='',
                              type=f'{typ} – formation', rem=forms[0]))
        return
    colls = [a for a in d['acts'] if a['lab'] and target(a, 'ASSE') == 'collecte mobile' and (sn, a['row']) in NUM]
    if not colls:
        sur = [a for a in d['acts'] if a['lab'] and target(a, 'ASSE') == 'ASSE']
        mdd = [a for a in d['acts'] if a['lab'].upper() == 'SITE FIXE']
        if False:
            a = min(sur, key=lambda a: a['segs'][0][0])
            P0 = {p.strip().upper() for x in d['acts'] for p in (x['poste'] or '').split('/') if p.strip()}
            cat = 'Chauffeur' if typ == 'Chauffeur' else cat_of(sn, ' '.join(P0))
            ASSED[ds].append(dict(groupe='Sur place ASSE', name=name, cat=cat, t=f(a['segs'][0][0]), type='', rem=''))
        return
    a = trajet_target(d, colls) or min(colls, key=lambda a: a['segs'][0][0])
    P = {p.strip().upper() for x in d['acts'] for p in (x['poste'] or '').split('/') if p.strip()}
    if a['poste']:
        P |= {p.strip().upper() for p in a['poste'].split('/')}
    if typ == 'Chauffeur':
        drives = bool(P & {'CHAUFFEUR', 'CHAUFF'}) or not (P & {'SEC', 'COLLATION'})
        aussi_erd = any(re.search(r'(deuxi|troisi|toisi)\w*\s*sec', _n(x)) or ('chauff' in _n(x) and re.search(r'\bsec', _n(x)))
                        for x in d['rems'])
        if aussi_erd:
            t, cat = 'Chauffeur et ERD – en collecte mobile', 'Chauffeur + ERD'
        elif not drives and P & {'SEC'}:
            t, cat = 'Chauffeur – ERDcohér uniquement en collecte mobile', 'ERDcohér'
        elif P & {'SEC', 'COLLATION'}:
            t, cat = 'Chauffeur et ERD – en collecte mobile', 'Chauffeur + ERD'
        else:
            t, cat = 'Chauffeur – en collecte mobile', 'Chauffeur'
    elif typ == 'ERD':
        cat = cat_of(sn, a['poste'] or ' '.join(P))
        if cat in ('ERDcohér', 'ERD'):
            cat = sec_colour(name, d['date']) or cat
        t = 'ERD – ERDcohér en collecte mobile' if cat == 'ERDcohér' else 'ERD – ERD en collecte mobile'
    else:
        cat = cat_of(sn, a['poste'] or ' '.join(P))
        if typ == 'Médecin':
            cat = cat if cat in ('SPV', 'MRC') else 'EPD'
            t = f'Médecin – {cat} en collecte mobile'
        else:
            t = f'IDE – {cat} en collecte mobile'
    ASSED[ds].append(dict(groupe=nice(a['lab']), name=name, cat=cat, t=f(a['segs'][0][0]), type=t, rem=''))


# --- 1. qui se gare à MTY, dans quel groupe, quelle catégorie ---
VEH = defaultdict(lambda: defaultdict(list))   # date -> groupe -> [vehicule]
ASSED = defaultdict(list)                       # date -> départs d'ASSE (hors MDD)


def ptype(name, sn, chauff):
    u = name.upper()
    if chauff: return 'Chauffeur'
    if sn.startswith('ERD'): return 'ERD'
    if 'MRC' in u or 'MONASTIRI' in u: return 'Médecin'
    if 'EPDI' in u: return 'EPD'
    return 'IDE'


def is_formation(t):
    n = _n(t)
    return n.startswith('form') and not re.search(r'annul|repos|e learning', n)
DETAIL = []
REU = defaultdict(bool)
PDAY = {}                                       # (nom, date) -> infos du jour
PEOPLE = []
for sn, name, days, (base, _) in people:
    NAME_SHEET[name] = sn
    if not any(x in name.lower() for x in EXCLUS):   # personnes exclues : absentes de tous les tableaux
        PEOPLE.append(name)
    _b0 = base
    for k_, b_ in FORCE_BASE.items():
        if k_ in name.lower(): _b0 = b_
    for d in days:
        _be = 'MTY' if any(re.search(r'direct\s*mty', x, re.I) for x in d['rems']) else _b0
        PDAY[(name, str(d['date']))] = (sn, _be, d, ptype(name, sn, name in CHAUFFEURS))
    if any(x in name.lower() for x in EXCLUS):
        continue
    chauff = name in CHAUFFEURS
    for k_, b_ in FORCE_BASE.items():
        if k_ in name.lower(): base = b_
    base0 = base
    typ = ptype(name, sn, chauff)
    for d in days:
        base = 'MTY' if any(re.search(r'direct\s*mty', x, re.I) for x in d['rems']) else base0
        ds = str(d['date'])
        if not (D0 <= ds <= D1) or d['date'].weekday() >= 5:
            continue
        if any(re.search(r'promo\s*don', x, re.I) for x in d['rems']):
            st0 = min((a['segs'][0][0] for a in d['acts'] if a['segs']), default=None)
            ASSED[ds].append(dict(groupe='Promo don', name=name, cat='promo don', t=f(st0) if st0 else '', type='',
                                  rem='prend la place du véhicule EFS', pk='départ MTY', site='ASSE',
                                  fill='FFFCE4EC', fixed=True))
        if base == 'ASSE':
            asse_departs(ds, d, sn, name, typ, chauff)
        acts = [a for a in d['acts'] if a['lab']]          # hors lignes trajets / libres
        if not acts:
            continue
        kinds = []
        for a in acts:
            t = target(a, base)
            L = a['lab'].upper()
            if t == 'collecte mobile' and (sn, a['row']) not in NUM:
                continue                                    # lieu sans numéro de collecte : ignoré
            if t == 'collecte mobile': k = 'coll'
            elif L == 'SITE FIXE': k = 'mdd'
            elif t == 'ASSE': k = 'asse'
            else: k = 'autre'
            if L.startswith('REUNION'): REU[(ds, a['segs'][0][0] < dt.time(13))] = True
            kinds.append((k, a))
        if not kinds:
            continue
        acts = [a for _, a in kinds]
        postes = {p.strip().upper() for a in d['acts'] for p in (a['poste'] or '').split('/') if p.strip()}
        if chauff:
            if postes == {'COLLATION'}: forced = 'Coll'
            elif postes == {'SEC'}: forced = 'ERDcohér'
            else: continue
        else:
            forced = None
        if base == 'ASSE':
            mdd = [a for k, a in kinds if k == 'mdd']
            if not mdd or any(k == 'coll' for k, _ in kinds):
                continue
            a = min(mdd, key=lambda a: a['segs'][0][0])
            g = 'MDDmatin' if a['segs'][0][0] < dt.time(13) else 'MDDapmidi'
            cat = forced or cat_of(sn, a['poste'] or ' '.join(postes))
            VEH[ds][g].append(dict(names=[name], cats=[cat], asse=True, key=f(a['segs'][0][0]), t=f(a['segs'][0][0]),
                                   types=[None]))
            continue
        if any(k == 'asse' for k, _ in kinds):
            continue                                        # voiture laissée à ASSE / départ ASSE
        colls = [a for k, a in kinds if k == 'coll']
        mdd = [a for k, a in kinds if k == 'mdd']
        if colls:
            a = min(colls, key=lambda a: a['segs'][0][0]); g = 'C:' + a['lab'] + '|' + a['local']
            tg = trajet_target(d, [x for x in colls])
            if tg is not None:
                a = tg; g = 'C:' + a['lab'] + '|' + a['local']
            cat = forced or cat_of(sn, a['poste'] or ' '.join(postes))
        elif mdd:
            a = min(mdd, key=lambda a: a['segs'][0][0])
            a0 = min((a for k, a in kinds if k != 'autre' or not a['lab'].upper().startswith('REUNION')), key=lambda a: a['segs'][0][0])
            g = 'MDDmatin' if a0['segs'][0][0] < dt.time(13) else 'MDDapmidi'
            cat = forced or cat_of(sn, a['poste'] or ' '.join(postes))
        else:
            a = min((a for k, a in kinds), key=lambda a: a['segs'][0][0])
            g = 'MDDmatin' if a['segs'][0][0] < dt.time(13) else 'MDDapmidi'
            cat = forced or 'Autre'
        VEH[ds][g].append(dict(names=[name], cats=[cat], asse=False, key=None, t=f(a['segs'][0][0])))

# regrouper les personnes d'ASSE arrivant à la même heure dans un seul véhicule
for ds in VEH:
    for g, vs in VEH[ds].items():
        out, by = [], OrderedDict()
        for v in vs:
            if v['asse']:
                if v['key'] in by:
                    by[v['key']]['names'] += v['names']; by[v['key']]['cats'] += v['cats']; by[v['key']]['types'] += v['types']
                else:
                    by[v['key']] = v
            else:
                out.append(v)
        VEH[ds][g] = out + list(by.values())


def block(g, v):
    if v['asse']: return 'A'
    kind = 'MDD' if g.startswith('MDD') else 'COLL'
    return 'S' if v['cats'][0] in SOIGNANTS[kind] else 'N'


PK = list(CAP) + [MDD]


def pref(g):
    return PREF.get(g, 'Terractem vert')


# --- 2. options d'affectation par groupe ---
def options(g, vs):
    n = len(vs)
    if g.endswith('|A'):                      # véhicules ASSE : orange ou MDD uniquement
        return {(o, 0, 0, n - o): ((n - o, n - o, n - o, 0, int(0 < o < n), 0), ('split', (o, 0, 0, n - o))) for o in range(n + 1)}
    coll = g.startswith('C:')
    nN = sum(1 for v in vs if block(g, v) == 'N')
    blocks = OrderedDict()
    for v in vs: blocks.setdefault(block(g, v), []).append(v)
    opts = {}
    for combo in itertools.product(PK, repeat=len(blocks)):
        cnt = [0] * 4
        for (b, lst), p in zip(blocks.items(), combo):
            cnt[PK.index(p)] += len(lst)
        used = sum(1 for c in cnt if c)
        bad = sum(len(lst) for (b, lst), p in zip(blocks.items(), combo) if p == MDD and not (coll and b == 'N'))
        cost = (0, bad, cnt[3], 0, used - 1, n - cnt[PK.index(pref(g))])
        key = tuple(cnt)
        if key not in opts or cost < opts[key][0]:
            opts[key] = (cost, ('blocks', dict(zip(blocks, combo))))
    for o in range(n + 1):
        for j in range(n + 1 - o):
            for vv in range(n + 1 - o - j):
                m = n - o - j - vv
                key = (o, j, vv, m)
                if key in opts: continue
                cnt = list(key); used = sum(1 for c in cnt if c)
                bad = max(0, m - nN) if coll else m
                cost = (0, bad, m, 1, used - 1, n - cnt[PK.index(pref(g))])
                opts[key] = (cost, ('split', key))
    return opts


def solve(groups):
    dp = {(5, 5, 8): ((0, 0, 0, 0, 0, 0), [])}
    for g, vs in groups:
        if not vs:
            continue
        opts = options(g, vs)
        nd = {}
        for (o, j, v), (cost, ch) in dp.items():
            for cnt, (c2, how) in opts.items():
                if cnt[0] > o or cnt[1] > j or cnt[2] > v: continue
                s = (o - cnt[0], j - cnt[1], v - cnt[2])
                tc = tuple(a + b for a, b in zip(cost, c2))
                if s not in nd or tc < nd[s][0]:
                    nd[s] = (tc, ch + [(g, cnt, how)])
        dp = nd
    return min(dp.values(), key=lambda x: x[0])


def realise(g, vs, cnt, how):
    res = defaultdict(list)
    if how[0] == 'blocks':
        for v in vs: res[how[1][block(g, v)]].append(v)
        return res
    order = sorted(vs, key=lambda v: 'SAN'.index(block(g, v)))
    pks = sorted(range(4), key=lambda i: (PK[i] != pref(g), i == 3, i))
    i = 0
    for pi in pks:
        for _ in range(cnt[pi]):
            res[PK[pi]].append(order[i]); i += 1
    return res


def short(n):
    out = []
    for w in n.split():
        if any(ch.isdigit() for ch in w) or '/' in w or len(out) == 2: break
        out.append(w)
    return ' '.join(out) or n


DFMT = '[$-40C]dddd d mmmm yyyy'


def counts(vs):
    c = OrderedDict((k, [0, 0]) for k in CATS)
    for v in vs:
        for k in v['cats']:
            c['SPV' if k == 'MRC' else k][1 if v['asse'] else 0] += 1   # MRC compté comme SPV
    return c


def cell(mty, asse):
    if not mty and not asse: return None
    if not asse: return mty
    if not mty: return f'{asse}ASSE'
    return f'{mty} + {asse}ASSE'


def badge(vs):
    c = counts(vs); parts = []
    for k, (m, a) in c.items():
        if m: parts.append(f'{m}{k}')
    na = sum(1 for v in vs if v['asse'])
    if na: parts.append('ASSE' if na == 1 else f'{na}ASSE')
    return f"{len(vs)} ({'+'.join(parts)})" if vs else ''


_CODE = re.compile(r'\b(rtp|rtt|cp|rh|f[ée]ri[ée])\b', re.I)


def cell_info(sn, name, date):
    """-> (textes saisis, présence d'horaires) pour la personne ce jour-là"""
    c = _TCOL.get(sn, {}).get(name); rows = _TBLK.get((sn, date))
    if not c or not rows:
        return [], False
    ws_ = wb[sn]; lc = _TCFG[sn][1]
    texts, times = [], False
    for rr in rows:
        pauses = norm(ws_.cell(rr, lc).value or '').upper() == 'PAUSES'
        for k in range(4):
            v = ws_.cell(rr, c + k).value
            if isinstance(v, str) and v.strip():
                if not pauses: texts.append(norm(v))
            elif as_time(v) and not pauses:
                times = True
    return texts, times


def code_status(name, date):
    """-> (code seul pour la colonne Catégorie ou None, mentions à mettre en Remarque)"""
    texts, times = cell_info(NAME_SHEET.get(name, ''), name, date)
    texts = [t for t in texts if _n(t) != 'doit travailler']
    codes = [t for t in texts if _CODE.search(t)]
    if not codes:
        return None, []
    uniq = {_n(t).replace('+', '').strip().upper() for t in texts}   # « RTP +++ » = RTP seul
    if not times and len(uniq) == 1 and next(iter(uniq)) in ('RTP', 'RTT', 'CP', 'RH', 'FERIE'):
        return next(iter(uniq)), []
    return None, list(dict.fromkeys(codes))


def remark_arrival(name, day, arr, rem):
    tl, st = tasks(NAME_SHEET.get(name, ''), name, day)
    tl = tl + code_status(name, day)[1]
    if st and arr:
        h, m = map(int, arr.split(':'))
        if st < dt.time(h, m):
            arr = f(st)
    items, seen = [], set()
    for x in ([y.strip() for y in rem.split(' ; ')] if rem else []) + tl:
        k = _n(x)
        if x and k not in seen:
            seen.add(k); items.append(x)
    txt = ' ; '.join(items)
    return txt or None, arr


WRITTEN = set()


def day_span(name, date):
    """Heure la plus tôt et la plus tard saisies dans les cases de la personne ce jour-là (hors pauses et total)."""
    sn = NAME_SHEET.get(name, '')
    c = _TCOL.get(sn, {}).get(name); rows = _TBLK.get((sn, date))
    if not c or not rows:
        return None, None
    ws_ = wb[sn]; lc = _TCFG[sn][1]
    ts = []
    for rr in rows:
        if norm(ws_.cell(rr, lc).value or '').upper() == 'PAUSES':
            continue
        for k in range(4):
            t = as_time(ws_.cell(rr, c + k).value)
            if t: ts.append(t)
    return (f(min(ts)), f(max(ts))) if ts else (None, None)


def put_det(row, vals, fill, fullname):
    """vals = [date, groupe, parking, personne, site, catégorie, arrivée, remarque] -> 9 colonnes avec Sortie."""
    a_, s_ = day_span(fullname, vals[0])
    out_ = vals[:6] + [a_ or vals[6], s_, vals[7]]
    for i, val in enumerate(out_, 1):
        det.cell(row, i, val)
        if fill:
            det.cell(row, i).fill = PatternFill('solid', fgColor=fill)
    det.cell(row, 1).number_format = DFMT
SUR_PLACE_SEC = ['gondry', 'mendes', 'martelli']           # Sur place ASSE + SEC -> Catégorie SEC
SUR_PLACE_BUR = ['charlet', 'duding', 'dujardin']          # Sur place ASSE -> Catégorie BUR


def other_row(nm, day, sn, base, d, typ):
    """Ligne de l'onglet Détail pour une personne non concernée par les parkings ni par un départ d'ASSE."""
    code, _ = code_status(nm, day)
    acts = sorted([a for a in d['acts'] if a['lab']], key=lambda a: a['segs'][0][0])
    if code:
        return [day, 'Absent', None, short(nm), base, code, None, None], None
    if not acts:
        rem_, _ = remark_arrival(nm, day, None, ' ; '.join(d['abs']) or None)
        return [day, 'Absent' if d['abs'] else 'Non planifié', None, short(nm), base, None, None, rem_], None
    a = acts[0]
    L = a['lab'].upper()
    if L == 'SITE FIXE': grp = 'MDD'
    elif L.startswith('ACCUEIL SITE FIXE'): grp = 'Accueil ASSE'
    elif 'BUREAU' in L or 'PHONING' in L: grp = 'Bureau ' + base
    else: grp = nice(a['lab'])
    if base == 'ASSE' and target(a, base) == 'ASSE':
        grp, pk = 'Sur place ASSE', 'sur place ASSE'
    elif any(x in nm.lower() for x in EXCLUS):
        pk = 'non compté'
    else:
        pk = '—'
    P = {p.strip().upper() for x in d['acts'] for p in (x['poste'] or '').split('/') if p.strip()}
    cat = 'Chauffeur' if typ == 'Chauffeur' else cat_of(sn, a['poste'] or ' '.join(P))
    if grp == 'Sur place ASSE':
        low = nm.lower()
        if any(k in low for k in SUR_PLACE_SEC) and any('SEC' in p for p in P):
            cat = 'SEC'
        elif any(k in low for k in SUR_PLACE_BUR):
            cat = 'BUR'
    rem_, arr_ = remark_arrival(nm, day, f(a['segs'][0][0]), ' ; '.join(d['abs']) or None)
    return [day, grp, pk, short(nm), base, cat, arr_, rem_], ('FFDDEBF7' if base == 'ASSE' else None)


# --- 3. écriture ---
out = openpyxl.Workbook()
ws = out.active; ws.title = 'Parkings'
hdr = {3: 'ERD', 4: 'ERDcohér', 5: 'Coll', 6: 'SPV', 7: 'EPD', 8: 'IDE', 9: 'Autre', 10: 'Nombre réel',
       11: 'Badges', 12: 'Parking', 13: 'Prévisionnel'}
for c, h in hdr.items():
    ws.cell(1, c, h); ws.cell(1, c + 13, h)
for c in range(1, 27): ws.cell(1, c).font = Font(name='Arial', bold=True, size=10)
det = out.create_sheet('Détail')
for i, h in enumerate(['Date', 'Groupe', 'Parking', 'Personne(s)', 'Site', 'Catégorie', 'Arrivée', 'Sortie', 'Remarque'], 1):
    det.cell(1, i, h).font = Font(name='Arial', bold=True, size=10)
dr = 2
r = 2
day = dt.date.fromisoformat(D0)
SUMMARY = []
while str(day) <= D1:
    ds = str(day)
    active = bool(VEH.get(ds) or COLLECTES.get(day))
    if day.weekday() < 5 and (active or any((nm, ds) in PDAY for nm in PEOPLE)):
        groups = [('MDDmatin', VEH[ds].get('MDDmatin', [])), ('MDDapmidi', VEH[ds].get('MDDapmidi', []))]
        prev = {}
        for lab, pv in COLLECTES.get(day, []):
            if 'C:' + lab in prev:
                continue                      # même lieu et même salle sur deux lignes : un seul groupe
            groups.append(('C:' + lab, VEH[ds].get('C:' + lab, []))); prev['C:' + lab] = pv
        for g in VEH[ds]:
            if g not in dict(groups): groups.append((g, VEH[ds][g]))
        if not active:
            groups = []                       # jour sans activité (férié…) : seulement l'onglet Détail
        sgroups = []
        for g, vs in groups:
            sgroups.append((g, [v for v in vs if not v['asse']]))
            sgroups.append((g + '|A', [v for v in vs if v['asse']]))
        cost, choice = solve(sgroups)
        chosen = {g: (cnt, how) for g, cnt, how in choice}
        if active:
            SUMMARY.append((ds, cost))
            ws.cell(r, 1, day).number_format = DFMT
        for g, vs in groups:
            if g.startswith('C:') and not vs:
                continue                      # collecte sans personne comptée : retirée
            if g.startswith('C:'):
                lab, loc = g[2:].split('|', 1)
                label = nice(lab)
                if sum(1 for x, _ in groups if x.startswith('C:' + lab + '|')) > 1 and loc:
                    label += f' ({loc})'
            else:
                label = {'MDDmatin': 'MDD matin', 'MDDapmidi': 'MDD apmidi'}[g]
            if g == 'MDDmatin' and REU.get((ds, True)): label += ' (réu matin)'
            if g == 'MDDapmidi' and REU.get((ds, True)): label += ' (réu matin)'
            parts = defaultdict(list)
            if g in chosen:
                for p, l in realise(g, [v for v in vs if not v['asse']], *chosen[g]).items(): parts[p] += l
            if g + '|A' in chosen:
                for p, l in realise(g + '|A', [v for v in vs if v['asse']], *chosen[g + '|A']).items(): parts[p] += l
            seq = [p for p in PK if parts.get(p)] or [None]
            if len(seq) > 1:          # comptage global (colonnes O-Z) quand le groupe est réparti
                c = counts(vs)
                ws.cell(r, 15, label)
                for i, k in enumerate(CATS):
                    val = cell(*c[k])
                    if val is not None: ws.cell(r, 16 + i, val)
                ws.cell(r, 23, len(vs)); ws.cell(r, 24, badge(vs))
                ws.cell(r, 25, ' + '.join(p for p in seq)); ws.cell(r, 26, prev.get(g) or None)
            for p in seq:
                lst = parts.get(p, []) if p else []
                ws.cell(r, 2, label)
                c = counts(lst)
                for i, k in enumerate(CATS):
                    val = cell(*c[k])
                    if val is not None: ws.cell(r, 3 + i, val)
                if lst:
                    ws.cell(r, 10, len(lst)); ws.cell(r, 11, badge(lst)); ws.cell(r, 12, p)
                if prev.get(g): ws.cell(r, 13, prev[g])
                if p in FILL:
                    for cc in range(2, 14): ws.cell(r, cc).fill = PatternFill('solid', fgColor=FILL[p])
                for v in lst:
                    for k_, (nm, ct) in enumerate(zip(v['names'], v['cats'])):
                        tp = v['types'][k_] if v.get('types') else None
                        WRITTEN.add(nm)
                        rem_, arr_ = remark_arrival(nm, day, v['t'], None)
                        put_det(dr, [day, label, p, short(nm), 'ASSE' if v['asse'] else 'MTY', ct, arr_, rem_],
                                FILL.get(p), nm)
                        dr += 1
                r += 1
        for x in sorted(ASSED.get(ds, []), key=lambda x: (x['groupe'] in ('Formation', 'Promo don'), x['groupe'], x['type'], x['name'])):
            WRITTEN.add(x['name'])
            if x.get('fixed'):
                rem_, arr_ = x['rem'], x['t'] or None
            else:
                rem_, arr_ = remark_arrival(x['name'], day, x['t'] or None, x['rem'] or None)
            pk_ = x.get('pk') or ('sur place ASSE' if x['groupe'] == 'Sur place ASSE' else 'départ ASSE')
            put_det(dr, [day, x['groupe'], pk_, short(x['name']), x.get('site', 'ASSE'), x['cat'], arr_, rem_],
                    x.get('fill', 'FFDDEBF7'), x['name'])
            dr += 1
        # une ligne pour chaque membre du personnel non encore listé ce jour-là
        extra = []
        for nm in PEOPLE:
            if nm in WRITTEN or (nm, ds) not in PDAY:
                continue
            extra.append(other_row(nm, day, *PDAY[(nm, ds)]) + (nm,))
        for row_, fill_, nm in sorted(extra, key=lambda x: (x[0][1] in ('Absent', 'Non planifié'), x[0][1], x[0][3])):
            put_det(dr, row_, fill_, nm)
            dr += 1
        WRITTEN.clear()
        if dr > 2 and det.cell(dr - 1, 1).value is not None:
            dr += 1                           # ligne vide entre deux jours
        if active:
            r += 1
    day += dt.timedelta(days=1)

for wsx in (ws, det):
    for row in wsx.iter_rows():
        for c in row:
            if c.row > 1: c.font = Font(name='Arial', size=10)
for col, w in zip('ABCDEFGHIJKLMNOPQRSTUVWXYZ', [27, 24, 6, 9, 6, 6, 6, 10, 6, 11, 34, 16, 11, 1, 24, 6, 9, 6, 6, 6, 10, 6, 11, 30, 30, 11]):
    ws.column_dimensions[col].width = w
for col, w in zip('ABCDEFGHI', [27, 24, 16, 24, 7, 16, 8, 8, 90]):
    det.column_dimensions[col].width = w
ws.freeze_panes = 'C2'; det.freeze_panes = 'A2'; det.auto_filter.ref = f'A1:I{dr - 1}'

# --- onglet Equipes : reprise du Détail, classé par groupe puis par fonction ---
eq = out.create_sheet('Equipes')
EQ_HDR = ['Date', 'Groupe', 'Personnes', 'Site', 'Catégorie', 'Arrivée', 'Sortie', 'Remarque']
for i, h in enumerate(EQ_HDR, 1):
    eq.cell(1, i, h).font = Font(name='Arial', bold=True, size=10)
CAT_ORDER = ['Chauffeur', 'Chauffeur + ERD', 'ERDcohér', 'SEC', 'ERD', 'BUR', 'promo don', 'Coll', 'SPV', 'MRC', 'EPD', 'IDE', 'Autre']
GROUP_FILLS = ['FFDDEBF7', 'FFE2EFDA', 'FFFCE4EC', 'FFFFF2CC', 'FFFCE4D6']   # bleu, vert, rose, jaune, orange clairs


MIXTE = 'MDD matin / MDD apmidi'


def _mixte(rw):
    """IDE de la MDD du matin arrivant entre 10h et 12h, sans réunion ni formation."""
    if not (rw[1] or '').startswith('MDD matin') or rw[5] != 'IDE' or not rw[6]:
        return False
    rem = _n(rw[8] or '')
    return '10:00' <= rw[6] <= '12:00' and not re.search(r'reunion|form', rem)


def _gkey(g):
    g = g or ''
    if g == MIXTE: return (0.5, g)
    if g.startswith('MDD matin'): return (0, g)
    if g.startswith('MDD apmidi'): return (1, g)
    if g in ('Sur place ASSE', 'Accueil ASSE') or g.startswith('Bureau'): return (3, g)
    if g == 'Formation': return (4, g)
    if g == 'Promo don': return (5, g)
    if g == 'Absent': return (6, g)
    if g == 'Non planifié': return (7, g)
    return (2, g.lower())                       # collectes mobiles, par ordre alphabétique


def _ckey(c):
    return CAT_ORDER.index(c) if c in CAT_ORDER else len(CAT_ORDER) + (0 if c else 1)


by_day = OrderedDict()
for row in det.iter_rows(min_row=2, values_only=True):
    if row[0] is None:
        continue
    by_day.setdefault(row[0], []).append(row)
er = 2
for day_, rows_ in by_day.items():
    rows_ = [tuple([rw[0], MIXTE] + list(rw[2:])) if _mixte(rw) else rw for rw in rows_]
    groups_ = OrderedDict()
    for rw in sorted(rows_, key=lambda x: (_gkey(x[1]), _ckey(x[5]), x[3])):
        groups_.setdefault(rw[1], []).append(rw)
    colours, gi = {}, 0
    for g in groups_:
        if g != MIXTE:
            colours[g] = GROUP_FILLS[gi % len(GROUP_FILLS)]; gi += 1
    c_matin = next((v for k, v in colours.items() if k.startswith('MDD matin')), GROUP_FILLS[0])
    c_apm = next((v for k, v in colours.items() if k.startswith('MDD apmidi')), GROUP_FILLS[1])
    for g, rws in groups_.items():
        for rw in rws:
            vals = [rw[0], rw[1], rw[3], rw[4], rw[5], rw[6], rw[7], rw[8]]
            for i, val in enumerate(vals, 1):
                col_ = (c_matin if i <= 3 else c_apm) if g == MIXTE else colours[g]
                c_ = eq.cell(er, i, val); c_.fill = PatternFill('solid', fgColor=col_); c_.font = Font(name='Arial', size=10)
            eq.cell(er, 1).number_format = DFMT
            er += 1
    er += 1                                      # ligne vide entre deux jours
for col, w in zip('ABCDEFGH', [27, 26, 24, 7, 16, 8, 8, 90]):
    eq.column_dimensions[col].width = w
eq.freeze_panes = 'A2'; eq.auto_filter.ref = f'A1:H{er - 2}'

note = out.create_sheet('Règles')
rules = [
    'Règles appliquées (cycle source : ' + os.path.basename(SRC) + ')',
    'Capacités par jour (une place libérée le matin n\'est pas reprise l\'après-midi) : CDG74 orange 5, Terractem jaune 5, Terractem vert 8 ; MDD sans limite mais à minimiser.',
    'Préférences : MDD matin -> CDG74 orange ; collectes -> Terractem vert ; MDD après-midi -> Terractem jaune ; libre si nécessaire.',
    'Groupes : MDD matin (arrivée avant 13h00), MDD apmidi (arrivée à partir de 13h00), chaque collecte mobile. Pas de samedi.',
    'Personnes comptées : rattachées à MTY et dont la voiture reste à MTY (MDD, bureau/réunion à MTY, départ en collecte). Une personne qui travaille à ASSE ce jour-là n\'est pas comptée.',
    'Personnes d\'ASSE venant à la MDD : notées « ASSE », uniquement au parking CDG74 orange (seul badge), matin comme après-midi ; celles qui arrivent à la même heure comptent pour un seul véhicule.',
    'Mention « direct mty » : la personne n\'est pas associée à ASSE ce jour-là et se gare à MTY comme le personnel de MTY.',
    'Saturation : sur une collecte mobile, ce sont l\'ERDcohér et le SPV (bloc ERD+SPV) qui vont en priorité au parking MDD ; on évite d\'y mettre l\'équipe MDD matin/après-midi.',
    'Lignes de lieu sans numéro de collecte (colonne B) : ignorées. Cathy Arnaud n\'est pas comptée. Lina Kasmi et Clarisse Ngolo sont rattachées à ASSE.',
    'Non pris en compte (ni parkings ni Détail) : Emmanuelle Dequidt, Laurence Reinert, Sandrine Monastiri, Cathy Arnaud. Chauffeurs non comptés aux parkings sauf journée uniquement Collation ou uniquement Secrétaire.',
    'Catégories : SEC = ERDcohér, COLLATION = Coll, ERD sans poste = ERD, SPV, EPD (EPD ou MRC), IDE (IDE, M4, PA, TMC, sans poste), Autre = uniquement bureau/réunion.',
    'Répartition : on garde ensemble les blocs (MDD : soignants / ERD-Coll ; collecte : EPD+IDE / ERD+SPV ; véhicule ASSE), on ne coupe un bloc que si cela évite des places à la MDD.',
    'Colonnes O à Z : comptage global d\'un groupe réparti sur plusieurs parkings.',
    'Les collectes sans personne comptée (équipe venant d\'ASSE, par exemple) ne sont pas listées.',
    'Onglet Détail : qui est compté où, pour vérification.',
    'Arrivée / Sortie (onglets Détail et Equipes) : heure la plus tôt et heure la plus tard saisies dans les cases de la personne ce jour-là (hors ligne des pauses et total).',
    'Onglet Equipes : reprise du Détail par jour, classé par groupe (MDD matin, MDD apmidi, collectes, sur place, formation, promo don, absents, non planifiés) puis par fonction (chauffeurs, ERDcohér, ERD, promo don, Coll, SPV, MRC, EPD, IDE) ; une couleur par groupe dans la journée. IDE de la MDD arrivant entre 10h et 12h sans réunion ni formation : groupe « MDD matin / MDD apmidi », couleur du matin jusqu\'à la colonne C puis couleur de l\'après-midi.',
    'Sur place ASSE : Jeanne Gondry, Hillary Mendes et Marie-Ann Martelli en SEC -> Catégorie SEC ; Laurence Charlet, Nathalie Duding et Gaëtane Dujardin -> Catégorie BUR.',
    'MRC (poste saisi dans le cycle) : traité comme un SPV pour les parkings (colonne SPV), mais indiqué MRC dans la colonne Catégorie.',
    'Onglet Détail, départs d\'ASSE (Parking = « départ ASSE ») : chauffeurs, ERD, IDE/EPD et médecins rattachés à ASSE qui partent en collecte mobile ou en formation ; Les ASSE venant à la MDD restent comptés comme avant (parking orange), sans type de départ.',
    'Lignes sur fond bleu clair : personnel au départ d\'ASSE. ERD en collecte : case « sec » rose dans le cycle = ERDcohér, vert pâle = ERD. Chauffeur noté « deuxième/troisième sec » (ou chauffeur + sec) = « Chauffeur et ERD – en collecte mobile ».',
    'Remarque : tâches annexes saisies dans le cycle (visite médicale, réunion, phoning, réparations, habilitation…), avec leurs horaires quand ils figurent sur une ligne voisine ; « dont … » est ajouté en complément (+gédéon). Si une tâche commence avant l\'activité principale, l\'heure d\'arrivée est avancée. Les notes de gestion (confirmé, modifié, covoit, trajets, repos…) ne sont pas reprises.',
    'Promo don (mention « promo don » dans le cycle) : ligne rose clair, départ MTY vers ASSE ; la personne prend la place du véhicule EFS.',
    'Une ligne par membre du personnel et par jour. Ceux qui ne sont ni au parking de MTY ni en départ d\'ASSE sont listés après : Sur place ASSE (bleu clair), Accueil ASSE / Bureau / collecte (non concernés par les parkings MTY), Absent, Non planifié.',
    'RTP, RTT, CP, RH ou FERIE seul ce jour-là (aucune autre mention, aucun horaire ; « RTP +++ » compte comme RTP seul) : indiqué dans la colonne Catégorie (groupe Absent). Sinon (ex. « 1/2 RTT »), la mention est reprise dans la colonne Remarque.',
    'Formation : mention commençant par « form »/« formation » dans le cycle (hors « repos noct form », formations annulées, e-learning).',
]
for i, t in enumerate(rules, 1):
    note.cell(i, 1, t).font = Font(name='Arial', size=10, bold=(i == 1))
note.column_dimensions['A'].width = 160
out.save(POUT)
print('Fichier créé :', POUT)
tot = [(ds, c) for ds, c in SUMMARY if c[2]]
print(f"{len(SUMMARY)} jours traités ; {len(tot)} jour(s) avec des véhicules au parking MDD :")
for ds, c in tot:
    print(f"  {ds} : {c[2]} véhicule(s) MDD")
