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
  - Détail   : une ligne par personne et par jour (parkings, départs d'ASSE, sur place, absences…).
  - Equipes  : le Détail classé par groupe puis par fonction, une couleur par groupe.
  - Règles   : rappel des règles appliquées.
Les réglages (capacités, personnes exclues, couleurs…) sont en tête de la partie « PARKINGS ».
"""
import argparse, os, sys, re, datetime as dt, itertools, unicodedata
from collections import defaultdict, OrderedDict
import openpyxl
from openpyxl.utils import column_index_from_string as CI
from openpyxl.styles import Font, PatternFill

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


def as_time(v):
    if isinstance(v, dt.datetime):
        v = v.time()
    if isinstance(v, dt.time):
        return None if (v.hour == 0 and v.minute == 0) else v
    return None


def norm(s):
    return re.sub(r'\s+', ' ', str(s)).strip()


def _n(x):
    """minuscules, sans accents ni ponctuation"""
    x = unicodedata.normalize('NFD', str(x).lower())
    x = ''.join(ch for ch in x if unicodedata.category(ch) != 'Mn')
    return re.sub(r'[^a-z0-9]+', ' ', x).strip()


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


MAXROW = 800


def block_end(ws, r):
    """fin (exclue) du bloc du dernier jour : ligne TOTAUX suivante"""
    for rr in range(r + 1, r + 15):
        if ws.cell(rr, 1).value == 'TOTAUX':
            return rr
    return r + 11


def day_starts(ws):
    st = []
    for r in range(4, MAXROW):
        if ws.cell(r, 1).value == 'TOTAUX' and str(ws.cell(r + 1, 1).value or '').startswith('Totaux cycle'):
            break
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


# --- cases barrées (trait diagonal) ou grisées (motif gris) = annulées ---
def is_marked(cell):
    b = cell.border
    if b is not None and (b.diagonalUp or b.diagonalDown) and b.diagonal is not None and b.diagonal.style:
        return True
    return cell.fill is not None and cell.fill.fill_type == 'gray125'


# --- site de rattachement d'après la couleur du nom (ligne 3) ---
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


def _stop_header(n):
    hn = norm(n or '').lower()
    return bool(n) and hn.startswith(('(', 'équipe prévue'))


def site_bases(ws, first):
    cols, c = [], first
    while True:
        n = ws.cell(3, c).value
        hn = norm(n or '').lower()
        if _stop_header(n):
            break
        if not n and not ws.cell(3, c + 4).value:
            break
        if n and not hn.startswith('motifs') and not hn.startswith('renfort région'):
            cols.append((c, fill_class(ws.cell(3, c))))
        c += 4
    res = {}
    for i, (c, k) in enumerate(cols):
        if k:
            res[c] = (k, ''); continue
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


# Vendredi : la ligne Pauses et la ligne sans libellé juste au-dessus portent souvent des mentions du samedi
SPILL = set()
for _sn, _cfg in CFG.items():
    _ws = wb[_sn]; _st = day_starts(_ws)
    for _i, (_r, _d, _x) in enumerate(_st):
        if _d.weekday() != 4: continue
        _e = _st[_i + 1][0] if _i + 1 < len(_st) else block_end(_ws, _r)
        for _rr in range(_r, _e):
            if norm(_ws[f"{_cfg['lieu']}{_rr}"].value or '').upper() == 'PAUSES':
                SPILL.add((_sn, _rr))
                if not norm(_ws[f"{_cfg['lieu']}{_rr - 1}"].value or ''):
                    SPILL.add((_sn, _rr - 1))
                break

people = []  # (onglet, nom, jours, (site, note))
for sn, cfg in CFG.items():
    ws = wb[sn]
    starts = day_starts(ws)
    blocks = []
    for i, (r, d, note) in enumerate(starts):
        end = starts[i + 1][0] if i + 1 < len(starts) else block_end(ws, r)
        rows, rr = [], r
        while rr < end and ws.cell(rr, 1).value != 'TOTAUX':
            rows.append(rr); rr += 1
        blocks.append((d, note, rows[:-1]))            # dernière ligne = total du jour
    BASE = site_bases(ws, CI(cfg['first']))
    c = CI(cfg['first'])
    while True:
        name = ws.cell(3, c).value
        hn = norm(name or '').lower()
        if _stop_header(name):
            break
        if not name:
            if not ws.cell(3, c + 4).value:
                break
            c += 4; continue
        if hn.startswith('motifs'):
            c += 4; continue
        has = any(isinstance(ws.cell(r, c + k).value, str) or as_time(ws.cell(r, c + k).value)
                  for d, note, rows in blocks for r in rows for k in range(4))
        if has:
            days = []
            for d, note, rows in blocks:
                acts, absn, rems, postes_day, free_rem = [], [], [], [], {}
                for rr in rows:
                    lieu = ws[f"{cfg['lieu']}{rr}"].value
                    local = ws[f"{cfg['local']}{rr}"].value
                    vals = [ws.cell(rr, c + k).value for k in range(4)]
                    lab = norm(lieu) if lieu else ''
                    if (sn, rr) in SPILL:               # vendredi : souvent des mentions du samedi
                        for v in vals:                  # sauf « trajet », qui reste au vendredi
                            if isinstance(v, str) and 'trajet' in _n(v):
                                rems.append(norm(v))
                        continue
                    if lab.upper() == 'PAUSES':         # ligne des pauses : pas une activité
                        for v in vals:
                            if isinstance(v, str):
                                k_, s_ = classify(v)
                                if k_ in ('abs', 'rem'):
                                    (absn if k_ == 'abs' else rems).append(s_)
                        continue
                    ts = [as_time(v) for v in vals]
                    segs = []
                    for a_, b_ in ((0, 1), (2, 3)):
                        if ts[a_] and ts[b_]:
                            segs.append([ts[a_], ts[b_]])
                        elif ts[a_] or ts[b_]:
                            segs.append([ts[a_] or ts[b_], None])
                    if len(segs) == 2 and segs[0][1] and segs[0][1] == segs[1][0]:
                        segs = [[segs[0][0], segs[1][1]]]
                    poste, rowrem = [], []
                    for v in vals:
                        if isinstance(v, str):
                            k_, s_ = classify(v)
                            if k_ == 'abs': absn.append(s_)
                            elif k_ == 'poste': poste.append(s_)
                            elif k_ == 'rem': rowrem.append(s_)
                    if segs:
                        place = lab
                        if local and norm(local) and norm(local).upper() != lab.upper():
                            place = f'{lab} — {norm(local)}' if lab else norm(local)
                        acts.append(dict(row=rr, lab=lab, local=norm(local) if local else '', place=place,
                                         segs=segs, poste=' / '.join(dict.fromkeys(poste)), rem=rowrem))
                    else:
                        postes_day += poste
                        if rowrem:
                            if not lab:
                                free_rem[rr] = rowrem
                            rems.extend(rowrem)
                for a in acts:                          # ligne libre : libellé = commentaire « trajet » voisin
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
                days.append(dict(date=d, acts=acts, abs=list(dict.fromkeys(absn)), rems=list(dict.fromkeys(rems))))
            people.append((sn, norm(name), days, BASE.get(c, ('?', ''))))
        c += 4

_all = [d for _, d, _ in day_starts(wb['IDE-MRC-SPV'])]
D0 = ARGS.du or str(min(_all))
D1 = ARGS.au or str(max(_all))

# =====================================================================
#  PARKINGS — réglages
# =====================================================================
CAP = OrderedDict([('CDG74 orange', 5), ('Terractem jaune', 5), ('Terractem vert', 8)])
MDD = 'MDD'
FILL = {'CDG74 orange': 'FFFFC000', 'Terractem jaune': 'FFFFFF00', 'Terractem vert': 'FF92D050'}
PREF = {'MDDmatin': 'CDG74 orange', 'MDDapmidi': 'Terractem jaune'}   # collectes -> vert
EXCLUS = ['dequidt', 'reinert laurence', 'monastiri', 'arnaud cathy']   # absents de tous les tableaux
FORCE_BASE = {'kasmi': 'ASSE', 'ngolo': 'ASSE'}
SUR_PLACE_SEC = ['gondry', 'mendes', 'martelli']        # Sur place ASSE + SEC -> Catégorie SEC
SUR_PLACE_BUR = ['charlet', 'duding', 'dujardin']       # Sur place ASSE -> Catégorie BUR
SEUIL_INDISPO = 3                                       # plus de 3 cases barrées/grisées = indisponible
CATS = ['ERD', 'ERDcohér', 'Coll', 'SPV', 'EPD', 'IDE', 'Autre']
SOIGNANTS = {'MDD': {'SPV', 'MRC', 'EPD', 'IDE'}, 'COLL': {'EPD', 'IDE'}}
MIDI = dt.time(13)                                      # MDD matin = arrivée avant 13h
DFMT = '[$-40C]dddd d mmmm yyyy'
ASSE_FILL = 'FFDDEBF7'

wsE = wb['ERD-CHAUFFEURS']
erd_start = [c.column for c in wsE[2] if c.value and 'EMPLOYES RELATION' in str(c.value).upper()][0]
CHAUFFEURS = {norm(wsE.cell(3, c).value) for c in range(CI('L'), erd_start) if wsE.cell(3, c).value}

# --- collectes du jour (lignes numérotées) + équipe prévue ---
wsI = wb['IDE-MRC-SPV']
eq_col = [c.column for c in wsI[3] if c.value and norm(c.value).lower().startswith('équipe prévue')]
eq_col = eq_col[0] if eq_col else None
# lignes de collecte : numéro en colonne B, ou (s'il n'y a pas encore de numéros) une des 5 premières lignes
# du jour avec un lieu et une heure de début de collecte
NUM = set()
for sn_, cfg_ in CFG.items():
    ws_ = wb[sn_]
    for r0_, d_, x_ in day_starts(ws_):
        for r_ in range(r0_, r0_ + 5):
            lab_ = norm(ws_[f"{cfg_['lieu']}{r_}"].value or '').upper()
            if not lab_ or lab_ in ('SITE FIXE', 'PAUSES') or lab_.startswith('ACCUEIL') or 'BUREAU' in lab_:
                continue
            if ws_.cell(r_, 2).value not in (None, '') or as_time(ws_[f"{cfg_['h1']}{r_}"].value):
                NUM.add((sn_, r_))
COLLECTES = defaultdict(list)
COLL_INFO = {}
st = day_starts(wsI)
for i, (r, d, note) in enumerate(st):
    end = st[i + 1][0] if i + 1 < len(st) else block_end(wsI, r)
    for rr in range(r, min(r + 5, end)):
        lab = norm(wsI.cell(rr, 4).value or '')
        if not lab or lab.upper() in ('SITE FIXE', 'PAUSES') or 'BUREAU' in lab.upper():
            continue
        if ('IDE-MRC-SPV', rr) not in NUM:
            continue                                    # ni numéro ni horaires de collecte : ignoré
        prev = ''
        if eq_col:
            m = re.search(r'(\d+)\s*med\D*(\d+)\s*ide', str(wsI.cell(rr, eq_col).value or ''), re.I)
            if m: prev = f'{m[1]}+{m[2]}'
        key_ = lab + '|' + norm(wsI.cell(rr, 5).value or '')
        COLLECTES[d].append((key_, prev))
        if (d, key_) not in COLL_INFO:
            COLL_INFO[(d, key_)] = tuple(as_time(wsI.cell(rr, c_).value) for c_ in (3, 6, 7))   # départ, début, fin


def canon(date, lab, local):
    """clé « lieu|local » de la collecte telle que saisie dans l'onglet IDE-MRC-SPV"""
    cands = [k for k, _ in COLLECTES.get(date, []) if k.split('|', 1)[0].upper() == lab.upper()]
    if not cands:
        return lab + '|' + local
    if len(cands) == 1:
        return cands[0]
    lw = set(_n(local).split())
    return max(cands, key=lambda k: len(lw & set(_n(k.split('|', 1)[1]).split())))


def coll_label(key):
    lab, loc = key.split('|', 1)
    return f'{lab} / {loc}' if loc else lab


def coll_start(date, key):
    i = COLL_INFO.get((date, key))
    return (i[1] or i[0]) if i and (i[1] or i[0]) else dt.time(23, 59)


def coll_horaires(date, key):
    i = COLL_INFO.get((date, key))
    if not i or not any(i):
        return None
    dep, h1, h2 = (f(t) if t else '?' for t in i)
    return f'{dep} > {h1} - {h2}'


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
    if 'MRC' in P: return 'MRC'                         # traité comme un SPV, affiché MRC
    if 'SPV' in P: return 'SPV'
    if 'EPD' in P: return 'EPD'
    return 'IDE'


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


def trajet_target(d, colls):
    """« trajets mty X » / « trajets asse X » : X désigne la collecte de la personne."""
    for rem in d['rems'] + [a['place'] for a in d['acts']]:
        m = re.search(r'trajets?\s+(?:mty|asse)\s+(.+)', _n(rem))
        if not m:
            continue
        toks = [('saint' if t == 'st' else 'sainte' if t == 'ste' else t) for t in m[1].split()]
        toks = [t for t in toks if t not in ('et', 'pause', 'pr', 'de', 'le', 'la', 'les')] or m[1].split()
        best, bs, seen = None, 0, set()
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


# --- accès direct aux cases d'une personne ---
_TCFG = {'ERD-CHAUFFEURS': ('L', 5), 'IDE-MRC-SPV': ('K', 4)}
_TCOL, _TBLK = {}, {}
for _sn, (_first, _lc) in _TCFG.items():
    _ws = wb[_sn]
    _TCOL[_sn] = {norm(_ws.cell(3, c).value): c for c in range(CI(_first), _ws.max_column) if _ws.cell(3, c).value}
    _st = day_starts(_ws)
    for _i, (_r, _d, _x) in enumerate(_st):
        _e = _st[_i + 1][0] if _i + 1 < len(_st) else block_end(_ws, _r)
        _rows = []
        for _rr in range(_r, _e):
            if _ws.cell(_rr, 1).value == 'TOTAUX': break
            _rows.append(_rr)
        _TBLK[(_sn, _d)] = _rows[:-1]                   # sans la ligne total
NAME_SHEET = {}
_MARKS = {}


def person_cells(name, date):
    """-> [(ligne, libellé, cellule)] des 4 colonnes de la personne ce jour-là (hors total)"""
    sn = NAME_SHEET.get(name, '')
    c = _TCOL.get(sn, {}).get(name); rows = _TBLK.get((sn, date))
    if not c or not rows:
        return []
    ws_ = wb[sn]; lc = _TCFG[sn][1]
    return [(rr, 'SPILL' if (sn, rr) in SPILL else norm(ws_.cell(rr, lc).value or '').upper(), ws_.cell(rr, c + k))
            for rr in rows for k in range(4)]


def marks(name, date):
    """cases barrées ou grisées (annulées) : liste des cellules"""
    key = (name, date)
    if key not in _MARKS:
        _MARKS[key] = [cel for _, lab, cel in person_cells(name, date) if lab not in ('PAUSES', 'SPILL') and is_marked(cel)]
    return _MARKS[key]


def indispo(name, date):
    return len(marks(name, date)) > SEUIL_INDISPO


def annule_text(name, date):
    vals = []
    for cel in marks(name, date):
        v = cel.value
        t = as_time(v)
        if t: vals.append(f(t))
        elif isinstance(v, str) and v.strip(): vals.append(norm(v))
        elif isinstance(v, (int, float)) and v: vals.append(str(v))
    vals = list(dict.fromkeys(vals))
    return ('Annulé: ' + ' '.join(vals)) if vals else None


def sec_colour(name, date):
    """Case « sec » du cycle : rose = ERDcohér, vert pâle = ERD."""
    for rr, lab, cel in person_cells(name, date):
        if isinstance(cel.value, str) and re.search(r'\bsec', cel.value, re.I) and cel.fill.fill_type == 'solid':
            fc = cel.fill.fgColor
            if fc.type == 'rgb' and str(fc.rgb).upper().endswith('FF6699'): return 'ERDcohér'
            if fc.type == 'theme' and fc.theme == 6: return 'ERD'
    return None


# --- tâches annexes (colonne Remarque) ---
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


def _hm(t):
    return f'{t.hour}h{t.minute:02d}'


def _txt_start(t):
    m = re.search(r'(\d{1,2})\s*[h:]\s*(\d{2})?\s*(?:à|a|-|/)\s*\d{1,2}\s*[h:]', t, re.I)
    if m and int(m[1]) < 24:
        return dt.time(int(m[1]), int(m[2] or 0))
    return None


def tasks(name, date):
    """-> (remarques, heure de début la plus tôt des tâches horodatées) ; cases annulées ignorées"""
    texts, trows = [], {}
    by_row = defaultdict(list)
    for rr, lab, cel in person_cells(name, date):
        by_row[rr].append((lab, cel))
    sn = NAME_SHEET.get(name, '')
    for rr, cells in by_row.items():
        lab = cells[0][0]
        if lab in ('PAUSES', 'SPILL'):
            continue
        live = [cel for _, cel in cells if not is_marked(cel)]
        vals = [cel.value if not is_marked(cel) else None for _, cel in cells]
        ts = [as_time(v) for v in vals]
        segs = [(ts[a], ts[b]) for a, b in ((0, 1), (2, 3)) if ts[a] and ts[b]]
        numbered = (sn, rr) in NUM
        if segs and not (lab == 'SITE FIXE' or numbered):
            trows[rr] = segs
        for cel in live:
            v = cel.value
            if isinstance(v, str) and len(v.strip()) > 2:
                t = norm(v)
                k_, _ = classify(t)
                if k_ in ('abs', 'poste', 'skip') or is_formation(t):
                    continue
                texts.append((rr, t, not NOISE.search(_n(t)) and not NOISE.search(t.lower())))
    cand = {i: sorted((abs(tr - rr), tr) for tr in trows if abs(tr - rr) <= 2) for i, (rr, t, ok) in enumerate(texts)}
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
        st_ = _txt_start(t)
        if low.startswith('dont '):
            extra.append('+gédéon' if 'gedeon' in low else '+' + t[5:].strip())
        else:
            if i in pair and not st_ and not re.search(r'\d{1,2}\s*h', t, re.I):
                sg = []
                for a_, b_ in trows[pair[i]]:
                    if sg and sg[-1][1] == a_: sg[-1] = (sg[-1][0], b_)
                    else: sg.append((a_, b_))
                t = t + ' ' + ' et '.join(f'de {_hm(a)} à {_hm(b)}' for a, b in sg)
                st_ = sg[0][0]
            main.append(t)
        if st_ and (start is None or st_ < start):
            start = st_
    out = list(dict.fromkeys(main))
    if extra:
        if out: out[-1] = out[-1] + ' ' + ' '.join(dict.fromkeys(extra))
        else: out = [' '.join(dict.fromkeys(extra)).lstrip('+')]
    return out, start


def live_texts(name, date):
    """textes et présence d'horaires, hors pauses et hors cases annulées"""
    texts, times = [], False
    for rr, lab, cel in person_cells(name, date):
        if lab in ('PAUSES', 'SPILL') or is_marked(cel):
            continue
        v = cel.value
        if isinstance(v, str) and v.strip(): texts.append(norm(v))
        elif as_time(v): times = True
    return texts, times


_CODE = re.compile(r'\b(rtp|rtt|cp|rh|f[ée]ri[ée])\b', re.I)


def code_status(name, date):
    """-> (code seul pour la Catégorie ou None, mentions à reporter en Remarque)"""
    texts, times = live_texts(name, date)
    texts = [t for t in texts if _n(t) != 'doit travailler']
    codes = [t for t in texts if _CODE.search(t)]
    if not codes:
        return None, []
    uniq = {_n(t).replace('+', '').strip().upper() for t in texts}    # « RTP +++ » = RTP seul
    if not times and len(uniq) == 1 and next(iter(uniq)) in ('RTP', 'RTT', 'CP', 'RH', 'FERIE'):
        return next(iter(uniq)), []
    return None, list(dict.fromkeys(codes))


def extra_mentions(name, date):
    """direct mty, formation à Décines"""
    texts, _ = live_texts(name, date)
    out = []
    for t in texts:
        n = _n(t)
        if re.search(r'direct\s*mty', n):
            out.append('direct mty')
        if 'form' in n and ('relation' in n or 'hygi' in n):
            out.append('à Décines')
    return list(dict.fromkeys(out))


def spill(name, day):
    """Mentions de la ligne Pauses du vendredi (et de la ligne sans libellé au-dessus) :
    au samedi si la personne a des horaires le samedi et que la mention ne parle pas de « trajet » ;
    sinon au vendredi."""
    if day.weekday() == 5:
        fri, sat, want = day - dt.timedelta(days=1), day, 'sat'
    elif day.weekday() == 4:
        fri, sat, want = day, day + dt.timedelta(days=1), 'fri'
    else:
        return []
    texts = [norm(cel.value) for rr, lab, cel in person_cells(name, fri)
             if lab == 'SPILL' and isinstance(cel.value, str) and cel.value.strip() and classify(cel.value)[0] != 'skip']
    if not texts:
        return []
    sat_hours = day_span(name, sat)[0] is not None
    out = []
    for t in texts:
        where = 'fri' if ('trajet' in _n(t) or not sat_hours) else 'sat'
        if where == want:
            out.append(t)
    return out


def remark_arrival(name, day, arr, rem):
    tl, st_ = tasks(name, day)
    tl = spill(name, day) + tl
    tl = tl + code_status(name, day)[1] + extra_mentions(name, day)
    an = annule_text(name, day)
    if an: tl.append(an)
    if st_ and arr:
        h, m = map(int, arr.split(':'))
        if st_ < dt.time(h, m):
            arr = f(st_)
    items, seen = [], set()
    for x in ([y.strip() for y in rem.split(' ; ')] if rem else []) + tl:
        k = _n(x)
        if x and k not in seen:
            seen.add(k); items.append(x)
    return ' ; '.join(items) or None, arr


def day_span(name, date):
    """heure la plus tôt / la plus tard saisies (hors pauses, total et cases annulées)"""
    ts = [as_time(cel.value) for rr, lab, cel in person_cells(name, date)
          if lab not in ('PAUSES', 'SPILL') and not is_marked(cel) and as_time(cel.value)]
    return (f(min(ts)), f(max(ts))) if ts else (None, None)


# --- départs d'ASSE (collectes mobiles, formations) ---
VEH = defaultdict(lambda: defaultdict(list))   # date -> groupe -> [véhicule]
ASSED = defaultdict(list)
REU = defaultdict(bool)


def asse_departs(ds, d, sn, name, typ):
    forms = [x for x in d['rems'] if is_formation(x)]
    if forms:
        ASSED[ds].append(dict(groupe='Formation', name=name, cat=typ, t='', type=f'{typ} – formation', rem=forms[0]))
        return
    colls = [a for a in d['acts'] if a['lab'] and target(a, 'ASSE') == 'collecte mobile' and (sn, a['row']) in NUM]
    if not colls:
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
        t = f'ERD – {cat} en collecte mobile'
    else:
        cat = cat_of(sn, a['poste'] or ' '.join(P))
        if typ == 'Médecin':
            cat = cat if cat in ('SPV', 'MRC') else 'EPD'
            t = f'Médecin – {cat} en collecte mobile'
        else:
            t = f'IDE – {cat} en collecte mobile'
    key_ = canon(d['date'], a['lab'], a['local'])
    ASSED[ds].append(dict(groupe=coll_label(key_), ckey=key_, name=name, cat=cat, t=f(a['segs'][0][0]), type=t, rem=''))


# --- 1. qui se gare à MTY, dans quel groupe, quelle catégorie ---
PDAY, PEOPLE = {}, []
for sn, name, days, (base, _) in people:
    NAME_SHEET[name] = sn
    excl = any(x in name.lower() for x in EXCLUS)
    if not excl:
        PEOPLE.append(name)
    chauff = name in CHAUFFEURS
    for k_, b_ in FORCE_BASE.items():
        if k_ in name.lower(): base = b_
    base0 = base
    typ = ptype(name, sn, chauff)
    for d in days:
        base = 'MTY' if any(re.search(r'direct\s*mty', x, re.I) for x in d['rems']) else base0
        ds = str(d['date'])
        PDAY[(name, ds)] = (sn, base, d, typ)
        if excl or not (D0 <= ds <= D1) or d['date'].weekday() == 6:
            continue
        if indispo(name, d['date']):
            continue                                    # cases barrées / grisées : indisponible
        if any(re.search(r'promo\s*don', x, re.I) for x in d['rems']):
            st0 = min((a['segs'][0][0] for a in d['acts'] if a['segs']), default=None)
            ASSED[ds].append(dict(groupe='Promo don', name=name, cat='promo don', t=f(st0) if st0 else '', type='',
                                  rem='prend la place du véhicule EFS', pk='départ MTY', site='ASSE',
                                  fill='FFFCE4EC', fixed=True))
        if base == 'ASSE':
            asse_departs(ds, d, sn, name, typ)
        acts = [a for a in d['acts'] if a['lab']]
        if not acts:
            continue
        kinds = []
        for a in acts:
            t = target(a, base)
            L = a['lab'].upper()
            if t == 'collecte mobile' and (sn, a['row']) not in NUM:
                continue                                # lieu sans numéro de collecte : ignoré
            if t == 'collecte mobile': k = 'coll'
            elif L == 'SITE FIXE': k = 'mdd'
            elif t == 'ASSE': k = 'asse'
            else: k = 'autre'
            if L.startswith('REUNION'): REU[(ds, a['segs'][0][0] < MIDI)] = True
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
            g = 'MDDmatin' if a['segs'][0][0] < MIDI else 'MDDapmidi'
            cat = forced or cat_of(sn, a['poste'] or ' '.join(postes))
            VEH[ds][g].append(dict(names=[name], cats=[cat], asse=True, key=f(a['segs'][0][0]), t=f(a['segs'][0][0])))
            continue
        if any(k == 'asse' for k, _ in kinds):
            continue                                    # voiture laissée à ASSE
        colls = [a for k, a in kinds if k == 'coll']
        mdd = [a for k, a in kinds if k == 'mdd']
        if colls:
            a = trajet_target(d, colls) or min(colls, key=lambda a: a['segs'][0][0])
            g = 'C:' + canon(d['date'], a['lab'], a['local'])
            cat = forced or cat_of(sn, a['poste'] or ' '.join(postes))
        elif mdd:
            a = min(mdd, key=lambda a: a['segs'][0][0])
            a0 = min((x for k, x in kinds if k != 'autre' or not x['lab'].upper().startswith('REUNION')),
                     key=lambda x: x['segs'][0][0])
            g = 'MDDmatin' if a0['segs'][0][0] < MIDI else 'MDDapmidi'
            cat = forced or cat_of(sn, a['poste'] or ' '.join(postes))
        else:
            a = min(acts, key=lambda a: a['segs'][0][0])
            g = 'MDDmatin' if a['segs'][0][0] < MIDI else 'MDDapmidi'
            cat = forced or 'Autre'
        VEH[ds][g].append(dict(names=[name], cats=[cat], asse=False, key=None, t=f(a['segs'][0][0])))

# personnes d'ASSE arrivant à la même heure : un seul véhicule
for ds in VEH:
    for g, vs in VEH[ds].items():
        out, by = [], OrderedDict()
        for v in vs:
            if v['asse']:
                if v['key'] in by:
                    by[v['key']]['names'] += v['names']; by[v['key']]['cats'] += v['cats']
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


# --- 2. répartition : coût = (ASSE en MDD, MDD non recommandés, MDD total, blocs coupés, parkings en plus, hors préférence)
def options(g, vs):
    n = len(vs)
    if g.endswith('|A'):                                 # véhicules ASSE : orange ou MDD uniquement
        return {(o, 0, 0, n - o): ((n - o, n - o, n - o, 0, int(0 < o < n), 0), ('split', (o, 0, 0, n - o)))
                for o in range(n + 1)}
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
    dp = {(CAP['CDG74 orange'], CAP['Terractem jaune'], CAP['Terractem vert']): ((0,) * 6, [])}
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


def counts(vs):
    c = OrderedDict((k, [0, 0]) for k in CATS)
    for v in vs:
        for k in v['cats']:
            c['SPV' if k == 'MRC' else k][1 if v['asse'] else 0] += 1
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


# --- 3. écriture ---
out = openpyxl.Workbook()
ws = out.active; ws.title = 'Parkings'
hdr = {3: 'ERD', 4: 'ERDcohér', 5: 'Coll', 6: 'SPV', 7: 'EPD', 8: 'IDE', 9: 'Autre', 10: 'Nombre réel',
       11: 'Badges', 12: 'Parking', 13: 'Prévisionnel'}
for c, h in hdr.items():
    ws.cell(1, c, h); ws.cell(1, c + 13, h)
for c in range(1, 27): ws.cell(1, c).font = Font(name='Arial', bold=True, size=10)
det = out.create_sheet('Détail')
for i, h in enumerate(['Date', 'Groupe', 'Parking', 'Personne(s)', 'Site', 'Catégorie', 'Arrivée', 'Sortie', 'Horaires', 'Remarque'], 1):
    det.cell(1, i, h).font = Font(name='Arial', bold=True, size=10)

WRITTEN = set()


LABEL_KEY = {}                                          # (date, libellé) -> clé de collecte


def ide_coher(name, date):
    """Onglet IDE-MRC-SPV : une case rose-mauve (FF6699) dans la journée = IDE de cohérence."""
    if NAME_SHEET.get(name) != 'IDE-MRC-SPV':
        return False
    for rr, lab, cel in person_cells(name, date):
        if lab in ('PAUSES', 'SPILL') or is_marked(cel) or cel.value is None:
            continue
        fc = cel.fill.fgColor
        if cel.fill.fill_type == 'solid' and fc.type == 'rgb' and str(fc.rgb).upper().endswith('FF6699'):
            return True
    return False


def put_det(row, vals, fill, fullname):
    """vals = [date, groupe, parking, personne, site, catégorie, arrivée, remarque]"""
    a_, s_ = day_span(fullname, vals[0])
    key_ = LABEL_KEY.get((vals[0], vals[1]))
    cat_ = 'IDEcohér' if vals[5] == 'IDE' and ide_coher(fullname, vals[0]) else vals[5]
    hor_ = coll_horaires(vals[0], key_) if key_ and not str(cat_ or '').startswith('Chauffeur') else None
    out_ = vals[:5] + [cat_, a_ or vals[6], s_, hor_, vals[7]]
    for i, val in enumerate(out_, 1):
        det.cell(row, i, val)
        if fill:
            det.cell(row, i).fill = PatternFill('solid', fgColor=fill)
    det.cell(row, 1).number_format = DFMT


def other_row(nm, day, sn, base, d, typ):
    """Ligne du Détail pour une personne ni comptée aux parkings MTY ni en départ d'ASSE."""
    if indispo(nm, day):
        rem_, _ = remark_arrival(nm, day, None, None)
        return [day, 'Indisponible', None, short(nm), base, 'Indisponible', None, rem_], None
    code, _ = code_status(nm, day)
    acts = sorted([a for a in d['acts'] if a['lab']], key=lambda a: a['segs'][0][0])
    if code:
        rem_ = ' ; '.join(x for x in spill(nm, day) + [annule_text(nm, day)] if x) or None
        return [day, 'Absent', None, short(nm), base, code, None, rem_], None
    if not acts:
        forms = [x for x in d['rems'] if is_formation(x)]
        if forms:
            rem_, _ = remark_arrival(nm, day, None, forms[0])
            return [day, 'Formation', None, short(nm), base, typ, None, rem_], (ASSE_FILL if base == 'ASSE' else None)
        rem_, _ = remark_arrival(nm, day, None, ' ; '.join(d['abs']) or None)
        return [day, 'Absent' if d['abs'] else 'Non planifié', None, short(nm), base, None, None, rem_], None
    a = acts[0]
    L = a['lab'].upper()
    if L == 'SITE FIXE': grp = 'MDD'
    elif L.startswith('ACCUEIL SITE FIXE'): grp = 'Accueil ASSE'
    elif 'BUREAU' in L or 'PHONING' in L: grp = 'Bureau ' + base
    elif (sn, a['row']) in NUM and target(a, base) == 'collecte mobile':
        key_ = canon(day, a['lab'], a['local']); grp = coll_label(key_); LABEL_KEY[(day, grp)] = key_
    else: grp = nice(a['lab'])
    if base == 'ASSE' and target(a, base) == 'ASSE':
        grp, pk = 'Sur place ASSE', 'sur place ASSE'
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
    return [day, grp, pk, short(nm), base, cat, arr_, rem_], (ASSE_FILL if base == 'ASSE' else None)


SAT_WORKED = {ds_ for (nm_, ds_), (sn_, b_, d_, t_) in PDAY.items()
              if d_['date'].weekday() == 5 and nm_ in PEOPLE and d_['acts']}   # samedis travaillés
dr = 2
r = 2
day = dt.date.fromisoformat(D0)
SUMMARY = []
while str(day) <= D1:
    ds = str(day)
    active = bool(VEH.get(ds) or COLLECTES.get(day))
    if (day.weekday() < 5 and (active or any((nm, ds) in PDAY for nm in PEOPLE))) or ds in SAT_WORKED:
        groups = [('MDDmatin', VEH[ds].get('MDDmatin', [])), ('MDDapmidi', VEH[ds].get('MDDapmidi', []))]
        prev = {}
        for lab, pv in COLLECTES.get(day, []):
            if 'C:' + lab in prev:
                continue                                # même lieu et même salle sur deux lignes
            groups.append(('C:' + lab, VEH[ds].get('C:' + lab, []))); prev['C:' + lab] = pv
        for g in VEH[ds]:
            if g not in dict(groups): groups.append((g, VEH[ds][g]))
        groups.sort(key=lambda gv: (0, ['MDDmatin', 'MDDapmidi'].index(gv[0]) if gv[0] in ('MDDmatin', 'MDDapmidi') else 2) if not gv[0].startswith('C:') else (1, coll_start(day, gv[0][2:]).strftime('%H:%M'), gv[0]))
        if not active:
            groups = []                                 # jour sans activité : seulement le Détail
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
                continue                                # collecte sans personne comptée
            if g.startswith('C:'):
                lab, loc = g[2:].split('|', 1)
                label = nice(lab)
                if sum(1 for x, _ in groups if x.startswith('C:' + lab + '|')) > 1 and loc:
                    label += f' ({loc})'
            else:
                label = {'MDDmatin': 'MDD matin', 'MDDapmidi': 'MDD apmidi'}[g]
                if REU.get((ds, True)): label += ' (réu matin)'
            parts = defaultdict(list)
            if g in chosen:
                for p, l in realise(g, [v for v in vs if not v['asse']], *chosen[g]).items(): parts[p] += l
            if g + '|A' in chosen:
                for p, l in realise(g + '|A', [v for v in vs if v['asse']], *chosen[g + '|A']).items(): parts[p] += l
            seq = [p for p in PK if parts.get(p)] or [None]
            if len(seq) > 1:                            # comptage global (colonnes O-Z)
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
                    for nm, ct in zip(v['names'], v['cats']):
                        WRITTEN.add(nm)
                        rem_, arr_ = remark_arrival(nm, day, v['t'], None)
                        dlabel = label
                        if g.startswith('C:'):
                            dlabel = coll_label(g[2:]); LABEL_KEY[(day, dlabel)] = g[2:]
                        put_det(dr, [day, dlabel, p, short(nm), 'ASSE' if v['asse'] else 'MTY', ct, arr_, rem_],
                                FILL.get(p), nm)
                        dr += 1
                r += 1
        for x in sorted(ASSED.get(ds, []), key=lambda x: (x['groupe'] in ('Formation', 'Promo don'),
                                                          coll_start(day, x['ckey']) if x.get('ckey') else dt.time(23, 59),
                                                          x['groupe'], x['type'], x['name'])):
            if x.get('ckey'): LABEL_KEY[(day, x['groupe'])] = x['ckey']
            WRITTEN.add(x['name'])
            if x.get('fixed'):
                rem_, arr_ = x['rem'], x['t'] or None
            else:
                rem_, arr_ = remark_arrival(x['name'], day, x['t'] or None, x['rem'] or None)
            pk_ = x.get('pk') or 'départ ASSE'
            put_det(dr, [day, x['groupe'], pk_, short(x['name']), x.get('site', 'ASSE'), x['cat'], arr_, rem_],
                    x.get('fill', ASSE_FILL), x['name'])
            dr += 1
        extra = []
        for nm in PEOPLE:
            if nm in WRITTEN or (nm, ds) not in PDAY:
                continue
            extra.append(other_row(nm, day, *PDAY[(nm, ds)]) + (nm,))
        for row_, fill_, nm in sorted(extra, key=lambda x: (x[0][1] in ('Indisponible', 'Absent', 'Non planifié'), x[0][1], x[0][3])):
            put_det(dr, row_, fill_, nm)
            dr += 1
        WRITTEN.clear()
        if dr > 2 and det.cell(dr - 1, 1).value is not None:
            dr += 1                                     # ligne vide entre deux jours
        if active:
            r += 1
    day += dt.timedelta(days=1)

for wsx in (ws, det):
    for row in wsx.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name='Arial', size=10)
for col, w in zip('ABCDEFGHIJKLMNOPQRSTUVWXYZ', [27, 24, 6, 9, 6, 6, 6, 10, 6, 11, 34, 16, 11, 1, 24, 6, 9, 6, 6, 6, 10, 6, 11, 30, 30, 11]):
    ws.column_dimensions[col].width = w
for col, w in zip('ABCDEFGHIJ', [27, 34, 16, 24, 7, 16, 8, 8, 20, 90]):
    det.column_dimensions[col].width = w
ws.freeze_panes = 'C2'; det.freeze_panes = 'A2'; det.auto_filter.ref = f'A1:J{dr - 1}'

# --- onglet Equipes ---
eq = out.create_sheet('Equipes')
for i, h in enumerate(['Date', 'Groupe', 'Personnes', 'Site', 'Catégorie', 'Arrivée', 'Sortie', 'Horaires', 'Remarque'], 1):
    eq.cell(1, i, h).font = Font(name='Arial', bold=True, size=10)
CAT_ORDER = ['Chauffeur', 'Chauffeur + ERD', 'ERDcohér', 'SEC', 'ERD', 'BUR', 'promo don', 'Coll', 'SPV', 'MRC', 'EPD', 'IDEcohér', 'IDE', 'Autre']
GROUP_FILLS = ['FFDDEBF7', 'FFE2EFDA', 'FFFCE4EC', 'FFFFF2CC', 'FFFCE4D6']   # bleu, vert, rose, jaune, orange clairs
MIXTE = 'MDD matin / MDD apmidi'


def _mixte(rw):
    """IDE de la MDD du matin arrivant entre 10h et 12h, sans réunion ni formation."""
    if not (rw[1] or '').startswith('MDD matin') or rw[5] not in ('IDE', 'IDEcohér') or not rw[6]:
        return False
    return '10:00' <= rw[6] <= '12:00' and not re.search(r'reunion|form', _n(rw[9] or ''))


def _gkey(g, day_=None):
    g = g or ''
    if day_ is not None and (day_, g) in LABEL_KEY:
        return (2, coll_start(day_, LABEL_KEY[(day_, g)]).strftime('%H:%M'), g.lower())
    if g == MIXTE: return (0.5, g)
    if g.startswith('MDD matin'): return (0, g)
    if g.startswith('MDD apmidi'): return (1, g)
    if g in ('Sur place ASSE', 'Accueil ASSE', 'MDD') or g.startswith('Bureau'): return (3, g)
    if g == 'Formation': return (4, g)
    if g == 'Promo don': return (5, g)
    if g in ('Indisponible', 'Absent'): return (6, g)
    if g == 'Non planifié': return (7, g)
    return (2, '99:99', g.lower())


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
    for rw in sorted(rows_, key=lambda x: (_gkey(x[1], day_), _ckey(x[5]), x[3])):
        groups_.setdefault(rw[1], []).append(rw)
    colours, gi = {}, 0
    for g in groups_:
        if g != MIXTE:
            colours[g] = GROUP_FILLS[gi % len(GROUP_FILLS)]; gi += 1
    c_matin = next((v for k, v in colours.items() if k.startswith('MDD matin')), GROUP_FILLS[0])
    c_apm = next((v for k, v in colours.items() if k.startswith('MDD apmidi')), GROUP_FILLS[1])
    for g, rws in groups_.items():
        for rw in rws:
            vals = [rw[0], rw[1], rw[3], rw[4], rw[5], rw[6], rw[7], rw[8], rw[9]]
            for i, val in enumerate(vals, 1):
                col_ = (c_matin if i <= 3 else c_apm) if g == MIXTE else colours[g]
                c_ = eq.cell(er, i, val); c_.fill = PatternFill('solid', fgColor=col_); c_.font = Font(name='Arial', size=10)
            eq.cell(er, 1).number_format = DFMT
            er += 1
    er += 1
for col, w in zip('ABCDEFGHI', [27, 34, 24, 7, 16, 8, 8, 20, 90]):
    eq.column_dimensions[col].width = w
eq.freeze_panes = 'A2'; eq.auto_filter.ref = f'A1:I{er - 2}'

# --- onglet Règles ---
note = out.create_sheet('Règles')
rules = [
    'Règles appliquées (cycle source : ' + os.path.basename(SRC) + ')',
    'Capacités par jour (une place libérée le matin n\'est pas reprise l\'après-midi) : CDG74 orange 5, Terractem jaune 5, Terractem vert 8 ; MDD sans limite mais à minimiser.',
    'Préférences : MDD matin -> CDG74 orange ; collectes -> Terractem vert ; MDD apmidi -> Terractem jaune ; libre si nécessaire.',
    'Groupes : MDD matin (arrivée avant 13h00), MDD apmidi (arrivée à partir de 13h00), chaque collecte mobile (numéro en colonne B ou, à défaut, lieu + horaires de collecte dans les 5 premières lignes du jour). Samedis inclus quand quelqu\'un y travaille. Collectes sans personne comptée non listées.',
    'Personnes comptées : rattachées à MTY et dont la voiture reste à MTY (MDD, bureau/réunion à MTY, départ en collecte). Une personne qui travaille à ASSE ce jour-là n\'est pas comptée.',
    'Personnel d\'ASSE venant à la MDD : uniquement au parking CDG74 orange (seul badge), matin comme après-midi ; arrivées à la même heure = un seul véhicule.',
    'Mention « direct mty » : la personne se gare à MTY comme le personnel de MTY ; la mention est reprise en Remarque.',
    'Saturation : sur une collecte mobile, l\'ERDcohér et le SPV (bloc ERD+SPV) vont en priorité au parking MDD.',
    'Non pris en compte (aucun tableau) : Emmanuelle Dequidt, Laurence Reinert, Sandrine Monastiri, Cathy Arnaud. Chauffeurs non comptés aux parkings sauf journée uniquement Collation ou uniquement Secrétaire. Lina Kasmi et Clarisse Ngolo rattachées à ASSE.',
    'Catégories : SEC = ERDcohér (case rose ; vert pâle = ERD), COLLATION = Coll, SPV, MRC (traité comme SPV), EPD, IDE (IDE, M4, PA, TMC, sans poste), Autre = uniquement bureau/réunion.',
    '« trajets mty X » : X désigne la collecte de la personne.',
    'Cases barrées (trait diagonal) ou grisées : contenu repris en Remarque après « Annulé: » ; plus de 3 cases annulées dans la journée = personne indisponible (groupe Indisponible, non comptée aux parkings).',
    'Formation (mention « form… ») ; « form » + « relation » ou « hygi » = formation à Décines, « à Décines » en Remarque.',
    'Mentions de la ligne Pauses du vendredi (ou de la ligne sans libellé juste au-dessus) : en Remarque du samedi si la personne a des horaires le samedi ; en Remarque du vendredi si elles parlent de « trajet » ou si la personne n\'a pas d\'horaires le samedi.',
    'Collectes mobiles (Détail, Equipes) : Groupe = LIEU / LOCAL ; collectes classées par heure de début ; colonne Horaires = heure de départ > début - fin de la collecte (vide pour les chauffeurs).',
    'IDEcohér : IDE (onglet IDE-MRC-SPV) ayant ce jour-là une case rose-mauve (couleur FF6699, comme l\'ERDcohér) ; compté comme IDE pour les parkings.',
    'Colonnes O à Z : comptage global d\'un groupe réparti sur plusieurs parkings.',
    'Onglet Détail : une ligne par personne et par jour. Bleu clair = personnel d\'ASSE (départs, sur place), rose clair = promo don (départ MTY, prend la place du véhicule EFS).',
    'Arrivée / Sortie : heure la plus tôt / la plus tard saisies dans les cases de la personne (hors pauses, total et cases annulées).',
    'RTP, RTT, CP, RH ou FERIE seul ce jour-là (« RTP +++ » compris) : colonne Catégorie (groupe Absent). Sinon (ex. « 1/2 RTT ») : colonne Remarque.',
    'Remarque : tâches annexes (visite médicale, réunion, phoning…) avec leurs horaires ; « dont … » ajouté en complément (+gédéon) ; si une tâche commence plus tôt, l\'arrivée est avancée.',
    'Sur place ASSE : Gondry, Mendes, Martelli en SEC -> SEC ; Charlet, Duding, Dujardin -> BUR.',
    'Onglet Equipes : groupes MDD matin, MDD apmidi, collectes, sur place, formation, promo don, indisponibles/absents, non planifiés ; fonctions chauffeurs, ERDcohér, SEC, ERD, BUR, promo don, Coll, SPV, MRC, EPD, IDE. IDE de la MDD arrivant entre 10h et 12h sans réunion ni formation : « MDD matin / MDD apmidi », couleur du matin jusqu\'à la colonne C puis de l\'après-midi.',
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
