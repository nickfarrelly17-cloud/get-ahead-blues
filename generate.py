"""
generate.py — Bristol Blues site generator
--------------------------------------------
Put this file in the same folder as "Blues Website.xlsx" and template.html.

Usage:
    python generate.py

Output:
    index.html  (push this to GitHub Pages)

Requirements:
    pip install openpyxl
"""

import re
from openpyxl import load_workbook

# ── CONFIG ──────────────────────────────────────────────────────────────
EXCEL_FILE    = 'Blues Website.xlsx'
TEMPLATE_FILE = 'template.html'
OUTPUT_FILE   = 'index.html'
# ──────────────────────────────────────────────────────────────────────

# ── Helpers ───────────────────────────────────────────────────────────

def sheet_rows(wb, sheet):
    """Row dicts keyed by header. NOTE: unsafe if a sheet has duplicate
    header text — see hitter_pitch_type_rows() below for that case."""
    ws = wb[sheet]
    data = list(ws.iter_rows(values_only=True))
    headers = data[0]
    return [dict(zip(headers, row)) for row in data[1:]
            if any(v is not None for v in row)]

def parse_num(v, default=None):
    if v is None:
        return default
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except (ValueError, TypeError):
        return default

def js(v):
    """Convert a Python value to a JS literal string."""
    if v is None:
        return 'null'
    if isinstance(v, bool):
        return 'true' if v else 'false'
    if isinstance(v, (int, float)):
        if v != v:  # NaN check
            return 'null'
        return repr(v)
    if isinstance(v, str):
        escaped = (v.replace('\\', '\\\\')
                    .replace("'", "\\'")
                    .replace('\n', '\\n')
                    .replace('\r', ''))
        return f"'{escaped}'"
    if isinstance(v, dict):
        inner = ', '.join(f"'{k}':{js(val)}" for k, val in v.items())
        return '{' + inner + '}'
    if isinstance(v, list):
        return '[' + ', '.join(js(i) for i in v) + ']'
    return 'null'

def obj_to_js(obj, indent='  '):
    lines = [f"{indent}'{k}': {js(v)}" for k, v in obj.items()]
    return '{\n' + ',\n'.join(lines) + '\n}'


def hitter_pitch_type_rows(wb):
    """'Hitter Splits By Pitch Type' has the header 'Swing %' repeated
    (FB's and OFS's swing columns are both literally 'Swing %'), which
    breaks a normal dict(zip(headers,row)) parse — the second one silently
    overwrites the first. Parse by fixed column position instead.
    Column order: Player, FB AVG, FB OPS, FB Chase, FB Whiff, FB Swing,
                  BB AVG, BB OPS, BB Chase, BB Whiff, BB Swing,
                  OFS AVG, OFS OPS, OFS Chase, OFS Whiff, OFS Swing
    """
    ws = wb['Hitter Splits By Pitch Type']
    rows = list(ws.iter_rows(values_only=True))[1:]
    out = {}
    for r in rows:
        if not any(v is not None for v in r):
            continue
        name = r[0]
        if not name:
            continue
        out[name] = {
            'FB':  {'avg': parse_num(r[1]),  'ops': parse_num(r[2]),  'chase': parse_num(r[3]),  'whiff': parse_num(r[4]),  'swing': parse_num(r[5])},
            'BB':  {'avg': parse_num(r[6]),  'ops': parse_num(r[7]),  'chase': parse_num(r[8]),  'whiff': parse_num(r[9]),  'swing': parse_num(r[10])},
            'OFS': {'avg': parse_num(r[11]), 'ops': parse_num(r[12]), 'chase': parse_num(r[13]), 'whiff': parse_num(r[14]), 'swing': parse_num(r[15])},
        }
    return out


# ── Load workbook ────────────────────────────────────────────────────

print(f'Reading {EXCEL_FILE}...')
wb = load_workbook(EXCEL_FILE, data_only=True)

hitter_splits    = {r['Player']: r for r in sheet_rows(wb, 'Hitter Splits') if r.get('Player')}
hitter_pitch     = hitter_pitch_type_rows(wb)
pitcher_usage    = {r['Player']: r for r in sheet_rows(wb, 'Pitcher Usage') if r.get('Player')}
pitcher_pitch    = {r['Player']: r for r in sheet_rows(wb, 'Pitch Type By Pitcher') if r.get('Player')}
pitcher_splits   = {r['Player']: r for r in sheet_rows(wb, 'Pitcher Splits') if r.get('Player')}
leverage_rows    = [r for r in sheet_rows(wb, 'Leverage+ (Active)') if r.get('Pitcher')]
hhi_rows         = [r for r in sheet_rows(wb, 'HHI') if r.get('Pitcher')] if 'HHI' in wb.sheetnames else []
backstop_rows    = [r for r in sheet_rows(wb, 'Backstop+') if r.get('Player')]

# The opposing-lineup sheet is named per opponent, e.g. "Newport Opposing Lineup".
# Find any sheet ending in "Opposing Lineup" and pull the opponent name from its title.
opp_sheet_name = next((s for s in wb.sheetnames if s.strip().lower().endswith('opposing lineup')), None)
if opp_sheet_name:
    opponent_name = opp_sheet_name[:-len('Opposing Lineup')].strip() or 'Opponent'
    opp_hitter_rows = [r for r in sheet_rows(wb, opp_sheet_name) if r.get('Player')]
else:
    opponent_name = 'Opponent'
    opp_hitter_rows = []

# Same pattern for the opposing pitchers sheet, e.g. "Newport Opposing Pitchers".
opp_pitchers_sheet_name = next((s for s in wb.sheetnames if s.strip().lower().endswith('opposing pitchers')), None)
if opp_pitchers_sheet_name:
    opp_pitchers_opponent = opp_pitchers_sheet_name[:-len('Opposing Pitchers')].strip() or 'Opponent'
    if opponent_name == 'Opponent':
        opponent_name = opp_pitchers_opponent
    opp_pitcher_rows = [r for r in sheet_rows(wb, opp_pitchers_sheet_name) if r.get('Player')]
else:
    opp_pitcher_rows = []

# ── Build hitters ─────────────────────────────────────────────────────

hitters_out = []
for name, h in hitter_splits.items():
    pd_raw = hitter_pitch.get(name, {})
    pd = {}
    for k in ['FB', 'BB', 'OFS']:
        entry = pd_raw.get(k, {})
        if entry.get('avg') is not None:
            pd[k] = entry
    hitters_out.append({
        'name':     name,
        'rhpAvg':   parse_num(h.get('RHP AVG')),
        'rhpOps':   parse_num(h.get('RHP OPS')),
        'rhpChase': parse_num(h.get('RHP Chase')),
        'rhpWhiff': parse_num(h.get('RHP Whiff')),
        'lhpAvg':   parse_num(h.get('LHP AVG')),
        'lhpOps':   parse_num(h.get('LHP OPS')),
        'lhpChase': parse_num(h.get('LHP Chase')),
        'lhpWhiff': parse_num(h.get('LHP Whiff')),
        'pitchData': pd if pd else None,
    })

# ── Build pitchers ────────────────────────────────────────────────────

def pitch_detail(pp, prefix):
    avg = pp.get(f'{prefix} AVG')
    if avg is None:
        return None
    return {
        'strike': parse_num(pp.get(f'{prefix} Strike')),
        'avg':    parse_num(avg),
        'ops':    parse_num(pp.get(f'{prefix} OPS')),
        'chase':  parse_num(pp.get(f'{prefix} Chase')),
        'whiff':  parse_num(pp.get(f'{prefix} Whiff')),
    }

pitchers_out = []
all_pitcher_names = set(pitcher_usage) | set(pitcher_pitch) | set(pitcher_splits)
for name in all_pitcher_names:
    pu = pitcher_usage.get(name, {})
    pp = pitcher_pitch.get(name, {})
    sp = pitcher_splits.get(name, {})

    details = {k: pitch_detail(pp, k) for k in ['FB', 'BB', 'OFS']}
    details = {k: v for k, v in details.items() if v}

    pitchers_out.append({
        'name':         name,
        'fbPct':        parse_num(pu.get('FB %')),
        'bbPct':        parse_num(pu.get('BB%')),
        'ofsPct':       parse_num(pu.get('OFS%')),
        'firstPitch':   pu.get('First Pitch'),
        'twoStrikes':   pu.get('2-Strikes'),
        'pitcherAhead': pu.get('Pitcher Ahead'),
        'hitterAhead':  pu.get('Hitter Ahead'),
        'risp':         pu.get('RISP'),
        'pitchDetails': details if details else None,
        'rhhAvg':       parse_num(sp.get('RHH AVG')),
        'rhhOps':       parse_num(sp.get('RHH OPS')),
        'rhhChase':     parse_num(sp.get('RHH Chase')),
        'rhhWhiff':     parse_num(sp.get('RHH Whiff')),
        'rhhStrike':    parse_num(sp.get('RHH Strike')),
        'rhhK':         parse_num(sp.get('RHH K')),
        'rhhFp':        parse_num(sp.get('RHH FP')),
        'lhhAvg':       parse_num(sp.get('LHH AVG')),
        'lhhOps':       parse_num(sp.get('LHH OPS')),
        'lhhChase':     parse_num(sp.get('LHH Chase')),
        'lhhWhiff':     parse_num(sp.get('LHH Whiff')),
        'lhhStrike':    parse_num(sp.get('LHH Strike')),
        'lhhK':         parse_num(sp.get('LHH K')),
        'lhhFp':        parse_num(sp.get('LHH FP')),
    })

# ── Build leverage ───────────────────────────────────────────────────

leverage_out = [
    {
        'name':  r['Pitcher'],
        'bf':    parse_num(r.get('BF')),
        'score': parse_num(r.get('Leverage+')),
    }
    for r in leverage_rows
]

hhi_out = [
    {
        'name': r['Pitcher'],
        'hhi':  parse_num(r.get('HHI')),
    }
    for r in hhi_rows
]

# ── Build backstop+ ───────────────────────────────────────────────────

backstop_out = [
    {
        'name':  r['Player'],
        'score': parse_num(r.get('Backstop+')),
    }
    for r in backstop_rows
]

# ── Build opposing hitters (scouting: number / bats / speed / attack / avoid) ─

opp_hitters_out = [
    {
        'number': r.get('Number'),
        'name':   r['Player'],
        'bats':   r.get('Handedness'),
        'speed':  r.get('Speed Color'),
        'attack': r.get('Attack'),
        'avoid':  r.get('Avoid'),
    }
    for r in opp_hitter_rows
]

# ── Build opposing pitchers (scouting: pitch mix / tendencies / LHH-RHH notes) ─

def notes_list(cell):
    """LHH/RHH note cells may have multiple bullets, one per line (Alt+Enter
    in Excel), optionally each starting with '- '. Split on newlines first;
    fall back to ';' if the cell is a single line."""
    if not cell:
        return []
    text = str(cell)
    parts = text.split('\n') if '\n' in text else text.split(';')
    cleaned = []
    for p in parts:
        p = p.strip()
        if p.startswith('-'):
            p = p[1:].strip()
        if p:
            cleaned.append(p)
    return cleaned

opp_pitchers_out = [
    {
        'number':       r.get('Number'),
        'throws':       r.get('Throws'),
        'name':         r['Player'],
        'topNote':      r.get('Top Thing to Know'),
        'numPitches':   parse_num(r.get('Num Pitches')),
        'pitchMix':     r.get('Pitch Mix'),
        'velo':         r.get('Velo (Sits/Tops)') or r.get('Velo'),
        'firstPitch':   r.get('First Pitch'),
        'twoStrikes':   r.get('Two Strikes'),
        'hitterAhead':  r.get('Hitter Ahead'),
        'pitcherAhead': r.get('Pitcher Ahead'),
        'lhhNotes':     notes_list(r.get('LHH Notes')),
        'rhhNotes':     notes_list(r.get('RHH Notes')),
    }
    for r in opp_pitcher_rows
]

# ── Build park factor (transpose: columns -> park entries) ────────────

ws_park = wb['Park Factor Pitcher Recs']
park_rows = list(ws_park.iter_rows(values_only=True))
park_headers = park_rows[0]  # ('Rank', 'Alumni Field', 'Cardines Field', ...)
park_names = park_headers[1:]

# Keep only rows where Rank is an actual number (sheet has trailing blank rows)
ranked_rows = [r for r in park_rows[1:] if isinstance(r[0], (int, float))]
ranked_rows.sort(key=lambda r: r[0])  # rank ascending

parkFactor_out = []
for col_idx, park in enumerate(park_names, start=1):
    if not park:
        continue
    rankings = [r[col_idx] for r in ranked_rows if r[col_idx]]
    parkFactor_out.append({'park': park, 'rankings': rankings})

# ── Build JS array strings ────────────────────────────────────────────

h_js  = 'const hitters2026 = [\n'    + ',\n'.join(obj_to_js(x) for x in hitters_out)    + '\n];'
p_js  = 'const pitchers2026 = [\n'   + ',\n'.join(obj_to_js(x) for x in pitchers_out)   + '\n];'
l_js  = 'const leverage2026 = [\n'   + ',\n'.join(obj_to_js(x) for x in leverage_out)   + '\n];'
hh_js = 'const hhi2026 = [\n'       + ',\n'.join(obj_to_js(x) for x in hhi_out)         + '\n];'
b_js  = 'const backstop2026 = [\n'   + ',\n'.join(obj_to_js(x) for x in backstop_out)   + '\n];'
pk_js = 'const parkFactor2026 = [\n' + ',\n'.join(obj_to_js(x) for x in parkFactor_out) + '\n];'
oh_js = 'const oppHitters2026 = [\n' + ',\n'.join(obj_to_js(x) for x in opp_hitters_out) + '\n];'
op_js = 'const oppPitchers2026 = [\n' + ',\n'.join(obj_to_js(x) for x in opp_pitchers_out) + '\n];'

# ── Inject into template ──────────────────────────────────────────────

print(f'Reading {TEMPLATE_FILE}...')
html = open(TEMPLATE_FILE, encoding='utf-8').read()

html = re.sub(r'const hitters2026 = \[\];\s*// \{\{HITTERS_2026\}\}',       h_js,  html)
html = re.sub(r'const pitchers2026 = \[\];\s*// \{\{PITCHERS_2026\}\}',     p_js,  html)
html = re.sub(r'const leverage2026 = \[\];\s*// \{\{LEVERAGE_2026\}\}',     l_js,  html)
html = re.sub(r'const hhi2026 = \[\];\s*// \{\{HHI_2026\}\}',               hh_js, html)
html = re.sub(r'const backstop2026 = \[\];\s*// \{\{BACKSTOP_2026\}\}',     b_js,  html)
html = re.sub(r'const parkFactor2026 = \[\];\s*// \{\{PARK_FACTOR_2026\}\}', pk_js, html)
html = re.sub(r'const oppHitters2026 = \[\];\s*// \{\{OPP_HITTERS_2026\}\}', oh_js, html)
html = re.sub(r'const oppPitchers2026 = \[\];\s*// \{\{OPP_PITCHERS_2026\}\}', op_js, html)
html = html.replace('__OPP_TEAM_NAME__', opponent_name)

with open(OUTPUT_FILE, 'w', encoding='utf-8') as f:
    f.write(html)

print(f'Done! {len(hitters_out)} hitters, {len(pitchers_out)} pitchers, '
      f'{len(leverage_out)} leverage rows, {len(hhi_out)} HHI rows, '
      f'{len(backstop_out)} catchers, '
      f'{len(parkFactor_out)} parks, {len(opp_hitters_out)} opposing hitters, '
      f'{len(opp_pitchers_out)} opposing pitchers ({opponent_name})')
print(f'Output: {OUTPUT_FILE}')
print('Push index.html to GitHub Pages to go live.')
