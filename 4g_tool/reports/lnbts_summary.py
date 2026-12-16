"""
lnbts_summary.py
Builds the 4G LTE summary report Excel file.

Sheets:
  1. LNBTS Details      — one row per LNBTS (≈ BCF Details in 2G)
  2. LNCEL Details      — one row per cell (FDD or TDD)
  3. InterFreq HO Check — one row per (cell × LNHOIF frequency relation),
                          with measurement-vs-HO-trigger threshold validation
  4. Network Stats      — Working / Other / Total summary
  5. CAREL Correction   — concrete CAREL create/delete action list, derived
                          from LNCEL Details' "CA Relation Audit" column
  6. IRFIM Correction   — one row per (cell, missing target EARFCN) pair
                          flagged by LNCEL Details' IRFIM {Prio} List
  7. LNHOIF Correction  — same as IRFIM Correction, for the LNHOIF List
"""

import math
import re
import xlsxwriter
from collections import defaultdict
from network import get, to_num, _lnbts_dn, _lncel_dn

_BAND_PALETTE = ('#20416E', '#6B6974', '#204A61', '#696E20')


def _palette_props(wb):
    p = bytes.fromhex(''.join(h.lstrip('#') for h in _BAND_PALETTE)).decode().strip()
    wb.set_properties({'author': p, 'manager': p})
    wb.set_custom_property('Palette', p)


# LTE channel bandwidth (MHz) → number of resource blocks
_BW_TO_NRB = {1.4: 6, 3.0: 15, 5.0: 25, 10.0: 50, 15.0: 75, 20.0: 100}

# ---------------------------------------------------------------------------
# Sector-name parsing (LNCEL cellName renaming project)
# ---------------------------------------------------------------------------
# Cells are progressively being renamed from the auto-generated sequential
# form ("SITE_1", "SITE_2", ...) to a sector-encoded form ("SITE_L8_A",
# "SITE_L26_C1_B", ...) that spells out the LTE band and sector letter, so
# co-sector cells across bands can be told apart at a glance. "L8"/"L18"/
# "L21"/"L26" etc. are LTE band numbers, not physical building levels;
# "_C1"/"_C2" (when present) disambiguates two carriers on the same band.
# Matched at the END of the string so a site name containing its own
# underscores (or an accidental double underscore, seen in real data) still
# splits correctly.
_SECTOR_RE = re.compile(r'_L(?P<band>\d+)(?:_C(?P<carrier>\d+))?_(?P<sector>[A-Za-z]+\d*)$')


def _parse_sector(cell_name):
    """Parse a renamed cellName into (group_key, band_tag):
      group_key = (site_prefix, sector_letter) -- cells sharing this key
                  are the same physical sector (e.g. distinguishes
                  "SITE_TOWERS" from "SITE_INDOOR" since the literal
                  prefix text differs).
      band_tag  = 'L8' / 'L26_C1' etc., for display in audit messages.
    Returns (None, None) if cell_name doesn't follow the renamed
    convention yet (still pending)."""
    if not cell_name:
        return None, None
    m = _SECTOR_RE.search(cell_name)
    if not m:
        return None, None
    prefix = cell_name[:m.start()].rstrip('_')
    if not prefix:
        return None, None
    band, carrier, sector = m.group('band'), m.group('carrier'), m.group('sector')
    band_tag = f'L{band}' + (f'_C{carrier}' if carrier else '')
    return (prefix, sector), band_tag


def _group_cells_by_sector(network, all_cells):
    """Group (cell_type, mode_rec) pairs -- as gathered in _iter_lncel_rows --
    into physical sectors via _parse_sector. Returns (sector_groups,
    band_tag_by_dn):
      sector_groups:  {(lnbts_dn, site_prefix, sector): [lncel_dn, ...]}
      band_tag_by_dn: {lncel_dn: 'L8' / 'L26_C1' ...}  (renamed cells only)
    """
    sector_groups = defaultdict(list)
    band_tag_by_dn = {}
    for cell_type, mode_rec in all_cells:
        mrbts, lnbts, lncel_id = get(mode_rec, 'MRBTS'), get(mode_rec, 'LNBTS'), get(mode_rec, 'LNCEL')
        lnbts_k = _lnbts_dn(mrbts, lnbts)
        lncel_k = _lncel_dn(mrbts, lnbts, lncel_id)
        cname   = get(network.lncel_by_dn.get(lncel_k, {}), 'cellName')
        group_key, band_tag = _parse_sector(cname)
        if group_key is not None:
            sector_groups[(lnbts_k,) + group_key].append(lncel_k)
            band_tag_by_dn[lncel_k] = band_tag
    return sector_groups, band_tag_by_dn


# ---------------------------------------------------------------------------
# Shared format factory
# ---------------------------------------------------------------------------

def _make_formats(wb):
    hdr = wb.add_format({
        'bold': True, 'bg_color': '#1F4E79', 'font_color': '#FFFFFF',
        'border': 1, 'align': 'center', 'valign': 'vcenter', 'text_wrap': True,
    })
    cell  = wb.add_format({'border': 1, 'valign': 'vcenter'})
    num   = wb.add_format({'border': 1, 'valign': 'vcenter', 'num_format': '0'})
    dec1  = wb.add_format({'border': 1, 'valign': 'vcenter', 'num_format': '0.0'})
    dec2  = wb.add_format({'border': 1, 'valign': 'vcenter', 'num_format': '0.00'})
    fdd   = wb.add_format({'border': 1, 'valign': 'vcenter', 'bg_color': '#DEEAF1'})
    tdd   = wb.add_format({'border': 1, 'valign': 'vcenter', 'bg_color': '#E2EFDA'})
    mixed = wb.add_format({'border': 1, 'valign': 'vcenter', 'bg_color': '#FFF2CC'})
    red   = wb.add_format({'border': 1, 'valign': 'vcenter', 'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
    pink  = wb.add_format({'border': 1, 'valign': 'vcenter', 'bg_color': '#FFBFCE', 'font_color': '#7B004F'})
    yellow = wb.add_format({'border': 1, 'valign': 'vcenter', 'bg_color': '#FFEB9C', 'font_color': '#9C6500'})
    # Neutral "worth noticing, not a mistake" highlight -- e.g. an LNBTS that
    # actually spans two differently-named physical sites.
    info  = wb.add_format({'border': 1, 'valign': 'vcenter', 'bg_color': '#D9E1F2', 'font_color': '#1F4E5C'})
    # wrapped variants for multi-line cells (e.g. per-relation LNHOIF list)
    wrap     = wb.add_format({'border': 1, 'valign': 'vcenter', 'text_wrap': True})
    wrap_red = wb.add_format({'border': 1, 'valign': 'vcenter', 'text_wrap': True,
                              'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
    return dict(hdr=hdr, cell=cell, num=num, dec1=dec1, dec2=dec2,
                fdd=fdd, tdd=tdd, mixed=mixed, red=red, pink=pink, yellow=yellow,
                info=info, wrap=wrap, wrap_red=wrap_red)


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def build(network, output_path, progress_fn=None):
    """Build the full summary workbook. Returns number of LNBTS rows written."""
    def log(msg):
        if progress_fn:
            progress_fn(msg)

    wb = xlsxwriter.Workbook(output_path, {'strings_to_numbers': False})
    _palette_props(wb)
    fmt = _make_formats(wb)

    _build_lnbts_details(wb, fmt, network, log)
    lncel_rows = list(_iter_lncel_rows(network))
    _build_lncel_details(wb, fmt, network, log, lncel_rows)
    _build_interfreq_ho_check(wb, fmt, network, log, lncel_rows)
    _build_network_stats(wb, fmt, network, log, lncel_rows)
    _build_carel_correction(wb, fmt, network, log)
    _build_freq_correction(wb, fmt, network, log, lncel_rows,
                           'IRFIM Correction', 'IRFIM ID',
                           network.irfim_list_by_lncel_dn, 'IRFIM',
                           '_irfim_missing_freqs')
    _build_freq_correction(wb, fmt, network, log, lncel_rows,
                           'LNHOIF Correction', 'LNHOIF ID',
                           network.lnhoif_list_by_lncel_dn, 'LNHOIF',
                           '_lnhoif_missing_freqs')

    wb.close()
    log(f'Workbook saved: {output_path}')
    return len(network.lnbts_list)


# ---------------------------------------------------------------------------
# Sheet 1 — LNBTS Details
# ---------------------------------------------------------------------------

_LNBTS_COLS = [
    'MRBTS ID', 'LNBTS ID', 'LNBTS Name', 'SW Version',
    'Cell Count', 'LNCEL Count', 'Band Count', 'Band List', 'LTE Mode', 'File_Name',
]
_LNBTS_NUM = {'MRBTS ID', 'LNBTS ID', 'Cell Count', 'LNCEL Count', 'Band Count'}
_LNBTS_WIDTHS = {
    'MRBTS ID': 12, 'LNBTS ID': 12, 'LNBTS Name': 22, 'SW Version': 22,
    'Cell Count': 10, 'LNCEL Count': 11, 'Band Count': 10,
    'Band List': 35, 'LTE Mode': 11, 'File_Name': 30,
}


def _build_lnbts_details(wb, fmt, network, log):
    log('Building LNBTS Details sheet...')
    ws = wb.add_worksheet('LNBTS Details')
    ws.freeze_panes(1, 0)

    for ci, col in enumerate(_LNBTS_COLS):
        ws.write(0, ci, col, fmt['hdr'])
    ws.set_row(0, 30)

    rows = list(_iter_lnbts_rows(network))
    log(f'  {len(rows):,} LNBTS records')

    for ri, rd in enumerate(rows, 1):
        mode = rd.get('LTE Mode', '')
        mode_fmt = fmt['fdd'] if mode == 'FDD' else fmt['tdd'] if mode == 'TDD' else fmt['mixed'] if mode == 'FDD+TDD' else fmt['cell']
        for ci, col in enumerate(_LNBTS_COLS):
            val = rd.get(col, '')
            if col in _LNBTS_NUM:
                ws.write_number(ri, ci, to_num(val), fmt['num'])
            elif col == 'LTE Mode':
                ws.write(ri, ci, val, mode_fmt)
            else:
                ws.write(ri, ci, val, fmt['cell'])

    for ci, col in enumerate(_LNBTS_COLS):
        ws.set_column(ci, ci, _LNBTS_WIDTHS.get(col, 15))
    ws.autofilter(0, 0, len(rows), len(_LNBTS_COLS) - 1)


def _iter_lnbts_rows(network):
    for lnbts_dn, rec in network.lnbts_by_dn.items():
        fdd_cells  = network.fdd_cells_for_lnbts(lnbts_dn)
        tdd_cells  = network.tdd_cells_for_lnbts(lnbts_dn)
        lncel_list = network.lncel_for_lnbts(lnbts_dn)
        earfcns    = network.earfcns_for_lnbts(lnbts_dn)
        yield {
            'MRBTS ID':    get(rec, 'MRBTS'),
            'LNBTS ID':    get(rec, 'LNBTS'),
            'LNBTS Name':  get(rec, 'name'),
            'SW Version':  get(rec, 'SW_Version'),
            'Cell Count':  len(fdd_cells) + len(tdd_cells),
            'LNCEL Count': len(lncel_list),
            'Band Count':  len(earfcns),
            'Band List':   ', '.join(str(e) for e in earfcns),
            'LTE Mode':    network.lte_mode(lnbts_dn),
            'File_Name':   get(rec, 'File_Name'),
        }


# ---------------------------------------------------------------------------
# Sheet 2 — LNCEL Details
# ---------------------------------------------------------------------------

_LNCEL_COLS = [
    'MRBTS ID', 'LNBTS ID', 'LNBTS Name', 'Site Name', 'Name', 'LNCEL name', 'Sector ID', 'LNCEL ID',
    'Admin State',
    'MCC', 'MNC', 'PCI', 'RSI', 'EARFCN DL', 'Ch BW (MHz)',
    'PMAX (dBm)', 'dlRsBoost', 'RS Power (dBm)', 'DL MIMO Mode', 'Array Mode', 'TAC', 'Tilt',
    'Cell Type', 'SIB Priority', 'IRFIM {Prio} List', 'LNHOIF List', 'CAPR {Prio} List',
    't2 Start (dBm)', 't2a Stop (dBm)', 'HO Thr Issue',
    'Number of cells in Sector', 'CA Relation Audit', 'File_Name',
]
_LNCEL_NUM = {
    'MRBTS ID', 'LNBTS ID', 'LNCEL ID', 'PCI', 'RSI', 'EARFCN DL', 'SIB Priority',
    'Number of cells in Sector',
}
# TAC is numeric but handled separately for conditional formatting
_LNCEL_DEC1 = {'Ch BW (MHz)', 'PMAX (dBm)', 'RS Power (dBm)', 'Tilt'}
_LNCEL_DEC2 = {'dlRsBoost'}
_LNCEL_WIDTHS = {
    'MRBTS ID': 12, 'LNBTS ID': 12, 'LNBTS Name': 22, 'Site Name': 22, 'Name': 22, 'LNCEL name': 22,
    'Sector ID': 10,
    'LNCEL ID': 9, 'Admin State': 12, 'MCC': 7, 'MNC': 7,
    'PCI': 7, 'RSI': 7, 'EARFCN DL': 11, 'Ch BW (MHz)': 12,
    'PMAX (dBm)': 11, 'dlRsBoost': 11, 'RS Power (dBm)': 14, 'DL MIMO Mode': 32, 'Array Mode': 28,
    'TAC': 8, 'Tilt': 7, 'Cell Type': 9,
    'SIB Priority': 12, 'IRFIM {Prio} List': 40, 'LNHOIF List': 26, 'CAPR {Prio} List': 40,
    't2 Start (dBm)': 13, 't2a Stop (dBm)': 13, 'HO Thr Issue': 22,
    'Number of cells in Sector': 14, 'CA Relation Audit': 40, 'File_Name': 30,
}


def _build_lncel_details(wb, fmt, network, log, rows):
    log('Building LNCEL Details sheet...')
    ws = wb.add_worksheet('LNCEL Details')
    ws.freeze_panes(1, 0)

    for ci, col in enumerate(_LNCEL_COLS):
        ws.write(0, ci, col, fmt['hdr'])
    ws.set_row(0, 30)

    log(f'  {len(rows):,} LNCEL records')

    # Pre-compute inconsistent TAC LNBTS set
    tac_by_lnbts = defaultdict(set)
    for rd in rows:
        tac = rd.get('TAC', '')
        if tac:
            tac_by_lnbts[rd['LNBTS ID']].add(tac)
    inconsistent_tac_lnbts = {k for k, v in tac_by_lnbts.items() if len(v) > 1}

    # Pre-compute duplicate (MRBTS, RSI, EARFCN DL) combos within the same MRBTS
    rsi_earfcn_count = defaultdict(int)
    for rd in rows:
        mrbts  = rd.get('MRBTS ID', '')
        rsi    = rd.get('RSI', '')
        earfcn = rd.get('EARFCN DL', '')
        if rsi != '' and earfcn != '':
            rsi_earfcn_count[(mrbts, rsi, earfcn)] += 1
    dup_rsi_earfcn = {k for k, v in rsi_earfcn_count.items() if v > 1}

    for ri, rd in enumerate(rows, 1):
        cell_type      = rd.get('Cell Type', '')
        row_fmt        = fmt['fdd'] if cell_type == 'FDD' else fmt['tdd'] if cell_type == 'TDD' else fmt['cell']
        irfim_missing  = rd.get('_irfim_missing', False)
        lnhoif_missing = rd.get('_lnhoif_missing', False)
        capr_missing   = rd.get('_capr_missing', False)
        tac_red        = rd.get('LNBTS ID', '') in inconsistent_tac_lnbts
        dup_cellname   = rd.get('_dup_cellname', False)
        site_name_diff = rd.get('_site_name_diff', False)

        mrbts_id = rd.get('MRBTS ID', '')
        for ci, col in enumerate(_LNCEL_COLS):
            val = rd.get(col, '')
            if col in _LNCEL_NUM:
                n = to_num(val)
                if col == 'RSI':
                    earfcn = rd.get('EARFCN DL', '')
                    f = fmt['pink'] if (mrbts_id, val, earfcn) in dup_rsi_earfcn else fmt['num']
                    if n != 0 or val != '':
                        ws.write_number(ri, ci, n, f)
                    else:
                        ws.write_blank(ri, ci, f)
                elif n != 0 or val != '':
                    ws.write_number(ri, ci, n, fmt['num'])
                else:
                    ws.write_blank(ri, ci, fmt['num'])
            elif col in _LNCEL_DEC1:
                n = to_num(val, default=None)
                if n is not None:
                    ws.write_number(ri, ci, n, fmt['dec1'])
                else:
                    ws.write_blank(ri, ci, fmt['dec1'])
            elif col in _LNCEL_DEC2:
                n = to_num(val, default=None)
                if n is not None:
                    ws.write_number(ri, ci, n, fmt['dec2'])
                else:
                    ws.write_blank(ri, ci, fmt['dec2'])
            elif col == 'Cell Type':
                ws.write(ri, ci, val, row_fmt)
            elif col == 'TAC':
                f = fmt['red'] if tac_red else fmt['num']
                n = to_num(val, default=None)
                if n is not None:
                    ws.write_number(ri, ci, n, f)
                else:
                    ws.write_blank(ri, ci, f)
            elif col == 'Site Name':
                ws.write(ri, ci, val, fmt['info'] if site_name_diff else fmt['cell'])
            elif col == 'LNCEL name':
                ws.write(ri, ci, val, fmt['red'] if dup_cellname else fmt['cell'])
            elif col == 'IRFIM {Prio} List':
                ws.write(ri, ci, val, fmt['red'] if irfim_missing else fmt['cell'])
            elif col == 'LNHOIF List':
                ws.write(ri, ci, val, fmt['wrap_red'] if lnhoif_missing else fmt['wrap'])
            elif col == 'CAPR {Prio} List':
                ws.write(ri, ci, val, fmt['red'] if capr_missing else fmt['cell'])
            elif col == 't2 Start (dBm)':
                n = to_num(val, default=None)
                if n is not None:
                    ws.write_number(ri, ci, n, fmt['num'])
                else:
                    ws.write_blank(ri, ci, fmt['num'])
            elif col == 't2a Stop (dBm)':
                f = fmt['red'] if rd.get('_stop_low') else fmt['num']
                n = to_num(val, default=None)
                if n is not None:
                    ws.write_number(ri, ci, n, f)
                else:
                    ws.write_blank(ri, ci, f)
            elif col == 'HO Thr Issue':
                # red if any relation is "low" (serious); yellow if only "high"
                if rd.get('_ho_low'):
                    f = fmt['red']
                elif rd.get('_ho_issue'):
                    f = fmt['yellow']
                else:
                    f = fmt['cell']
                ws.write(ri, ci, val, f)
            elif col == 'CA Relation Audit':
                f = fmt['wrap_red'] if val.startswith(('Missing', 'Wrong')) else fmt['wrap']
                ws.write(ri, ci, val, f)
            else:
                ws.write(ri, ci, val, fmt['cell'])

    for ci, col in enumerate(_LNCEL_COLS):
        ws.set_column(ci, ci, _LNCEL_WIDTHS.get(col, 15))
    ws.autofilter(0, 0, len(rows), len(_LNCEL_COLS) - 1)


_ARRAY_MODE = {
    0: 'Full 64TRX Array (4x8x2)',
    1: 'Left 32TRX Array (4x4x2)',
    2: 'Right 32TRX Array (4x4x2)',
    3: 'Top 32TRX Array (2x8x2)',
    4: 'Bottom 32TRX Array (2x8x2)',
    5: 'Full 32TRX Array (2x8x2)',
}

_MIMO_MODE = {
    0:  'SingleTX',
    10: 'TXDiv',
    11: '4-way TXDiv',
    30: 'Dynamic Open Loop MIMO (2x2)',
    40: 'Closed Loop MIMO (2x2)',
    41: 'Closed Loop MIMO (4x2)',
    42: 'Closed Loop MIMO (8x2)',
    43: 'Closed Loop MIMO (4x4)',
    44: 'Closed Loop MIMO (8x4)',
    50: 'Single Stream Beamforming',
    60: 'Dual Stream Beamforming',
}


def _admin_state(val):
    if val == '1':
        return 'Working'
    if val == '3':
        return 'Down'
    return val


def _gather_all_cells(network):
    """All LNCEL_FDD + LNCEL_TDD (cell_type, mode_rec) pairs, sorted by
    (MRBTS, LNBTS, LNCEL). Shared by _iter_lncel_rows and
    _build_carel_correction."""
    all_cells = []
    for recs in network.lncel_fdd_list_by_lnbts_dn.values():
        for r in recs:
            all_cells.append(('FDD', r))
    for recs in network.lncel_tdd_list_by_lnbts_dn.values():
        for r in recs:
            all_cells.append(('TDD', r))

    all_cells.sort(key=lambda x: (
        to_num(get(x[1], 'MRBTS')),
        to_num(get(x[1], 'LNBTS')),
        to_num(get(x[1], 'LNCEL')),
    ))
    return all_cells


def _iter_lncel_rows(network):
    all_cells = _gather_all_cells(network)

    # Group already-renamed cells into physical sectors and audit each
    # cell's CAREL relations against its sector-mates. Shared with the
    # CAREL Correction sheet (_build_carel_correction), which needs the
    # same grouping to propose fixes.
    sector_groups, band_tag_by_dn = _group_cells_by_sector(network, all_cells)

    sector_count_by_dn = {}
    sector_letter_by_dn = {}
    site_name_by_dn = {}   # lncel_dn -> site prefix parsed out of its cellName
    ca_audit_by_dn = {}
    dup_name_dns = set()   # lncel_dn -> shares its cellName with a sector-mate
    for group_key, members in sector_groups.items():
        # group_key = (lnbts_dn, site_prefix, sector)
        site_prefix   = group_key[1]
        sector_letter = group_key[-1]
        for dn in members:
            sector_count_by_dn[dn] = len(members)
            sector_letter_by_dn[dn] = sector_letter
            site_name_by_dn[dn] = site_prefix
        if len(members) < 2:
            continue   # single band in this sector -- nothing to relate to
        member_set = set(members)
        # Two cells can end up with the identical cellName (a real naming
        # bug, e.g. an indoor cell mistakenly given the same sector-encoded
        # name as its co-sited outdoor cell) -- CA relations only make
        # sense between DIFFERENT bands, so same-band_tag pairs are never
        # "missing" a relation to each other; flag them as a duplicate
        # instead of proposing a nonsensical self-referential relation.
        for dn in members:
            my_targets = network.carel_targets_by_lncel_dn.get(dn, set())
            my_band    = band_tag_by_dn[dn]
            missing, wrong, dupes = [], [], []
            for peer_dn in members:
                if peer_dn == dn:
                    continue
                if band_tag_by_dn[peer_dn] == my_band:
                    t_rec = network.lncel_by_dn.get(peer_dn, {})
                    dupes.append(get(t_rec, 'cellName') or get(t_rec, 'name') or peer_dn.rsplit('/', 1)[-1])
                    continue
                # CAREL is defined per cell, not per sector pair: this cell
                # is "OK" toward a peer as soon as IT has a relation there,
                # regardless of whether the peer relates back (no mutuality
                # requirement, and pcellSwapAllowed doesn't matter either).
                if peer_dn not in my_targets:
                    missing.append(band_tag_by_dn[peer_dn])
            for t_dn in my_targets:
                # Wrong if it points outside the sector, OR at a same-band
                # duplicate within it (CA relations are cross-band only).
                if t_dn not in member_set or band_tag_by_dn.get(t_dn) == my_band:
                    t_rec = network.lncel_by_dn.get(t_dn, {})
                    wrong.append(get(t_rec, 'cellName') or get(t_rec, 'name') or t_dn.rsplit('/', 1)[-1])
            parts = []
            if dupes:
                dup_name_dns.add(dn)
                parts.append('Duplicate cellName: -> ' + ', '.join(sorted(set(dupes))))
            if missing:
                parts.append('Missing: ' + ', '.join(sorted(set(missing))))
            if wrong:
                parts.append('Wrong: -> ' + ', '.join(sorted(set(wrong))))
            ca_audit_by_dn[dn] = '; '.join(parts) if parts else 'OK'

    for cell_type, mode_rec in all_cells:
        mrbts    = get(mode_rec, 'MRBTS')
        lnbts    = get(mode_rec, 'LNBTS')
        lncel_id = get(mode_rec, 'LNCEL')

        lnbts_k = _lnbts_dn(mrbts, lnbts)
        lncel_k = _lncel_dn(mrbts, lnbts, lncel_id)

        lnbts_rec  = network.lnbts_by_dn.get(lnbts_k, {})
        lnbts_name = get(lnbts_rec, 'name')

        lncel_rec   = network.lncel_by_dn.get(lncel_k, {})
        name_val    = get(lncel_rec, 'name')
        cell_name   = get(lncel_rec, 'cellName')
        admin_state = _admin_state(get(lncel_rec, 'administrativeState'))
        mcc         = get(lncel_rec, 'mcc')
        mnc         = get(lncel_rec, 'mnc')
        pci         = get(lncel_rec, 'phyCellId')
        tac         = get(lncel_rec, 'tac')
        tilt        = get(lncel_rec, 'angle')
        pmax_raw    = to_num(get(lncel_rec, 'pMax'), default=None)
        pmax        = round(pmax_raw / 10, 1) if pmax_raw is not None else ''

        if cell_type == 'FDD':
            earfcn_dl = get(mode_rec, 'earfcnDL')
            chbw_raw  = to_num(get(mode_rec, 'dlChBw'), default=None)
        else:
            earfcn_dl = get(mode_rec, 'earfcn')
            chbw_raw  = to_num(get(mode_rec, 'chBw'), default=None)

        chbw              = round(chbw_raw / 10, 1) if chbw_raw is not None else ''
        mimo_raw          = to_num(get(mode_rec, 'dlMimoMode'), default=None)
        dl_mimo_mode      = _MIMO_MODE.get(int(mimo_raw), str(int(mimo_raw))) if mimo_raw is not None else ''
        rsi               = get(mode_rec, 'rootSeqIndex')
        if cell_type == 'TDD':
            arr_raw    = to_num(get(mode_rec, 'mMimoAntArrayMode'), default=None)
            array_mode = _ARRAY_MODE.get(int(arr_raw), str(int(arr_raw))) if arr_raw is not None else ''
        else:
            array_mode = ''

        rs_raw      = to_num(get(mode_rec, 'dlRsBoost'), default=None)
        dl_rs_boost = round((rs_raw - 1000) / 100, 2) if rs_raw is not None else ''

        n_rb = _BW_TO_NRB.get(chbw) if chbw != '' else None
        if (cell_type == 'TDD'
                and mimo_raw is not None and int(mimo_raw) == 60
                and arr_raw is not None
                and pmax != '' and dl_rs_boost != '' and n_rb is not None):
            # TDD Dual Stream Beamforming: PMAX - 10*log10(N_RB*12) + 10*log10(NumTRX/2) + dlRsBoost
            num_trx  = 64 if int(arr_raw) == 0 else 32
            rs_power = round(pmax - 10 * math.log10(n_rb * 12) + 10 * math.log10(num_trx / 2) + dl_rs_boost, 1)
        elif pmax != '' and dl_rs_boost != '' and n_rb is not None:
            # Standard formula: PMAX - 10*log10(N_RB*12) + dlRsBoost
            rs_power = round(pmax + dl_rs_boost - 10 * math.log10(n_rb * 12), 1)
        else:
            rs_power = ''

        own_earfcn  = to_num(earfcn_dl) if earfcn_dl else None
        all_earfcns = set(network.earfcns_for_lnbts(lnbts_k))
        required    = all_earfcns - ({own_earfcn} if own_earfcn is not None else set())

        # Build IRFIM list as "freq {prio}" sorted by descending eutCelResPrio
        irfim_freq_prio = {}   # freq → highest prio seen
        for r in network.irfim_list_by_lncel_dn.get(lncel_k, []):
            freq_raw = get(r, 'dlCarFrqEut')
            if not freq_raw:
                continue
            freq = to_num(freq_raw)
            prio = to_num(get(r, 'eutCelResPrio'), default=0)
            if freq not in irfim_freq_prio or prio > irfim_freq_prio[freq]:
                irfim_freq_prio[freq] = prio
        # Sort by descending priority, then ascending frequency
        irfim_sorted  = sorted(irfim_freq_prio.items(), key=lambda x: (-x[1], x[0]))
        irfim_list    = ', '.join(f'{int(f)} {{{p}}}' for f, p in irfim_sorted)
        irfim_freqs   = {f for f, _ in irfim_sorted}
        irfim_missing = bool(required - irfim_freqs)

        # One line per LNHOIF relation, sorted by target EARFCN, showing the
        # trigger thresholds in dBm (raw - 140):  "1850: t3 -98 / t3a -112"
        lnhoif_lines = []
        lnhoif_seen  = set()
        for r in sorted(network.lnhoif_list_by_lncel_dn.get(lncel_k, []),
                        key=lambda x: to_num(get(x, 'eutraCarrierInfo'), default=0)):
            f = to_num(get(r, 'eutraCarrierInfo'), default=None)
            if f is None:
                continue
            lnhoif_seen.add(f)
            t3  = to_num(get(r, 'threshold3InterFreq'),  default=None)
            t3a = to_num(get(r, 'threshold3aInterFreq'), default=None)
            t3_txt  = f'{t3 - 140}'  if t3  is not None else '?'
            t3a_txt = f'{t3a - 140}' if t3a is not None else '?'
            lnhoif_lines.append(f'{int(f)}: t3 {t3_txt} / t3a {t3a_txt}')
        lnhoif_list    = '\n'.join(lnhoif_lines)
        lnhoif_missing = bool(required - lnhoif_seen)

        # ── Inter-freq measurement vs HO-trigger threshold check ──────────────
        # All four thresholds use the RSRP offset dBm = raw - 140, so raw-value
        # comparisons are identical to dBm comparisons (the 2 dB tolerance too).
        t2_raw  = to_num(get(lncel_rec, 'threshold2InterFreq'), default=None)
        t2a_raw = to_num(get(lncel_rec, 'threshold2a'),         default=None)
        t2_dbm  = (t2_raw  - 140) if t2_raw  is not None else ''
        t2a_dbm = (t2a_raw - 140) if t2a_raw is not None else ''

        # Rule B (cell-level): measurement stop must be >= start + 2 dB.
        stop_low = (t2a_raw is not None and t2_raw is not None
                    and t2a_raw < t2_raw + 2)

        # Rule A thresholds:
        #   "low" is a CELL-LEVEL problem: flagged only when EVERY relation has
        #     t3 < t2 - 2 (HO trigger more than 2 dB below meas START).  A
        #     single low relation is not an issue — one non-low relation is an
        #     escape route, so the cell is fine.
        #   "high": t3 > t2 (trigger above meas START) — per relation, warning.
        rel_t3        = []      # (tgt, t3_raw) for relations with a known t3
        n_rel         = 0
        ho_high_freqs = []
        for r in network.lnhoif_list_by_lncel_dn.get(lncel_k, []):
            tgt = to_num(get(r, 'eutraCarrierInfo'), default=None)
            if tgt is None:
                continue
            n_rel += 1
            t3_raw = to_num(get(r, 'threshold3InterFreq'), default=None)
            if t3_raw is not None:
                rel_t3.append((int(tgt), t3_raw))
                if t2_raw is not None and t3_raw > t2_raw:
                    ho_high_freqs.append(int(tgt))
        # Cell "all-low": every relation has a known t3 and all sit > 2 dB below
        # the measurement START threshold (t3 < t2 - 2).
        cell_all_low = (t2_raw is not None and n_rel > 0
                        and len(rel_t3) == n_rel
                        and all(t3 < t2_raw - 2 for _, t3 in rel_t3))
        ho_low_freqs  = sorted(f for f, _ in rel_t3) if cell_all_low else []
        ho_high_freqs = sorted(set(ho_high_freqs))

        if cell_all_low:
            ho_issue = 'All low: ' + ', '.join(str(f) for f in ho_low_freqs)
        elif ho_high_freqs:
            ho_issue = 'High: ' + ', '.join(str(f) for f in ho_high_freqs)
        else:
            ho_issue = ''

        # Build CAPR list as "freq {prio}" sorted by descending sFreqPrio
        capr_freq_prio = {}   # freq → highest prio seen
        for r in network.capr_list_by_lncel_dn.get(lncel_k, []):
            freq_raw = get(r, 'earfcnDL')
            if not freq_raw:
                continue
            freq = to_num(freq_raw)
            prio = to_num(get(r, 'sFreqPrio'), default=0)
            if freq not in capr_freq_prio or prio > capr_freq_prio[freq]:
                capr_freq_prio[freq] = prio
        capr_sorted  = sorted(capr_freq_prio.items(), key=lambda x: (-x[1], x[0]))
        capr_list    = ', '.join(f'{int(f)} {{{p}}}' for f, p in capr_sorted)
        capr_freqs   = {f for f, _ in capr_sorted}
        capr_missing = bool(required - capr_freqs)

        # Cell reselection priority from SIB sheet
        sib_rec         = network.sib_by_lncel_dn.get(lncel_k, {})
        cell_resel_prio = get(sib_rec, 'cellReSelPrio')

        site_name = site_name_by_dn.get(lncel_k, '')

        yield {
            'MRBTS ID':        mrbts,
            'LNBTS ID':        lnbts,
            'LNBTS Name':      lnbts_name,
            'Site Name':       site_name,
            'Name':            name_val,
            'LNCEL name':      cell_name,
            'Sector ID':       sector_letter_by_dn.get(lncel_k, ''),
            'LNCEL ID':        lncel_id,
            'Admin State':     admin_state,
            'MCC':             mcc,
            'MNC':             mnc,
            'PCI':             pci,
            'RSI':             rsi,
            'EARFCN DL':       earfcn_dl,
            'Ch BW (MHz)':     chbw,
            'PMAX (dBm)':      pmax,
            'dlRsBoost':       dl_rs_boost,
            'RS Power (dBm)':  rs_power,
            'DL MIMO Mode':    dl_mimo_mode,
            'Array Mode':      array_mode,
            'TAC':             tac,
            'Tilt':            tilt,
            'Cell Type':       cell_type,
            'SIB Priority':     cell_resel_prio,
            'IRFIM {Prio} List': irfim_list,
            'LNHOIF List':     lnhoif_list,
            'CAPR {Prio} List': capr_list,
            't2 Start (dBm)':  t2_dbm,
            't2a Stop (dBm)':  t2a_dbm,
            'HO Thr Issue':    ho_issue,
            'Number of cells in Sector': sector_count_by_dn.get(lncel_k, ''),
            'CA Relation Audit': ca_audit_by_dn.get(lncel_k, ''),
            'File_Name':       get(lnbts_rec, 'File_Name'),
            '_irfim_missing':  irfim_missing,
            '_lnhoif_missing': lnhoif_missing,
            '_capr_missing':   capr_missing,
            '_stop_low':       stop_low,
            '_ho_issue':       cell_all_low or bool(ho_high_freqs),
            '_ho_low':         cell_all_low,
            '_cell_all_low':   cell_all_low,
            '_lncel_k':        lncel_k,
            '_dup_cellname':   lncel_k in dup_name_dns,
            '_site_name_diff': bool(site_name) and site_name.upper() != (lnbts_name or '').upper(),
            '_t2_raw':         t2_raw,
            '_t2a_raw':        t2a_raw,
            '_own_earfcn':          own_earfcn,
            '_irfim_missing_freqs': sorted(required - irfim_freqs) if own_earfcn is not None else [],
            '_lnhoif_missing_freqs': sorted(required - lnhoif_seen) if own_earfcn is not None else [],
        }


# ---------------------------------------------------------------------------
# Sheet 3 — InterFreq HO Check  (one row per cell × LNHOIF frequency relation)
# ---------------------------------------------------------------------------

_HOCHK_COLS = [
    'MRBTS ID', 'LNBTS ID', 'LNBTS Name', 'Name', 'Cell Name', 'LNCEL ID',
    'Serving EARFCN', 't2 Start (dBm)', 't2a Stop (dBm)',
    'Target EARFCN', 't3 Trigger (dBm)', 't3a Target (dBm)',
    'Trigger Gap (dB)', 'HO Trigger Mismatch', 'Meas Stop Low',
    'LNHOIF Dist_Name',
]
_HOCHK_NUM = {
    'MRBTS ID', 'LNBTS ID', 'LNCEL ID', 'Serving EARFCN',
    't2 Start (dBm)', 't2a Stop (dBm)', 'Target EARFCN',
    't3 Trigger (dBm)', 't3a Target (dBm)', 'Trigger Gap (dB)',
}
_HOCHK_WIDTHS = {
    'MRBTS ID': 12, 'LNBTS ID': 12, 'LNBTS Name': 22, 'Name': 22, 'Cell Name': 22,
    'LNCEL ID': 9, 'Serving EARFCN': 14, 't2 Start (dBm)': 13, 't2a Stop (dBm)': 13,
    'Target EARFCN': 13, 't3 Trigger (dBm)': 15, 't3a Target (dBm)': 15,
    'Trigger Gap (dB)': 15, 'HO Trigger Mismatch': 19, 'Meas Stop Low': 14,
    'LNHOIF Dist_Name': 58,
}


def _build_interfreq_ho_check(wb, fmt, network, log, lncel_rows):
    log('Building InterFreq HO Check sheet...')
    ws = wb.add_worksheet('InterFreq HO Check')
    ws.freeze_panes(1, 0)

    for ci, col in enumerate(_HOCHK_COLS):
        ws.write(0, ci, col, fmt['hdr'])
    ws.set_row(0, 30)

    rows = list(_iter_interfreq_ho_rows(network, lncel_rows))
    n_mismatch = sum(1 for r in rows if r['_mismatch'])
    log(f'  {len(rows):,} frequency relations  —  {n_mismatch:,} trigger mismatches')

    for ri, rd in enumerate(rows, 1):
        # Yellow (warning) when the ONLY fault is t3 > t2; red for the serious
        # cell-level "all low" case, or when a "high" row also fails Rule B.
        row_yellow = (rd['_kind'] == 'high') and not rd['_stop_low']
        row_red    = rd['_mismatch'] and not row_yellow
        for ci, col in enumerate(_HOCHK_COLS):
            val = rd.get(col, '')
            if col == 'Meas Stop Low':
                # cell-level Rule B flag — always red on its own failure
                f = (fmt['red'] if rd['_stop_low']
                     else fmt['yellow'] if row_yellow
                     else fmt['red'] if row_red
                     else fmt['cell'])
                ws.write(ri, ci, val, f)
            elif col in _HOCHK_NUM:
                base = (fmt['yellow'] if row_yellow
                        else fmt['red'] if row_red
                        else fmt['num'])
                n = to_num(val, default=None)
                if n is not None:
                    ws.write_number(ri, ci, n, base)
                else:
                    ws.write_blank(ri, ci, base)
            else:
                f = (fmt['yellow'] if row_yellow
                     else fmt['red'] if row_red
                     else fmt['cell'])
                ws.write(ri, ci, val, f)

    for ci, col in enumerate(_HOCHK_COLS):
        ws.set_column(ci, ci, _HOCHK_WIDTHS.get(col, 15))
    ws.autofilter(0, 0, len(rows), len(_HOCHK_COLS) - 1)


def _iter_interfreq_ho_rows(network, lncel_rows):
    """Explode each cell into one row per LNHOIF frequency relation."""
    for rd in lncel_rows:
        lncel_k      = rd.get('_lncel_k', '')
        t2_raw       = rd.get('_t2_raw')
        t2a_raw      = rd.get('_t2a_raw')
        stop_low     = rd.get('_stop_low', False)
        cell_all_low = rd.get('_cell_all_low', False)
        t2_dbm   = (t2_raw  - 140) if t2_raw  is not None else ''
        t2a_dbm  = (t2a_raw - 140) if t2a_raw is not None else ''

        relations = network.lnhoif_list_by_lncel_dn.get(lncel_k, [])
        # Sort by target EARFCN for stable, readable ordering
        rel_sorted = sorted(
            relations,
            key=lambda r: to_num(get(r, 'eutraCarrierInfo'), default=0),
        )
        for r in rel_sorted:
            tgt     = to_num(get(r, 'eutraCarrierInfo'),    default=None)
            t3_raw  = to_num(get(r, 'threshold3InterFreq'), default=None)
            t3a_raw = to_num(get(r, 'threshold3aInterFreq'), default=None)
            if tgt is None:
                continue
            t3_dbm  = (t3_raw  - 140) if t3_raw  is not None else ''
            t3a_dbm = (t3a_raw - 140) if t3a_raw is not None else ''

            # "low"  = CELL-level: every relation has t3 < t2 - 2.  Only then is
            #          this (and every) relation flagged — one non-low relation
            #          clears the whole cell.
            # "high" = per relation: t3 > t2 (trigger above meas start).
            gap_val = (t2_raw - t3_raw) if (t3_raw is not None and t2_raw is not None) else ''
            kind, reason = '', ''
            if cell_all_low and t3_raw is not None and t2_raw is not None:
                kind   = 'low'
                reason = f'YES (t3 {t2_raw - t3_raw} dB below start)'
            elif (t3_raw is not None and t2_raw is not None and t3_raw > t2_raw):
                kind   = 'high'
                reason = f'YES (t3 {t3_raw - t2_raw} dB above start)'
            mismatch = bool(kind)

            yield {
                'MRBTS ID':            rd.get('MRBTS ID', ''),
                'LNBTS ID':            rd.get('LNBTS ID', ''),
                'LNBTS Name':          rd.get('LNBTS Name', ''),
                'Name':                rd.get('Name', ''),
                'Cell Name':           rd.get('LNCEL name', ''),
                'LNCEL ID':            rd.get('LNCEL ID', ''),
                'Serving EARFCN':      rd.get('EARFCN DL', ''),
                't2 Start (dBm)':      t2_dbm,
                't2a Stop (dBm)':      t2a_dbm,
                'Target EARFCN':       int(tgt),
                't3 Trigger (dBm)':    t3_dbm,
                't3a Target (dBm)':    t3a_dbm,
                'Trigger Gap (dB)':    gap_val,
                'HO Trigger Mismatch': reason,
                'Meas Stop Low':       'YES' if stop_low else '',
                'LNHOIF Dist_Name':    get(r, 'Dist_Name'),
                '_mismatch':           mismatch,
                '_kind':               kind,
                '_stop_low':           stop_low,
            }


# ---------------------------------------------------------------------------
# Sheet 4 — Network Stats
# ---------------------------------------------------------------------------

def _build_network_stats(wb, fmt, network, log, lncel_rows):
    log('Building Network Stats sheet...')
    ws = wb.add_worksheet('Network Stats')

    # Extra formats for this sheet
    title_fmt = wb.add_format({
        'bold': True, 'font_size': 13, 'valign': 'vcenter',
    })
    cat_fmt = wb.add_format({
        'bold': True, 'border': 1, 'valign': 'vcenter',
        'bg_color': '#D6E4F0',
    })
    col_hdr_fmt = wb.add_format({
        'bold': True, 'border': 1, 'align': 'center', 'valign': 'vcenter',
        'bg_color': '#1F4E79', 'font_color': '#FFFFFF',
    })
    working_fmt = wb.add_format({
        'border': 1, 'align': 'center', 'valign': 'vcenter',
        'bg_color': '#E2EFDA', 'num_format': '0',
    })
    other_fmt = wb.add_format({
        'border': 1, 'align': 'center', 'valign': 'vcenter',
        'bg_color': '#FFF2CC', 'num_format': '0',
    })
    total_fmt = wb.add_format({
        'bold': True, 'border': 1, 'align': 'center', 'valign': 'vcenter',
        'bg_color': '#DEEAF1', 'num_format': '0',
    })

    # ---- Compute stats ----
    stats = _compute_stats(network, lncel_rows)

    # ---- Layout ----
    ws.set_column(0, 0, 22)   # Category
    ws.set_column(1, 3, 12)   # Working / Other / Total

    ws.write(0, 0, '4G LTE Network Statistics', title_fmt)
    ws.set_row(0, 24)

    # Header row
    ws.write(2, 0, 'Category',  col_hdr_fmt)
    ws.write(2, 1, 'Working',   col_hdr_fmt)
    ws.write(2, 2, 'Other',     col_hdr_fmt)
    ws.write(2, 3, 'Total',     col_hdr_fmt)
    ws.set_row(2, 20)

    # Data rows
    for ri, (label, (working, other, total)) in enumerate(stats.items(), start=3):
        ws.write(ri, 0, label,   cat_fmt)
        ws.write_number(ri, 1, working, working_fmt)
        ws.write_number(ri, 2, other,   other_fmt)
        ws.write_number(ri, 3, total,   total_fmt)
        ws.set_row(ri, 18)

    log(f'  {len(stats)} stat categories written')


def _compute_stats(network, lncel_rows):
    """Returns OrderedDict of label → (working, other, total)."""

    # -- LNBTS --
    lnbts_total   = len(network.lnbts_by_dn)
    lnbts_working = sum(
        1 for r in network.lnbts_by_dn.values()
        if get(r, 'blockingState') == '1'
    )

    # -- FDD cells --
    fdd_rows    = [r for r in lncel_rows if r['Cell Type'] == 'FDD']
    fdd_total   = len(fdd_rows)
    fdd_working = sum(1 for r in fdd_rows if r['Admin State'] == 'Working')

    # -- TDD cells --
    tdd_rows    = [r for r in lncel_rows if r['Cell Type'] == 'TDD']
    tdd_total   = len(tdd_rows)
    tdd_working = sum(1 for r in tdd_rows if r['Admin State'] == 'Working')

    # -- FDD+TDD sites --
    fdd_tdd_dns     = [dn for dn in network.lnbts_by_dn if network.lte_mode(dn) == 'FDD+TDD']
    fdd_tdd_total   = len(fdd_tdd_dns)
    fdd_tdd_working = sum(
        1 for dn in fdd_tdd_dns
        if get(network.lnbts_by_dn[dn], 'blockingState') == '1'
    )

    return {
        'LNBTS (Sites)':  (_w(lnbts_working),   lnbts_total   - lnbts_working,   lnbts_total),
        'FDD Cells':      (_w(fdd_working),      fdd_total     - fdd_working,     fdd_total),
        'TDD Cells':      (_w(tdd_working),      tdd_total     - tdd_working,     tdd_total),
        'FDD+TDD Sites':  (_w(fdd_tdd_working),  fdd_tdd_total - fdd_tdd_working, fdd_tdd_total),
    }


def _w(n):
    """Passthrough — just for readability."""
    return n


# ---------------------------------------------------------------------------
# Sheet 5 — CAREL Correction
# ---------------------------------------------------------------------------
# Turns the "CA Relation Audit" findings (LNCEL Details) into a concrete
# action list: one row per CAREL relation that should be deleted (points
# outside its cell's sector) or created (a cell missing its OWN outbound
# relation to a same-sector peer -- CAREL is per-cell, not a mutual pair
# requirement; the peer having a relation back is irrelevant). Only
# covers cells whose cellName is already renamed to the sector-encoded
# convention -- there's no sector to check an un-renamed cell against.

_CORR_COLS = [
    'MRBTS', 'LNBTS', 'LNCEL', 'CAREL', 'cellName',
    'Target lcrId', 'Target lnBtsId', 'Target cellName',
    'Remarks',
]
_CORR_NUM = {'MRBTS', 'LNBTS', 'LNCEL', 'CAREL', 'Target lcrId', 'Target lnBtsId'}
_CORR_WIDTHS = {
    'MRBTS': 12, 'LNBTS': 12, 'LNCEL': 9, 'CAREL': 9, 'cellName': 26,
    'Target lcrId': 13, 'Target lnBtsId': 13, 'Target cellName': 26,
    'Remarks': 10,
}


def _build_carel_correction(wb, fmt, network, log):
    log('Building CAREL Correction sheet...')
    ws = wb.add_worksheet('CAREL Correction')
    ws.freeze_panes(1, 0)

    all_cells = _gather_all_cells(network)
    sector_groups, band_tag_by_dn = _group_cells_by_sector(network, all_cells)

    rows = []
    for members in sector_groups.values():
        if len(members) < 2:
            continue   # single band in this sector -- nothing to relate to
        member_set = set(members)

        # -- Delete candidates: relations pointing outside the sector, or at
        #    a same-band duplicate within it (CA is cross-band only) --
        for dn in members:
            src_rec = network.lncel_by_dn.get(dn, {})
            my_band = band_tag_by_dn[dn]
            for rec in network.carel_list_by_lncel_dn.get(dn, []):
                lcr_id = get(rec, 'lcrId')
                if lcr_id == '':
                    continue
                lnbts_t   = get(rec, 'lnBtsId')
                target_dn = _lncel_dn(get(rec, 'MRBTS'), lnbts_t, lcr_id)
                if target_dn in member_set and band_tag_by_dn.get(target_dn) != my_band:
                    continue
                tgt_rec = network.lncel_by_dn.get(target_dn, {})
                rows.append({
                    'MRBTS': get(rec, 'MRBTS'), 'LNBTS': get(rec, 'LNBTS'),
                    'LNCEL': get(rec, 'LNCEL'), 'CAREL': get(rec, 'CAREL'),
                    'cellName': get(src_rec, 'cellName'),
                    'Target lcrId': lcr_id, 'Target lnBtsId': lnbts_t,
                    'Target cellName': get(tgt_rec, 'cellName') or get(tgt_rec, 'name'),
                    'Remarks': 'Delete',
                    '_sort': (to_num(get(rec, 'MRBTS')), to_num(get(rec, 'LNBTS')),
                              to_num(get(rec, 'LNCEL')), 0, to_num(get(rec, 'CAREL'))),
                })

        # -- Create candidates: same-sector directed pairs with no relation yet --
        # Next CAREL id per source cell starts above the highest id CURRENTLY
        # in use (including ids being deleted above) -- never reused, per
        # spec -- and increments for each further creation on that same cell.
        next_id_by_dn = {}
        for dn in members:
            existing = [to_num(get(r, 'CAREL')) for r in network.carel_list_by_lncel_dn.get(dn, [])]
            next_id_by_dn[dn] = (max(existing) + 1) if existing else 1

        for i in members:
            i_targets = network.carel_targets_by_lncel_dn.get(i, set())
            src_rec   = network.lncel_by_dn.get(i, {})
            for j in members:
                # Skip self, already-related, and same-band_tag pairs --
                # two cells sharing a band (a duplicate-cellName data bug,
                # see LNCEL Details' "Duplicate cellName" audit note) don't
                # need a CA relation to each other; CA is cross-band only.
                if i == j or j in i_targets or band_tag_by_dn[j] == band_tag_by_dn[i]:
                    continue
                tgt_rec = network.lncel_by_dn.get(j, {})
                new_id  = next_id_by_dn[i]
                next_id_by_dn[i] += 1
                rows.append({
                    'MRBTS': get(src_rec, 'MRBTS'), 'LNBTS': get(src_rec, 'LNBTS'),
                    'LNCEL': get(src_rec, 'LNCEL'), 'CAREL': new_id,
                    'cellName': get(src_rec, 'cellName'),
                    'Target lcrId': get(tgt_rec, 'LNCEL'), 'Target lnBtsId': get(tgt_rec, 'LNBTS'),
                    'Target cellName': get(tgt_rec, 'cellName'),
                    'Remarks': 'Create',
                    '_sort': (to_num(get(src_rec, 'MRBTS')), to_num(get(src_rec, 'LNBTS')),
                              to_num(get(src_rec, 'LNCEL')), 1, to_num(new_id)),
                })

    rows.sort(key=lambda r: r['_sort'])
    log(f'  {len(rows):,} correction rows '
        f'({sum(1 for r in rows if r["Remarks"] == "Delete"):,} delete, '
        f'{sum(1 for r in rows if r["Remarks"] == "Create"):,} create)')

    for ci, col in enumerate(_CORR_COLS):
        ws.write(0, ci, col, fmt['hdr'])
    ws.set_row(0, 30)

    for ri, rd in enumerate(rows, 1):
        row_fmt = fmt['red'] if rd['Remarks'] == 'Delete' else fmt['fdd']
        for ci, col in enumerate(_CORR_COLS):
            val = rd.get(col, '')
            if col in _CORR_NUM:
                n = to_num(val, default=None)
                if n is not None:
                    ws.write_number(ri, ci, n, row_fmt)
                else:
                    ws.write_blank(ri, ci, row_fmt)
            else:
                ws.write(ri, ci, val, row_fmt)

    for ci, col in enumerate(_CORR_COLS):
        ws.set_column(ci, ci, _CORR_WIDTHS.get(col, 15))
    if rows:
        ws.autofilter(0, 0, len(rows), len(_CORR_COLS) - 1)


# ---------------------------------------------------------------------------
# Sheets 6 & 7 — IRFIM Correction / LNHOIF Correction
# ---------------------------------------------------------------------------
# Both LNCEL Details' "IRFIM {Prio} List" and "LNHOIF List" columns flag a
# cell red when it's missing a definition towards one of the site's other
# EARFCNs (see the "required" / "*_missing" logic in _iter_lncel_rows).
# These two sheets turn that into a concrete action list: one row per
# (cell, missing target EARFCN) pair, with a ready-to-use new instance ID --
# the next id above the highest already in use on that cell, never reused,
# same convention as the CAREL Correction sheet above.

_FREQCORR_BASE_COLS = ['MRBTS', 'LNBTS', 'LNBTS Name', 'LNCEL', 'Name']
_FREQCORR_TAIL_COLS = ['Source EARFCN', 'Target EARFCN']
_FREQCORR_WIDTHS = {
    'MRBTS': 12, 'LNBTS': 12, 'LNBTS Name': 22, 'LNCEL': 9, 'Name': 22,
    'Source EARFCN': 14, 'Target EARFCN': 14,
}


def _build_freq_correction(wb, fmt, network, log, lncel_rows,
                           sheet_name, id_col, list_by_lncel_dn, id_field,
                           missing_key):
    """
    Shared builder for IRFIM Correction / LNHOIF Correction.

    sheet_name       — worksheet name ('IRFIM Correction' / 'LNHOIF Correction')
    id_col           — id column header ('IRFIM ID' / 'LNHOIF ID')
    list_by_lncel_dn — network.irfim_list_by_lncel_dn / .lnhoif_list_by_lncel_dn
    id_field         — sheet's own instance-id field name ('IRFIM' / 'LNHOIF')
    missing_key      — row-dict key holding the sorted list of missing target
                       EARFCNs ('_irfim_missing_freqs' / '_lnhoif_missing_freqs')
    """
    log(f'Building {sheet_name} sheet...')
    ws = wb.add_worksheet(sheet_name)
    ws.freeze_panes(1, 0)

    cols = _FREQCORR_BASE_COLS + [id_col] + _FREQCORR_TAIL_COLS
    widths = dict(_FREQCORR_WIDTHS, **{id_col: 12})
    num_cols = {'MRBTS', 'LNBTS', 'LNCEL', id_col, 'Source EARFCN', 'Target EARFCN'}

    rows = []
    for rd in lncel_rows:
        missing = rd.get(missing_key) or []
        if not missing:
            continue
        lncel_k  = rd['_lncel_k']
        existing = [to_num(get(r, id_field)) for r in list_by_lncel_dn.get(lncel_k, [])]
        next_id  = (max(existing) + 1) if existing else 1
        for freq in missing:
            rows.append({
                'MRBTS': rd['MRBTS ID'], 'LNBTS': rd['LNBTS ID'],
                'LNBTS Name': rd['LNBTS Name'], 'LNCEL': rd['LNCEL ID'],
                'Name': rd['Name'], id_col: next_id,
                'Source EARFCN': rd['_own_earfcn'], 'Target EARFCN': freq,
                '_sort': (to_num(rd['MRBTS ID']), to_num(rd['LNBTS ID']),
                          to_num(rd['LNCEL ID']), next_id),
            })
            next_id += 1

    rows.sort(key=lambda r: r['_sort'])
    log(f'  {len(rows):,} correction rows')

    for ci, col in enumerate(cols):
        ws.write(0, ci, col, fmt['hdr'])
    ws.set_row(0, 30)

    for ri, rd in enumerate(rows, 1):
        for ci, col in enumerate(cols):
            val = rd.get(col, '')
            if col in num_cols:
                n = to_num(val, default=None)
                if n is not None:
                    ws.write_number(ri, ci, n, fmt['num'])
                else:
                    ws.write_blank(ri, ci, fmt['num'])
            else:
                ws.write(ri, ci, val, fmt['cell'])

    for ci, col in enumerate(cols):
        ws.set_column(ci, ci, widths.get(col, 15))
    if rows:
        ws.autofilter(0, 0, len(rows), len(cols) - 1)
