#!/usr/bin/env python3
"""
Rebuild the farm list in organic_soybean_farms_map.html from a USDA Organic
INTEGRITY Database monthly snapshot.

Usage:
    uv run --no-project --with openpyxl python build_map_data.py \
        ~/Downloads/INTEGRITY_Export_YYYYMMDD.xlsx

Download the snapshot from https://organic.ams.usda.gov/integrity/Reports/DataHistory
("Search Results Export Format" column). The server only serves it to a browser.

Selection: operations whose operation status AND crops-scope status are both
"Certified", whose certified crop products mention soy, and whose physical
(else mailing) address is in one of STATES. Ranked by "Total Certified Acres",
which is the whole operation's certified acreage, not soybean acres alone.

Dairy = the certifier's Dairy flag, or livestock products that include milk,
or "dairy" in the operation name.

Locations are city centroids (US Census 2023 Gazetteer), falling back to ZIP
centroids; farms that share a town are fanned out slightly so markers don't
stack. Relative maturity (RM) keeps the hand-set value for farms that were on
the February 2026 map, copies the nearest February farm's RM for other farms
in those four states, and uses latitude bands for the newer states.
"""
import json, math, os, re, sys, csv
from collections import defaultdict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
HTML = os.path.join(HERE, 'organic_soybean_farms_map.html')
ORIG = os.path.join(HERE, 'data', 'feb2026_original_40.json')
GEO = os.path.expanduser('~/Code/Hubspot/data/geo')
TOP_N = 20

STATES = {  # display order
    'Iowa': 'IA', 'Illinois': 'IL', 'Indiana': 'IN', 'Missouri': 'MO',
    'Minnesota': 'MN', 'Wisconsin': 'WI', 'Nebraska': 'NE',
    'South Dakota': 'SD', 'Kansas': 'KS',
    'Ohio': 'OH', 'Michigan': 'MI', 'Pennsylvania': 'PA', 'New York': 'NY',
}


def rm_band(lat):
    for lo, rm in ((47.5, '0.0 – 0.5'), (46.5, '0.5 – 1.0'), (45.5, '1.0 – 1.5'),
                   (44.5, '1.5 – 2.0'), (42.5, '2.0 – 2.5'), (41.5, '2.5 – 3.0'),
                   (40.5, '3.0 – 3.5'), (39.5, '3.5 – 4.0'), (38.5, '3.5 – 4.5')):
        if lat >= lo:
            return rm
    return '4.0 – 5.0'


def norm(s):
    s = (s or '').lower()
    s = re.sub(r'\b(llc|l\.l\.c|inc|ltd|sole prop|gp|llp)\b', '', s)
    return re.sub(r'[^a-z0-9]', '', s)


def clean_name(s):
    s = re.sub(r'\s+Sole Prop\b', '', s or '').strip()
    s = re.sub(r'^Producer:\s*', '', s)
    s = re.sub(r'\s*\((?:[A-Za-z .]+, [A-Z]{2})\)$', '', s)  # "(Nashua, IA)"
    return re.sub(r'\s+', ' ', s)


def clean_contact(first, last):
    parts = [p for p in (first, last) if p and p != 'None']
    return re.sub(r'^None\s+', '', ' '.join(parts)).strip()


def fmt_phone(p):
    p = (p or '').strip()
    digits = re.sub(r'\D', '', p)
    if len(digits) == 11 and digits[0] == '1':
        digits = digits[1:]
    return f'{digits[:3]}-{digits[3:6]}-{digits[6:]}' if len(digits) == 10 else p


def title_city(c):
    c = (c or '').strip()
    return c.title() if c.isupper() or c.islower() else c


def acres(d):
    try:
        return float(str(d.get('op_totalAcreage') or '').replace(',', ''))
    except ValueError:
        return 0.0


def load_ops(path):
    ws = openpyxl.load_workbook(path, read_only=True)['Operations']
    rows = ws.iter_rows(values_only=True)
    keys, seen = [], defaultdict(int)
    for k in next(rows):
        seen[k] += 1
        keys.append(k if seen[k] == 1 else f'{k}_{seen[k]}')
    next(rows); next(rows)  # human-readable header + field descriptions
    for r in rows:
        d = dict(zip(keys, r))
        if (d.get('opPA_state') or d.get('opMA_state') or '').strip() in STATES:
            yield d


def main(snapshot):
    city_ll = {}
    with open(os.path.join(GEO, 'city_centroids.csv')) as fh:
        for r in csv.DictReader(fh):
            city_ll[(r['state'], r['city'].lower())] = (float(r['lat']), float(r['lon']))
    zip_ll = {}
    with open(os.path.join(GEO, 'zcta_centroids.csv')) as fh:
        for r in csv.DictReader(fh):
            zip_ll[r['zip']] = (float(r['lat']), float(r['lon']))

    orig = json.load(open(ORIG))
    orig_by_name = {(o['state'], norm(o['name'])): o for o in orig}

    cand = defaultdict(list)
    for d in load_ops(snapshot):
        if d.get('op_status') != 'Certified' or d.get('opSC_CR') != 'Certified':
            continue
        crops = f"{d.get('CR_CertifiedProducts') or ''} {d.get('CR_CertifiedProducts_Add') or ''}"
        if not re.search(r'soy', crops, re.I):
            continue
        cand[(d.get('opPA_state') or d.get('opMA_state')).strip()].append(d)

    farms, missing = [], []
    for state, ab in STATES.items():
        top = sorted(cand[state], key=acres, reverse=True)[:TOP_N]
        for rank, d in enumerate(top, 1):
            city = title_city(d.get('opPA_city') or d.get('opMA_city'))
            zp = str(d.get('opPA_zip') or d.get('opMA_zip') or '')[:5]
            county = (d.get('opPA_County') or d.get('opMA_County') or d.get('opMA_County_2') or '').strip()
            ll = city_ll.get((ab, city.lower())) or city_ll.get((ab, city.lower().replace('st. ', 'saint '))) or zip_ll.get(zp)
            if not ll:
                missing.append(f'{d["op_name"]} ({city}, {ab} {zp})')
                continue
            name = clean_name(d['op_name'])
            o = orig_by_name.get((state, norm(name)))
            if not o:  # same farm under a reworded name: match on town + contact surname
                last = (d.get('op_contLastName') or '').split()[-1:] or ['']
                o = next((x for x in orig if x['state'] == state and x['city'].lower() == city.lower()
                          and last[0] and last[0].lower() in x['contact'].lower()), None)
            if o:
                name = o['name']
            ls = f"{d.get('LS_CertifiedProducts') or ''} {d.get('LS_CertifiedProducts_Add') or ''}"
            dairy = bool(d.get('opEx_dairy')) or bool(re.search(r'\bmilk', ls, re.I)) or 'dairy' in name.lower()
            if o:
                rm = o['rm']
            elif state in {x['state'] for x in orig}:
                near = min((x for x in orig if x['state'] == state),
                           key=lambda x: (float(x['lat']) - ll[0]) ** 2 + (float(x['lng']) - ll[1]) ** 2)
                rm = near['rm']
            else:
                rm = rm_band(ll[0])
            if county and not county.lower().endswith('county'):
                county = f'{county.title()} County'
            phone = fmt_phone(d.get('op_phone'))
            email = (d.get('op_email') or '').strip()
            if o:  # keep details from the February map that the snapshot leaves blank
                county = county or o['county']
                phone = phone or o['phone']
                email = email or o['email']
            farms.append(dict(state=state, rank=rank, name=name,
                              contact=clean_contact(d.get('op_contFirstName'), d.get('op_contLastName')),
                              city=city, county=county, acres=round(acres(d)), dairy=dairy,
                              phone=phone, email=email, rm=rm, lat=ll[0], lng=ll[1]))

    # fan out farms that share a town so their markers don't sit on top of each other
    groups = defaultdict(list)
    for f in farms:
        groups[(round(f['lat'], 3), round(f['lng'], 3))].append(f)
    for g in groups.values():
        if len(g) > 1:
            for i, f in enumerate(g):
                a = 2 * math.pi * i / len(g)
                f['lat'] = round(f['lat'] + 0.012 * math.sin(a), 4)
                f['lng'] = round(f['lng'] + 0.016 * math.cos(a), 4)
    for f in farms:
        f['lat'], f['lng'] = round(f['lat'], 4), round(f['lng'], 4)

    lines = []
    for state in STATES:
        lines.append(f'  // {state.upper()}')
        lines += ['  ' + json.dumps(f, ensure_ascii=False) + ',' for f in farms if f['state'] == state]
    js = 'const farms = [\n' + '\n'.join(lines).rstrip(',') + '\n];'

    html = open(HTML, encoding='utf-8').read()
    html, n = re.subn(r'const farms = \[.*?\n\];', lambda m: js, html, count=1, flags=re.S)
    assert n == 1, 'farms array not found in HTML'
    open(HTML, 'w', encoding='utf-8').write(html)

    print(f'{len(farms)} farms written')
    for s in STATES:
        print(f'  {s}: {sum(f["state"] == s for f in farms)}')
    if missing:
        print('NOT GEOCODED (left off the map):', *missing, sep='\n  ')


if __name__ == '__main__':
    main(os.path.expanduser(sys.argv[1]))
