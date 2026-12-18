"""AEC helpers, preloaded next to FILES. Page numbers count from 1; DXF indexes count from 0.

IFC:   ifc_storeys()  ifc_find(cls=None, storey=None, name=None, where=None)  ifc_prop(el, 'Pset.Prop')
DXF:   dxf_layers()  dxf_entities(layer=None, type=None, block=None)  -> entities with an 'index' key (the e<index> in change lists)
       dxf_scale()  metres per drawing unit (from INSUNITS: 4 mm, 6 m, 1 in, 2 ft, 5 cm); coordinates are in drawing units, so
       multiply lengths by it and areas by its square.   dxf_rooms(area_layer, name_layer)  closed polylines with the room name
       (the text inside) and area_m2;  dxf_entities(type='DIMENSION') have 'measurement', INSERTs may have 'attribs';  dxf_length_m(layer, type=None)  total length in metres;  dxf_count(block, layer=None)
XLSX:  xlsx_rows(sheet, first=1, last=None)  xlsx_formulas(sheet)  xlsx_typed(sheet, column)  (typed = a number where a formula should be)
PDF:   find(text), page(n), toc() as before;  verify_quote(page, quote) -> True/False
Edits: check_changes(changes, template) prints each change as old -> new and lists problems (wrong format, unknown id,
       already correct, duplicate). Run it on your draft before submit_answer; it changes nothing.
"""

# These read FILES only. They import nothing outside re/collections, which the file sandbox allows.


def _model(kind, file=None):
    names = [file] if file else [n for n, d in FILES.items() if d.get('kind') == kind]
    if not names:
        raise ValueError('no %s file in FILES: %s' % (kind, list(FILES.keys())))
    return FILES[names[0]]


def ifc_storeys(file=None):
    '''Storey names in the model, in the order first seen.'''
    seen = []
    for e in _model('ifc', file)['elements']:
        if e['storey'] and e['storey'] not in seen:
            seen.append(e['storey'])
    return seen


def ifc_prop(el, path, default=None):
    '''One property of an element: ifc_prop(el, 'Pset_WallCommon.IsExternal'). Also 'name', 'class', 'storey', 'type'.'''
    if path in ('name', 'Name'):
        return el['name']
    if path in ('class', 'storey', 'type', 'guid', 'id', 'predefined'):
        return el[path]
    pset, _, prop = path.partition('.')
    return (el['psets'].get(pset) or {}).get(prop, default)


def ifc_find(cls=None, storey=None, name=None, where=None, file=None):
    '''Elements matching all given filters. cls: 'IfcWall' (exact) or a prefix such as 'IfcDoor'; storey: exact storey name;
    name: the element name starts with this text; where: {'Pset_WallCommon.IsExternal': True} each property must equal the value.'''
    out = []
    for e in _model('ifc', file)['elements']:
        if cls and not e['class'].startswith(cls):
            continue
        if storey and e['storey'] != storey:
            continue
        if name and not (e['name'] or '').startswith(name):
            continue
        if where and any(ifc_prop(e, k) != v for k, v in where.items()):
            continue
        out.append(e)
    return out


def dxf_layers(file=None):
    '''{layer: number of entities on it}.'''
    c = {}
    for e in _model('dxf', file)['entities']:
        c[e['layer']] = c.get(e['layer'], 0) + 1
    return c


def dxf_entities(layer=None, type=None, block=None, file=None):
    '''Entities matching the filters, each a copy with 'index' = its position in FILES[...]['entities'] (use as e<index>).'''
    out = []
    for i, e in enumerate(_model('dxf', file)['entities']):
        if layer and e['layer'] != layer:
            continue
        if type and e['type'] != type:
            continue
        if block and e.get('block') != block:
            continue
        d = dict(e)
        d['index'] = i
        out.append(d)
    return out


_UNIT_M = {1: 0.0254, 2: 0.3048, 3: 1609.344, 4: 0.001, 5: 0.01, 6: 1.0, 7: 1000.0, 14: 0.1}


def dxf_scale(file=None):
    '''Metres per drawing unit. Raises if the drawing has no units set (INSUNITS 0): then read the scale from the task or the drawing.'''
    u = _model('dxf', file)['units']
    if u not in _UNIT_M:
        raise ValueError('drawing units code %r is not set or not known; check the task text for the scale' % (u,))
    return _UNIT_M[u]


def _area(pts):
    a = 0.0
    for i in range(len(pts)):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % len(pts)]
        a += x1 * y2 - x2 * y1
    return abs(a) / 2.0


def _inside(pt, pts):
    x, y = pt
    c = False
    for i in range(len(pts)):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % len(pts)]
        if (y1 > y) != (y2 > y) and x < (x2 - x1) * (y - y1) / (y2 - y1) + x1:
            c = not c
    return c


def dxf_rooms(area_layer, name_layer, file=None):
    '''Closed polylines on area_layer as [{'index', 'name', 'area_m2', 'points'}]: name = the text on name_layer inside the polygon
    (None if there is none); area is converted from drawing units to m2. Use the exact layer names of the task.'''
    k = dxf_scale(file)
    texts = dxf_entities(layer=name_layer, file=file)
    out = []
    for e in dxf_entities(layer=area_layer, file=file):
        if e['type'] not in ('LWPOLYLINE', 'POLYLINE') or not e.get('closed') or len(e['points']) < 3:
            continue
        names = [t['text'] for t in texts if t['type'] in ('TEXT', 'MTEXT') and _inside(t['insert'], e['points'])]
        out.append({'index': e['index'], 'name': names[0] if names else None, 'area_m2': _area(e['points']) * k * k,
                    'points': e['points']})
    return out


def dxf_length_m(layer, type=None, file=None):
    '''Total length in metres of LINEs (and polyline edges) on a layer; type 'LINE' or 'LWPOLYLINE' to limit it.'''
    k = dxf_scale(file)
    tot = 0.0
    for e in dxf_entities(layer=layer, file=file):
        if e['type'] == 'LINE' and type in (None, 'LINE'):
            tot += ((e['end'][0] - e['start'][0]) ** 2 + (e['end'][1] - e['start'][1]) ** 2) ** 0.5
        elif e['type'] in ('LWPOLYLINE', 'POLYLINE') and type in (None, e['type']):
            p = e['points'] + (e['points'][:1] if e.get('closed') else [])
            tot += sum(((p[i + 1][0] - p[i][0]) ** 2 + (p[i + 1][1] - p[i][1]) ** 2) ** 0.5 for i in range(len(p) - 1))
    return tot * k


def dxf_count(block, layer=None, file=None):
    '''Number of INSERTs of a block (optionally on one layer).'''
    return len(dxf_entities(layer=layer, type='INSERT', block=block, file=file))


def _sheet(name, file=None):
    for s in _model('xlsx', file)['sheets']:
        if s['name'] == name:
            return s
    raise ValueError('no sheet %r; sheets: %s' % (name, [s['name'] for s in _model('xlsx', file)['sheets']]))


def _rc(coord):
    import re
    m = re.match(r'([A-Z]+)(\d+)$', coord)
    return m.group(1), int(m.group(2))


def xlsx_rows(sheet, first=1, last=None, file=None):
    '''Rows of a sheet as {row number: {column letter: value}} (cached values), for rows first..last.'''
    rows = {}
    for coord, c in _sheet(sheet, file)['cells'].items():
        col, r = _rc(coord)
        if r >= first and (last is None or r <= last):
            rows.setdefault(r, {})[col] = c['value']
    return dict(sorted(rows.items()))


def xlsx_formulas(sheet, file=None):
    '''[(cell, formula, cached value)] for every formula cell, in row order.'''
    cells = _sheet(sheet, file)['cells']
    out = [(k, c['formula'], c['value']) for k, c in cells.items() if c['formula']]
    return sorted(out, key=lambda t: (_rc(t[0])[1], _rc(t[0])[0]))


def xlsx_typed(sheet, column, file=None):
    '''Cells in one column holding a typed number where neighbours hold formulas: [(cell, value)].'''
    cells = _sheet(sheet, file)['cells']
    col = [(k, c) for k, c in cells.items() if _rc(k)[0] == column]
    if not any(c['formula'] for _, c in col):
        return []
    return sorted([(k, c['value']) for k, c in col if not c['formula'] and isinstance(c['value'], (int, float))],
                  key=lambda t: _rc(t[0])[1])


def verify_quote(page_no, quote, file=None):
    '''True if the quote (spaces and case ignored) appears on that PDF page. Check it before you cite a page.'''
    import re
    norm = lambda s: re.sub(r'\s+', ' ', s).strip().lower()
    pages = _model('pdf', file)['pages']
    return 1 <= page_no <= len(pages) and norm(quote) in norm(pages[page_no - 1])


def _current(path, where):
    '''(found, current value) of a change target, or (False, None) if the id does not exist.'''
    import re
    kinds = {d.get('kind') for d in FILES.values()}
    if 'xlsx' in kinds and '!' in where:
        sheet, _, cell = where.partition('!')
        try:
            c = _sheet(sheet)['cells'].get(cell)
        except ValueError:
            return False, None
        if path == 'formula':
            return True, (c or {}).get('formula')
        return True, (c or {}).get('value')
    if 'dxf' in kinds and re.match(r'e\d+$', where):
        ents = _model('dxf')['entities']
        i = int(where[1:])
        if i >= len(ents):
            return False, None
        return True, ents[i].get({'text': 'text', 'layer': 'layer'}.get(path, path))
    if 'ifc' in kinds:
        for e in _model('ifc')['elements']:
            if e['guid'] == where:
                return True, ifc_prop(e, path)
    return False, None


def check_changes(changes, template=None):
    '''Preview a draft change list and list problems; nothing is modified. changes: ["<where>|<what>|<value>", ...];
    template: the entry format quoted in the task, e.g. "<GlobalId>|Name|<new name>" (its fixed middle part must match).
    Prints each change as  where | what : current -> new  and returns the list of problems (empty = looks right).'''
    problems, seen = [], set()
    fixed = None
    if template:
        parts = template.strip('"').split('|')
        if len(parts) == 3 and not parts[1].startswith('<'):
            fixed = parts[1]
    for entry in changes:
        parts = str(entry).split('|', 2)
        if len(parts) != 3:
            problems.append('%r is not <where>|<what>|<value>' % (entry,))
            continue
        where, what, value = parts
        if fixed is not None and what != fixed:
            problems.append('%r: the middle part must be exactly %r (the property being changed), not %r' % (entry, fixed, what))
        if entry in seen:
            problems.append('%r appears twice' % (entry,))
        seen.add(entry)
        found, cur = _current(what, where)
        if not found:
            problems.append('%r: %r does not exist in the file' % (entry, where))
            print(where, '|', what, ': ?', '->', value)
            continue
        print(where, '|', what, ':', cur, '->', value)
        if what != 'delete' and cur is not None and str(cur) == value:
            problems.append('%r: already has this value, so it needs no entry' % (entry,))
    print('%d entries, %d problems' % (len(changes), len(problems)))
    for p in problems:
        print('PROBLEM', p)
    return problems
