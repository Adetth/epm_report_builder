"""
report_engine.py - core of the EPM Report Builder (runs in the browser via PyScript, or locally with CPython).

Flow
    project = ReportProject()
    project.load_template(zip_bytes)          # migration export with a report to copy columns / POV / styles from
    project.load_metadata(zip_bytes)          # Export Metadata zip (CSV per dimension, needs UUID column)
    project.load_excel(xlsx_bytes)            # GL working paper
    project.generate_lines(sheet, value_col="P", preview_cols="P,Q,R,S")
    ... edit project.lines (include / label / bold / order / filters / formulas) ...
    zip_bytes = project.build_zip(name, folder)
    html = project.preview_html()

Everything stays in memory: nothing is uploaded anywhere.
Rules and file-format notes: see README.md ("How it works").
"""
import base64, csv, html, io, itertools, json, re, uuid, zipfile

ENGINE_VERSION = "0.3.1"
SUPPORTED_SCHEMA = {"29"}

DIMS = ['Entity', 'Department', 'Location', 'Event', 'Projects', 'Account', 'MIS', 'Future']
TOP = {'Entity': 'Total Entity', 'Department': 'Total Department', 'Projects': 'Total Projects',
       'Event': 'Total Event', 'MIS': 'Total MIS', 'Account': '4000000', 'Location': 'Total Location',
       'Future': 'Total Future'}
PFX = {'Entity': 'C_', 'Department': 'D_', 'Projects': 'P_', 'Event': 'E_', 'MIS': 'M_', 'Location': 'L_'}
PARAM_LABELS = {'period', 'balance type', 'translated flag', 'currency', 'actual flag', 'budget encumbrance', 'ledger'}
HEAD_NAMES = {'company': 'Entity', 'department': 'Department', 'location': 'Location', 'event': 'Event',
              'project': 'Projects', 'natural account': 'Account', 'mis': 'MIS', 'future': 'Future'}
SEG_RE = re.compile(r'<(dataSegment|formulaSegment|textSegment|separatorSegment)\b[^>]*?(/>|>.*?</\1>)', re.S)


class EngineError(Exception):
    pass


def _esc(t):
    return html.escape(str(t), quote=True)


def col_idx(letter):
    n = 0
    for ch in letter.strip().upper():
        n = n * 26 + ord(ch) - 64
    return n


def read_zip(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith('/')}


def write_zip(files):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)
    return buf.getvalue()


# =============================================================================== metadata
class Metadata:
    """Dimension metadata from an EPM 'Export Metadata' zip (one CSV per dimension)."""

    def __init__(self, data, cube):
        files = read_zip(data)
        self.uuid, self.parent, self.valid, self.children, self.alias = {}, {}, {}, {}, {}
        for dim in DIMS:
            name = next((n for n in files if n.lower().endswith(f'_{dim.lower()}.csv')), None)
            if not name:
                raise EngineError(f'Metadata zip has no CSV for dimension "{dim}".')
            rows = csv.reader(io.StringIO(files[name].decode('utf-8-sig', 'replace')))
            head = [h.strip() for h in next(rows)]
            for need in ('UUID', 'Parent', 'Data Storage'):
                if need not in head:
                    raise EngineError(f'{name}: column "{need}" missing - export metadata with all properties.')
            ui, pi, si = head.index('UUID'), head.index('Parent'), head.index('Data Storage')
            ai = head.index('Alias: Default') if 'Alias: Default' in head else None
            pt = head.index(f'Plan Type ({cube})') if f'Plan Type ({cube})' in head else None
            u, p, v, a = {}, {}, {}, {}
            for r in rows:
                if len(r) <= ui:
                    continue
                n = r[0]
                u.setdefault(n, r[ui])
                if ai is not None:
                    a.setdefault(n, r[ai])
                if r[si] != 'shared' and n not in p:
                    p[n] = r[pi]
                if pt is not None and r[pt] != '':
                    v.setdefault(n, r[pt])
            self.uuid[dim], self.parent[dim], self.valid[dim], self.alias[dim] = u, p, v, a
            self.children[dim] = set(p.values())

    def exists(self, dim, m):
        return m in self.uuid[dim]

    def is_parent(self, dim, m):
        return m in self.children[dim]

    def is_desc(self, dim, child, anc):
        par, n = self.parent[dim], 0
        while child in par and n < 40:
            child = par[child]
            n += 1
            if child == anc:
                return True
        return False


# =============================================================================== template report
class TemplateReport:
    def __init__(self, files, report_name):
        self.files = files
        cand = [n for n in files if '/resource/' in n and n.endswith('.xml')
                and f'name="{report_name}"'.encode() in files[n][:4000]]
        if not cand:
            raise EngineError(f'Report "{report_name}" not found in the template zip.')
        self.path = cand[0]
        self.name = report_name
        self.app_dir = self.path.split('/')[0]
        self.wrapper = files[self.path].decode('utf-8')
        m = re.search(r'<contents encoded="true" >(.*?)</contents>', self.wrapper, re.S)
        if not m:
            raise EngineError('Template report has no encoded contents.')
        self.xml = base64.b64decode(m.group(1)).decode('utf-8')
        sv = re.search(r'schemaVersion="(\d+)"', self.xml)
        self.schema = sv.group(1) if sv else '?'
        i = self.xml.find('<axis type="ROW"')
        j = self.xml.find('</axis>', i)
        if i < 0:
            raise EngineError('Template report has no grid rows.')
        if self.xml.count('<gridObject') != 1:
            raise EngineError('Template must contain exactly one grid (v0.1 limitation).')
        self.ax_i, self.ax_j = i, j
        ax = self.xml[i:j]
        self.segs = [m.group(0) for m in SEG_RE.finditer(ax)]
        self.pre = ax[:ax.find(self.segs[0])]
        self.styles = dict(re.findall(r'<segStyles row="(\d+)" indexes="([^"]+)"', self.xml))
        pos = {}
        for n, s in enumerate(self.segs, 1):
            k = s[1:s.find(' ')]
            if k == 'formulaSegment' and 'total' not in pos:
                pos['total'] = n
            if k == 'dataSegment' and 'data' not in pos:
                pos['data'] = n
            if k == 'formulaSegment' and 'data' in pos and n > pos['data'] and 'label' not in pos:
                pos['label'] = n
            if k == 'separatorSegment' and 'blank' not in pos:
                pos['blank'] = n
        for need in ('total', 'data', 'label'):
            if need not in pos:
                raise EngineError('Template grid needs: a bold total formula row, a hidden data row and a label formula row '
                                  '(copy an existing PC Matrix report).')
        self.proto = {k: self.segs[v - 1] for k, v in pos.items()}
        self.style = {k: self.styles.get(str(v + 4), '') for k, v in pos.items()}
        self.head_rows = {r: self.styles[str(r)] for r in range(5) if str(r) in self.styles}
        self.dimid = dict((d, i) for i, d in re.findall(r'dimId="([^"]+)" dimName="([^"]+)"', self.proto['data']))
        self.parent_attr = re.search(r'parent="([^"]+)"', self.wrapper).group(1)
        self.folder_path = self.path.split('/resource/', 1)[1].rsplit('/', 1)[0]   # Global Artifacts/Reports/.../<folder>

    def describe(self):
        return {'name': self.name, 'schema': self.schema, 'rows': len(self.segs),
                'folder': self.folder_path.rsplit('/', 1)[-1], 'supported': self.schema in SUPPORTED_SCHEMA}


def list_reports(files):
    out = []
    for n, b in files.items():
        if '/resource/' in n and n.endswith('.xml'):
            m = re.search(rb'<Report name="([^"]+)"', b[:3000])
            if m:
                out.append(m.group(1).decode())
    return sorted(out)


# =============================================================================== Excel working paper
class WorkingPaper:
    def __init__(self, data):
        import openpyxl
        self.wbf = openpyxl.load_workbook(io.BytesIO(data))
        self.wbv = openpyxl.load_workbook(io.BytesIO(data), data_only=True)

    def sheets(self):
        return self.wbf.sheetnames

    def summary_layout(self, sheet):
        """A summary sheet: header row with 'Type' and 'Q1', lines link to other sheets. Returns dict or None."""
        if sheet not in self.wbf.sheetnames:
            return None
        f, v = self.wbf[sheet], self.wbv[sheet]
        for r in range(1, 40):
            cells = {str(f.cell(r, c).value or '').strip().lower(): c for c in range(1, 30)}
            if 'type' in cells and 'q1' in cells:
                links = {}
                for rr in range(r + 1, min(f.max_row, r + 300) + 1):
                    for c in range(cells['type'] + 1, cells['type'] + 25):
                        x = f.cell(rr, c).value
                        if isinstance(x, str) and x.startswith('=') and '!' in x and '[' not in x:
                            links[c] = links.get(c, 0) + 1
                if not links:
                    return None
                obj = cells.get('objective #') or cells.get('objective') or (cells['type'] - 1 if cells['type'] > 1 else None)
                return {'f': f, 'v': v, 'head': r, 'label_col': cells['type'], 'obj_col': obj, 'links': links}
        return None

    def open(self, sheet):
        if sheet not in self.wbf.sheetnames:
            raise EngineError(f'Sheet "{sheet}" not found.')
        f, v = self.wbf[sheet], self.wbv[sheet]
        cols, head = {}, None
        for r in range(1, 60):
            found = {}
            for c in range(1, 30):
                t = str(f.cell(r, c).value or '').strip().lower()
                if t in HEAD_NAMES:
                    found[HEAD_NAMES[t]] = c
            if 'Department' in found and len(found) >= 4:
                cols, head = found, r
                break
        if not cols:
            raise EngineError('No header row with Company / Department / Event ... found on this sheet.')
        return f, v, cols, head, max(cols.values()) + 1


# =============================================================================== GL filter -> EPM members
class Translator:
    def __init__(self, md, ledger_companies):
        self.md = md
        self.ledger = [c for c in ledger_companies if md.exists('Entity', c)]

    def _tok(self, dim, t, warn):
        t = t.strip().lstrip("'")
        if dim == 'Account':
            if t == '4%':
                return '4000000'
            if t == '5%':
                return '5000000'
            if t.endswith('%'):
                return None
            return t
        if t.endswith('%'):
            base = t[:-1]
            if dim == 'Event' and len(base) == 1:
                return f'E_{base}000'
            if self.md.exists(dim, PFX.get(dim, '') + base) and (dim in PFX or dim == 'Future'):
                return PFX.get(dim, '') + base
            warn.append(f'{dim} wildcard {t} has no EPM member - skipped')
            return None
        if dim == 'Entity':
            t = t.zfill(2)
        return PFX.get(dim, '') + t

    def parse(self, dim, raw, warn):
        s = (raw or '%').strip()
        if s == '%':
            return [TOP[dim]], []
        inc, exc = [], []
        for t in s.split(','):
            t = t.strip()
            if not t:
                continue
            if t == '%':
                inc.append(TOP[dim])
                continue
            neg = t.startswith('~')
            m = self._tok(dim, t[1:] if neg else t, warn)
            if not m:
                continue
            if not self.md.exists(dim, m):
                warn.append(f'{dim} {m} not in metadata - skipped')
                continue
            if self.md.valid[dim].get(m) == 'false':
                warn.append(f'{dim} {m} not valid for this cube - skipped')
                continue
            (exc if neg else inc).append(m)
        same = [e for e in exc if e in inc]                 # X and ~X in one list: the exclusion wins
        inc = [i for i in inc if i not in same]
        exc = [e for e in exc if e not in same]
        if not inc:
            inc = [TOP[dim]]

        def dedupe(lst):                                    # parent + its own child -> keep parent
            lst = list(dict.fromkeys(lst))
            return [m for m in lst if not any(o != m and self.md.is_desc(dim, m, o) for o in lst)]
        inc, exc = dedupe(inc), dedupe(exc)
        exc = [e for e in exc if any(i == TOP[dim] or self.md.is_desc(dim, e, i) for i in inc)]
        for i in inc:
            if i != TOP[dim] and dim in ('Event', 'Department', 'MIS') and self.md.is_parent(dim, i):
                warn.append(f'{dim} {i} is a parent in EPM (includes its children) - the GL may mean the single code')
        return inc, exc

    def line(self, filters, ent_override, warn):
        inc, exc = {}, {}
        for dim in DIMS:
            raw = (filters.get(dim) or '%').strip()
            if dim == 'Entity' and ent_override:
                inc[dim], exc[dim] = [ent_override], []
                if not self.md.exists('Entity', ent_override):
                    warn.append(f'Entity {ent_override} not in metadata')
                continue
            if dim == 'Entity' and raw == '%':
                inc[dim], exc[dim] = [TOP[dim]], list(self.ledger)
                continue
            inc[dim], exc[dim] = self.parse(dim, raw, warn)
        return inc, exc


# =============================================================================== project
class ReportProject:
    """Holds the loaded inputs and the editable list of report lines."""

    def __init__(self):
        self.template_files = None
        self.template = None
        self.metadata = None
        self.paper = None
        self.lines = []
        self.sheet = None
        self.preview_headers = ['Q1', 'Q2', 'Q3', 'Q4']
        self.cube = 'RevOpex'
        self.ledger_companies = []          # Company % = Total Entity, nothing left out (set in Settings if a sheet needs it)
        self._next = 1

    # ---------------------------------------------------------------- loading
    def load_template(self, data):
        self.template_files = read_zip(data)
        names = list_reports(self.template_files)
        if not names:
            raise EngineError('No report found in this zip. Export a report via Migration (Reports artifact).')
        return names

    def select_template(self, name):
        self.template = TemplateReport(self.template_files, name)
        return self.template.describe()

    def load_metadata(self, data, cube=None):
        if cube:
            self.cube = cube
        self.metadata = Metadata(data, self.cube)
        return {d: len(self.metadata.uuid[d]) for d in DIMS}

    def load_excel(self, data):
        self.paper = WorkingPaper(data)
        return self.paper.sheets()

    # ---------------------------------------------------------------- lines
    def _new_id(self):
        self._next += 1
        return self._next

    def new_line(self, kind, label='', **kw):
        ln = {'id': self._new_id(), 'kind': kind, 'label': label, 'include': True,
              'bold': kind == 'subtotal', 'filters': {}, 'entity': '', 'formula': '', 'parts': [],
              'excel_row': None, 'values': [], 'warnings': [], 'note': ''}
        ln.update(kw)
        return ln

    def generate_lines(self, sheet, value_col='P', preview_cols='P,Q,R,S', first_row=None, last_row=None,
                       skip_rows=(), entity_overrides=None):
        """Turn an Excel tab into lines. Returns the number of lines created."""
        f, v, cols, head, label_col = self.paper.open(sheet)
        self.sheet = sheet
        L = value_col.strip().upper()
        pcols = [c.strip().upper() for c in preview_cols.split(',') if c.strip()]
        self.preview_headers = []
        for c in pcols:                                      # use the Excel's own Period labels when present
            hdr = None
            for r in range(1, head):
                val = v.cell(r, col_idx(c)).value
                if val is not None and str(f.cell(r, label_col).value or '').strip().lower() == 'period':
                    hdr = str(val)
            self.preview_headers.append(hdr or c)
        entity_overrides = entity_overrides or {}
        lines, by_row, section = [], {}, None
        head_lab = str(f.cell(head, label_col).value or '').strip()

        def lab(r):
            x = v.cell(r, label_col).value
            return str(x).strip() if x not in (None, '') else ''

        def vals(r):
            out = []
            for c in pcols:
                x = v.cell(r, col_idx(c)).value
                out.append(x if isinstance(x, (int, float)) else 0)
            return out

        def close():
            nonlocal section
            if section and len(section['parts']) >= 2:
                lines.append(self.new_line('subtotal', section['label'], parts=list(section['parts'])))
            section = None

        if head_lab:
            section = {'label': head_lab, 'parts': []}
        last = last_row or f.max_row
        for r in range((first_row or head + 1), last + 1):
            if r in skip_rows:
                continue
            label, fml = lab(r), str(f.cell(r, col_idx(L)).value or '')
            if str(f.cell(r, cols['Department']).value or '').strip().lower() == 'department':
                close()                                       # a repeated header row starts a new block
                hl = lab(r)
                if hl:
                    section = {'label': hl, 'parts': []}
                continue
            if not label and not fml and f.cell(r, cols['Department']).value in (None, ''):
                close()                                       # a blank Excel row ends a section
                continue
            dval = str(f.cell(r, cols['Department']).value or '').strip()
            if dval and (not label or label.lower() in PARAM_LABELS):
                continue                                  # GL settings block / unlabeled helper row
            if f.cell(r, cols['Department']).value not in (None, ''):
                filt = {d: str(f.cell(r, c).value).strip() for d, c in cols.items() if f.cell(r, c).value is not None}
                ln = self.new_line('data', label or f'Row {r}', filters=filt, excel_row=r, values=vals(r),
                                   entity=entity_overrides.get(r, ''))
                if self.ledger_companies and 'saudi' in (label or '').lower() and (filt.get('Entity', '%') == '%') and not ln['entity']:
                    ln['note'] = 'Label says Saudi but Company is % - if it comes from the SAR ledger set Entity = C_13'
                if 'Get_Balance' in fml:
                    rest = re.sub(r'-?_xll\.\w*Get_Balance\([^)]*\)|-?GLW_Get_Balance\([^)]*\)', '', fml.lstrip('=')).strip()
                    if rest and not re.fullmatch(r'\*\$?[A-Z]*\$?[\d.]+', rest):
                        ln['extra'] = rest                    # e.g. "-P73": resolved below
                lines.append(ln)
                by_row[r] = ln['id']
                if section is not None:
                    section['parts'].append(ln['id'])
            elif fml.startswith('=') and '!' not in fml and re.search(rf'\$?{L}\$?\d', fml):
                close()
                if not label:
                    label = ('Control Check (should be 0)'
                             if re.search(r'-\s*SUM\(|^=\s*\+?\$?[A-Z]+\$?\d+\s*-', fml, re.I) else f'Row {r}')
                ln = self.new_line('formula', label, formula=fml, excel_row=r, values=vals(r))
                lines.append(ln)
                by_row[r] = ln['id']
            elif fml.startswith('=') and '!' in fml and label:
                lines.append(self.new_line('formula', label, include=False, excel_row=r, values=vals(r),
                                           formula='', note='Pulls from another sheet - not supported, left out'))
            elif label and not fml and not any(f.cell(r, c).value for c in range(label_col + 1, label_col + 12)):
                close()
                section = {'label': label, 'parts': []}
        close()
        # translate Excel references (P57, SUM(P14:P56)) into line references {id}
        for ln in lines:
            if ln['kind'] == 'formula' and ln['formula']:
                ln['formula'] = self._excel_to_ref(ln['formula'], L, by_row, ln)
            if ln.get('extra'):
                ref = self._excel_to_ref('=' + ln.pop('extra'), L, by_row, ln)
                ln['adjust'] = ref
                ln['warnings'].append(f'Excel adjusts this GL balance by "{ref}" - included')
        self.lines = lines
        self.validate()
        return len(lines)

    def _excel_to_ref(self, fml, L, by_row, ln):
        f = fml.lstrip('=').replace('++', '+').strip()
        f = re.sub(rf'SUM\(\$?{L}\$?(\d+):\$?{L}\$?(\d+)\)',
                   lambda m: '(' + '+'.join(f'{L}{x}' for x in range(int(m.group(1)), int(m.group(2)) + 1) if x in by_row) + ')',
                   f, flags=re.I)
        if re.search(r'IFERROR|IF\(|/|\*', f, re.I):
            ln['include'] = False
            ln['note'] = 'Uses IF / multiplication / division - not supported, left out'
            return ''

        def rp(m):
            x = int(m.group(1))
            if x not in by_row:
                ln['warnings'].append(f'refers to Excel row {x}, which is not a line - treated as 0')
                return '0'
            return '{%d}' % by_row[x]
        out = re.sub(rf'\$?{L}\$?(\d+)', rp, f).replace('()', '0')
        if re.search(r'[^\d\s+\-(){}.]', re.sub(r'\{\d+\}', '', out)):
            ln['include'] = False
            ln['note'] = f'Excel formula "{fml[:40]}" uses something the report cannot do - left out'
            return ''
        return out

    def find(self, lid):
        return next((l for l in self.lines if l['id'] == lid), None)

    def move(self, lid, step):
        i = next(k for k, l in enumerate(self.lines) if l['id'] == lid)
        j = max(0, min(len(self.lines) - 1, i + step))
        self.lines.insert(j, self.lines.pop(i))

    def delete(self, lid):
        self.lines = [l for l in self.lines if l['id'] != lid]
        for l in self.lines:
            l['parts'] = [p for p in l['parts'] if p != lid]

    def add(self, kind, after_id=None, label=''):
        ln = self.new_line(kind, label or {'data': 'New line', 'formula': 'New formula', 'subtotal': 'New subtotal',
                                          'blank': ''}[kind])
        if kind == 'data':
            ln['filters'] = {'Department': '', 'Account': '4%'}
        if after_id is None:
            self.lines.append(ln)
        else:
            i = next(k for k, l in enumerate(self.lines) if l['id'] == after_id)
            self.lines.insert(i + 1, ln)
        return ln['id']

    # ---------------------------------------------------------------- checks
    def validate(self):
        """Fill each line's warnings. Returns (errors, warnings) for the whole report."""
        errors, warns = [], []
        if not (self.template and self.metadata):
            return ['Load a template report and metadata first.'], []
        tr = Translator(self.metadata, self.ledger_companies)
        ids = {l['id'] for l in self.lines if l['include']}
        for l in self.lines:
            keep = [w for w in l['warnings'] if w.startswith('Excel adjusts') or w.startswith('refers to')]
            l['warnings'] = keep
            if not l['include']:
                continue
            if l['kind'] == 'data':
                if not (l['filters'].get('Department') or '').strip():
                    l['warnings'].append('No Department filter')
                tr.line(l['filters'], l['entity'], l['warnings'])
            if l['kind'] == 'combo':
                for w in l.get('src_warnings', []):
                    l['warnings'].append(w)
                for t in l.get('terms', []):
                    tr.line(t['filters'], t['entity'], l['warnings'])
                if not l.get('terms'):
                    l['warnings'].append('no GL rows behind this line')
            if l['kind'] in ('formula',) or l.get('adjust'):
                for ref in re.findall(r'\{(\d+)\}', (l['formula'] or '') + (l.get('adjust') or '')):
                    if int(ref) not in ids:
                        l['warnings'].append(f'uses line #{ref}, which is not included - it will count as 0')
                if l['kind'] == 'formula' and re.search(r'[^\d\s+\-(){}.]', re.sub(r'\{\d+\}', '', l['formula'] or '')):
                    errors.append(f'"{l["label"]}": formula may only use line references, numbers, + - ( )')
            if l['kind'] == 'subtotal':
                missing = [p for p in l['parts'] if p not in ids]
                if missing:
                    l['warnings'].append(f'{len(missing)} part(s) not included')
                if not l['parts']:
                    errors.append(f'"{l["label"]}": subtotal has no parts')
            if l['kind'] == 'blank' and 'blank' not in self.template.proto:
                l['warnings'].append('Template has no blank row to copy - will be skipped')
            warns += [f'{l["label"] or "#%d" % l["id"]}: {w}' for w in l['warnings']]
        if self.template.schema not in SUPPORTED_SCHEMA:
            errors.append(f'Template report format version {self.template.schema} has not been tested '
                          f'(tested: {", ".join(sorted(SUPPORTED_SCHEMA))}). Import into a test environment only.')
        return errors, warns

    # ---------------------------------------------------------------- build
    def build_xml(self):
        t, md = self.template, self.metadata
        tr = Translator(md, self.ledger_companies)
        rows, pos = [], {}
        nid = [6000]

        def newid():
            nid[0] += 1
            return str(nid[0])

        def member(dim, name):
            cat = ' category="ACCOUNTS"' if dim == 'Account' else ''
            return (f'<member dimId="{t.dimid[dim]}" dimName="{dim}"{cat} memId="{md.uuid[dim][name]}" '
                    f'memName="{_esc(name)}"><defaultMember memName="{dim}"/></member>')

        def data_seg(sel):
            s = re.sub(r'\bid="[^"]+"', f'id="{newid()}"', t.proto['data'], count=1)

            def rep(m):
                b = m.group(0)
                dim = re.search(r'dimName="([^"]+)"', b).group(1)
                if dim in sel:
                    return '<dataExpression><set>' + ''.join(member(dim, n) for n in sel[dim]) + '</set></dataExpression>'
                return b
            return re.sub(r'<dataExpression>.*?</dataExpression>', rep, s, flags=re.S)

        def form_seg(proto, f, label):
            s = re.sub(r'\bid="[^"]+"', f'id="{newid()}"', t.proto[proto], count=1)
            s = re.sub(r'formula="[^"]*"', f'formula="{f}"', s)
            return re.sub(r'<textExpression heading="[^"]*"/>', f'<textExpression heading="{_esc(label)}"/>', s, count=1)

        def add(xml, style):
            rows.append((xml, style))
            return len(rows)

        later = []
        for l in self.lines:
            if not l['include']:
                continue
            proto = 'total' if l['bold'] else 'label'
            if l['kind'] == 'data':
                inc, exc = tr.line(l['filters'], l['entity'], [])
                xd = [d for d in DIMS if exc.get(d)]
                terms = []
                for n in range(len(xd) + 1):
                    for sub in itertools.combinations(xd, n):
                        sel = {d: (exc[d] if d in sub else inc[d]) for d in DIMS}
                        terms.append(('-' if n % 2 else '+', add(data_seg(sel), 'data')))
                f = ''.join(f'{sg}[{ix}]' for sg, ix in terms).lstrip('+')
                ix = add(None, proto)
                pos[l['id']] = ix
                later.append((ix, l, proto, f))
            elif l['kind'] == 'combo':
                parts = []
                for term in l.get('terms', []):
                    inc, exc = tr.line(term['filters'], term['entity'], [])
                    xd = [d for d in DIMS if exc.get(d)]
                    sub_terms = []
                    for n in range(len(xd) + 1):
                        for sub in itertools.combinations(xd, n):
                            sel = {d: (exc[d] if d in sub else inc[d]) for d in DIMS}
                            sub_terms.append(('-' if n % 2 else '+', add(data_seg(sel), 'data')))
                    expr = ''.join(f'{sg}[{ix}]' for sg, ix in sub_terms).lstrip('+')
                    parts.append(('+' if term['sign'] > 0 else '-') + (f'({expr})' if len(sub_terms) > 1 else expr))
                f = ''.join(parts).lstrip('+') or '0'
                ix = add(None, proto)
                pos[l['id']] = ix
                later.append((ix, l, proto, f))
            elif l['kind'] in ('formula', 'subtotal'):
                ix = add(None, proto)
                pos[l['id']] = ix
                later.append((ix, l, proto, None))
            elif l['kind'] == 'blank' and 'blank' in t.proto:
                add(re.sub(r'\bid="[^"]+"', f'id="{newid()}"', t.proto['blank'], count=1), 'blank')

        def refs(expr):
            return re.sub(r'\{(\d+)\}', lambda m: f'[{pos[int(m.group(1))]}]' if int(m.group(1)) in pos else '0', expr)

        for ix, l, proto, f in later:
            if l['kind'] == 'combo':
                pass
            elif l['kind'] == 'data':
                if l.get('adjust'):
                    a = refs(l['adjust'])
                    f = f'({f}){a if a[:1] in "+-" else "+" + a}'
            elif l['kind'] == 'subtotal':
                f = '+'.join(f'[{pos[p]}]' for p in l['parts'] if p in pos) or '0'
            else:
                f = refs(l['formula'] or '0') or '0'
            f = f.replace(' ', '')
            rows[ix - 1] = (form_seg(proto, f, l['label']), proto)
        if not rows:
            raise EngineError('No lines are included.')
        Y = t.xml[:t.ax_i] + t.pre + ''.join(r[0] for r in rows) + t.xml[t.ax_j:]
        ns = ''.join(f'<segStyles row="{r}" indexes="{s}"/>' for r, s in sorted(t.head_rows.items()))
        ns += ''.join(f'<segStyles row="{n + 4}" indexes="{t.style.get(k, "")}"/>' for n, (_, k) in enumerate(rows, 1))
        Y = re.sub(r'<cellStyleIndexes>.*?</cellStyleIndexes>', f'<cellStyleIndexes>{ns}</cellStyleIndexes>', Y, flags=re.S)
        keep = {re.search(r'\bid="([^"]+)"', r[0]).group(1) for r in rows}
        Y = re.sub(r'<cell id="([^"]+)">.*?</cell>',
                   lambda m: m.group(0) if (m.group(1).split(':')[0] in keep or not m.group(1).split(':')[0].isdigit()) else '',
                   Y, flags=re.S)
        Y = re.sub(r'<cachedQuery>.*?</cachedQuery>', '', Y, flags=re.S)
        self._last_row_count = len(rows)
        return Y

    def _retitle(self, Y, title):
        def fix(m):
            h = base64.b64decode(m.group(1)).decode('utf-8', 'replace')
            if 'MemberAlias("Years"' in h or 'MATRIX' in h.upper():
                h = f'<p><span style="font-size: 11pt;"><strong>MemberAlias("Years", B) {_esc(title)}</strong></span></p>'
            return m.group(0).replace(m.group(1), base64.b64encode(h.encode()).decode())
        return re.sub(r'<htmlContent[^>]*>(.*?)</htmlContent>', fix, Y, flags=re.S)

    def build_zip(self, name, folder=None, title=None):
        """Returns (zip_bytes, summary dict). Raises EngineError on any blocking problem."""
        errors, _ = self.validate()
        hard = [e for e in errors if 'not been tested' not in e]
        if hard:
            raise EngineError('Fix these first: ' + '; '.join(hard))
        name = name.strip()
        if not name or re.search(r'[<>:"/\\|?*&]', name):
            raise EngineError('Report name is empty or has characters EPM does not allow (< > : " / \\ | ? * &).')
        t = self.template
        folder = (folder or '').strip() or t.folder_path.rsplit('/', 1)[-1]
        Y = self.build_xml()
        if title:
            Y = self._retitle(Y, title)
        import xml.dom.minidom
        xml.dom.minidom.parseString(Y.encode('utf-8'))
        bad = [f for f in re.findall(r'formula="([^"]*)"', Y) if ':' in f or 'SUM' in f.upper()]
        if bad:
            raise EngineError(f'Formulas with ranges left: {bad[:3]}')
        n_rows = Y[Y.find('<axis type="ROW"'):].count('Segment ')
        for f in re.findall(r'formula="([^"]*)"', Y):
            for r in re.findall(r'\[(\d+)\]', f):
                if int(r) > self._last_row_count:
                    raise EngineError(f'Formula {f} points past the last row')
        # wrapper
        w = t.wrapper
        old_parent = t.parent_attr
        new_parent = old_parent.rsplit('/', 1)[0] + '/' + folder
        w = re.sub(r'(<contents encoded="true" >).*?(</contents>)',
                   lambda m: m.group(1) + base64.b64encode(Y.encode()).decode() + m.group(2), w, flags=re.S)
        w = w.replace(f'name="{t.name}"', f'name="{_esc(name)}"', 1).replace(f'parent="{old_parent}"', f'parent="{new_parent}"', 1)
        w = re.sub(r'uuid="[^"]+"', f'uuid="{uuid.uuid4()}"', w, count=1)
        m = re.search(r'<impactReference encoded="true" >(.*?)</impactReference>', w, re.S)
        if not m:
            raise EngineError('Template has no impact reference block (EPM rejects imports without it).')
        j = json.loads(base64.b64decode(m.group(1)))
        used = {}
        for d, mid in re.findall(r'dimName="([^"]+)"(?: category="\w+")? memId="([^"]+)"', Y):
            used.setdefault(d, []).append(mid)
        for c in j['apps'][0]['cubes']:
            for d in c['dimensions']:
                if d['dimName'] in used:
                    d['members'] = ','.join(dict.fromkeys(used[d['dimName']]))
        w = w.replace(m.group(1), base64.b64encode(json.dumps(j, separators=(',', ':')).encode()).decode())
        # package
        files = {k: v for k, v in self.template_files.items() if '/resource/' not in k}
        old_gp = '/' + t.folder_path
        new_gp = '/' + t.folder_path.rsplit('/', 1)[0] + '/' + folder
        files[f'{t.app_dir}/resource{new_gp}/{name}.xml'] = w.encode('utf-8')
        lp = f'{t.app_dir}/info/listing.xml'
        if lp not in files:
            raise EngineError('Template zip has no info/listing.xml.')
        lst = files[lp].decode('utf-8')
        ours = None
        for r in re.findall(r'<resource [^>]*/>', lst):
            if f'name="{t.name}"' in r:
                ours = r
            lst = lst.replace(r, '')
        if not ours:
            raise EngineError('listing.xml in the template has no entry for the template report.')
        ours = ours.replace(f'name="{t.name}"', f'name="{_esc(name)}"').replace(f'id="{t.name}"', f'id="{_esc(name)}"').replace(old_gp, new_gp)
        lst = lst.replace('<artifactListing>', '<artifactListing>' + ours, 1)
        old_folder = old_gp.rsplit('/', 1)[1]
        lst = re.sub(r'<folder name="' + re.escape(old_folder) + r'"([^>]*)path="' + re.escape(old_gp) + '"',
                     lambda mm: f'<folder name="{_esc(folder)}"' + mm.group(1) + f'path="{new_gp}"', lst)
        if _esc(name) not in lst:
            raise EngineError('listing.xml check failed.')
        files[lp] = lst.encode('utf-8')
        for k in list(files):
            if k.endswith('Import.xml') or k.endswith('Export.xml'):
                txt = files[k].decode('utf-8')
                txt = re.sub(r'<Artifact parentPath="[^"]*"[^>]*/>',
                             f'<Artifact parentPath="{new_gp}" pattern="*" recursive="true"/>', txt)
                files[k] = txt.encode('utf-8')
        out = write_zip(files)
        summary = {'name': name, 'folder': new_gp, 'rows': self._last_row_count,
                   'visible_lines': sum(1 for l in self.lines if l['include'] and l['kind'] != 'blank'),
                   'bytes': len(out)}
        return out, summary

    # ---------------------------------------------------------------- preview
    def line_values(self):
        vals = {}
        n = len(self.preview_headers)
        inc = [l for l in self.lines if l['include']]
        for l in inc:
            if l['kind'] in ('data', 'combo'):
                vals[l['id']] = [float(x or 0) for x in (l['values'] + [0] * n)[:n]]

        def ev(expr, k):
            e = re.sub(r'\{(\d+)\}', lambda m: f'({vals.get(int(m.group(1)), [0] * n)[k]})', expr or '0')
            if re.search(r'[^\d\s+\-().eE]', e):
                return 0.0
            try:
                return float(eval(e, {'__builtins__': {}}, {}))
            except Exception:
                return 0.0
        for _ in range(3):                                  # formulas may reference later lines
            for l in inc:
                if l['kind'] == 'subtotal':
                    vals[l['id']] = [sum(vals.get(p, [0] * n)[k] for p in l['parts']) for k in range(n)]
                elif l['kind'] == 'formula':
                    vals[l['id']] = [ev(l['formula'], k) for k in range(n)]
                elif l['kind'] == 'data' and l.get('adjust'):
                    base = [float(x or 0) for x in (l['values'] + [0] * n)[:n]]
                    vals[l['id']] = base   # Excel values already include the adjustment
        return vals

    def preview_html(self, suppress_zero=True, design=False, theme=None):
        th = {'band': '#343F4E', 'sub': '#7F7F7F', 'total_bg': '#F2F2F2', 'neg': '#E00000', 'font': 'Georgia, serif'}
        th.update(theme or {})
        vals = self.line_values()
        title = _esc(getattr(self, 'title', '') or self.sheet or 'Report')
        hdr = ''.join(f'<th>{_esc(h)}</th>' for h in self.preview_headers)

        def fmt(x):
            if abs(x) < 0.5:
                return '-'
            s = f'{abs(x):,.0f}'
            return f'<span style="color:{th["neg"]}">({s})</span>' if x < 0 else s
        body = ''
        for l in self.lines:
            if not l['include']:
                if design:
                    body += (f'<tr class="excluded"><td>{_esc(l["label"])}</td>'
                             f'<td colspan="{len(self.preview_headers)}">left out</td></tr>')
                continue
            if l['kind'] == 'blank':
                body += f'<tr class="blank"><td colspan="{len(self.preview_headers) + 1}">&nbsp;</td></tr>'
                continue
            v = vals.get(l['id'], [0] * len(self.preview_headers))
            if suppress_zero and not design and all(abs(x) < 0.5 for x in v):
                continue
            cls = 'tot' if l['bold'] else ''
            tag = f' <span class="tag">{l["kind"]}</span>' if design else ''
            warn = f' <span class="warn" title="{_esc("; ".join(l["warnings"]))}">!</span>' if design and l['warnings'] else ''
            body += f'<tr class="{cls}" data-id="{l["id"]}"><td class="lbl">{_esc(l["label"])}{tag}{warn}</td>' + ''.join(f'<td>{fmt(x)}</td>' for x in v) + '</tr>'
        return f"""<div class="rpt" style="font-family:{th['font']}">
<style>
.rpt table{{border-collapse:collapse;min-width:640px;background:#fff;color:#000;font-size:13px}}
.rpt .title{{font-weight:bold;font-family:Arial,sans-serif;font-size:15px;margin:6px 0 14px;color:#000}}
.rpt th{{background:{th['sub']};color:#fff;padding:5px 10px;text-align:right;position:sticky;top:0;z-index:2}}
.rpt tr:first-child th{{top:0}} .rpt tr:nth-child(2) th{{top:28px}}
.rpt tbody tr[data-id]:hover td{{background:#eef2ff;cursor:pointer}}
.rpt th.band{{background:{th['band']};text-align:center}}
.rpt th:first-child{{text-align:center}}
.rpt td{{padding:4px 10px;text-align:right;white-space:nowrap}}
.rpt td.lbl{{text-align:left}}
.rpt tr.tot td{{background:{th['total_bg']};font-weight:bold}}
.rpt tr.excluded td{{color:#999;text-decoration:line-through;font-style:italic}}
.rpt .tag{{font:10px monospace;background:#eef;color:#336;padding:1px 4px;border-radius:3px;margin-left:6px}}
.rpt .warn{{background:#f59e0b;color:#000;border-radius:50%;padding:0 5px;font:bold 10px sans-serif;margin-left:4px;cursor:help}}
</style>
<div style="background:#fff;padding:14px;border-radius:6px;display:inline-block">
<div class="title">{title}</div>
<table style="font-size:calc(13px * var(--zoom,1))"><tr><th class="band"></th><th class="band" colspan="{len(self.preview_headers)}">Preview values from Excel</th></tr>
<tr><th>Type</th>{hdr}</tr>{body}</table></div></div>"""



    # ---------------------------------------------------------------- summary sheets (lines that link to W.P tabs)
    _TOK = re.compile(r"('[^']+'|[A-Za-z_][\w.]*)!\$?([A-Z]{1,3})\$?(\d+)|\$?([A-Z]{1,3})\$?(\d+)|([+\-()])|(\d+(?:\.\d+)?)")

    def _gl_sheet(self, sheet):
        cache = self.__dict__.setdefault('_gl_cache', {})
        if sheet not in cache:
            cache[sheet] = self.paper.open(sheet)
        return cache[sheet]

    def _resolve_row(self, sheet, col, row, sign, depth, warn, trail):
        """Terms (sign, filters, entity, source) that make up sheet!col+row."""
        key = (sheet, col, row)
        if depth > 10 or key in trail:
            warn.append(f'{sheet}!{col}{row}: links go too deep or loop - left out')
            return []
        trail = trail | {key}
        try:
            f, v, cols, head, label_col = self._gl_sheet(sheet)
        except EngineError:
            warn.append(f'"{sheet}" is not a GL sheet - {col}{row} left out')
            return []
        dept = f.cell(row, cols['Department']).value
        fml = f.cell(row, col_idx(col)).value
        if dept not in (None, '') and str(dept).strip().lower() != 'department':
            filt = {d: str(f.cell(row, c).value).strip() for d, c in cols.items() if f.cell(row, c).value is not None}
            lab = str(v.cell(row, label_col).value or '').strip()
            ent = ''
            if self.ledger_companies and 'saudi' in lab.lower() and filt.get('Entity', '%') == '%':
                ent = 'C_13'
                warn.append(f'{sheet} row {row} "{lab}": treated as the SAR ledger (Entity C_13)')
            terms = [(sign, filt, ent, f'{sheet}!{row}')]
            if isinstance(fml, str) and 'Get_Balance' in fml:
                rest = re.sub(r'-?_xll\.\w*Get_Balance\([^)]*\)|-?GLW_Get_Balance\([^)]*\)', '', fml.lstrip('=')).strip()
                if rest and not re.fullmatch(r'\*\$?[A-Z]*\$?[\d.]+', rest):
                    terms += self._resolve_expr(sheet, rest, sign, depth + 1, warn, trail)
            return terms
        if isinstance(fml, str) and fml.startswith('='):
            return self._resolve_expr(sheet, fml[1:], sign, depth + 1, warn, trail)
        if isinstance(fml, (int, float)) and abs(fml) >= 0.5:
            warn.append(f'{sheet}!{col}{row} is a typed number, not a GL row - left out')
        return []

    def _resolve_expr(self, sheet, expr, sign, depth, warn, trail):
        e = expr.replace('$', '').strip()
        e = re.sub(r"SUM\((?:('[^']+'|[A-Za-z_][\w.]*)!)?([A-Z]{1,3})(\d+):([A-Z]{1,3})(\d+)\)",
                   lambda m: '(' + '+'.join(f"{(m.group(1) + '!') if m.group(1) else ''}{m.group(2)}{r}"
                                            for r in range(int(m.group(3)), int(m.group(5)) + 1)) + ')', e, flags=re.I)
        if re.search(r'[*/]|IF|ROUND|#REF|\[', e, re.I):
            warn.append(f'{sheet}: formula "{expr[:50]}" uses something the report cannot do - left out')
            return []
        terms, stack, cur, pending = [], [sign], sign, 1
        for m in self._TOK.finditer(e):
            sh, c1, r1, c2, r2, op, num = m.groups()
            if op == '+':
                pending = 1
            elif op == '-':
                pending = -1
            elif op == '(':
                stack.append(stack[-1] * pending); pending = 1
            elif op == ')':
                stack.pop() if len(stack) > 1 else None
            elif num is not None:
                if float(num) != 0:
                    warn.append(f'{sheet}: constant {num} in a formula ignored')
                pending = 1
            else:
                target = sh.strip("'") if sh else sheet
                col, row = (c1, r1) if sh else (c2, r2)
                terms += self._resolve_row(target, col, int(row), stack[-1] * pending, depth, warn, trail)
                pending = 1
        return terms

    def generate_summary(self, sheet, value_col=None, preview_cols=None):
        lay = self.paper.summary_layout(sheet)
        if not lay:
            raise EngineError(f'"{sheet}" is not a summary sheet (needs a Type / Q1 header and links to other sheets).')
        from openpyxl.utils import get_column_letter
        f, v, head, label_col, obj_col = lay['f'], lay['v'], lay['head'], lay['label_col'], lay['obj_col']
        if not value_col:
            top = max(lay['links'].values())
            cols_ = sorted(c for c, n in lay['links'].items() if n >= top * 0.5)
            groups, cur = [], []
            for c in cols_:
                if cur and c != cur[-1] + 1:
                    groups.append(cur); cur = []
                cur.append(c)
            groups.append(cur)
            def weight(g):
                tot = 0
                for c in g[:4]:
                    for rr in range(head + 1, min(f.max_row, head + 300) + 1):
                        x = v.cell(rr, c).value
                        tot += abs(x) if isinstance(x, (int, float)) else 0
                return tot
            vcol = max(groups, key=weight)[0]
            value_col = get_column_letter(vcol)
        vc = col_idx(value_col)
        pcols = ([c.strip().upper() for c in preview_cols.split(',')] if preview_cols
                 else [get_column_letter(vc + k) for k in range(4)])
        self.preview_headers = [str(f.cell(head, col_idx(c)).value or c) for c in pcols]
        self.sheet = sheet
        self._gl_cache = {}
        lines, by_row = [], {}
        for r in range(head + 1, f.max_row + 1):
            lab = str(v.cell(r, label_col).value or '').strip()
            obj = str(v.cell(r, obj_col).value or '').strip() if obj_col else ''
            if lab.lower() == 'type' or obj.lower().startswith('objective'):
                continue                                          # repeated header row
            fml = f.cell(r, vc).value
            if not lab or not (isinstance(fml, str) and fml.startswith('=')):
                continue
            label = f'{obj} {lab}'.strip() if obj and not obj.lower().startswith('*') else lab
            vals = []
            for c in pcols:
                x = v.cell(r, col_idx(c)).value
                vals.append(x if isinstance(x, (int, float)) else 0)
            if '!' in fml:
                warn = []
                terms = self._resolve_expr(sheet, fml[1:], 1, 0, warn, frozenset())
                ln = self.new_line('combo', label, excel_row=r, values=vals,
                                   terms=[{'sign': sg, 'filters': fl, 'entity': en, 'src': src} for sg, fl, en, src in terms])
                ln['src_warnings'] = warn
                if not terms:
                    ln['include'] = False
                    ln['note'] = 'Nothing to pull: ' + ('; '.join(warn) or 'no GL rows behind this link')
                ln['bold'] = bool(obj)
            else:
                ln = self.new_line('formula', label, formula=fml, excel_row=r, values=vals)
                ln['bold'] = True
            lines.append(ln)
            by_row[r] = ln['id']
        L = value_col.upper()
        for ln in lines:
            if ln['kind'] == 'formula':
                ln['formula'] = self._excel_to_ref(ln['formula'], L, by_row, ln)
        self.lines = lines
        self.validate()
        return len(lines)

    def sheet_kind(self, sheet):
        try:
            self.paper.open(sheet)
            return 'gl'
        except EngineError:
            return 'summary' if self.paper.summary_layout(sheet) else None

    # ---------------------------------------------------------------- helpers for Simple mode
    def usable_sheets(self):
        """Sheets that look like GL working papers (have the Company / Department ... header row)."""
        out = []
        for s in self.paper.sheets():
            try:
                f, v, cols, head, label_col = self.paper.open(s)
                n = sum(1 for r in range(head + 1, f.max_row + 1)
                        if str(f.cell(r, cols['Department']).value or '').strip().lower() not in ('', 'department')
                        and str(v.cell(r, label_col).value or '').strip().lower() not in ('',) | PARAM_LABELS)
                if n:
                    out.append({'sheet': s, 'lines': n})
            except EngineError:
                lay = self.paper.summary_layout(s)
                if lay:
                    out.append({'sheet': s, 'lines': sum(lay['links'].values()) // max(1, len(lay['links'])), 'kind': 'summary'})
        return out

    def suggest_columns(self, sheet):
        """Pick the GL formula column and 4 preview columns automatically.
        Returns (value_col, 'A,B,C,D'): the block of up to 4 adjacent GL columns holding the biggest numbers."""
        from openpyxl.utils import get_column_letter
        f, v, cols, head, label_col = self.paper.open(sheet)
        count, size = {}, {}
        for r in range(head + 1, min(f.max_row, head + 400) + 1):
            for c in range(label_col + 1, label_col + 30):
                x = f.cell(r, c).value
                if isinstance(x, str) and 'Get_Balance' in x:
                    count[c] = count.get(c, 0) + 1
                    y = v.cell(r, c).value
                    size[c] = size.get(c, 0) + (abs(y) if isinstance(y, (int, float)) else 0)
        if not count:                                   # snapshot workbook: values only -> use numeric columns
            for r in range(head + 1, min(f.max_row, head + 400) + 1):
                if f.cell(r, cols['Department']).value in (None, ''):
                    continue
                for c in range(label_col + 1, label_col + 30):
                    y = v.cell(r, c).value
                    if isinstance(y, (int, float)):
                        count[c] = count.get(c, 0) + 1
                        size[c] = size.get(c, 0) + abs(y)
        if not count:
            raise EngineError('No GL values found to the right of the labels on this sheet.')
        top = max(count.values())
        gl = sorted(c for c, n in count.items() if n >= top * 0.5)
        groups, cur = [], []
        for c in gl:
            if cur and c != cur[-1] + 1:
                groups.append(cur); cur = []
            cur.append(c)
        if cur:
            groups.append(cur)
        best = max(groups, key=lambda g: (sum(size.get(c, 0) for c in g[:4]), -g[0]))[:4]
        return get_column_letter(best[0]), ','.join(get_column_letter(c) for c in best)

    def auto_generate(self, sheet):
        """Simple mode: generate with automatic columns; ratio / cross-sheet lines are left out automatically."""
        if self.sheet_kind(sheet) == 'summary':
            n = self.generate_summary(sheet)
            vc = ''
            pc = ','.join(self.preview_headers)
            return n, vc, pc
        vc, pc = self.suggest_columns(sheet)
        n = self.generate_lines(sheet, vc, pc)
        return n, vc, pc

    def auto_template(self):
        """Simple mode: choose the first report in the template zip that works as a template."""
        last = None
        for n in list_reports(self.template_files):
            try:
                return self.select_template(n)
            except EngineError as e:
                last = e
        raise last or EngineError('No usable report in the template zip.')

    # ---------------------------------------------------------------- project file (save / reopen edits)
    def to_json(self):
        return json.dumps({'engine': ENGINE_VERSION, 'sheet': self.sheet, 'preview_headers': self.preview_headers,
                           'lines': self.lines, 'next': self._next}, indent=1)

    def from_json(self, text):
        d = json.loads(text)
        self.sheet, self.preview_headers, self.lines, self._next = d['sheet'], d['preview_headers'], d['lines'], d['next']


# =============================================================================== tie-out
def tieout(export_bytes, paper, sheet, value_cols, export_offset=0, tolerance=5.0):
    """Compare a report's Excel export with the source tab. Returns dict with rows and summary."""
    import openpyxl
    obj_col = None
    try:
        f, v, cols, head, label_col = paper.open(sheet)
    except EngineError:
        lay = paper.summary_layout(sheet)
        if not lay:
            raise
        f, v, head, label_col, obj_col = lay['f'], lay['v'], lay['head'], lay['label_col'], lay['obj_col']
    vc = [c.strip().upper() for c in value_cols.split(',') if c.strip()]
    src = {}
    for r in range(head + 1, f.max_row + 1):
        x = v.cell(r, label_col).value
        lab = str(x).strip() if x not in (None, '') else ''
        if obj_col:
            o = str(v.cell(r, obj_col).value or '').strip()
            if o and not o.lower().startswith(('objective', '*')):
                lab = f'{o} {lab}'.strip()
        if not lab:
            continue
        vals = [v.cell(r, col_idx(c)).value for c in vc]
        vals = [y if isinstance(y, (int, float)) else 0 for y in vals]
        if any(abs(y) > 0.5 for y in vals):
            src.setdefault(lab, []).append((r, vals))
    ws = openpyxl.load_workbook(io.BytesIO(export_bytes), data_only=True).active
    exp = []
    for row in ws.iter_rows(values_only=True):
        cells = [c for c in row if c is not None]
        if len(cells) < 3 or not isinstance(cells[0], str) or cells[0].strip() in ('Type', 'Actual', 'Budget'):
            continue
        nums = [c if isinstance(c, (int, float)) else 0 for c in cells[1:]]
        exp.append((cells[0].strip(), nums[export_offset:export_offset + len(vc)]))
    seen, out = {}, []
    for lab, rep in exp:
        if lab not in src:
            kind = 'check' if ('check' in lab.lower() or 'control' in lab.lower()) else 'nomatch'
            out.append({'label': lab, 'status': kind, 'report': rep, 'excel': None, 'diff': None, 'row': None})
            continue
        k = seen.get(lab, 0)
        seen[lab] = k + 1
        r, xl = src[lab][min(k, len(src[lab]) - 1)]
        d = [round((a or 0) - (b or 0)) for a, b in zip(rep, xl)]
        out.append({'label': lab, 'status': 'ok' if all(abs(x) <= tolerance for x in d) else 'diff',
                    'report': rep, 'excel': xl, 'diff': d, 'row': r})
    pool = [(e[0], e[1]) for e in exp]
    for o in out:
        if o['status'] != 'diff':
            continue
        d, hit = o['diff'], None
        for l1, v1 in pool:
            if l1 != o['label'] and all(abs(abs(x) - abs(y or 0)) <= tolerance for x, y in zip(d, v1)):
                hit = l1
                break
        if not hit:
            for (l1, v1), (l2, v2) in itertools.combinations(pool, 2):
                if all(abs(abs(x) - abs((y or 0) + (z or 0))) <= tolerance for x, y, z in zip(d, v1, v2)):
                    hit = f'{l1} + {l2}'
                    break
        o['explain'] = (f'difference equals {hit}' if hit else
                        'no single line explains it - check the Excel formula for extras and the GL filters')
    return {'rows': out, 'compared': sum(1 for o in out if o['status'] in ('ok', 'diff')),
            'diffs': sum(1 for o in out if o['status'] == 'diff')}
