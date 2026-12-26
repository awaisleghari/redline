"""Stress test tooling: a second opinion on a tracked-changes file, sharing no code with the engine or the Checker.

It accepts every change itself and compares the result with the modified upload; then rejects every change and compares
with the original upload. Unlike the Checker it compares everything it can read, not only words and the main
kinds of formatting: every setting of every character and paragraph, list membership, table shape, links, fields,
pictures (by content), section settings, bookmarks and comments.

Usage: python3 -I scripts/stress/second_opinion.py <folder of pair folders> <results.jsonl> [workers] [only this engine]
"""
import collections, hashlib, json, os, posixpath, re, sys, zipfile
from concurrent.futures import ProcessPoolExecutor
from lxml import etree

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
S = 'http://purl.oclc.org/ooxml/wordprocessingml/main'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
PARSER = etree.XMLParser(huge_tree=True, resolve_entities=False)
q = lambda n: W + n
GONE = {'accept': {q('del'), q('moveFrom')}, 'reject': {q('ins'), q('moveTo')}}
KEPT = {'accept': {q('ins'), q('moveTo')}, 'reject': {q('del'), q('moveFrom')}}
# (Settings for right-to-left and Asian letters alone, the 'Cs' ones, change nothing in these contracts.)
NOISE = {q(n) for n in ('lang', 'noProof', 'szCs', 'bCs', 'iCs', 'rPrChange', 'pPrChange', 'ins', 'del', 'moveFrom', 'moveTo', 'rsid', 'webHidden', 'sectPr')}
OFF = ('0', 'false', 'off', 'none', 'baseline', 'auto')
SWITCHES = ('b', 'i', 'u', 'caps', 'smallCaps', 'strike', 'dstrike', 'vanish', 'vertAlign', 'highlight', 'spacing', 'outline', 'shadow', 'emboss', 'imprint', 'color', 'shd', 'position', 'kern', 'w')
MARKERS = {q(n) for n in ('proofErr', 'lastRenderedPageBreak', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd', 'permStart', 'permEnd')}


class Docx:
    def __init__(self, path):
        z = zipfile.ZipFile(path)
        self.parts = {n: z.read(n) for n in z.namelist()}
        self.trees = {}; self.rel = {}
        self.main = next(n for n in self.parts if re.match(r'word/document\d*\.xml$', n))
        self.styles = {}; self.nums = {}; self.default_style = ''; self.turns_on = {}; self.always_on = set()
        if 'word/styles.xml' in self.parts:
            for s in self.tree('word/styles.xml').iter(q('style')):
                name = s.find(q('name')); self.styles[s.get(q('styleId'))] = (name.get(q('val')) if name is not None else s.get(q('styleId'))).lower()
            for s in self.tree('word/styles.xml').iter(q('style')):
                box = s.find(q('rPr')); base = s.find(q('basedOn'))
                self.turns_on[s.get(q('styleId'))] = (self.switched_on(box), None if base is None else base.get(q('val')))
                if s.get(q('type')) == 'paragraph' and s.get(q('default')) in ('1', 'true', 'on'): self.default_style = s.get(q('styleId'))
            self.always_on = self.switched_on(self.tree('word/styles.xml').find('.//' + q('rPrDefault') + '/' + q('rPr')))
        if 'word/numbering.xml' in self.parts:
            t = self.tree('word/numbering.xml'); abstract = {}
            for a in t.iter(q('abstractNum')):
                abstract[a.get(q('abstractNumId'))] = '|'.join(f"{l.get(q('ilvl'))}:{self.val(l, 'numFmt')}:{self.val(l, 'lvlText')}:{self.val(l, 'start')}" for l in a.iter(q('lvl'))) or 'link:' + str(self.val(a, 'numStyleLink'))
            for n in t.iter(q('num')):
                over = ','.join(f"{o.get(q('ilvl'))}={self.val(o, 'startOverride')}" for o in n.iter(q('lvlOverride')))
                self.nums[n.get(q('numId'))] = hashlib.md5((abstract.get(self.val(n, 'abstractNumId'), '?') + over).encode()).hexdigest()[:8]

    @staticmethod
    def switched_on(box):
        return set() if box is None else {e.tag.split('}')[1] for e in box if isinstance(e.tag, str) and e.get(q('val')) not in OFF}

    def from_styles(self, *ids):
        """The kinds of formatting that these styles, and those they build on, switch on."""
        out = set(self.always_on)
        for i in ids:
            for _ in range(12):
                if i not in self.turns_on: break
                on, i = self.turns_on[i]; out |= on
        return out

    @staticmethod
    def val(e, name):
        c = e.find(q(name)); return None if c is None else c.get(q('val'))

    def tree(self, name):
        if name not in self.trees:
            raw = self.parts[name]
            if S.encode() in raw:  # the strict form of the file format: same names, other addresses
                raw = raw.replace(b'http://purl.oclc.org/ooxml/officeDocument/relationships', b'http://schemas.openxmlformats.org/officeDocument/2006/relationships').replace(S.encode(), W[1:-1].encode())
            self.trees[name] = etree.fromstring(raw, PARSER)
        return self.trees[name]

    def rels(self, part):
        if part not in self.rel:
            name = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels'); out = {}
            if name in self.parts:
                for r in etree.fromstring(self.parts[name], PARSER):
                    out[r.get('Id')] = (r.get('Type', '').rsplit('/', 1)[-1], r.get('Target', ''), r.get('TargetMode', ''))
            self.rel[part] = out
        return self.rel[part]

    def target(self, part, rid):
        """What a reference points to: an address, or the content of a file inside the document."""
        kind, target, mode = self.rels(part).get(rid, ('missing', rid, ''))
        if mode == 'External' or kind in ('hyperlink', 'missing'): return f'{kind}:{target}'
        path = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
        data = self.parts.get(path)
        return f'{kind}:' + (hashlib.md5(data).hexdigest()[:10] if data is not None else 'FILE MISSING')


class Held(str):
    """What a picture, text box or note holds, with the bare words in it."""
    words = ''


def held(value, words):
    h = Held(value); h.words = words; return h


class Reader:
    def __init__(self, docx, view):
        self.d, self.view, self.gone, self.kept, self.style = docx, view, GONE[view], KEPT[view], None

    def settings(self, box, changed):
        """A list of settings in a fixed order, as it stands (accept) or stood before a formatting change (reject)."""
        if box is None: return ()
        if self.view == 'reject':
            c = box.find(q(changed))
            if c is not None: box = c.find(box.tag)
            if box is None: return ()
        out = []
        on = None
        for e in box:
            if not isinstance(e.tag, str) or e.tag in NOISE or e.tag == q('rPr'): continue
            name = e.tag.split('}')[1]
            # "Not bold" says nothing where no style says bold.
            if changed == 'rPrChange' and name in SWITCHES and e.get(q('val')) in OFF + (('100',) if name == 'w' else ()):
                if on is None: on = self.d.from_styles(self.style or self.d.default_style, self.d.val(box, 'rStyle'))
                if name not in on: continue
            a = {k.split('}')[-1]: v for k, v in e.attrib.items() if 'rsid' not in k}
            if name in ('rStyle', 'pStyle', 'tblStyle'):
                a = {'val': self.d.styles.get(a.get('val'), 'NOT DEFINED IN THE FILE: ' + a.get('val', ''))}
                if a['val'] in ('normal', 'default paragraph font'): continue
            if name == 'numPr':
                n = self.d.val(e, 'numId'); a = {'list': 'none' if n in (None, '0') else self.d.nums.get(n, 'unknown'), 'level': self.d.val(e, 'ilvl') or '0'}
                out.append((name, tuple(sorted(a.items())))); continue
            if a.get('val') in ('1', 'true', 'on') and len(a) == 1 and not len(e): a = {}
            inner = tuple(sorted((c.tag.split('}')[1], tuple(sorted((k.split('}')[-1], v) for k, v in c.attrib.items()))) for c in e if isinstance(c.tag, str)))
            out.append((name, tuple(sorted(a.items())), inner) if inner else (name, tuple(sorted(a.items()))))
        return tuple(sorted(out))

    def marked(self, p):
        rpr = p.find(q('pPr') + '/' + q('rPr'))
        return rpr is not None and any(c.tag in self.gone for c in rpr)

    def content(self, node, part, out, link=''):
        for e in node:
            if not isinstance(e.tag, str) or e.tag in MARKERS or e.tag in self.gone: continue
            t = e.tag
            if t in self.kept or t in (q('smartTag'), q('sdtContent'), q('customXml')): self.content(e, part, out, link)
            elif t == q('sdt'):
                c = e.find(q('sdtContent'))
                if c is not None: self.count['content control'] += 1; self.content(c, part, out, link)
            elif t == q('hyperlink'):
                rid = e.get(R + 'id'); where = self.d.target(part, rid) if rid else ''
                n = len(out); self.content(e, part, out, where + '#' + (e.get(q('anchor')) or ''))
                if len(out) == n: self.count['empty link'] += 1
            elif t == q('fldSimple'):
                out.append(('field', re.sub(r'\s+', ' ', e.get(q('instr'), '')).strip(), (), link)); self.content(e, part, out, link)
            elif t == q('r'): self.run(e, part, out, link)
            elif t == q('bookmarkStart'):
                if e.get(q('name')) != '_GoBack': self.names['bookmark'].append(e.get(q('name')))
            elif t == q('commentRangeStart'): self.count['comment range'] += 1
            elif t.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/math}'):
                out.append(('maths', ''.join(e.itertext()), (), link))

    def run(self, r, part, out, link):
        look = self.settings(r.find(q('rPr')), 'rPrChange')
        for e in r:
            if not isinstance(e.tag, str): continue
            t = e.tag
            if t in (q('t'), q('delText')): out.append(('t', e.text or '', look, link))
            elif t == q('tab') or t == q('ptab'): out.append(('t', '\t', look, link))
            elif t == q('br'): out.append(('br', e.get(q('type'), 'line'), (), link))
            elif t == q('cr'): out.append(('br', 'line', (), link))
            elif t == q('noBreakHyphen'): out.append(('t', '\u2011', look, link))
            elif t == q('softHyphen'): out.append(('t', '\u00ad', look, link))
            elif t == q('sym'): out.append(('sym', e.get(q('font'), '') + e.get(q('char'), ''), look, link))
            elif t in (q('instrText'), q('delInstrText')): out.append(('instr', e.text or '', (), link))
            elif t == q('fldChar'): out.append(('fld', e.get(q('fldCharType')), (), link))
            elif t in (q('footnoteReference'), q('endnoteReference')):
                kind = 'footnote' if t == q('footnoteReference') else 'endnote'
                out.append((kind, self.note(kind, e.get(q('id'))), (), link))
            elif t == q('commentReference'): self.count['comment'] += 1
            elif t in (q('drawing'), q('pict'), q('object'), MC + 'AlternateContent'): self.picture(e, part, out, link)

    def picture(self, e, part, out, link):
        refs = []
        for x in e.iter():
            if not isinstance(x.tag, str): continue
            for k, v in x.attrib.items():
                if k in (R + 'embed', R + 'link', R + 'id', R + 'pict'): refs.append(self.d.target(part, v))
        size = [(x.get('cx'), x.get('cy')) for x in e.iter() if isinstance(x.tag, str) and x.tag.endswith('}extent')]
        out.append(('picture', json.dumps([sorted(refs), size]), (), link))
        for box in e.iter(q('txbxContent')):
            if any(a.tag == q('txbxContent') for a in box.iterancestors() if a is not e and e in list(a.iterancestors())): continue
            for p in self.blocks(box, part): out.append(('box', held(json.dumps(p['key']), p['words']), (), link))

    def note(self, kind, i):
        part = f'word/{kind}s.xml'
        if part not in self.d.parts: return 'MISSING'
        for n in self.d.tree(part).iter(q(kind)):
            if n.get(q('id')) == i:
                inside = self.blocks(n, part); return held(json.dumps([p['key'] for p in inside]), ''.join(p['words'] for p in inside))
        return 'MISSING'

    def blocks(self, node, part, where=''):
        """The paragraphs of a container after accepting or rejecting; a paragraph whose mark goes joins the next one."""
        out = []; carry = []
        def walk(node, where):
            nonlocal carry
            for e in node:
                if not isinstance(e.tag, str): continue
                if e.tag == q('p'):
                    runs = carry; pr = e.find(q('pPr')); self.style = self.d.val(pr, 'pStyle') if pr is not None else None; self.content(e, part, runs)
                    if self.marked(e): carry = runs; continue
                    carry = []
                    pieces = []
                    for kind, value, look, link in runs:
                        if pieces and kind == 't' and pieces[-1][0] == 't' and pieces[-1][2:] == (look, link): pieces[-1] = ('t', pieces[-1][1] + value, look, link)
                        elif not (kind == 't' and value == ''): pieces.append((kind, value, look, link))
                    out.append({'where': where, 'pieces': pieces, 'para': self.settings(e.find(q('pPr')), 'pPrChange'), 'key': ''.join(v if k == 't' else f'[{k}:{v}]' for k, v, _, _ in pieces if k not in ('instr', 'fld', 'field')), 'words': ''.join(v if k == 't' else getattr(v, 'words', '') for k, v, _, _ in pieces)})
                elif e.tag == q('tbl'):
                    rows = 0
                    for r in e.iter(q('tr')):
                        if next(a for a in r.iterancestors() if a.tag == q('tbl')) is not e: continue
                        trpr = r.find(q('trPr'))
                        if trpr is not None and any(c.tag in self.gone for c in trpr): continue
                        cells = []
                        for c in r.iter(q('tc')):
                            if next(a for a in c.iterancestors() if a.tag == q('tr')) is not r: continue
                            pr = c.find(q('tcPr')); flag = {'accept': 'cellDel', 'reject': 'cellIns'}[self.view]
                            if pr is not None and pr.find(q(flag)) is not None: continue
                            cells.append(c)
                        if not cells: continue
                        rows += 1
                        shape = []
                        for c in cells:
                            pr = c.find(q('tcPr')); s = pr.find(q('gridSpan')) if pr is not None else None; v = pr.find(q('vMerge')) if pr is not None else None
                            shape.append((s.get(q('val')) if s is not None else '1') + ('' if v is None else 'v' + (v.get(q('val')) or 'c')))
                        out.append({'where': where + '/row', 'pieces': [], 'para': (), 'key': '<row ' + ' '.join(shape) + '>', 'words': '', 'row': True})
                        for c in cells: walk(c, where + '/cell')
                elif e.tag in self.kept or e.tag in (q('sdtContent'), q('customXml')): walk(e, where)
                elif e.tag == q('sdt'):
                    c = e.find(q('sdtContent'))
                    if c is not None: self.count['content control'] += 1; walk(c, where)
                elif e.tag == q('bookmarkStart') and e.get(q('name')) != '_GoBack': self.names['bookmark'].append(e.get(q('name')))
        walk(node, where)
        if carry and any(k == 't' and v for k, v, _, _ in carry): out.append({'where': where, 'pieces': carry, 'para': (), 'key': 'UNFINISHED ' + ''.join(v for k, v, _, _ in carry if k == 't'), 'words': ''.join(v for k, v, _, _ in carry if k == 't')})
        return out

    def everything(self):
        self.count = collections.Counter(); self.names = collections.defaultdict(list)
        root = self.d.tree(self.d.main); body = root.find(q('body'))
        out = {'body': self.blocks(body, self.d.main, 'body')}
        sections = []; seen = {}; standing = {}
        flag = self.d.tree('word/settings.xml').find(q('evenAndOddHeaders')) if 'word/settings.xml' in self.d.parts else None
        even = flag is not None and flag.get(q('val')) not in OFF
        for s in body.iter(q('sectPr')):
            parent = s.getparent()
            if parent.tag == q('sectPrChange'): continue
            if parent.tag == q('pPr') and self.marked(parent.getparent()): continue
            now = s
            if self.view == 'reject' and s.find(q('sectPrChange')) is not None:
                now = s.find(q('sectPrChange')).find(q('sectPr'))
                if now is None: now = etree.Element(q('sectPr'))
            keep = ('pgSz', 'pgMar', 'cols', 'type', 'pgNumType', 'titlePg', 'vAlign', 'docGrid', 'pgBorders')
            sections.append(tuple(sorted((e.tag.split('}')[1], tuple(sorted((k.split('}')[-1], v) for k, v in e.attrib.items()))) for e in now if isinstance(e.tag, str) and e.tag.split('}')[1] in keep and e.tag != q('docGrid'))))
            for ref in s:
                if ref.tag in (q('headerReference'), q('footerReference')):
                    slot = ref.tag.split('}')[1][:6] + ':' + ref.get(q('type'), 'default')
                    kind, target, _ = self.d.rels(self.d.main).get(ref.get(R + 'id'), ('', '', ''))
                    path = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('word', target))
                    if path in self.d.parts: standing[slot] = path
            # A section that names no header of a kind has the one of the section before; first-page and even-page ones print only when switched on.
            title = now.find(q('titlePg')); on = {'first': title is not None and title.get(q('val')) not in OFF, 'even': even, 'default': True}
            for slot, path in standing.items():
                if on[slot.split(':')[1]]: seen[f'{slot} of section {len(sections)}'] = self.blocks(self.d.tree(path), path, slot)
        out.update(seen)
        return out, sections


def compare(want, got):
    """Differences, by kind, between two readings; a few examples of each."""
    (a, sa), (b, sb) = want[0], got[0]
    found = collections.Counter(); eg = {}
    def hit(kind, example, n=1):
        found[kind] += n; eg.setdefault(kind, example)
    clip = lambda x: str(x)[:160]
    for story in sorted(set(a) | set(b)):
        # A header with nothing in it is the same to a reader as no header.
        x = [p for p in a.get(story, [])]; y = [p for p in b.get(story, [])]
        if story != 'body' and not ''.join(p['key'] for p in x).strip() and not ''.join(p['key'] for p in y).strip(): continue
        kx, ky = [p['key'] for p in x], [p['key'] for p in y]
        if kx != ky:
            i = next((i for i, (m, n) in enumerate(zip(kx, ky)) if m != n), min(len(kx), len(ky)))
            only_empty = [k for k in kx if k.strip()] == [k for k in ky if k.strip()]
            label = 'header or footer' if story != 'body' else 'main text'
            words = lambda ps: ''.join(p['words'] for p in ps)
            sort = 'empty paragraphs differ' if only_empty else 'WORDS DIFFER' if words(x) != words(y) else 'paragraph, row, picture or note structure differs'
            hit(f'{label}: {sort}', f'{story} #{i}: want {clip(kx[i] if i < len(kx) else "(end)")!r} got {clip(ky[i] if i < len(ky) else "(end)")!r}')
            continue
        for p, r in zip(x, y):
            if p['pieces'] == r['pieces'] and p['para'] == r['para']: continue
            if p['para'] != r['para']:
                lost = [s for s in p['para'] if s not in r['para']]; extra = [s for s in r['para'] if s not in p['para']]
                names = {s[0] for s in lost + extra}
                hit('paragraph settings: ' + ('list numbering' if 'numPr' in names else 'style' if 'pStyle' in names else 'layout'), f'{clip(p["key"])[:50]!r}: want {clip(lost)} got {clip(extra)}')
            def chars(pp): return [(c, look) for k, v, look, _ in pp['pieces'] if k in ('t', 'sym') for c in (v if k == 't' else [v])]
            cp, cr = chars(p), chars(r)
            if len(cp) == len(cr):
                bad = [(m, n) for m, n in zip(cp, cr) if m[1] != n[1] and (m[0].strip() or any(s[0] in ('u', 'highlight', 'strike') for s in m[1] + n[1]))]
                if bad:
                    names = sorted({s[0] for m, n in bad for s in set(m[1]) ^ set(n[1])})
                    hit('character formatting', f'{clip(p["key"])[:50]!r}: {names}: want {clip(set(bad[0][0][1]) - set(bad[0][1][1]))} got {clip(set(bad[0][1][1]) - set(bad[0][0][1]))}', 1)
            def links(pp): return [(l, ''.join(v for k, v, _, m in pp['pieces'] if k == 't' and m == l)) for l in dict.fromkeys(m for _, _, _, m in pp['pieces'] if m)]
            if links(p) != links(r): hit('links', f'{clip(p["key"])[:50]!r}: want {clip(links(p))} got {clip(links(r))}')
            def fields(pp):
                s = ''.join({'begin': '{', 'separate': '|', 'end': '}'}[v] if k == 'fld' else v if k == 'instr' else f'{{{v}}}' if k == 'field' else '' for k, v, _, _ in pp['pieces'])
                return re.sub(r'\s+', ' ', s)
            if fields(p) != fields(r): hit('fields', f'{clip(p["key"])[:50]!r}: want {clip(fields(p))} got {clip(fields(r))}')
    if sa != sb: hit('section settings', f'want {len(sa)} sections {clip([s for s in sa if s not in sb][:1])} got {len(sb)} {clip([s for s in sb if s not in sa][:1])}')
    for name in ('comment', 'comment range', 'content control'):
        if want[1].count[name] > got[1].count[name]: hit(f'{name} lost', f'{want[1].count[name]} -> {got[1].count[name]}', want[1].count[name] - got[1].count[name])
    lost = set(want[1].names['bookmark']) - set(got[1].names['bookmark'])
    if lost: hit('bookmark lost', clip(sorted(lost)[:4]), len(lost))
    return dict(found), eg


def one(job):
    folder, engine = job
    row = {'id': os.path.basename(folder), 'engine': engine}
    try:
        out = Docx(f'{folder}/{engine}-tracked.docx')
        for side, view in (('modified', 'accept'), ('original', 'reject')):
            w = Reader(Docx(f'{folder}/{side}.docx'), 'accept'); g = Reader(out, view)
            row[view], row[view + 'Examples'] = compare((w.everything(), w), (g.everything(), g))
        row['broken'] = sorted({f'{p}: {i}' for p in out.parts if re.match(r'word/(document\d*|header\d*|footer\d*|footnotes|endnotes)\.xml$', p) for e in out.tree(p).iter() if isinstance(e.tag, str) for k, i in e.attrib.items() if k.startswith(R) and i and i not in out.rels(p)})[:5]
    except Exception as error:
        import traceback; row['error'] = traceback.format_exc()[-400:]
    return row


if __name__ == '__main__':
    folder, results = sys.argv[1:3]; workers = int(sys.argv[3]) if len(sys.argv) > 3 else 4; only = sys.argv[4] if len(sys.argv) > 4 else None
    done = {(r['id'], r['engine']) for r in map(json.loads, open(results))} if os.path.exists(results) else set()
    jobs = [(f'{folder}/{d}', e) for d in sorted(os.listdir(folder)) for e in ('rust', 'dotnet') if (not only or e == only) and (d, e) not in done and os.path.exists(f'{folder}/{d}/{e}-tracked.docx')]
    with ProcessPoolExecutor(workers) as pool, open(results, 'a') as f:
        for row in pool.map(one, jobs, chunksize=2): f.write(json.dumps(row) + '\n')
    print('read', len(jobs), 'outputs')
