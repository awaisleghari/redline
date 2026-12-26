"""Stress test tooling: what is in each contract, and which contracts are real versions of one another.

Reads every .docx in a folder and writes profile.json: how long each is and how much of the hard-to-compare
machinery of Word it uses (tables, merged cells, nested tables, footnotes, text boxes, fields, content controls,
tracked changes, pictures, numbering ...). With --pairs it also finds pairs of contracts that share most of their
wording (real deviations of one form), by comparing sets of eight-word stretches.

Usage: python3 -I scripts/stress/profile.py <folder> <profile.json> [--pairs <pairs.json>]
"""
import collections, json, os, re, sys, zipfile
from concurrent.futures import ProcessPoolExecutor
from lxml import etree

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
STRICT = '{http://purl.oclc.org/ooxml/wordprocessingml/main}'
COUNTED = ['p', 'tbl', 'tr', 'vMerge', 'gridSpan', 'footnoteReference', 'endnoteReference', 'txbxContent', 'fldChar', 'fldSimple',
           'sdt', 'ins', 'del', 'moveFrom', 'rPrChange', 'pPrChange', 'drawing', 'pict', 'object', 'hyperlink', 'bookmarkStart',
           'commentReference', 'numPr', 'sectPr', 'br', 'noBreakHyphen', 'sym', 'altChunk', 'customXml', 'smartTag', 'ruby', 'bidi']
parser = etree.XMLParser(huge_tree=True, resolve_entities=False, recover=False)


def look(path):
    row = {'file': os.path.basename(path), 'bytes': os.path.getsize(path)}
    try:
        z = zipfile.ZipFile(path)
        names = z.namelist()
        main = next(n for n in names if re.match(r'word/document\d*\.xml$', n))
        counts = collections.Counter(); words = []
        for n in names:
            if not re.match(r'word/(document\d*|header\d*|footer\d*|footnotes|endnotes)\.xml$', n):
                continue
            root = etree.fromstring(z.read(n), parser)
            for e in root.iter():
                if not isinstance(e.tag, str): continue
                if e.tag.startswith(W) or e.tag.startswith(STRICT):
                    name = e.tag.split('}')[1]
                    if name in COUNTED: counts[name] += 1
                    if name == 'tbl' and any(a.tag.endswith('}tc') for a in e.iterancestors()): counts['nestedTbl'] += 1
                    if name == 't' and n == main and e.text: words.append(e.text)
                    if name == 'p' and n == main: words.append(' ')
                    if e.tag.startswith(STRICT) and name == 'document': row['strict'] = True
        row['headersFooters'] = sum(1 for n in names if re.match(r'word/(header|footer)\d*\.xml$', n))
        text = re.sub(r'\s+', ' ', ''.join(words)).split(' ')
        row['words'] = len(text); row['counts'] = dict(counts)
        shingles = {hash(' '.join(text[i:i + 8]).lower()) for i in range(0, max(0, len(text) - 8))}
        # keep one in eight, chosen by value, so every document keeps the same ones
        row['_s'] = [h for h in shingles if h % 8 == 0]
    except Exception as error:
        row['error'] = repr(error)[:200]
    return row


if __name__ == '__main__':
    if os.environ.get('PYTHONHASHSEED') != '0':  # the same stretches must get the same number in every worker
        os.environ['PYTHONHASHSEED'] = '0'
        os.execv(sys.executable, [sys.executable] + sys.argv)
    folder, out = sys.argv[1:3]
    files = sorted(os.path.join(folder, f) for f in os.listdir(folder) if f.endswith('.docx'))
    with ProcessPoolExecutor(4) as pool: rows = list(pool.map(look, files, chunksize=4))
    if '--pairs' in sys.argv:
        where = collections.defaultdict(list)
        for i, r in enumerate(rows):
            for h in r.get('_s', []): where[h].append(i)
        shared = collections.Counter()
        for owners in where.values():
            if len(owners) > 60: continue
            for a in range(len(owners)):
                for b in range(a + 1, len(owners)): shared[(owners[a], owners[b])] += 1
        pairs = []
        for (a, b), n in shared.items():
            size = max(len(rows[a]['_s']), len(rows[b]['_s']))
            if size >= 40 and n / size >= 0.35: pairs.append({'a': rows[a]['file'], 'b': rows[b]['file'], 'alike': round(n / size, 3), 'words': [rows[a]['words'], rows[b]['words']]})
        pairs.sort(key=lambda p: -p['alike'])
        json.dump(pairs, open(sys.argv[sys.argv.index('--pairs') + 1], 'w'), indent=1)
        print('pairs that are versions of one another:', len(pairs))
    for r in rows: r.pop('_s', None)
    json.dump(rows, open(out, 'w'), indent=1)
    good = [r for r in rows if 'counts' in r]
    print('documents', len(rows), 'unreadable', [(r['file'], r['error']) for r in rows if 'error' in r])
    w = sorted(r['words'] for r in good)
    print('words: median', w[len(w) // 2], 'largest', w[-1], 'total', sum(w), '; under 1,000:', sum(x < 1000 for x in w), '; over 30,000:', sum(x > 30000 for x in w))
    for name in COUNTED + ['nestedTbl']:
        have = [r['counts'].get(name, 0) for r in good]
        print(f'  {name:18} in {sum(h > 0 for h in have):4} documents, {sum(have):8} in all, most in one {max(have)}')
