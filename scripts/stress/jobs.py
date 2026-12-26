"""Stress test tooling: writes the list of pairs to make. Everything is chosen by a fixed seed, so a run can be repeated.
Usage: python3 -I scripts/stress/jobs.py <corpus folder> <profile.json> <pairs.json> <output folder> <make.jsonl>"""
import json, os, random, re, sys
corpus, profile, pairs, out, target = sys.argv[1:6]
rng = random.Random(20261226)
rows = json.load(open(profile)); by = {r['file']: r for r in rows}
kinds = re.findall(r"^  '([^']+)': \{(?:\n| expect)", open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'hard.ts')).read(), re.M)
jobs = []
seed = lambda name: sum((i + 1) * ord(c) for i, c in enumerate(name)) % 1000003
def job(scenario, a, b=None, k=None, tag=''):
    n = len(jobs) + 1
    jobs.append({'type': 'make', 'id': f'{scenario}{tag}-{n:05}', 'dir': f'{out}/{scenario}{tag}-{n:05}', 'scenario': scenario, 'a': f'{corpus}/{a}', **({'b': f'{corpus}/{b}'} if b else {}), **({'kinds': k} if k else {}), 'seed': seed(a) + (kinds.index(k[0]) if k else 0)})
files = [r['file'] for r in rows]
for f in files: job('plain', f)
for f in rng.sample([f for f in files if by[f]['words'] < 80000], 200): job('light', f)
for f in files: job('self', f)
for f in files:
    c = by[f]['counts']
    if any(c.get(t) for t in ('ins', 'del', 'moveFrom', 'rPrChange', 'pPrChange')): job('raw', f)
fresh = [f for f in files if f.startswith('d-')]
mixed = lambda n: rng.sample([f for f in files if 3000 < by[f]['words'] < 80000], n)
for f in mixed(80): job('tracked-original', f)
for f in mixed(80): job('tracked-modified', f)
# real versions of one another: at most four pairs to a document, spread over how alike they are
seen = {}; chosen = []
all_pairs = json.load(open(pairs)); rng.shuffle(all_pairs)
for band in ((.35, .6), (.6, .8), (.8, .92), (.92, .985), (.985, 1.01)):
    n = 0
    for p in all_pairs:
        if band[0] <= p['alike'] < band[1] and seen.get(p['a'], 0) < 4 and seen.get(p['b'], 0) < 4 and n < 40:
            seen[p['a']] = seen.get(p['a'], 0) + 1; seen[p['b']] = seen.get(p['b'], 0) + 1; chosen.append(p); n += 1
for p in chosen: job('versions', p['a'], p['b'])
for p in chosen[::5]: job('backwards', p['a'], p['b'])
# each hard kind on documents likely to be able to take it (documents that cannot are dropped when the pair is made)
needs = {'footnote': 'footnoteReference', 'link': 'hyperlink', 'cross-reference': 'fldChar', 'table of contents': 'fldChar', 'table': 'tr', 'merged': 'gridSpan', 'numbering': 'numPr', 'picture': 'drawing', 'text box': 'txbxContent', 'content controls': 'sdt', 'section break': 'sectPr'}
for k in kinds:
    want = [t for word, t in needs.items() if word in k]
    able = [f for f in files if all(by[f]['counts'].get(t, 0) > (1 if t == 'sectPr' else 0) for t in want) and 1500 < by[f]['words'] < 80000]
    for f in rng.sample(able, min(20, len(able))): job('hard', f, k=[k])
mix = [k for k in kinds if 'nothing changed' not in k]
for f in mixed(130): job('everything', f, k=rng.sample(mix, 6))
for f in mixed(50): job('resaved', f)
for _ in range(16):
    a, b = rng.sample([f for f in files if 2000 < by[f]['words'] < 25000], 2); job('unrelated', a, b)
rng.shuffle(jobs)
open(target, 'w').write(''.join(json.dumps(j) + '\n' for j in jobs))
import collections
print(len(kinds), 'kinds of hard edit;', len(jobs), 'pairs:', dict(collections.Counter(j['scenario'] for j in jobs)))
