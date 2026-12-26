"""Stress test tooling: the zip files for the owner. One holds a reference set of pairs (both contracts, the redline of
each engine, the PDFs where there are any, and what the Checker said), the others every contract of the corpus.

Usage: python3 scripts/stress/bundle.py <corpus> <pair folder> <results.jsonl> <where to> [pairs in the reference set=70] [largest zip in MB=90] [pairs that must be in it, with commas]
"""
import collections, csv, io, itertools, json, os, sys, zipfile

corpus, folder, results, out = sys.argv[1:5]
wanted = int(sys.argv[5]) if len(sys.argv) > 5 else 70
largest = (int(sys.argv[6]) if len(sys.argv) > 6 else 90) * 1_000_000
always = sys.argv[7].split(',') if len(sys.argv) > 7 else []
KINDS = {
    'versions': 'A two real published versions', 'backwards': 'B the same, newer against older', 'raw': 'C as published, edited',
    'plain': 'D about 160 ordinary edits', 'light': 'E about 12 ordinary edits', 'hard': 'F one hard structural edit', 'everything': 'G ordinary and hard edits together',
    'tracked-original': 'H original holds tracked changes', 'tracked-modified': 'I modified holds tracked changes', 'resaved': 'J edited, then saved by another program',
    'unrelated': 'K two unrelated contracts', 'self': 'L a contract against itself',
}
FILES = [('original.docx', '1 original.docx'), ('modified.docx', '2 modified.docx'), ('rust-static.docx', '3 Rust - redline.docx'), ('rust-tracked.docx', '4 Rust - tracked changes.docx'), ('redline.pdf', '5 Rust - redline.pdf'), ('changed-pages.pdf', '6 Rust - changed pages.pdf'), ('dotnet-static.docx', '7 docxodus - redline.docx'), ('dotnet-tracked.docx', '8 docxodus - tracked changes.docx')]


def kind(i): return i.rsplit('-', 1)[0]


def verdict(r):
    if not r: return 'not run with this engine', ''
    if r.get('error') or r.get('engineError'): return 'engine stopped', str(r.get('error') or r.get('engineError'))[:200]
    if r.get('trackedPassed') and r.get('staticPassed'): return 'passed every check', ''
    f = ((r.get('trackedFailures') or []) + (r.get('staticFailures') or []) + [{}])[0]
    return 'refused by the Checker', ' | '.join(str(x) for x in (f.get('message'), f.get('where')) if x)[:300]


rows = collections.defaultdict(dict)
for line in open(results):
    r = json.loads(line)
    if not r.get('skipped'): rows[r['id']][r['engine']] = r

# The reference set: the kinds of pair take turns (real versions, the hardest, get three turns in a round); within a kind
# the causes of failure take turns; within a cause, the smallest files come first.
size = lambda i: sum(os.path.getsize(f'{folder}/{i}/{n}') for n, _ in FILES if os.path.exists(f'{folder}/{i}/{n}'))
able = sorted((i for i in rows if os.path.exists(f'{folder}/{i}/modified.docx') and 'rust' in rows[i]), key=lambda i: (len(rows[i]) < 2, size(i)))
groups = collections.defaultdict(lambda: collections.defaultdict(list))
for i in able:
    said, why = verdict(rows[i].get('rust'))
    groups[kind(i)][said, why.split('(')[0].split(' | ')[0][:60]].append(i)
waiting = {k: [i for turn in itertools.zip_longest(*(g[c] for c in sorted(g, key=lambda c: (-len(g[c]), c)))) for i in turn if i] for k, g in groups.items()}
chosen = [i for i in always if i in rows]
waiting = {k: [i for i in l if i not in chosen] for k, l in waiting.items()}
while len(chosen) < wanted and any(waiting.values()):
    for k in KINDS:
        for _ in range(3 if k == 'versions' else 1):
            if waiting.get(k) and len(chosen) < wanted: chosen.append(waiting[k].pop(0))

os.makedirs(out, exist_ok=True)
table = io.StringIO(); w = csv.writer(table)
w.writerow(['folder', 'kind of pair', 'original came from', 'second document came from', 'edits made', 'words changed', 'Rust: Checker says', 'Rust: why', 'docxodus: Checker says', 'docxodus: why'])
part = f'{out}/redline-reference-pairs.zip'
with zipfile.ZipFile(part, 'w', zipfile.ZIP_DEFLATED, compresslevel=1) as z:
    for i in sorted(chosen, key=lambda i: (KINDS.get(kind(i), kind(i)), i)):
        pair = json.load(open(f'{folder}/{i}/pair.json')); base = f'{KINDS.get(kind(i), kind(i))}/{i}'
        for name, nice in FILES:
            if os.path.exists(f'{folder}/{i}/{name}'): z.write(f'{folder}/{i}/{name}', f'{base}/{nice}')
        t = pair.get('truth') or {}
        w.writerow([base, KINDS.get(kind(i), kind(i)), pair.get('a'), pair.get('b') or '(made from the original)', '; '.join(f'{k}: {v}' for k, v in (pair.get('edits') or {}).items()), (t.get('deleted') or 0) + (t.get('inserted') or 0), *verdict(rows[i].get('rust')), *verdict(rows[i].get('dotnet'))])
    z.writestr('LIST OF PAIRS.csv', '\ufeff' + table.getvalue())
print(part, len(chosen), 'pairs', os.path.getsize(part) // 1_000_000, 'MB')

files, number = sorted(os.listdir(corpus)), 0
while files:
    number += 1; total = 0; part = f'{out}/redline-contracts-{number}.zip'
    with zipfile.ZipFile(part, 'w', zipfile.ZIP_STORED) as z:
        while files and (total == 0 or total + os.path.getsize(f'{corpus}/{files[0]}') < largest):
            total += os.path.getsize(f'{corpus}/{files[0]}'); z.write(f'{corpus}/{files[0]}', files.pop(0))
    print(part, os.path.getsize(part) // 1_000_000, 'MB')
