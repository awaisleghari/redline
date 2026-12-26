"""Stress test tooling: the two engines side by side, from the results of a run.

Usage: python3 scripts/stress/summary.py <pair folder> <results.jsonl> [second-opinion.jsonl] [validator.jsonl]
"""
import collections, json, os, re, statistics as st, sys

folder, results = sys.argv[1:3]
D = {'rust': {}, 'dotnet': {}}
for l in open(results):
    r = json.loads(l); D[r['engine']][r['id']] = r
pair = lambda i, memo={}: memo.setdefault(i, json.load(open(f'{folder}/{i}/pair.json'))) if os.path.exists(f'{folder}/{i}/pair.json') else {}
def scenario(i):
    """The kind of pair. Two published files that turned out to say the same, word for word, are a kind of their own."""
    kind = i.rsplit('-', 1)[0]; t = pair(i).get('truth')
    return 'republished' if kind in ('versions', 'backwards') and t and t['inserted'] + t['deleted'] == 0 else kind


crashed = lambda r: bool(r.get('engineError') or r.get('error'))
good = lambda r: bool(r.get('trackedPassed') and r.get('staticPassed'))
NAMES = {'versions': 'two real published versions', 'backwards': 'the same, newer against older', 'republished': 'two published files with the same words', 'raw': 'files exactly as published, one edited', 'unrelated': 'two unrelated contracts', 'plain': 'about 160 ordinary edits', 'light': 'about 12 ordinary edits', 'hard': 'one hard structural edit', 'everything': 'ordinary and hard edits together', 'tracked-original': 'original holds tracked changes', 'tracked-modified': 'modified holds tracked changes', 'resaved': 'edited, then saved by another program', 'self': 'a contract against itself'}


def pct(a, b): return f'{a} of {b} ({round(100 * a / b)}%)' if b else '-'


def main_cause(r):
    if r.get('engineError'): return 'the engine stopped: ' + re.sub(r'\d+', 'N', r['engineError'])[:70]
    if r.get('error'): return 'did not finish: ' + r['error'][:60]
    F = [f for f in (r.get('trackedFailures') or []) + (r.get('staticFailures') or []) if 'could not be checked' not in f['message']]
    if not F: return 'static redline could not be made'
    f = F[0]; where = re.sub(r'[ (].*', '', f.get('where') or '')
    return f"{f['id']}: " + re.sub(r'"[^"]*"|\d+', '…', f['message'])[:95] + (f' [{where}]' if where else '')


# (Rust, being quick, was given more pairs than docxodus. Only the pairs that both were given can be set side by side.)
print('## Passed every check\n'); print('| Kind of pair | Rust | docxodus | either engine | neither | Rust, on all the pairs it was given |'); print('|---|---|---|---|---|---|')
total = collections.Counter()
for s in NAMES:
    a = {i: r for i, r in D['rust'].items() if scenario(i) == s and not r.get('skipped')}; b = {i: r for i, r in D['dotnet'].items() if scenario(i) == s and not r.get('skipped')}
    if not a and not b: continue
    both = [i for i in a if i in b]
    row = [sum(map(good, a.values())), len(a), sum(map(good, b.values())), len(b), sum(good(a[i]) for i in both), sum(good(b[i]) for i in both), sum(good(a[i]) or good(b[i]) for i in both), len(both)]
    for n, v in enumerate(row): total[n] += v
    print(f'| {NAMES[s]} | {pct(row[4], row[7])} | {pct(row[5], row[7])} | {pct(row[6], row[7])} | {pct(row[7] - row[6], row[7])} | {pct(row[0], row[1])} |')
print(f'| **all** | {pct(total[4], total[7])} | {pct(total[5], total[7])} | {pct(total[6], total[7])} | {pct(total[7] - total[6], total[7])} | |')

for e in D:
    c = collections.Counter(main_cause(r) for r in D[e].values() if not r.get('skipped') and not good(r)); print(f'\n## First thing wrong, {e} ({sum(c.values())} pairs)\n')
    for k, v in c.most_common(25): print(f'- {v}: {k}')

both = [i for i in D['rust'] if i in D['dotnet'] and D['rust'][i].get('score') and D['dotnet'][i].get('score') and good(D['rust'][i]) and good(D['dotnet'][i])]
print(f'\n## Quality, on the {len(both)} pairs both engines got right\n')
def marked(r): s = r['score']; return s['inserted'] + s['deleted'] + s['movedFrom'] + s['movedTo']
def need(i): t = pair(i)['truth']; return t['inserted'] + t['deleted']
changed = [i for i in both if need(i) > 0]
heaviest = max(changed, key=lambda i: abs(marked(D['rust'][i]) - marked(D['dotnet'][i])), default=None)
for e in D:
    ratio = sorted(marked(D[e][i]) / need(i) for i in changed)
    if not ratio: continue
    f = [D[e][i]['score']['wordFormat'] for i in both]; ms = [D[e][i]['engineMs'] for i in both]
    print(f"- {e}: words marked per word truly changed: middle {st.median(ratio):.2f}, one in ten above {ratio[int(.9 * len(ratio))]:.2f}, worst {ratio[-1]:.1f}; over the whole set {sum(marked(D[e][i]) for i in changed) / sum(map(need, changed)):.3f}, without the one pair that weighs most {(lambda rest: sum(marked(D[e][i]) for i in rest) / sum(map(need, rest)))([i for i in changed if i != heaviest]):.3f}")
    print(f"  stretches of marking {sum(D[e][i]['score']['stretches'] for i in changed)}; 1-2 word islands left between marks {sum(D[e][i]['score']['scraps'] for i in changed)}; moves {sum(D[e][i]['score']['moves'] for i in changed)}")
    print(f"  word-formatting records: {sum(f)} in all, middle {st.median(f)}, most {max(f)}; seconds in the engine: middle {st.median(ms) / 1000:.1f}, one in ten above {sorted(ms)[int(.9 * len(ms))] / 1000:.1f}, longest {max(ms) / 1000:.0f}")
if both: print(f"- time: docxodus took {sum(D['dotnet'][i]['engineMs'] for i in both) / sum(D['rust'][i]['engineMs'] for i in both):.1f} times as long as Rust over the set")
worse = [(marked(D['rust'][i]) - marked(D['dotnet'][i]), i) for i in changed]
print(f"- Rust marked fewer words than docxodus in {sum(d < 0 for d, _ in worse)}, more in {sum(d > 0 for d, _ in worse)}, the same in {sum(d == 0 for d, _ in worse)}")
print('- most extra marking by Rust:', [(i, d) for d, i in sorted(worse, reverse=True)[:6]]); print('- most extra marking by docxodus:', [(i, -d) for d, i in sorted(worse)[:6]])
for s in NAMES:
    these = [i for i in changed if scenario(i) == s]
    if these: print(f"  - {NAMES[s]} ({len(these)}): middle, Rust {st.median(marked(D['rust'][i]) / need(i) for i in these):.2f}, docxodus {st.median(marked(D['dotnet'][i]) / need(i) for i in these):.2f}; Rust marked fewer in {sum(marked(D['rust'][i]) < marked(D['dotnet'][i]) for i in these)}, more in {sum(marked(D['rust'][i]) > marked(D['dotnet'][i]) for i in these)}")
noisy = sorted(((D['rust'][i]['score']['wordFormat'], D['dotnet'][i]['score']['wordFormat'], i) for i in both), key=lambda x: x[1] - x[0])
print('- most extra formatting records by Rust:', noisy[:8])
quiet = [i for i in D['rust'] if ((pair(i) or {}).get('expect') == 'none' or scenario(i) == 'republished') and D['rust'][i].get('score') and i in D['dotnet'] and D['dotnet'][i].get('score')]
for e in D: print(f"- nothing really changed: {e} marked something in {sum(D[e][i]['score']['anything'] > 0 for i in quiet if i in D[e] and D[e][i].get('score'))} of {sum(i in D[e] and bool(D[e][i].get('score')) for i in quiet)}")
for e in D:
    m = [i for i, r in D[e].items() if (pair(i) or {}).get('expect') == 'marks' and scenario(i) != 'republished' and r.get('score') and good(r) and r['score']['anything'] == 0]
    print(f'- something changed, passed, and {e} marked nothing at all: {len(m)}', dict(collections.Counter((pair(i).get('kinds') or ['?'])[0] for i in m)))

if len(sys.argv) > 4:
    for name, path in (('second opinion', sys.argv[3]), ('Microsoft\'s rules', sys.argv[4])):
        for e in D:
            passed = {i for i, r in D[e].items() if good(r)}
            seen, bad, c, eg = set(), set(), collections.Counter(), {}
            for l in open(path):
                r = json.loads(l)
                if name == 'second opinion':
                    if r['engine'] != e or r['id'] not in passed: continue
                    seen.add(r['id'])
                    for side in ('accept', 'reject'):
                        for k in r.get(side, {}):
                            if k in ('bookmark lost',): continue
                            bad.add(r['id']); c[f'{side}: {k}'] += 1; eg.setdefault(f'{side}: {k}', r['id'])
                    if r.get('broken'): bad.add(r['id']); c['points at a file that is not there'] += 1
                else:
                    if not r['file'].startswith(e) or r['id'] not in passed: continue
                    seen.add(r['id'])
                    if r['faults']: bad.add(r['id'])
                    for k in r['faults']: c[k[:110]] += 1; eg.setdefault(k[:110], r['id'])
            print(f'\n## {name}, {e}: of the pairs the Checker passed, {pct(len(bad), len(seen))} have something\n')
            for k, v in c.most_common(16): print(f'- {v}: {k} (e.g. {eg.get(k)})')
