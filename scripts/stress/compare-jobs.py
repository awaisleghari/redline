"""Stress test tooling: a compare job for each engine and each pair already made.
Usage: python3 -I scripts/stress/compare-jobs.py <made.jsonl> <make.jsonl> <compare.jsonl> [rust|dotnet|both]"""
import json, sys
made, jobs, out = sys.argv[1:4]; which = sys.argv[4] if len(sys.argv) > 4 else 'both'
where = {j['id']: j['dir'] for j in map(json.loads, open(jobs))}
n = 0
with open(out, 'w') as f:
    for r in map(json.loads, open(made)):
        if r.get('skipped') or r.get('error'): continue
        for e in (['rust', 'dotnet'] if which == 'both' else [which]): f.write(json.dumps({'type': 'compare', 'id': r['id'], 'dir': where[r['id']], 'engine': e}) + '\n'); n += 1
print(n, 'comparisons')
