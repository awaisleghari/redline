"""Stress test tooling: an outside opinion on a tracked-changes redline, from LibreOffice, a word processor that shares
no code with this project. It opens each redline, accepts every change, and saves the result as plain text with the
clause numbers worked out; then the same with every change rejected. Those must read the same as the modified and the
original document saved the same way.

LibreOffice has limits of its own (it is not Word), so a difference here is a question to look into, not a verdict.

Usage: python3 scripts/stress/outside_opinion.py <folder of pair folders> <ids.txt> <results.jsonl> [engine=rust] [port=2002]
"""
import difflib, json, os, re, subprocess, sys, tempfile, time
import uno
from com.sun.star.beans import PropertyValue

folder, ids_path, results = sys.argv[1:4]
engine = sys.argv[4] if len(sys.argv) > 4 else 'rust'
port = sys.argv[5] if len(sys.argv) > 5 else '2002'
work = tempfile.mkdtemp(prefix='outside-')


def option(name, value):
    p = PropertyValue(); p.Name = name; p.Value = value; return p


class Office:
    def __init__(self): self.process = None

    def start(self):
        self.stop()
        self.process = subprocess.Popen(['soffice', f'-env:UserInstallation=file://{work}/profile', '--headless', '--norestore', f'--accept=socket,host=localhost,port={port};urp;'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
        for _ in range(120):
            try:
                self.context = resolver.resolve(f'uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext'); break
            except Exception: time.sleep(0.5)
        make = self.context.ServiceManager.createInstanceWithContext
        self.desktop, self.dispatch = make('com.sun.star.frame.Desktop', self.context), make('com.sun.star.frame.DispatchHelper', self.context)

    def stop(self):
        if self.process:
            subprocess.run(['pkill', '-P', str(self.process.pid)]); self.process.kill(); self.process.wait()

    def text(self, path, command=None):
        doc = self.desktop.loadComponentFromURL('file://' + os.path.abspath(path), '_blank', 0, (option('Hidden', True),))
        try:
            if command: self.dispatch.executeDispatch(doc.CurrentController.Frame, command, '', 0, ())
            out = f'{work}/out.txt'
            doc.storeToURL('file://' + out, (option('FilterName', 'Text (encoded)'), option('FilterOptions', 'UTF8,LF,,,false')))
            return open(out, encoding='utf-8').read()
        finally: doc.close(True)


def lines(text):
    # (Spaces at the ends of lines and empty lines say nothing about the wording; nor do the invisible direction marks
    # LibreOffice adds to a cross-reference when it works it out afresh.)
    text = re.sub('[\u200e\u200f\u202a-\u202e]', '', text)
    return [re.sub(r'\s+', ' ', l).strip() for l in text.split('\n') if l.strip()]


def compare(want, got):
    a, b = lines(want), lines(got)
    if a == b: return {'same': True}
    wrong, examples = 0, []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if tag == 'equal': continue
        wrong += max(i2 - i1, j2 - j1)
        if len(examples) < 4: examples.append({'want': [x[:160] for x in a[i1:i2][:2]], 'got': [x[:160] for x in b[j1:j2][:2]]})
    # The same words once the clause numbers are left aside: then only numbers differ.
    bare = lambda ls: re.sub(r'\s+', '', re.sub(r'(?m)^(\(?\d+(\.\d+)*[.)]?|\(?([ivxlcIVXLC]{1,6}|[A-Za-z]{1,2})[.)]|Schedule \d+|•|–|-|o|§)\s', '', '\n'.join(ls)))
    return {'same': False, 'lines': wrong, 'of': len(a), 'onlyNumbers': bare(a) == bare(b), 'examples': examples}


done = {json.loads(l)['id'] for l in open(results)} if os.path.exists(results) else set()
office = Office(); office.start()
for id_ in [l.strip() for l in open(ids_path) if l.strip()]:
    if id_ in done: continue
    row, d = {'id': id_, 'engine': engine}, f'{folder}/{id_}'
    try:
        row['accept'] = compare(office.text(f'{d}/modified.docx', '.uno:AcceptAllTrackedChanges'), office.text(f'{d}/{engine}-tracked.docx', '.uno:AcceptAllTrackedChanges'))
        row['reject'] = compare(office.text(f'{d}/original.docx', '.uno:AcceptAllTrackedChanges'), office.text(f'{d}/{engine}-tracked.docx', '.uno:RejectAllTrackedChanges'))
    except Exception as e:
        row['error'] = repr(e)[:200]; office.start()
    with open(results, 'a') as f: f.write(json.dumps(row, ensure_ascii=False) + '\n')
office.stop()
