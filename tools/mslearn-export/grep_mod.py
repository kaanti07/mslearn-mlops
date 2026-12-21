import json, glob, re, sys
def txt(bs):
    o = []
    for b in bs:
        if 'runs' in b: o.append(''.join(r.get('text', '') for r in b['runs']))
        if b['type'] == 'heading': o.append(b['text'])
        if b['type'] == 'code': o.append(b['text'])
        for it in b.get('items', []): o += txt(it)
        if 'blocks' in b: o += txt(b['blocks'])
        for r in b.get('rows', []):
            for c in r: o.append(' | '.join(txt(c['blocks'])))
    return o
idx, root, pats = sys.argv[1], sys.argv[2], sys.argv[3:]
d = json.load(open(glob.glob(f'{root}/0{idx}-*/module.json')[0]))
for u in d['units']:
    for line in txt(u['blocks']):
        for p in pats:
            if re.search(p, line, re.I):
                print(f'[{u["title"]}] {line[:400]}'); break
