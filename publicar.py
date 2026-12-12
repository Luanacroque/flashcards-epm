#!/usr/bin/env python3
"""Publica cards corrigidos no site público.
Uso: python3 publicar.py <pasta do site> <pacote.apkg> <AAAA-MM-DD> <resumos.json>
resumos.json = {"EPM-0123": "Resposta corrigida: ...", ...}  (só os IDs listados entram)
Escreve cards/<ID>.json, midias/<arquivo> e acrescenta em atualizacoes.json. Depois: commit + push no repositório do site."""
import sys, os, json, zipfile, sqlite3, tempfile, re
site, apkg, data, res = sys.argv[1:5]
resumos = json.load(open(res, encoding='utf-8'))
z = zipfile.ZipFile(apkg); tmp = tempfile.mkdtemp(); col = os.path.join(tmp, 'c.anki2')
open(col, 'wb').write(z.read('collection.anki2'))
mmap = {v: k for k, v in json.loads(z.read('media')).items()}
c = sqlite3.connect(col); n = 0
for guid, tags, flds, did in c.execute('select n.guid, n.tags, n.flds, c.did from notes n join cards c on c.nid = n.id'):
    f = flds.split('\x1f')
    if f[0] not in resumos: continue
    media = sorted(set(re.findall(r'<img src="([^"]+)"', flds) + re.findall(r'\[sound:([^\]]+)\]', flds)))
    for m in media:
        if m in mmap: open(os.path.join(site, 'midias', m), 'wb').write(z.read(mmap[m]))
    json.dump({'id': f[0], 'guid': guid, 'did': did, 'tags': tags.split(), 'flds': f, 'media': [m for m in media if m in mmap]},
              open(os.path.join(site, 'cards', f[0] + '.json'), 'w', encoding='utf-8'), ensure_ascii=False)
    n += 1
p = os.path.join(site, 'atualizacoes.json'); ups = json.load(open(p, encoding='utf-8'))
ups += [{'data': data, 'card': k, 'resumo': v} for k, v in resumos.items()]
json.dump(ups, open(p, 'w', encoding='utf-8'), ensure_ascii=False, indent=0)
print(n, 'cards publicados de', len(resumos))
