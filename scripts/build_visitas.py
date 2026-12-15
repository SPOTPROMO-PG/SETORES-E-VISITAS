#!/usr/bin/env python3
"""Gera data/visitas.json.gz.b64 (+ campos de visitas no meta) a partir do Catálogo de Assignação.

Uso: python3 scripts/build_visitas.py <CATALOGO.xlsx> [--data data] [--out DIR] [--catalogo-name NOME]

- Uma visita por (loja, setor, dia) com HORAS > 0; ordem vem de ORDEM <dia>.
- frequency/readingFrequency vêm do MOP (aba Base) já publicado em mop.json; lojas fora do MOP
  (ex.: LITE-SC*) mantêm o valor da versão anterior.
- specialistSector não existe no catálogo: herdado da versão anterior por (loja, setor).
- Rode build_mop.py depois, se o MOP também mudou (ele lê coordenador/especialista daqui).
"""
import argparse, base64, gzip, json, os, datetime
from collections import Counter
import openpyxl

DIAS = [('SEG', 'Segunda', 'Seg'), ('TER', 'Terça', 'Ter'), ('QUA', 'Quarta', 'Qua'), ('QUI', 'Quinta', 'Qui'),
        ('SEX', 'Sexta', 'Sex'), ('SAB', 'Sábado', 'Sáb'), ('DOM', 'Domingo', 'Dom')]

def load(p):
    with open(p, 'rb') as f: return json.loads(gzip.decompress(base64.b64decode(f.read())))

def dump(o, p):
    with open(p, 'wb') as f:
        f.write(base64.b64encode(gzip.compress(json.dumps(o, ensure_ascii=False, separators=(',', ':')).encode(), 9, mtime=0)))

def t(v):
    return '' if v is None or str(v).strip() == '-' else str(v).strip()

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsx'); ap.add_argument('--data', default='data'); ap.add_argument('--out', default=None)
    ap.add_argument('--catalogo-name', default=None)
    a = ap.parse_args(); out = a.out or a.data
    old = load(os.path.join(a.data, 'visitas.json.gz.b64'))
    meta = load(os.path.join(a.data, 'meta.json.gz.b64'))
    prev = {(x['idLoja'], x['setor']): x for x in old}
    mop = {(m['id'], m['setorPromotor']): m for m in load(os.path.join(a.data, 'mop.json.gz.b64')) if m['perfil'] == 'PROMOTOR' and not m.get('mopMissing')}
    ws = openpyxl.load_workbook(a.xlsx, read_only=True, data_only=True).worksheets[0]
    rows = ws.iter_rows(values_only=True); hdr = list(next(rows))
    vis = []
    for row in rows:
        r = dict(zip(hdr, row))
        if not r.get('ID LOJA'): continue
        k = (r['ID LOJA'], r['SETOR PROMOTOR']); p = prev.get(k, {}); m = mop.get(k)
        for i, (d, nome, ab) in enumerate(DIAS):
            hr = r.get('HORAS ' + d)
            if not (hr and hr > 0): continue
            o = r['ORDEM ' + d]
            vis.append({'dia': nome, 'abbr': ab, 'diaIdx': i, 'ordem': o, 'ordemSort': float(o), 'horas': hr,
                'setor': r['SETOR PROMOTOR'], 'idLoja': r['ID LOJA'], 'loja': t(r['NOME DA LOJA']),
                'endereco': t(r['ENDERECO']), 'cidade': t(r['CIDADE']), 'estado': t(r['ESTADO']), 'canal': t(r['CANAL']),
                'rede': t(r['REDE DISTRIBUIDOR']), 'tipo': t(r['TIPO']),
                'executivo': t(r['NOME SUPERVISOR REG']), 'executivoSetor': t(r['SETOR SUPERVISOR REG']),
                'coordenador': t(r['NOME COORDENADOR REG']), 'coordenadorSetor': t(r['SETOR COORDENADOR REG']),
                'frequency': m['frequency'] if m else p.get('frequency', ''),
                'readingFrequency': m['readingFrequency'] if m else p.get('readingFrequency', ''),
                'specialistSector': p.get('specialistSector', '')})
    vis.sort(key=lambda x: (x['setor'], x['diaIdx'], x['ordemSort']))
    os.makedirs(out, exist_ok=True)
    dump(vis, os.path.join(out, 'visitas.json.gz.b64'))
    meta['visitas'] = len(vis); meta['setores'] = len({x['setor'] for x in vis})
    meta['lojasVisita'] = len({x['idLoja'] for x in vis})
    meta['visitasPorDia'] = dict(Counter(x['dia'] for x in vis))
    meta['visitasPorDia'] = {d[1]: meta['visitasPorDia'].get(d[1], 0) for d in DIAS}
    if a.catalogo_name: meta['catalogo'] = meta['catalogoLojas'] = a.catalogo_name
    meta['geradoEm'] = datetime.datetime.now(datetime.timezone.utc).isoformat()
    dump(meta, os.path.join(out, 'meta.json.gz.b64'))
    novas = set(); 
    print(f"{len(vis)} visitas, {meta['setores']} setores, {meta['lojasVisita']} lojas; por dia {meta['visitasPorDia']}")
    return vis

if __name__ == '__main__':
    main()
