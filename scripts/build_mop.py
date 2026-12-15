#!/usr/bin/env python3
"""Gera data/mop.json.gz.b64 e data/meta.json.gz.b64 a partir do MOP 3.0 (aba Base).

Uso: python3 scripts/build_mop.py <MOP.xlsx> [--data data] [--out DIR]

- A aba `Base` do MOP (Catálogo de Assignação + metas) vira um registro por (loja, setor).
- Coordenador/executivo/especialista Gillette vêm de data/visitas.json.gz.b64 (roteiro).
- visitas.json NÃO é alterado aqui (dia/ordem/horas vêm do Catálogo de Assignação).
"""
import argparse, base64, gzip, json, os, datetime, re
from collections import Counter
import openpyxl

def load(path):
    with open(path, 'rb') as f:
        return json.loads(gzip.decompress(base64.b64decode(f.read())))

def dump(obj, path):
    raw = json.dumps(obj, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    with open(path, 'wb') as f:
        f.write(base64.b64encode(gzip.compress(raw, 9, mtime=0)))

def empty(v):
    if v is None: return True
    if isinstance(v, str): return v.strip() in ('', '-', '0')
    return v == 0

def num(v):
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return str(v)

def txt(v):
    return '' if v is None or (isinstance(v, str) and v.strip() == '-') else str(v).strip()

def pct(v):
    return f"{round(float(v) * 100)}%"

CKO = ['CKO - M3', 'CKO - M3 ap', 'CKO - M3 cg', 'CKO - Gillette Fem', 'CKO - Presto3 Masc', 'CKO - Escovas', 'CKO - Ampolas']
SOS = ['Downy', 'Pampers', 'Always', 'Desodorantes Masc', 'Desodorantes Fem', 'Cuidados com os Cabelos',
       'Oral-B Escovas', 'Oral-B Cremes', 'Gillette Masc', 'Gillette Fem']
PECA = ['SOS PECA OURO DOWNY']
DIRS = ['Baby - Direcionamentos', 'Shave - Direcionamentos', 'Hair - Direcionamentos', 'Hair Perfumarias - Direcionamentos',
        'Oral - Direcionamentos', 'Fabric - Direcionamentos', 'Always - Direcionamentos', 'Tampax - Direcionamentos',
        'Desodorantes - Direcionamentos', 'Direcionamentos Clipstrip HB', 'Direcionamento Display Balcão HB',
        'Direcionamentos Prateleira', 'Direcionamentos Display de Chão HB', 'Escreva seu direcionamento HB']
PHC_RE = re.compile(r'vick|metamucil|femibion|cebion|clearblue|bion3|sonozzz|flexive|cito', re.I)  # prateleira de PHC não entra no MOP HB
CLIP_ALL = ['Pampers', 'Gillette', 'Oral', 'Cabelos', 'Desodorantes', 'Fabric', 'Always', 'Tampax']
HB = ['Baby', 'Shave', 'Hair', 'Oral', 'Fabric', 'Always', 'Tampax', 'Desodorantes']
PE_NAME = {'Hair': 'Cabelo', 'Baby': 'Pampers', 'Oral': 'Oral-B', 'Fabric': 'Downy', 'Shave': 'Gillette',
           'Desodorantes': 'Desodorantes', 'Fem Care': 'Always'}
SUPERMOP = ['Baby', 'Shave', 'Hair', 'Oral', 'Fabric', 'Fem Care', 'Desodorantes']
CLIP = {'Cabelos': 'Cabelo', 'Oral': 'Oral-B', 'Gillette': 'Gillette', 'Desodorantes': 'Desodorantes', 'Pampers': 'Pampers'}
BANDEJA = {'Desodorantes': 'Desodorantes', 'Baby': 'Pampers', 'Hair': 'Cabelo', 'Oral': 'Oral-B', 'Shave': 'Gillette'}
BALCAO = {'Oral': 'Oral-B', 'Desodorantes': 'Desodorantes'}

def items(r, labels, fmt=num):
    return [{'label': l, 'value': fmt(r[l])} for l in labels if l in r and not empty(r[l])]

def build_record(r, setor, perfil, coord, exe):
    ck = lambda l: r.get(l)
    ckos = items(r, CKO, txt)
    tgt_reg, tgt_pf, tgt_pa = r.get('Target CK Regular'), r.get('Target CK Papa Fila'), r.get('Target CK Paredao')
    msg = txt(r.get('MENSAGEM TARGET CHECKOUT HB'))
    cko_target = ''
    if not empty(tgt_reg):
        cko_target = pct(tgt_reg) if isinstance(tgt_reg, (int, float)) else txt(tgt_reg)
        ckos.append({'label': 'Target CK Regular', 'value': cko_target})
    if not empty(tgt_pf): ckos.append({'label': 'Target CK Papa Fila', 'value': 'Presença'})
    if not empty(tgt_pa): ckos.append({'label': 'Target CK Paredao', 'value': 'Presença'})

    def sec(pred, fmt=num):
        return [{'label': l, 'value': fmt(v)} for l, v in r.items() if pred(l) and not empty(v)]

    brands = set(HB)
    neg = lambda l: (l == 'P. Extra de qualquer marca (Cliente Indireto)'
                     or (l.endswith(' - Outras Negociações') and l.split(' - ')[0] in brands)
                     or l.startswith('Display de chao outras negociações - ')
                     or l.startswith('Display balcao outras negociações'))
    sections = {
        'negociacoes': sec(neg),
        'supermop': sec(lambda l: l.endswith(' - SUPERMOP') and l.split(' - ')[0] in SUPERMOP),
        'display_chao': sec(lambda l: l.startswith('Display de chao - ') and l.split(' - ')[1].title() in brands),
        'display_chao_outros': sec(lambda l: l.startswith('Display de chao outras negociações - ') and l.split(' - ')[1].title() in brands),
        'clipstrips': sec(lambda l: l.startswith('Clipstrips ') and l[11:] in CLIP_ALL),
        'organizadores': sec(lambda l: l.startswith('Organizadores ') and l[14:] in brands),
        'displays_balcao': sec(lambda l: (l.startswith('Display balcao ') and not l.startswith('Display balcao outras')
                                          and l[15:] in brands) or l.startswith('Display balcao outras negociações')),
        'peca_ouro': [{'label': l, 'value': pct(r[l])} for l in PECA if not empty(r.get(l))],
    }
    sections = {k: v for k, v in sections.items() if v}

    ex = []
    if not empty(r.get('P. Extra de qualquer marca (Cliente Indireto)')):
        ex.append(('P&G — Ponto Extra', r['P. Extra de qualquer marca (Cliente Indireto)']))
    for b in SUPERMOP:
        v = r.get(f'{b} - SUPERMOP')
        if not empty(v): ex.append((f'{PE_NAME[b]} — Ponto Extra', v))
    for k, n in CLIP.items():
        v = r.get(f'Clipstrips {k}')
        if not empty(v): ex.append((f'{n} — Clipstrip', v))
    for k, n in BANDEJA.items():
        v = r.get(f'Organizadores {k}')
        if not empty(v): ex.append((f'{n} — Bandeja', v))
    for k, n in BALCAO.items():
        vals = [r.get(l) for l in (f'Display balcao {k}', f'Display balcao outras negociações - {k}')]
        vals = [x for x in vals if not empty(x)]
        if vals: ex.append((f'{n} — Display de balcão', sum(vals)))
    ex.sort(key=lambda x: x[0])
    executions = [{'label': l, 'value': num(v)} for l, v in ex]

    atend = txt(r['TIPO ATENDIMENTO'])
    rec = {
        'id': r['ID SALES FORCE'], 'setor': setor, 'setorPromotor': r['SETOR PROMOTOR'], 'perfil': perfil,
        'name': txt(r['NOME DA LOJA']), 'rede': txt(r['REDE DISTRIBUIDOR']), 'address': txt(r['ENDEREÇO']),
        'cidade': txt(r['CIDADE']), 'estado': txt(r['ESTADO']), 'canal': txt(r['CANAL']),
        'frequency': txt(r['FREQUENCIA DE VISITA']), 'readingFrequency': txt(r['FREQUENCIA DE LEITURA']),
        'checkouts': num(r['Nº CAIXAS']), 'targetMessage': msg, 'ckoTarget': cko_target,
        'conquistas': num(r['Conquistas']), 'mopType': txt(r['Qual é o MOP']),
        'tipoAtendimento': atend if atend == 'ATENDIMENTO HB' else '',
        'cnpj': num(r['CNPJ']), 'coordenador': coord, 'executivo': exe,
        'initiatives': [{'label': f'INICIATIVA HB {i}', 'value': txt(r[f'INICIATIVA HB {i}'])} for i in range(1, 7)
                        if not empty(r.get(f'INICIATIVA HB {i}'))],
        'cko': ckos,
        'sos': [{'label': l, 'value': pct(r[l])} for l in SOS if not empty(r.get(l))],
        'visibility': [{'label': l, 'value': num(r[l])} for l in PECA if not empty(r.get(l))],
        'directions': [{'label': 'Direcionamentos HB' if l == 'Escreva seu direcionamento HB' else l, 'value': txt(v)}
                       for l, v in r.items() if l in DIRS and not empty(v) and not (l == 'Direcionamentos Prateleira' and PHC_RE.search(str(v)))],
        'sections': sections, 'executions': executions, 'activeCount': len(executions),
    }
    return rec

def read_base(xlsx):
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    rows = wb['Base'].iter_rows(values_only=True)
    for _ in range(3): next(rows)
    hdr = list(next(rows))
    out = []
    for row in rows:
        r = dict(zip(hdr, row))
        if r.get('ID SALES FORCE'): out.append(r)
    return out

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsx'); ap.add_argument('--data', default='data'); ap.add_argument('--out', default=None); ap.add_argument('--mop-name', default=None, help='nome original do arquivo, gravado no meta')
    a = ap.parse_args()
    out = a.out or a.data
    visitas = load(os.path.join(a.data, 'visitas.json.gz.b64'))
    meta = load(os.path.join(a.data, 'meta.json.gz.b64'))
    vs = {}
    spec = {}
    for v in visitas:
        vs[v['setor']] = (v['coordenador'], v['executivo'])
        if 'ESPGILLETTE' in v['specialistSector']: spec[(v['idLoja'], v['setor'])] = v['specialistSector']
    rows = read_base(a.xlsx)
    recs, seen, dups = [], set(), []
    for r in rows:
        k = (r['ID SALES FORCE'], r['SETOR PROMOTOR'])
        if k in seen: dups.append(k); continue
        seen.add(k)
        coord, exe = vs.get(r['SETOR PROMOTOR'], ('', ''))
        recs.append(build_record(r, r['SETOR PROMOTOR'], 'PROMOTOR', coord, exe))
    base = list(recs)
    seen_sp = set()
    for p in base:
        s = spec.get((p['id'], p['setorPromotor']))
        if s and (p['id'], s) not in seen_sp:
            seen_sp.add((p['id'], s))
            c = dict(p); c['setor'] = s; c['perfil'] = 'ESPECIALISTA GILLETTE'; recs.append(c)
    # Especialista cuja loja não está no MOP: mantém o stub (mopMissing) que já estava publicado
    have = {(x['id'], x['setor']) for x in recs}
    stubs = 0
    try:
        for o in load(os.path.join(a.data, 'mop.json.gz.b64')):
            if o.get('mopMissing') and (o['id'], o['setor']) not in have \
               and not any(b['id'] == o['id'] and b['setorPromotor'] == o['setorPromotor'] for b in base):
                recs.append(o); stubs += 1
    except FileNotFoundError:
        pass
    promo = [x for x in recs if x['perfil'] == 'PROMOTOR']
    esp = [x for x in recs if x['perfil'] != 'PROMOTOR']
    meta['mop'] = a.mop_name or meta['mop']
    meta['geradoEm'] = datetime.datetime.now(datetime.timezone.utc).isoformat()
    meta['lojasMop'] = len(promo)
    meta['lojasEspecialistaGillette'] = len(esp)
    meta['setoresEspecialistaGillette'] = len({x['setor'] for x in esp})
    meta['frequenciaLeituraMop'] = dict(Counter(x['readingFrequency'] for x in promo))
    os.makedirs(out, exist_ok=True)
    dump(meta, os.path.join(out, 'meta.json.gz.b64'))
    dump(recs, os.path.join(out, 'mop.json.gz.b64'))
    print(f'{stubs} stub(s) mopMissing mantido(s)'); print(f'{len(recs)} registros ({len(base)} promotor + {len(recs)-len(base)} especialista); duplicados ignorados: {dups}')
    return recs

if __name__ == '__main__':
    main()
