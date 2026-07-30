# Lê a exportação "Analisador de Trabalho > Aplicação" do OPC (uma linha por
# máquina/operador/talhão/produto) e gera o JSON do relatório de Aplicação.
#
# Uso:  python parse_opc_aplicacao.py data/opc_aplicacao_2026.xlsx data/opc_aplicacao_2026.json
#
# Aplicação NÃO tem cultura confiável na API (vem vazia); então este relatório é por ANO.
# Agrega: por PRODUTO (área tratada, volume, taxa), por TALHÃO (nº de aplicações, área,
# volume — para o mapa) e por MÁQUINA (frota de pulverizadores, com ha/h, l/ha, l/h).
import json
import re
import sys
import unicodedata
from collections import defaultdict

import openpyxl


def norm(s):
    if s is None:
        return ''
    s = unicodedata.normalize('NFKD', str(s))
    s = ''.join(c for c in s if not unicodedata.combining(c))
    return re.sub(r'\s+', ' ', s).strip().lower()


COLS = {
    'talhoes': 'talhao', 'nome da maquina': 'apelido', 'equipamento': 'vin',
    'operadores': 'operador', 'produtos': 'produto', 'tipo de cultura': 'cultura',
    'area aplicada': 'area', 'taxa aplicada': 'taxa', 'total aplicado': 'total',
    'velocidade': 'velocidade', 'tempo de aplicacao': 'tempo',
    'combustivel total': 'combustivel', 'primeiro aplicado': 'ini', 'ultima aplicacao': 'fim',
}
OBRIG = {'talhao', 'apelido', 'vin', 'operador', 'produto', 'area', 'total', 'tempo'}

# Nome canônico do produto por chave normalizada (corrige digitação e junta variantes).
PRODUTO_ALIAS = {
    'desecacao': 'Dessecação', 'dessecacao': 'Dessecação',
    'pre emergente': 'Pré-emergente',
    'pos emergente': 'Pós-emergente', 'pos emegente': 'Pós-emergente',
    'cata de herbicida': 'Cata de herbicida',
    'glifosato': 'Glifosato', 'glifosat0': 'Glifosato',
    'fungicida': 'Fungicida', 'fugicida': 'Fungicida',
    'inseticida': 'Inseticida', 'foliar': 'Foliar',
    'ureia': 'Ureia', 'kcl': 'KCl',
    'ss': 'Super Simples', 'super simples': 'Super Simples', 'super simples (1)': 'Super Simples',
    'calcario': 'Calcário', 'calcario bruttus': 'Calcário',
    'plante aplique': 'Plante Aplique', 'aplique plante': 'Aplique Plante',
    'equilibrio': 'Equilíbrio', 'brachiaria': 'Brachiária',
}


def produto_canon(nome):
    k = norm(nome)
    if not k or k in ('---', '?'):
        return None
    return PRODUTO_ALIAS.get(k, str(nome).strip())


# Categoria da aplicação (definida pelo Juliano). Chave = nome canônico normalizado.
# Produto fora do mapa fica 'Outro' (aparece só em "Todas") até ser classificado.
CATEGORIA = {
    'dessecacao': 'Pulverização', 'pre-emergente': 'Pulverização', 'pos-emergente': 'Pulverização',
    'inseticida': 'Pulverização', 'cata de herbicida': 'Pulverização', 'foliar': 'Pulverização',
    'glifosato': 'Pulverização', 'fungicida': 'Pulverização',
    'plante aplique': 'Pulverização', 'aplique plante': 'Pulverização',  # confirmado Juliano 30/07
    # Brachiária = semente de capim (cobertura), NÃO é aplicação → fica 'Outro' (só em Todas)
    'ureia': 'Adubação', 'kcl': 'Adubação', 'super simples': 'Adubação',
    '30-00-20': 'Adubação', 'equilibrio': 'Adubação', 'calcario': 'Adubação',
}


# Classificação por palavra-chave dos NOMES COMERCIAIS dos anos antigos (2021-2024).
# Ordem: SEMENTE (fora) -> ADUBAÇÃO (fertilizante) -> PULVERIZAÇÃO (defensivo/foliar).
SEMENTE_KW = ['brachiaria', 'gergilim', 'gergelim', 'milheto', 'inoculante']  # não é aplicação
ADUB_KW = ['ureia', 'kcl', 'super simples', 'calcario', 'equilibrio', 'gesso',
           'npk', 'produbor', 'map']  # fertilizantes/corretivos sólidos
PULV_KW = [
    # herbicidas
    'glifosato', 'glyphosate', 'roundup', 'rondup', 'randup', 'gliphotal', 'gliph',
    'atrazina', 'atrasina', 'reglone', 'diqua', 'cletodi', 'clorimurom', 'imazetapir',
    'dual gold', 'glufosina', 'glufozina', 'karg', 'zeus', 'combate', 'herbicida',
    'fusao', 'fusão', 'fusion', 'java', 'esperto', 'facero', 'farcero', 'egan',
    'utilon', 'zettamax', 'maxizato', 'verdict', 'dessec',
    # fungicidas
    'fox', 'orkestra', 'okestra', 'orke', 'abacus', 'ativum', 'unizeb', 'priori',
    'blindado', 'dorai', 'anpligo', 'cipress', 'cypress', 'cyppres', 'fungicida',
    # inseticidas
    'imida', 'imunit', 'inseticida',
    # foliares / estimulantes / micronutrientes (Foliar = Pulverização, por decisão do Juliano)
    'foliar', 'folia', 'f0lia', 'viance', 'cropvit', 'complex', 'nitro', 'n30', 'boro', 'magnesio',
    'cab', 'organofol', 'orgonofol', 'orgamifol', 'biologico', 'evo', 'estimulo',
]


def categoria(nome_canon):
    k = norm(nome_canon)
    if k in CATEGORIA:
        return CATEGORIA[k]
    for kw in SEMENTE_KW:
        if kw in k:
            return 'Outro'
    # fórmula NPK (05-35-00, 20-00-20, 30-00-20, 11-52-00, 22102101...) -> Adubação
    if re.search(r'\d{1,2}[-_ ]?\d{2}[-_ ]?\d{2}', k) or k == '22102101':
        return 'Adubação'
    for kw in ADUB_KW:
        if kw in k:
            return 'Adubação'
    for kw in PULV_KW:
        if kw in k:
            return 'Pulverização'
    return 'Outro'


def nome_maquina(ap):
    """PV/DN/M/TR mantêm o apelido (ex.: 'PV M4040 02'); não force prefixo."""
    return str(ap or '').strip() or None


def vin_valido(v):
    return bool(v) and bool(re.fullmatch(r'[A-Za-z0-9]{10,}', str(v).strip()))


def parse(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = ws.iter_rows(values_only=True)
    header = next(rows)
    idx = {}
    for j, h in enumerate(header):
        k = COLS.get(norm(h))
        if k and k not in idx.values():
            idx[j] = k
    falta = OBRIG - set(idx.values())
    if falta:
        raise SystemExit('Colunas ausentes: %s' % ', '.join(sorted(falta)))
    # unidade fica na coluna à direita do valor
    jtotal = next(j for j, k in idx.items() if k == 'total')
    junid = jtotal + 1
    num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0

    produtos = defaultdict(lambda: {'area': 0.0, 'vol_l': 0.0, 'vol_kg': 0.0, 'taxa_x_area': 0.0, 'n': 0})
    talhoes = defaultdict(lambda: {'n': 0, 'area': 0.0, 'vol_l': 0.0, 'vol_kg': 0.0, 'prods': set(),
                                   'cat': defaultdict(lambda: {'n': 0, 'area': 0.0, 'vol_l': 0.0, 'vol_kg': 0.0})})
    maq = defaultdict(lambda: {'area': 0.0, 'tempo': 0.0, 'comb': 0.0, 'vel_x_t': 0.0, 't_vel': 0.0,
                               'n': 0, 'op_area': defaultdict(float), 'vins': set(), 'apelido': None})
    culturas = defaultdict(float)
    dts = []
    n_lin = 0

    for r in rows:
        if r is None or all(c is None for c in r):
            continue
        d = {k: r[j] for j, k in idx.items() if j < len(r)}
        area = num(d.get('area'))
        if area <= 0:
            continue
        n_lin += 1
        unid = norm(r[junid]) if junid < len(r) else 'l'   # l ou kg
        vol = num(d.get('total'))
        prod = produto_canon(d.get('produto'))
        talnome = str(d.get('talhao') or '').strip()
        talhao_ok = talnome and 'desconhec' not in norm(talnome)
        for ini_fim in ('ini', 'fim'):
            v = d.get(ini_fim)
            if v:
                dts.append(str(v)[:10])
        cult = str(d.get('cultura') or '').strip()
        if cult and 'desconhec' not in norm(cult):
            culturas[cult] += area

        if prod:
            p = produtos[prod]
            p['area'] += area
            p['n'] += 1
            if unid == 'kg':
                p['vol_kg'] += vol
            else:
                p['vol_l'] += vol
            p['taxa_x_area'] += num(d.get('taxa')) * area

        if talhao_ok:
            t = talhoes[talnome]
            t['n'] += 1
            t['area'] += area
            iskg = unid == 'kg'
            if iskg:
                t['vol_kg'] += vol
            else:
                t['vol_l'] += vol
            if prod:
                t['prods'].add(prod)
                c = t['cat'][categoria(prod)]
                c['n'] += 1; c['area'] += area
                if iskg:
                    c['vol_kg'] += vol
                else:
                    c['vol_l'] += vol

        vin = d.get('vin')
        apelido = str(d.get('apelido') or '').strip()
        op = str(d.get('operador') or '').strip()
        if vin_valido(vin) and apelido:
            m = maq[apelido]
            m['area'] += area
            m['tempo'] += num(d.get('tempo'))
            m['comb'] += num(d.get('combustivel'))
            v = num(d.get('velocidade')); tempo = num(d.get('tempo'))
            if v > 0 and tempo > 0:
                m['vel_x_t'] += v * tempo; m['t_vel'] += tempo
            m['n'] += 1
            m['apelido'] = apelido
            m['vins'].add(str(vin).strip())
            if op and op != '---':
                m['op_area'][op] += area
    wb.close()

    prod_list = []
    for nome, v in produtos.items():
        prod_list.append({
            'nome': nome, 'categoria': categoria(nome), 'area': round(v['area'], 1),
            'volumeL': round(v['vol_l'], 1) if v['vol_l'] else 0,
            'volumeKg': round(v['vol_kg'], 1) if v['vol_kg'] else 0,
            'unidade': 'kg' if v['vol_kg'] > v['vol_l'] else 'l',
            'taxaMedia': round(v['taxa_x_area'] / v['area'], 1) if v['area'] else None,
            'n': v['n'],
        })
    prod_list.sort(key=lambda x: -x['area'])

    tal_list = []
    for nome, v in talhoes.items():
        porCat = {c: {'nAplic': d['n'], 'area': round(d['area'], 1),
                      'volumeL': round(d['vol_l'], 1), 'volumeKg': round(d['vol_kg'], 1)}
                  for c, d in v['cat'].items()}
        tal_list.append({'talhao': nome, 'nAplic': v['n'], 'area': round(v['area'], 1),
                         'volumeL': round(v['vol_l'], 1), 'volumeKg': round(v['vol_kg'], 1),
                         'produtos': sorted(v['prods']), 'porCat': porCat})
    tal_list.sort(key=lambda x: -x['nAplic'])

    maq_list = []
    for apelido, m in maq.items():
        hrs = m['tempo'] / 3600.0
        dom = max(m['op_area'].items(), key=lambda x: x[1])[0] if m['op_area'] else None
        maq_list.append({
            'maq': nome_maquina(apelido), 'vin': max(m['vins'], key=len) if m['vins'] else None,
            'operador': dom, 'operadores': sorted(m['op_area'], key=m['op_area'].get, reverse=True),
            'ops': m['n'], 'ha': round(m['area'], 1),
            'haHr': round(m['area'] / hrs, 1) if hrs > 0 else None,
            'lha': round(m['comb'] / m['area'], 1) if m['area'] else None,
            'lh': round(m['comb'] / hrs, 1) if hrs > 0 else None,
            'velocidade': round(m['vel_x_t'] / m['t_vel'], 1) if m['t_vel'] else None,
        })
    maq_list.sort(key=lambda x: -(x['ha'] or 0))

    dts = sorted(d for d in dts if re.match(r'\d{4}-\d{2}-\d{2}', d))
    total_l = sum(p['volumeL'] for p in prod_list)
    total_kg = sum(p['volumeKg'] for p in prod_list)
    return {
        'nAplicacoes': n_lin,
        'areaTratada': round(sum(p['area'] for p in prod_list), 1),
        'volumeTotalL': round(total_l, 1), 'volumeTotalKg': round(total_kg, 1),
        'periodo': {'ini': dts[0] if dts else None, 'fim': dts[-1] if dts else None},
        'culturas': {k: round(v, 1) for k, v in sorted(culturas.items(), key=lambda x: -x[1])},
        'produtos': prod_list, 'talhoes': tal_list, 'maquinas': maq_list,
    }


if __name__ == '__main__':
    if len(sys.argv) < 3:
        raise SystemExit('uso: parse_opc_aplicacao.py <entrada.xlsx> <saida.json>')
    out = parse(sys.argv[1])
    with open(sys.argv[2], 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    print('[aplicacao] %s -> %s' % (sys.argv[1], sys.argv[2]))
    print('  aplicações: %d | área tratada: %.0f ha | %d produtos | %d talhões | %d máquinas'
          % (out['nAplicacoes'], out['areaTratada'], len(out['produtos']), len(out['talhoes']), len(out['maquinas'])))
    print('  volume: %.0f l  +  %.0f kg | período: %s a %s'
          % (out['volumeTotalL'], out['volumeTotalKg'], out['periodo']['ini'], out['periodo']['fim']))
    for p in out['produtos'][:6]:
        vol = ('%.0f l' % p['volumeL']) if p['unidade'] == 'l' else ('%.0f kg' % p['volumeKg'])
        print('   %-16s área=%7.0f ha  vol=%12s  taxa=%s  n=%d' % (p['nome'][:16], p['area'], vol, p['taxaMedia'], p['n']))
