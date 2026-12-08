#!/usr/bin/env python3
"""Reconstrói a carteira mês a mês a partir dos extratos da B3 e gera carteira.json para o Raio-X da Carteira.

Entradas (relativas à pasta do projeto):
  b3-raw/movimentacao-*.xlsx, b3-raw/posicao-*.xlsx
  mercado/precos-yahoo-*.json, mercado/PrecoTaxaTesouroDireto.csv, mercado/bcb-mensal.json
  manual/cripto.csv (opcional)
Saídas:
  dados/carteira.json, dados/operacoes.csv, dados/patrimonio_mensal.csv, dados/conferencia.txt
"""
import csv, glob, json, os, re, sys, datetime as dt, bisect, warnings
from collections import defaultdict
warnings.filterwarnings('ignore')
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
P = lambda *a: os.path.join(ROOT, *a)
latest = lambda pat: sorted(glob.glob(P(pat)))[-1]
D = lambda s: dt.date(int(s[6:10]), int(s[3:5]), int(s[0:2]))  # dd/mm/aaaa
num = lambda v: float(v) if isinstance(v, (int, float)) else None
log = []

# ---------- ajustes pessoais (opcional, fora do código: manual/ajustes.json) ----------
# Ex.: {"ignorar_creditos": [["2024-01-08","ABCD11"]], "incorporacoes": [["2024-11-08","NOVO11","VELHO11"]],
#       "saidas_reais": {"CDBXXXX": ["2024-05-10", 1000.0]}, "congelar_rendimento_em": {"CDBXXXX": "2024-03-01"},
#       "valor_cota_entrada": {"1234567FII": 100}, "nomes": {"1234567FII": "ABCD11"}, "data_base": "2024-12-31"}
_aj = P('manual', 'ajustes.json')
AJ = json.load(open(_aj, encoding='utf-8')) if os.path.exists(_aj) else {}
NOMES = AJ.get('nomes', {})
def _data_base():
    if AJ.get('data_base'): return dt.date.fromisoformat(AJ['data_base'])
    m = re.search(r'posicao-(\d{4})-(\d{2})-(\d{2})', os.path.basename(latest('b3-raw/posicao-*.xlsx')))
    d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else dt.date.today()
    return d - dt.timedelta(days=1)  # a posição da B3 vem com o fechamento do dia útil anterior
TODAY = _data_base()

# ---------- leitura ----------
mov = list(openpyxl.load_workbook(latest('b3-raw/movimentacao-*.xlsx')).active.iter_rows(values_only=True))[1:]
mov = [dict(es=r[0], data=D(r[1]), tipo=r[2].strip(), prod=r[3].strip(), inst=r[4], qtd=num(r[5]), pu=num(r[6]), valor=num(r[7])) for r in mov]
mov.sort(key=lambda m: m['data'])
pos_wb = openpyxl.load_workbook(latest('b3-raw/posicao-*.xlsx'))
pos = {ws.title: [dict(zip(list(ws.iter_rows(values_only=True))[0], r)) for r in list(ws.iter_rows(values_only=True))[1:] if r[0]] for ws in pos_wb.worksheets}
px = json.load(open(latest('mercado/precos-yahoo-*.json')))
bcb = json.load(open(P('mercado/bcb-mensal.json')))

def ticker(prod):
    return prod.split(' - ')[0].strip()

RECEIPT = re.compile(r'^([A-Z]{4})(1[2-9])$')
EQ = re.compile(r'^[A-Z]{4}(3|4|5|6|11|31)$')
NOT_FII = {'ALUP11': 'Ações', 'TAEE11': 'Ações', 'IVVB11': 'ETF', 'JURO11': 'FI-Infra'}

def classe(prod):
    t = ticker(prod)
    if prod.startswith('Tesouro'): return 'Tesouro Direto'
    if prod.startswith(('CDB', 'LCA', 'LCI')): return 'Renda fixa privada'
    if prod.startswith('CFF'): return 'Fundo fechado'
    m = RECEIPT.match(t)
    if m: t = m.group(1) + '11'
    if t in NOT_FII: return NOT_FII[t]
    if t.endswith('11'): return 'FII'
    if t.endswith('31'): return 'BDR'
    return 'Ações'

# ---------- índice CDI diário aproximado (mensal interpolado) ----------
cdi_m = {m: v for m, v in zip(bcb['meses'], bcb['CDI_indice'])}
def cdi_at(d):
    """índice CDI aproximado na data d (interpolação geométrica dentro do mês)."""
    key = f'{d.year}-{d.month:02d}'
    prev = (d.replace(day=1) - dt.timedelta(days=1))
    pk = f'{prev.year}-{prev.month:02d}'
    a = cdi_m.get(pk, 1.0); b = cdi_m.get(key, cdi_m[bcb['meses'][-1]])
    end = (d.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
    f = d.day / end.day
    return a * (b / a) ** f

# ---------- datas de avaliação ----------
first = mov[0]['data']
dates = []
y, m = first.year, first.month
while True:
    end = (dt.date(y, m, 28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
    if end >= TODAY: dates.append(TODAY); break
    dates.append(end)
    m += 1
    if m > 12: m = 1; y += 1

# ---------- preços de ações/FIIs (Yahoo, sem ajuste de desdobro) ----------
series = {}
for sym, s in px.items():
    ts = [dt.datetime.utcfromtimestamp(t).date() for t in s['t']]
    cl = s['c']
    splits = sorted(((dt.datetime.utcfromtimestamp(int(k)).date(), v['numerator'] / v['denominator']) for k, v in ((s.get('ev') or {}).get('splits') or {}).items()))
    pts = []
    for d0, c in zip(ts, cl):
        if c is None: continue
        f = 1.0
        for sd, ratio in splits:
            if d0 < sd: f *= ratio
        pts.append((d0, c * f))
    series[sym] = pts

def eq_price(t, d, fallback):
    s = series.get(t + '.SA')
    if s:
        i = bisect.bisect_right([p[0] for p in s], d) - 1
        if i >= 0 and (d - s[i][0]).days < 20: return s[i][1]
    return fallback.get(t)

# ---------- Tesouro ----------
tes = defaultdict(list)
with open(latest('mercado/PrecoTaxaTesouroDireto.csv'), encoding='latin-1') as f:
    rd = csv.reader(f, delimiter=';'); hdr = next(rd)
    ix = {h.strip(): i for i, h in enumerate(hdr)}
    for r in rd:
        nome = r[ix['Tipo Titulo']].strip(); venc = r[ix['Data Vencimento']]; base = D(r[ix['Data Base']])
        if base.year < 2019: continue
        pu = float(r[ix['PU Venda Manha']].replace(',', '.') or 0) or float(r[ix['PU Base Manha']].replace(',', '.'))
        tes[(nome, venc[-4:])].append((base, pu))
for k in tes: tes[k].sort()
def tes_key(prod):
    m = re.match(r'Tesouro (.+?) (\d{4})$', prod)
    nome = {'IPCA+ com Juros Semestrais': 'Tesouro IPCA+ com Juros Semestrais', 'IPCA+': 'Tesouro IPCA+', 'Selic': 'Tesouro Selic', 'Prefixado': 'Tesouro Prefixado'}[m.group(1)]
    return (nome, m.group(2))
def tes_price(prod, d):
    s = tes.get(tes_key(prod), [])
    i = bisect.bisect_right([p[0] for p in s], d) - 1
    return s[i][1] if i >= 0 else None

# ---------- processamento ----------
qty = defaultdict(float)          # ações/FIIs/Tesouro: quantidade por ticker/título
lastpx = {}                       # último preço negociado (fallback)
flows = []                        # (data, valor) + entra dinheiro / - sai dinheiro da carteira
ops = []                          # operações para o app
qty_events = []                   # (data, ticker, delta) aplicados em ordem
INCOME = {'Rendimento', 'Dividendo', 'Juros Sobre Capital Próprio', 'Juros', 'PAGAMENTO DE RENDIMENTO', 'PAGAMENTO DE RENDIMENTOS',
          'PAGAMENTO DE PRÊMIO/RENDIMENTOS', 'AMORTIZAÇÃO', 'Leilão de Fração'}
# conversões de recibos/incorporações já contadas em outro lançamento (data, ticker, qtd) -> ignorar
IGNORE_CREDIT = {tuple(x) for x in AJ.get('ignorar_creditos', [])}
# incorporações: (data, novo) -> antigo zerado
MERGE_FROM = {(d, novo): velho for d, novo, velho in AJ.get('incorporacoes', [])}

def base_ticker(t):
    m = RECEIPT.match(t)
    return m.group(1) + '11' if m else t

def chave_of(prod):
    if prod.startswith('Tesouro'): return prod
    if prod.startswith(('CDB', 'LCA', 'LCI', 'CFF')): return prod.split(' - ')[1].strip()
    return base_ticker(ticker(prod))

def add_op(mv, tipo, sinal):
    ops.append(dict(data=mv['data'].isoformat(), tipo=tipo, chave=chave_of(mv['prod']), ativo=ticker(mv['prod']) if not mv['prod'].startswith(('Tesouro', 'CDB', 'LCA', 'CFF')) else mv['prod'][:60],
                    classe=classe(mv['prod']), corretora=(mv['inst'] or '').split(' ')[0].title(), quantidade=mv['qtd'], preco=mv['pu'], valor=mv['valor']))

rf_rows = defaultdict(list)  # CDB/LCA/CFF por código
for mv in mov:
    t, tp, d, prod = ticker(mv['prod']), mv['tipo'], mv['data'], mv['prod']
    iso = d.isoformat()
    if prod.startswith(('CDB', 'LCA', 'CFF')):
        code = prod.split(' - ')[1].strip()
        if tp in INCOME and mv['valor']:
            flows.append((d, -mv['valor'])); add_op(mv, 'Rendimento', -1)
        else:
            rf_rows[code].append(mv)
        continue
    if prod.startswith('Tesouro'):
        if tp == 'Compra': qty[prod] += mv['qtd']; flows.append((d, mv['valor'])); add_op(mv, 'Compra', 1)
        elif tp in ('Venda', 'Resgate', 'VENCIMENTO'): qty[prod] -= mv['qtd']; flows.append((d, -mv['valor'])); add_op(mv, 'Venda' if tp == 'Venda' else 'Vencimento', -1)
        elif tp == 'Juros': flows.append((d, -mv['valor'])); add_op(mv, 'Juros', -1)
        elif tp == 'Cobrança de Taxa Semestral': add_op(mv, 'Taxa', -1)
        continue
    # ações / FIIs
    if tp == 'Transferência - Liquidação' and mv['valor']:
        b = base_ticker(t); s = 1 if mv['es'] == 'Credito' else -1
        qty[b] += s * mv['qtd']; flows.append((d, s * mv['valor'])); lastpx[b] = mv['pu']
        add_op(mv, 'Compra' if s > 0 else 'Venda', s); continue
    if tp == 'Direitos de Subscrição - Exercido':
        b = base_ticker(t)
        v = mv['valor'] if mv['valor'] else mv['qtd'] * (eq_price(b, d, lastpx) or 10)
        qty[b] += mv['qtd']; flows.append((d, v)); add_op({**mv, 'valor': v}, 'Subscrição', 1); continue
    if tp in INCOME or tp == 'Resgate':
        if mv['valor']: flows.append((d, -mv['valor'])); add_op(mv, 'Rendimento' if tp != 'Resgate' else 'Resgate em dinheiro', -1)
        continue
    if tp in ('Desdobro',):
        qty[t] += mv['qtd']; continue
    if tp in ('Incorporação', 'Cisão', 'Atualização') and mv['es'] == 'Credito':
        if (iso, t) in IGNORE_CREDIT: continue
        old = MERGE_FROM.get((iso, t))
        b = base_ticker(t)
        if old: qty[old] = 0
        qty[b] += mv['qtd']
        if not old: log.append(f'{iso} {tp} {t} +{mv["qtd"]} sem contrapartida (verificar)')
        continue
    if tp == 'Fração em Ativos' and mv['qtd']:
        qty[base_ticker(t)] -= mv['qtd']; continue
    # demais (transferências entre corretoras, direitos não exercidos, bloqueios): sem efeito
    qty_events  # noqa

# snapshot de quantidades por data: reprocessa cronologicamente
def snapshot_qty():
    """recalcula quantidades em cada data de avaliação repetindo a mesma lógica (simplificada) por data."""
    return None

# ---------- renda fixa: lotes ----------
pos_rf = {r['Código']: r for r in pos.get('Renda Fixa', [])}
lots = []  # (t0, v0, t1, v1)
# valores reais conhecidos fora da B3 (bruto, antes do IR) e datas em que um título parou de render
OVERRIDE_EXIT = {k: (dt.date.fromisoformat(d), float(v)) for k, (d, v) in AJ.get('saidas_reais', {}).items()}
FREEZE = {k: dt.date.fromisoformat(d) for k, d in AJ.get('congelar_rendimento_em', {}).items()}
COTA0 = AJ.get('valor_cota_entrada', {})
for code, rows in rf_rows.items():
    buys = [r for r in rows if r['tipo'] in ('COMPRA / VENDA', 'APLICAÇÃO') and r['es'] == 'Credito']
    outs = [r for r in rows if r['tipo'] in ('RESGATE ANTECIPADO', 'RESGATE ANTECIPADO/', 'VENCIMENTO', 'RETIRADA DE CUSTÓDIA')]
    prod = rows[0]['prod']
    cur = pos_rf.get(code)
    if buys:
        t0 = buys[0]['data']; v0 = sum(b['valor'] for b in buys)
    else:
        # sem registro de entrada (CDB sem aplicação na B3, cotas de fundo fechado): estima pela variação do PU
        if outs and outs[0]['pu'] and outs[0]['pu'] > 1.0001 and code.startswith('CDB'):
            pu, tr = outs[0]['pu'], outs[0]['data']
            t0 = min(dates[0], tr)
            for k in range(1, 3000):
                c = tr - dt.timedelta(days=k)
                if cdi_at(tr) / cdi_at(c) >= pu: t0 = c; break
            v0 = sum(o['qtd'] for o in outs) + (cur['Quantidade'] if cur else 0)
            log.append(f'{code}: entrada estimada em {t0} (PU {pu:.4f} em {tr}), R$ {v0:,.2f}')
        elif cur:
            t0 = D(cur['Data de Emissão']) if code.startswith('CDB') else None
            v0 = cur['Quantidade'] * (1.0 if code.startswith('CDB') else float(COTA0.get(code, 10)))
            if t0 is None:
                inc = [m for m in mov if code in m['prod'] and m['tipo'] in INCOME]
                t0 = (inc[0]['data'] - dt.timedelta(days=30)) if inc else dates[0]
            log.append(f'{code}: entrada estimada em {t0}, R$ {v0:,.2f}')
        else:
            log.append(f'{code}: sem dados suficientes, ignorado'); continue
    flows.append((t0, v0)); ops.append(dict(data=t0.isoformat(), tipo='Aplicação', chave=code, estimado=not buys, ativo=prod[:60], classe=classe(prod), corretora=(rows[0]['inst'] or '').split(' ')[0].title(), quantidade=None, preco=None, valor=round(v0, 2)))
    # saídas
    held = cur['Quantidade'] if cur else 0
    total_out_qty = sum(o['qtd'] or 0 for o in outs)
    tot_qty = total_out_qty + held or 1
    prev_t, prev_v = t0, v0
    for o in outs:
        frac = (o['qtd'] or 0) / tot_qty
        if code in OVERRIDE_EXIT:
            od, v1 = OVERRIDE_EXIT[code]; o = {**o, 'data': od}
            log.append(f'{code}: saída corrigida com valor real R$ {v1:,.2f} em {od}')
        elif o['valor']:
            v1 = o['valor']
        else:
            tend = min(o['data'], FREEZE[code]) if code in FREEZE else o['data']
            v1 = v0 * frac * cdi_at(tend) / cdi_at(t0)
            log.append(f'{code}: saída {o["tipo"]} em {o["data"]} sem valor na B3; estimado R$ {v1:,.2f} pelo CDI')
        lots.append((t0, v0 * frac, o['data'], v1))
        flows.append((o['data'], -v1))
        ops.append(dict(data=o['data'].isoformat(), tipo='Resgate' if 'RESGATE' in o['tipo'] else 'Vencimento', chave=code, custo=round(v0 * frac, 2), ativo=prod[:60], classe=classe(prod), corretora=(o['inst'] or '').split(' ')[0].title(), quantidade=o['qtd'], preco=o['pu'], valor=round(v1, 2)))
    if held:
        vcur = cur['Valor Atualizado CURVA'] if isinstance(cur.get('Valor Atualizado CURVA'), (int, float)) else cur.get('Valor Atualizado MTM')
        lots.append((t0, v0 * held / tot_qty, TODAY, vcur))
        cur['_usado'] = True
for code, cur in pos_rf.items():
    if not cur.get('_usado'):
        t0 = D(cur['Data de Emissão']); v0 = cur['Quantidade'] * 1.0
        lots.append((t0, v0, TODAY, cur['Valor Atualizado CURVA']))
        flows.append((t0, v0)); log.append(f'{code}: só na posição; entrada estimada em {t0}, R$ {v0:,.2f}')

def lot_value(d):
    tot = 0.0
    for t0, v0, t1, v1 in lots:
        if t0 <= d < t1 or (d == t1 == TODAY):
            f = (d - t0).days / max(1, (t1 - t0).days)
            tot += v0 * (v1 / v0) ** f
    return tot

# ---------- quantidades por data (replay) ----------
# refaz o histórico de quantidades guardando eventos datados
events = []
corp = []
qty2 = defaultdict(float)
def ev(d, k, delta): events.append((d, k, delta))
for mv in mov:
    t, tp, d, prod = ticker(mv['prod']), mv['tipo'], mv['data'], mv['prod']; iso = d.isoformat()
    if prod.startswith(('CDB', 'LCA', 'CFF')): continue
    if prod.startswith('Tesouro'):
        if tp == 'Compra': ev(d, prod, mv['qtd'])
        elif tp in ('Venda', 'Resgate', 'VENCIMENTO'): ev(d, prod, -mv['qtd'])
        continue
    if tp == 'Transferência - Liquidação' and mv['valor']: ev(d, base_ticker(t), (1 if mv['es'] == 'Credito' else -1) * mv['qtd'])
    elif tp == 'Direitos de Subscrição - Exercido': ev(d, base_ticker(t), mv['qtd'])
    elif tp == 'Desdobro': ev(d, t, mv['qtd']); corp.append((d, 'split', t, None, mv['qtd']))
    elif tp in ('Incorporação', 'Cisão', 'Atualização') and mv['es'] == 'Credito' and (iso, t) not in IGNORE_CREDIT:
        old = MERGE_FROM.get((iso, t))
        if old: events.append((d, old, 'zero'))
        ev(d, base_ticker(t), mv['qtd'])
        corp.append((d, 'merge' if old else 'split', base_ticker(t), old, mv['qtd']))
    elif tp == 'Fração em Ativos': events.append((d, base_ticker(t), -mv['qtd'] if mv['qtd'] else 'floor')); corp.append((d, 'fracao', base_ticker(t), None, mv['qtd']))
events.sort(key=lambda e: e[0])

patr, comp = [], []
ei = 0; q = defaultdict(float); px_fallback = {}
trade_px = defaultdict(list)
for mv in mov:
    if mv['tipo'] == 'Transferência - Liquidação' and mv['pu']: trade_px[base_ticker(ticker(mv['prod']))].append((mv['data'], mv['pu']))
missing_px = set()
for d in dates:
    while ei < len(events) and events[ei][0] <= d:
        _, k, delta = events[ei]
        if delta == 'zero': q[k] = 0
        elif delta == 'floor': q[k] = float(int(q[k] + 1e-9))
        else: q[k] += delta
        ei += 1
    for k, lst in trade_px.items():
        for td, p in lst:
            if td <= d: px_fallback[k] = p
    v_eq = v_td = 0.0
    for k, n in q.items():
        if abs(n) < 1e-6: continue
        if k.startswith('Tesouro'):
            p = tes_price(k, d) or 0; v_td += n * p
        else:
            p = eq_price(k, d, px_fallback)
            if p is None: missing_px.add(k); p = 0
            if (k + '.SA') not in series: missing_px.add(k)
            v_eq += n * p
    v_rf = lot_value(d)
    patr.append(round(v_eq + v_td + v_rf, 2)); comp.append((d, v_eq, v_td, v_rf))

# cripto manual (opcional)
cr_path = P('manual/cripto.csv')
if os.path.exists(cr_path):
    log.append('cripto.csv encontrado: ainda não integrado nesta versão')

# ---------- conferência com a posição atual ----------
final_q = {k: v for k, v in q.items() if abs(v) > 1e-6}
pos_q = {}
for r in pos.get('Fundo de Investimento', []): pos_q[r['Código de Negociação']] = r['Quantidade']
for r in pos.get('Tesouro Direto', []): pos_q[r['Produto']] = r['Quantidade']
for sh in pos:
    if sh in ('Fundo de Investimento', 'Tesouro Direto', 'Renda Fixa'):
        continue
    for r in pos[sh]:
        k = r.get('Código de Negociação') or r.get('Produto')
        pos_q[k] = r.get('Quantidade')
chk = []
for k in sorted(set(final_q) | set(pos_q)):
    a, b = round(final_q.get(k, 0), 4), pos_q.get(k, 0) or 0
    if abs(a - b) > 1e-3: chk.append(f'  DIFERENÇA {k}: reconstruído {a} x B3 {b}')
pos_total = 0.0
for sh, rows in pos.items():
    for r in rows:
        for col in ('Valor Atualizado', 'Valor Atualizado CURVA', 'Valor Atualizado MTM'):
            v = r.get(col)
            if isinstance(v, (int, float)): pos_total += v; break

# ---------- benchmarks ----------
# datas dos índices: fins de mês desde out/2019 (antes da primeira operação) + datas da carteira
bdates = set(dates)
_y, _m = (first.year, first.month - 5) if first.month > 5 else (first.year - 1, first.month + 7)
while True:
    _e = (dt.date(_y, _m, 28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
    if _e > dates[-1]: break
    bdates.add(_e); _m += 1
    if _m > 12: _m = 1; _y += 1
bdates = sorted(bdates)
def ser(sym):
    s = series.get(sym, [])
    out = []
    for d in bdates:
        i = bisect.bisect_right([p[0] for p in s], d) - 1
        if i >= 0: out.append({'data': d.isoformat(), 'valor': round(s[i][1], 4)})
    return out
mi = {m: i for i, m in enumerate(bcb['meses'])}
def bcbser(key, mult=None):
    out = []
    for d in bdates:
        k = f'{d.year}-{d.month:02d}'
        if k in mi:
            v = bcb[key][mi[k]]
            out.append({'data': d.isoformat(), 'valor': round(v, 6)})
    return out
def ifix_ser():
    pth = P('mercado', 'ifix-b3-mensal.json')
    if not os.path.exists(pth): return ser('XFIX11.SA')
    pts = sorted((dt.date.fromisoformat(d), v) for d, v in json.load(open(pth))['pontos'])
    out = []
    for d in bdates:
        i = bisect.bisect_right([p[0] for p in pts], d) - 1
        if i >= 0: out.append({'data': d.isoformat(), 'valor': pts[i][1]})
    return out
usd = bcbser('PTAX')
usd_map = {x['data']: x['valor'] for x in usd}
spx = [{'data': x['data'], 'valor': round(x['valor'] * usd_map[x['data']], 2)} for x in ser('^GSPC') if x['data'] in usd_map]
bench = {'CDI': bcbser('CDI_indice'), 'SELIC': bcbser('SELIC_indice'), 'IPCA': bcbser('IPCA_indice') if 'IPCA_indice' in bcb else [], 'IFIX': ifix_ser(), 'IBOV': ser('^BVSP'), 'USD': usd, 'SP500': spx}

# ---------- alocação atual ----------
aloc = defaultdict(float)
for r in pos.get('Tesouro Direto', []): aloc['Tesouro Direto'] += r['Valor Atualizado']
for r in pos.get('Fundo de Investimento', []): aloc['FII'] += r['Valor Atualizado']
for r in pos.get('Renda Fixa', []):
    aloc['Fundo fechado' if r['Produto'].startswith('CFF') else 'Renda fixa privada'] += r['Valor Atualizado CURVA'] if isinstance(r['Valor Atualizado CURVA'], (int, float)) else 0
for sh, rows in pos.items():
    if sh in ('Tesouro Direto', 'Fundo de Investimento', 'Renda Fixa'): continue
    for r in rows:
        v = r.get('Valor Atualizado')
        if isinstance(v, (int, float)): aloc[sh] += v

# ---------- posição atual detalhada ----------
posicao = []
def fnum(v): return v if isinstance(v, (int, float)) else None
for r in pos.get('Tesouro Direto', []):
    posicao.append(dict(classe='Tesouro Direto', chave=r['Produto'], ativo=r['Produto'], nome=r['Indexador'], corretora=r['Instituição'].split(' ')[0].title(), quantidade=r['Quantidade'],
                        preco=round(r['Valor Atualizado'] / r['Quantidade'], 2) if r['Quantidade'] else None, valor=r['Valor Atualizado'], aplicado=fnum(r.get('Valor Aplicado')), vencimento=r['Vencimento']))
for r in pos.get('Fundo de Investimento', []):
    t = r['Código de Negociação']
    posicao.append(dict(classe=classe(t), chave=t, ativo=t, nome=r['Produto'].split(' - ', 1)[-1].title(), corretora=r['Instituição'].split(' ')[0].title(), quantidade=r['Quantidade'],
                        preco=fnum(r['Preço de Fechamento']), valor=r['Valor Atualizado'], aplicado=None, vencimento=None))
for r in pos.get('Renda Fixa', []):
    cff = r['Produto'].startswith('CFF')
    v = fnum(r.get('Valor Atualizado CURVA')) or fnum(r.get('Valor Atualizado MTM')) or 0
    pu = fnum(r.get('Preço Atualizado CURVA')) or fnum(r.get('Preço Atualizado MTM'))
    nome = r['Emissor'].title() if cff else f"{r['Emissor'].title()} · {r['Indexador']}"
    posicao.append(dict(classe='Fundo fechado' if cff else 'Renda fixa privada', chave=r['Código'], ativo=NOMES.get(r['Código'], r['Código']) if cff else r['Produto'].split(' - ')[0] + ' ' + r['Código'],
                        nome=nome, corretora=r['Instituição'].split(' ')[0].title(), quantidade=r['Quantidade'], preco=pu, valor=v, aplicado=None, vencimento=None if cff else r['Vencimento']))
for sh, rows in pos.items():
    if sh in ('Tesouro Direto', 'Fundo de Investimento', 'Renda Fixa'): continue
    for r in rows:
        t = r.get('Código de Negociação') or r.get('Produto')
        posicao.append(dict(classe=sh, chave=str(t), ativo=str(t), nome=str(r.get('Produto', '')).title(), corretora=str(r.get('Instituição', '')).split(' ')[0].title(), quantidade=r.get('Quantidade'),
                            preco=fnum(r.get('Preço de Fechamento')), valor=fnum(r.get('Valor Atualizado')) or 0, aplicado=None, vencimento=None))
posicao.sort(key=lambda x: -(x['valor'] or 0))

# ---------- razão por ativo: preço médio, resultado realizado e em aberto ----------
nomes = {}
for mv in mov:
    k = chave_of(mv['prod']); parts = mv['prod'].split(' - ')
    if k not in nomes or len(parts[-1]) > len(nomes[k]): nomes[k] = parts[-1].strip().title() if len(parts) > 1 else mv['prod']
L = defaultdict(lambda: dict(q=0.0, custo=0.0, investido=0.0, recebido=0.0, proventos=0.0, realizado=0.0, estimado=False, primeira=None, ultima=None))
seq = [(o['data'], 0, 'op', o) for o in ops] + [(d.isoformat(), 1, 'corp', c) for d, *c in [(c[0], *c[1:]) for c in corp]]
seq.sort(key=lambda x: (x[0], x[1]))
BUY = {'Compra', 'Subscrição', 'Aplicação'}; SELL = {'Venda', 'Vencimento', 'Resgate'}; INC = {'Rendimento', 'Juros', 'Resgate em dinheiro'}
for d, _, kind, x in seq:
    if kind == 'corp':
        typ, k, old, qq = x
        a = L[k]
        if typ == 'split': a['q'] += qq or 0
        elif typ == 'merge':
            o = L[old]
            for f in ('custo', 'investido', 'recebido', 'proventos', 'realizado'): a[f] += o[f]; o[f] = 0
            a['q'] += qq or 0; o['q'] = 0; o['incorporado_em'] = k
            a['primeira'] = min(filter(None, [a['primeira'], o['primeira']]), default=None)
        elif typ == 'fracao':
            novo = a['q'] - qq if qq else float(int(a['q'] + 1e-9))
            if a['q'] > 0: a['custo'] *= max(novo, 0) / a['q']
            a['q'] = max(novo, 0)
        continue
    o = x; k = o['chave']; a = L[k]; v = o['valor'] or 0; qq = o['quantidade'] or 0
    a['primeira'] = a['primeira'] or d; a['ultima'] = d
    a['ativo'] = a.get('ativo') or (o['ativo'] if not o['ativo'].startswith(('CDB', 'LCA', 'CFF')) else o['ativo'])
    a['classe'] = o['classe']
    rf = o['classe'] in ('Renda fixa privada', 'Fundo fechado')
    if o['tipo'] in BUY:
        a['investido'] += v; a['custo'] += v; a['q'] += qq if not rf else 0
        if o.get('estimado'): a['estimado'] = True
    elif o['tipo'] in SELL:
        a['recebido'] += v
        if 'custo' in o: c = o['custo']
        else:
            pm = a['custo'] / a['q'] if a['q'] > 1e-9 else 0
            c = pm * qq; o['preco_medio'] = round(pm, 4); a['q'] -= qq
        c = min(c, a['custo']) if a['custo'] > 0 else c
        a['custo'] -= c; a['realizado'] += v - c
        o['custo'] = round(c, 2); o['resultado'] = round(v - c, 2)
    elif o['tipo'] in INC: a['proventos'] += v
    elif o['tipo'] == 'Taxa': a['proventos'] -= v
alias = {k: v['incorporado_em'] for k, v in L.items() if v.get('incorporado_em')}
def resolve(k):
    seen = set()
    while k in alias and k not in seen: seen.add(k); k = alias[k]
    return k
for o in ops:
    if o.get('chave') in alias: o['ativo_original'] = o['ativo']; o['chave'] = resolve(o['chave'])
posmap = {p['chave']: p for p in posicao}
ativos = []
for k, a in L.items():
    if a.get('incorporado_em') or (not a['investido'] and not a['proventos'] and k not in posmap): continue
    p = posmap.get(k); va = p['valor'] if p else 0.0
    aberto = (va - a['custo']) if p else 0.0
    tot = a['realizado'] + a['proventos'] + aberto
    disp = p['ativo'] if p else (k if a.get('classe') not in ('Renda fixa privada', 'Fundo fechado') else a.get('ativo', k))
    if disp.startswith(('CDB - ', 'LCA - ')): disp = disp.split(' - ')[0] + ' ' + k
    if k in NOMES: disp = NOMES[k]
    ativos.append(dict(chave=k, ativo=disp, nome=(p['nome'] if p else nomes.get(k, '')), classe=(p['classe'] if p else a.get('classe', '')),
                       em_carteira=bool(p), quantidade=(p['quantidade'] if p else 0), custo_atual=round(a['custo'], 2) if p else 0,
                       preco_medio=round(a['custo'] / a['q'], 4) if p and a['q'] > 1e-9 else None, valor_atual=round(va, 2),
                       investido=round(a['investido'], 2), recebido=round(a['recebido'], 2), proventos=round(a['proventos'], 2),
                       realizado=round(a['realizado'], 2), aberto=round(aberto, 2), resultado=round(tot, 2),
                       pct=round(tot / a['investido'], 4) if a['investido'] else None, estimado=a['estimado'],
                       incorporado_em=a.get('incorporado_em'), primeira=a['primeira'], ultima=a['ultima']))
ativos.sort(key=lambda x: x['resultado'])

flows.sort(key=lambda f: f[0])
out = {
    'gerado_em': dt.datetime.now().isoformat(timespec='seconds'),
    'fonte': f'B3 Área do Investidor (movimentação desde {first.isoformat()} e posição de {TODAY.isoformat()}); preços Yahoo Finance, Tesouro Transparente, BCB SGS, B3 (IFIX)',
    'patrimonio': [{'data': d.isoformat(), 'valor': v} for d, v in zip(dates, patr)],
    'fluxos': [{'data': d.isoformat(), 'valor': round(v, 2)} for d, v in flows],
    'benchmarks': bench,
    'operacoes': sorted(ops, key=lambda o: o['data']),
    'posicao_data': TODAY.isoformat(),
    'posicao': posicao,
    'ativos': ativos,
    'alocacao': [{'classe': k, 'valor': round(v, 2)} for k, v in sorted(aloc.items(), key=lambda x: -x[1])],
}
os.makedirs(P('dados'), exist_ok=True)
json.dump(out, open(P('dados', 'carteira.json'), 'w'), ensure_ascii=False)
with open(P('dados', 'operacoes.csv'), 'w', newline='') as f:
    w = csv.DictWriter(f, fieldnames=['data', 'tipo', 'chave', 'ativo', 'classe', 'corretora', 'quantidade', 'preco', 'valor', 'preco_medio', 'custo', 'resultado', 'estimado'], extrasaction='ignore'); w.writeheader(); w.writerows(out['operacoes'])
with open(P('dados', 'patrimonio_mensal.csv'), 'w', newline='') as f:
    w = csv.writer(f); w.writerow(['data', 'acoes_fiis', 'tesouro', 'renda_fixa_e_fundos_fechados', 'total'])
    for d, a, b, c in comp: w.writerow([d.isoformat(), round(a, 2), round(b, 2), round(c, 2), round(a + b + c, 2)])
rep = [f'Patrimônio reconstruído em {dates[-1]}: R$ {patr[-1]:,.2f}', f'Patrimônio segundo a posição da B3: R$ {pos_total:,.2f}',
       f'Fluxos líquidos totais: R$ {sum(v for _, v in flows):,.2f}', f'Ativos sem série de preço (usado último preço negociado): {", ".join(sorted(missing_px)) or "nenhum"}',
       'Quantidades que não batem com a posição da B3:'] + (chk or ['  nenhuma']) + ['Observações:'] + ['  ' + l for l in log]
open(P('dados', 'conferencia.txt'), 'w').write('\n'.join(rep) + '\n')
print('\n'.join(rep))
