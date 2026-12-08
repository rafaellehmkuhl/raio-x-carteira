/* Raio-X da Carteira: monta o carteira.json a partir dos extratos da B3 (Excel) e de séries públicas de mercado.
   Roda no navegador (index.html carrega este arquivo) e no Node:
     node builder.js [pasta]            lê pasta/b3-raw/*.xlsx e pasta/manual/ajustes.json, baixa as cotações e grava pasta/dados/
     node builder.js [pasta] --mercado  usa as séries já baixadas em pasta/mercado/ em vez de baixar
   Entradas da B3: Extratos > Movimentação (um ou mais arquivos) e Minha carteira > Posição. */
(function (root) {
'use strict';

// ---------- datas: número de dias desde 1970-01-01 (UTC) ----------
const ymd = (y, m, d) => Date.UTC(y, m - 1, d) / 864e5;
const isoOf = n => new Date(n * 864e5).toISOString().slice(0, 10);
const fromIso = s => ymd(+s.slice(0, 4), +s.slice(5, 7), +s.slice(8, 10));
const D = s => ymd(+s.slice(6, 10), +s.slice(3, 5), +s.slice(0, 2));          // dd/mm/aaaa
const ymdOf = n => { const d = new Date(n * 864e5); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; };
const monthEnd = (y, m) => ymd(y, m + 1, 0);
const ym = n => isoOf(n).slice(0, 7);
const num = v => typeof v === 'number' ? v : null;
const round = (v, d) => { const f = 10 ** d; return Math.round(v * f) / f; };
const title = s => String(s).toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, a, b) => a + b.toUpperCase());
const lastLE = (arr, d, key = x => x[0]) => { let lo = 0, hi = arr.length; while (lo < hi) { const m = (lo + hi) >> 1; if (key(arr[m]) <= d) lo = m + 1; else hi = m; } return lo - 1; };
const brl = v => 'R$ ' + Number(v).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const starts = (s, ...p) => p.some(x => s.startsWith(x));

// ---------- leitura de .xlsx sem biblioteca (zip + XML) ----------
async function inflate(bytes) {
  const s = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(s).arrayBuffer());
}
async function unzip(buf) {
  const b = new Uint8Array(buf), v = new DataView(b.buffer, b.byteOffset, b.byteLength), out = {}, td = new TextDecoder();
  let e = b.length - 22; while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('arquivo não é um .xlsx válido');
  let p = v.getUint32(e + 16, true);
  for (let i = v.getUint16(e + 10, true); i > 0; i--) {
    const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true), nl = v.getUint16(p + 28, true);
    const name = td.decode(b.subarray(p + 46, p + 46 + nl)), lo = v.getUint32(p + 42, true);
    p += 46 + nl + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    const start = lo + 30 + v.getUint16(lo + 26, true) + v.getUint16(lo + 28, true), raw = b.subarray(start, start + size);
    out[name] = () => (method === 8 ? inflate(raw) : Promise.resolve(raw)).then(x => td.decode(x));
  }
  return out;
}
const unxml = s => s.replace(/&(#x?[0-9a-f]+|amp|lt|gt|quot|apos);/gi, (_, c) => ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[c.toLowerCase()] ?? String.fromCodePoint(c[1].toLowerCase() === 'x' ? parseInt(c.slice(2), 16) : +c.slice(1))));
const attr = (s, a) => (s.match(new RegExp(`(?:^|\\s)${a}="([^"]*)"`)) || [])[1];
const colIdx = r => { let n = 0; for (const ch of r.replace(/\d+$/, '')) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
/** Lê um .xlsx e devolve {nomeDaAba: [[célula, ...], ...]} com linhas densas, como o openpyxl com values_only. */
async function readXlsx(buf) {
  const z = await unzip(buf), get = n => z[n] ? z[n]() : Promise.resolve('');
  const ss = [...(await get('xl/sharedStrings.xml')).matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => unxml([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(t => t[1]).join('')));
  const rels = {}; for (const m of (await get('xl/_rels/workbook.xml.rels')).matchAll(/<Relationship\b([^>]*)>/g)) rels[attr(m[1], 'Id')] = attr(m[1], 'Target');
  const out = {};
  for (const m of (await get('xl/workbook.xml')).matchAll(/<sheet\b([^>]*)\/?>/g)) {
    const tgt = rels[attr(m[1], 'r:id')].replace(/^\/?(xl\/)?/, 'xl/'), rows = [];
    let maxC = 0;
    for (const r of (await get(tgt)).matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const ri = +attr(r[1], 'r') - 1, row = [];
      for (const c of (r[2] || '').matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const t = attr(c[1], 't'), body = c[2] || '', vv = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        let val = null;
        if (t === 's') val = ss[+vv];
        else if (t === 'inlineStr') val = unxml([...body.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join(''));
        else if (t === 'str' || t === 'e') val = vv == null ? null : unxml(vv);
        else if (t === 'b') val = vv === '1';
        else if (vv != null) val = +vv;
        row[colIdx(attr(c[1], 'r'))] = val;
      }
      rows[ri] = row; maxC = Math.max(maxC, row.length);
    }
    out[unxml(attr(m[1], 'name'))] = Array.from(rows, r => Array.from({ length: maxC }, (_, i) => (r && r[i] !== undefined) ? r[i] : null));
  }
  return out;
}

// ---------- classificação ----------
const ticker = prod => prod.split(' - ')[0].trim();
const RECEIPT = /^([A-Z]{4})(1[2-9])$/;
const NOT_FII = { ALUP11: 'Ações', TAEE11: 'Ações', IVVB11: 'ETF', JURO11: 'FI-Infra' };
function classe(prod) {
  let t = ticker(prod);
  if (prod.startsWith('Tesouro')) return 'Tesouro Direto';
  if (starts(prod, 'CDB', 'LCA', 'LCI')) return 'Renda fixa privada';
  if (prod.startsWith('CFF')) return 'Fundo fechado';
  const m = t.match(RECEIPT); if (m) t = m[1] + '11';
  if (NOT_FII[t]) return NOT_FII[t];
  if (t.endsWith('11')) return 'FII';
  if (t.endsWith('31')) return 'BDR';
  return 'Ações';
}
const baseTicker = t => { const m = t.match(RECEIPT); return m ? m[1] + '11' : t; };
const chaveOf = prod => prod.startsWith('Tesouro') ? prod : starts(prod, 'CDB', 'LCA', 'LCI', 'CFF') ? prod.split(' - ')[1].trim() : baseTicker(ticker(prod));
const isRF = prod => starts(prod, 'CDB', 'LCA', 'CFF');

/** Junta vários extratos de movimentação. Períodos sobrepostos não duplicam: cada linha entra o máximo de vezes
    que aparece num mesmo arquivo (duas compras idênticas no mesmo dia, dentro de um extrato, continuam sendo duas). */
function mergeMov(sheetsList) {
  const kept = new Map(), rows = [];
  for (const sheets of sheetsList) {
    const ws = Object.values(sheets)[0] || [], here = new Map();
    for (const r of ws.slice(1)) {
      if (!r[1]) continue;
      const k = JSON.stringify(r), c = (here.get(k) || 0) + 1; here.set(k, c);
      if (c > (kept.get(k) || 0)) { kept.set(k, c); rows.push(r); }
    }
  }
  return rows;
}
/** Símbolos do Yahoo que o build precisa, a partir da movimentação. */
function yahooSymbols(movRows) {
  const s = new Set(['^BVSP', '^GSPC', 'XFIX11.SA']);
  for (const r of movRows) { const prod = String(r[3] || '').trim(); if (!prod || starts(prod, 'Tesouro', 'CDB', 'LCA', 'LCI', 'CFF')) continue; const t = baseTicker(ticker(prod)); if (/^[A-Z0-9]{4,6}\d{0,2}$/.test(t)) s.add(t + '.SA'); }
  return [...s];
}
const firstDate = movRows => movRows.reduce((a, r) => Math.min(a, D(String(r[1]))), Infinity);

// ---------- o build ----------
/**
 * @param {object} inp
 *   movRows: linhas da movimentação (sem cabeçalho); pos: {aba: linhas com cabeçalho} da posição; posName: nome do arquivo da posição
 *   px: {SÍMBOLO: {t, c, ev:{splits}}} (Yahoo); bcb: {meses, CDI_indice, IPCA_indice, PTAX}; tesouroCsv: texto do CSV do Tesouro
 *   ifix: {pontos:[[iso, valor]]} opcional; ajustes: objeto do ajustes.json opcional; agora: Date opcional
 * @returns {{carteira: object, conferencia: string, componentes: Array}}
 */
function build(inp) {
  const AJ = inp.ajustes || {}, NOMES = AJ.nomes || {}, log = [];
  let TODAY;
  if (AJ.data_base) TODAY = fromIso(AJ.data_base);
  else { const m = String(inp.posName || '').match(/posicao-(\d{4})-(\d{2})-(\d{2})/); const n = new Date(); TODAY = (m ? ymd(+m[1], +m[2], +m[3]) : ymd(n.getFullYear(), n.getMonth() + 1, n.getDate())) - 1; } // posição = fechamento do dia útil anterior

  const mov = inp.movRows.map(r => ({ es: r[0], data: D(String(r[1])), tipo: String(r[2]).trim(), prod: String(r[3]).trim(), inst: r[4], qtd: num(r[5]), pu: num(r[6]), valor: num(r[7]) }))
    .sort((a, b) => a.data - b.data);
  if (!mov.length) throw new Error('a movimentação está vazia');
  const pos = {};
  for (const [name, ws] of Object.entries(inp.pos)) { const h = ws[0] || []; pos[name] = ws.slice(1).filter(r => r[0]).map(r => { const o = {}; h.forEach((k, i) => { if (i < r.length) o[k] = r[i]; }); return o; }); }
  const px = inp.px, bcb = inp.bcb;

  // CDI diário aproximado (mensal interpolado)
  const cdiM = {}; bcb.meses.forEach((m, i) => cdiM[m] = bcb.CDI_indice[i]);
  const cdiAt = d => { const [y, m, dd] = ymdOf(d); const prev = ymd(y, m, 1) - 1; const a = cdiM[ym(prev)] ?? 1.0, b = cdiM[ym(d)] ?? cdiM[bcb.meses[bcb.meses.length - 1]]; return a * (b / a) ** (dd / ymdOf(monthEnd(y, m))[2]); };

  // datas de avaliação: fins de mês + data-base
  const first = mov[0].data, dates = [];
  for (let [y, m] = ymdOf(first); ; ) { const e = monthEnd(y, m); if (e >= TODAY) { dates.push(TODAY); break; } dates.push(e); if (++m > 12) { m = 1; y++; } }

  // preços de ações/FIIs (Yahoo, desfazendo o ajuste de desdobro)
  const series = {};
  for (const [sym, s] of Object.entries(px)) {
    const splits = Object.entries((s.ev || {}).splits || {}).map(([k, v]) => [Math.floor(+k / 86400), v.numerator / v.denominator]).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    const pts = [];
    s.t.forEach((t, i) => { const c = s.c[i]; if (c == null) return; const d0 = Math.floor(t / 86400); let f = 1; for (const [sd, r] of splits) if (d0 < sd) f *= r; pts.push([d0, c * f]); });
    series[sym] = pts;
  }
  const eqPrice = (t, d, fb) => { const s = series[t + '.SA']; if (s) { const i = lastLE(s, d); if (i >= 0 && d - s[i][0] < 20) return s[i][1]; } return fb[t] ?? null; };

  // Tesouro
  const tes = {};
  { const lines = inp.tesouroCsv.split(/\r?\n/), hdr = lines[0].split(';').map(h => h.trim()), ix = {}; hdr.forEach((h, i) => ix[h] = i);
    for (const ln of lines.slice(1)) { if (!ln.trim()) continue; const r = ln.split(';');
      const base = D(r[ix['Data Base']]); if (+r[ix['Data Base']].slice(6, 10) < 2019) continue;
      const pu = +(r[ix['PU Venda Manha']].replace(',', '.') || 0) || +r[ix['PU Base Manha']].replace(',', '.');
      const k = r[ix['Tipo Titulo']].trim() + '|' + r[ix['Data Vencimento']].slice(-4); (tes[k] = tes[k] || []).push([base, pu]); }
    for (const k in tes) tes[k].sort((a, b) => a[0] - b[0] || a[1] - b[1]); }
  const TES_NOME = { 'IPCA+ com Juros Semestrais': 'Tesouro IPCA+ com Juros Semestrais', 'IPCA+': 'Tesouro IPCA+', Selic: 'Tesouro Selic', Prefixado: 'Tesouro Prefixado' };
  const tesPrice = (prod, d) => { const m = prod.match(/^Tesouro (.+?) (\d{4})$/); const s = m && tes[TES_NOME[m[1]] + '|' + m[2]] || []; const i = lastLE(s, d); return i >= 0 ? s[i][1] : null; };

  // processamento
  const lastpx = {}, flows = [], ops = [];
  const INCOME = new Set(['Rendimento', 'Dividendo', 'Juros Sobre Capital Próprio', 'Juros', 'PAGAMENTO DE RENDIMENTO', 'PAGAMENTO DE RENDIMENTOS', 'PAGAMENTO DE PRÊMIO/RENDIMENTOS', 'AMORTIZAÇÃO', 'Leilão de Fração']);
  const IGNORE_CREDIT = new Set((AJ.ignorar_creditos || []).map(([d, t]) => d + '|' + t));
  const MERGE_FROM = {}; for (const [d, novo, velho] of AJ.incorporacoes || []) MERGE_FROM[d + '|' + novo] = velho;
  const corretora = inst => title(String(inst || '').split(' ')[0]);
  const addOp = (mv, tipo) => ops.push({ data: isoOf(mv.data), tipo, chave: chaveOf(mv.prod), ativo: starts(mv.prod, 'Tesouro', 'CDB', 'LCA', 'CFF') ? mv.prod.slice(0, 60) : ticker(mv.prod),
    classe: classe(mv.prod), corretora: corretora(mv.inst), quantidade: mv.qtd, preco: mv.pu, valor: mv.valor });

  const rfRows = {};
  for (const mv of mov) {
    const t = ticker(mv.prod), tp = mv.tipo, d = mv.data, prod = mv.prod, iso = isoOf(d);
    if (isRF(prod)) {
      const code = prod.split(' - ')[1].trim();
      if (INCOME.has(tp) && mv.valor) { flows.push([d, -mv.valor]); addOp(mv, 'Rendimento'); }
      else (rfRows[code] = rfRows[code] || []).push(mv);
      continue;
    }
    if (prod.startsWith('Tesouro')) {
      if (tp === 'Compra') { flows.push([d, mv.valor]); addOp(mv, 'Compra'); }
      else if (['Venda', 'Resgate', 'VENCIMENTO'].includes(tp)) { flows.push([d, -mv.valor]); addOp(mv, tp === 'Venda' ? 'Venda' : 'Vencimento'); }
      else if (tp === 'Juros') { flows.push([d, -mv.valor]); addOp(mv, 'Juros'); }
      else if (tp === 'Cobrança de Taxa Semestral') addOp(mv, 'Taxa');
      continue;
    }
    if (tp === 'Transferência - Liquidação' && mv.valor) {
      const b = baseTicker(t), s = mv.es === 'Credito' ? 1 : -1;
      flows.push([d, s * mv.valor]); lastpx[b] = mv.pu; addOp(mv, s > 0 ? 'Compra' : 'Venda'); continue;
    }
    if (tp === 'Direitos de Subscrição - Exercido') {
      const b = baseTicker(t), v = mv.valor ? mv.valor : mv.qtd * (eqPrice(b, d, lastpx) || 10);
      flows.push([d, v]); addOp({ ...mv, valor: v }, 'Subscrição'); continue;
    }
    if (INCOME.has(tp) || tp === 'Resgate') { if (mv.valor) { flows.push([d, -mv.valor]); addOp(mv, tp !== 'Resgate' ? 'Rendimento' : 'Resgate em dinheiro'); } continue; }
    if (['Incorporação', 'Cisão', 'Atualização'].includes(tp) && mv.es === 'Credito') {
      if (IGNORE_CREDIT.has(iso + '|' + t)) continue;
      if (!MERGE_FROM[iso + '|' + t]) log.push(`${iso} ${tp} ${t} +${mv.qtd} sem contrapartida (verificar)`);
    }
  }

  // renda fixa: lotes interpolados entre a entrada e a saída
  const posRf = {}; for (const r of pos['Renda Fixa'] || []) posRf[r['Código']] = r;
  const lots = [];
  const OVERRIDE_EXIT = {}; for (const [k, [d, v]] of Object.entries(AJ.saidas_reais || {})) OVERRIDE_EXIT[k] = [fromIso(d), +v];
  const FREEZE = {}; for (const [k, d] of Object.entries(AJ.congelar_rendimento_em || {})) FREEZE[k] = fromIso(d);
  const COTA0 = AJ.valor_cota_entrada || {};
  for (const [code, rows] of Object.entries(rfRows)) {
    const buys = rows.filter(r => ['COMPRA / VENDA', 'APLICAÇÃO'].includes(r.tipo) && r.es === 'Credito');
    const outs = rows.filter(r => ['RESGATE ANTECIPADO', 'RESGATE ANTECIPADO/', 'VENCIMENTO', 'RETIRADA DE CUSTÓDIA'].includes(r.tipo));
    const prod = rows[0].prod, cur = posRf[code];
    let t0, v0;
    if (buys.length) { t0 = buys[0].data; v0 = buys.reduce((s, b) => s + b.valor, 0); }
    else if (outs.length && outs[0].pu && outs[0].pu > 1.0001 && code.startsWith('CDB')) {
      // sem registro de entrada: estima pela variação do PU contra o CDI
      const pu = outs[0].pu, tr = outs[0].data;
      t0 = Math.min(dates[0], tr);
      for (let k = 1; k < 3000; k++) { const c = tr - k; if (cdiAt(tr) / cdiAt(c) >= pu) { t0 = c; break; } }
      v0 = outs.reduce((s, o) => s + o.qtd, 0) + (cur ? cur['Quantidade'] : 0);
      log.push(`${code}: entrada estimada em ${isoOf(t0)} (PU ${pu.toFixed(4)} em ${isoOf(tr)}), ${brl(v0)}`);
    } else if (cur) {
      t0 = code.startsWith('CDB') ? D(cur['Data de Emissão']) : null;
      v0 = cur['Quantidade'] * (code.startsWith('CDB') ? 1.0 : +(COTA0[code] ?? 10));
      if (t0 == null) { const inc = mov.filter(m => m.prod.includes(code) && INCOME.has(m.tipo)); t0 = inc.length ? inc[0].data - 30 : dates[0]; }
      log.push(`${code}: entrada estimada em ${isoOf(t0)}, ${brl(v0)}`);
    } else { log.push(`${code}: sem dados suficientes, ignorado`); continue; }
    flows.push([t0, v0]);
    ops.push({ data: isoOf(t0), tipo: 'Aplicação', chave: code, estimado: !buys.length, ativo: prod.slice(0, 60), classe: classe(prod), corretora: corretora(rows[0].inst), quantidade: null, preco: null, valor: round(v0, 2) });
    const held = cur ? cur['Quantidade'] : 0;
    const totQty = (outs.reduce((s, o) => s + (o.qtd || 0), 0) + held) || 1;
    for (let o of outs) {
      const frac = (o.qtd || 0) / totQty; let v1;
      if (OVERRIDE_EXIT[code]) { const [od, val] = OVERRIDE_EXIT[code]; v1 = val; o = { ...o, data: od }; log.push(`${code}: saída corrigida com valor real ${brl(v1)} em ${isoOf(od)}`); }
      else if (o.valor) v1 = o.valor;
      else { const tend = FREEZE[code] != null ? Math.min(o.data, FREEZE[code]) : o.data; v1 = v0 * frac * cdiAt(tend) / cdiAt(t0); log.push(`${code}: saída ${o.tipo} em ${isoOf(o.data)} sem valor na B3; estimado ${brl(v1)} pelo CDI`); }
      lots.push([t0, v0 * frac, o.data, v1]);
      flows.push([o.data, -v1]);
      ops.push({ data: isoOf(o.data), tipo: o.tipo.includes('RESGATE') ? 'Resgate' : 'Vencimento', chave: code, custo: round(v0 * frac, 2), ativo: prod.slice(0, 60), classe: classe(prod), corretora: corretora(o.inst), quantidade: o.qtd, preco: o.pu, valor: round(v1, 2) });
    }
    if (held) { lots.push([t0, v0 * held / totQty, TODAY, typeof cur['Valor Atualizado CURVA'] === 'number' ? cur['Valor Atualizado CURVA'] : cur['Valor Atualizado MTM']]); cur._usado = true; }
  }
  for (const [code, cur] of Object.entries(posRf)) {
    if (cur._usado) continue;
    const t0 = D(cur['Data de Emissão']), v0 = cur['Quantidade'] * 1.0;
    lots.push([t0, v0, TODAY, cur['Valor Atualizado CURVA']]); flows.push([t0, v0]); log.push(`${code}: só na posição; entrada estimada em ${isoOf(t0)}, ${brl(v0)}`);
  }
  const lotValue = d => { let tot = 0; for (const [t0, v0, t1, v1] of lots) if ((t0 <= d && d < t1) || (d === t1 && t1 === TODAY)) tot += v0 * (v1 / v0) ** ((d - t0) / Math.max(1, t1 - t0)); return tot; };

  // quantidades por data (replay dos eventos)
  const events = [], corp = [];
  const ev = (d, k, delta) => events.push([d, k, delta]);
  for (const mv of mov) {
    const t = ticker(mv.prod), tp = mv.tipo, d = mv.data, prod = mv.prod, iso = isoOf(d);
    if (isRF(prod)) continue;
    if (prod.startsWith('Tesouro')) { if (tp === 'Compra') ev(d, prod, mv.qtd); else if (['Venda', 'Resgate', 'VENCIMENTO'].includes(tp)) ev(d, prod, -mv.qtd); continue; }
    if (tp === 'Transferência - Liquidação' && mv.valor) ev(d, baseTicker(t), (mv.es === 'Credito' ? 1 : -1) * mv.qtd);
    else if (tp === 'Direitos de Subscrição - Exercido') ev(d, baseTicker(t), mv.qtd);
    else if (tp === 'Desdobro') { ev(d, t, mv.qtd); corp.push([d, 'split', t, null, mv.qtd]); }
    else if (['Incorporação', 'Cisão', 'Atualização'].includes(tp) && mv.es === 'Credito' && !IGNORE_CREDIT.has(iso + '|' + t)) {
      const old = MERGE_FROM[iso + '|' + t];
      if (old) events.push([d, old, 'zero']);
      ev(d, baseTicker(t), mv.qtd); corp.push([d, old ? 'merge' : 'split', baseTicker(t), old || null, mv.qtd]);
    } else if (tp === 'Fração em Ativos') { events.push([d, baseTicker(t), mv.qtd ? -mv.qtd : 'floor']); corp.push([d, 'fracao', baseTicker(t), null, mv.qtd]); }
  }
  events.sort((a, b) => a[0] - b[0]);

  const patr = [], comp = [], q = new Map(), pxFallback = {}, tradePx = new Map(), missing = new Set();
  for (const mv of mov) if (mv.tipo === 'Transferência - Liquidação' && mv.pu) { const k = baseTicker(ticker(mv.prod)); if (!tradePx.has(k)) tradePx.set(k, []); tradePx.get(k).push([mv.data, mv.pu]); }
  let ei = 0;
  for (const d of dates) {
    for (; ei < events.length && events[ei][0] <= d; ei++) { const [, k, delta] = events[ei]; const c = q.get(k) || 0; q.set(k, delta === 'zero' ? 0 : delta === 'floor' ? Math.trunc(c + 1e-9) : c + delta); }
    for (const [k, lst] of tradePx) for (const [td, p] of lst) if (td <= d) pxFallback[k] = p;
    let vEq = 0, vTd = 0;
    for (const [k, n] of q) {
      if (Math.abs(n) < 1e-6) continue;
      if (k.startsWith('Tesouro')) vTd += n * (tesPrice(k, d) || 0);
      else { let p = eqPrice(k, d, pxFallback); if (p == null) { missing.add(k); p = 0; } if (!series[k + '.SA']) missing.add(k); vEq += n * p; }
    }
    const vRf = lotValue(d);
    patr.push(round(vEq + vTd + vRf, 2)); comp.push([d, vEq, vTd, vRf]);
  }

  // conferência com a posição atual
  const finalQ = {}; for (const [k, v] of q) if (Math.abs(v) > 1e-6) finalQ[k] = v;
  const posQ = {};
  for (const r of pos['Fundo de Investimento'] || []) posQ[r['Código de Negociação']] = r['Quantidade'];
  for (const r of pos['Tesouro Direto'] || []) posQ[r['Produto']] = r['Quantidade'];
  for (const [sh, rows] of Object.entries(pos)) { if (['Fundo de Investimento', 'Tesouro Direto', 'Renda Fixa'].includes(sh)) continue; for (const r of rows) posQ[r['Código de Negociação'] || r['Produto']] = r['Quantidade']; }
  const chk = [];
  for (const k of [...new Set([...Object.keys(finalQ), ...Object.keys(posQ)])].sort()) { const a = round(finalQ[k] || 0, 4), b = posQ[k] || 0; if (Math.abs(a - b) > 1e-3) chk.push(`  DIFERENÇA ${k}: reconstruído ${a} x B3 ${b}`); }
  let posTotal = 0;
  for (const rows of Object.values(pos)) for (const r of rows) for (const col of ['Valor Atualizado', 'Valor Atualizado CURVA', 'Valor Atualizado MTM']) if (typeof r[col] === 'number') { posTotal += r[col]; break; }

  // índices de referência: fins de mês desde 5 meses antes da primeira operação + datas da carteira
  const bset = new Set(dates);
  { let [y, m] = ymdOf(first); if (m > 5) m -= 5; else { y--; m += 7; }
    for (; ; ) { const e = monthEnd(y, m); if (e > dates[dates.length - 1]) break; bset.add(e); if (++m > 12) { m = 1; y++; } } }
  const bdates = [...bset].sort((a, b) => a - b);
  const ser = sym => { const s = series[sym] || [], out = []; for (const d of bdates) { const i = lastLE(s, d); if (i >= 0) out.push({ data: isoOf(d), valor: round(s[i][1], 4) }); } return out; };
  const mi = {}; bcb.meses.forEach((m, i) => mi[m] = i);
  const bcbser = key => bdates.filter(d => ym(d) in mi).map(d => ({ data: isoOf(d), valor: round(bcb[key][mi[ym(d)]], 6) }));
  const ifixSer = () => { if (!inp.ifix) return ser('XFIX11.SA'); const pts = inp.ifix.pontos.map(([d, v]) => [fromIso(d), v]).sort((a, b) => a[0] - b[0]); const out = []; for (const d of bdates) { const i = lastLE(pts, d); if (i >= 0) out.push({ data: isoOf(d), valor: pts[i][1] }); } return out; };
  const usd = bcbser('PTAX'), usdMap = {}; for (const x of usd) usdMap[x.data] = x.valor;
  const spx = ser('^GSPC').filter(x => x.data in usdMap).map(x => ({ data: x.data, valor: round(x.valor * usdMap[x.data], 2) }));
  const bench = { CDI: bcbser('CDI_indice'), IPCA: bcb.IPCA_indice ? bcbser('IPCA_indice') : [], IFIX: ifixSer(), IBOV: ser('^BVSP'), USD: usd, SP500: spx };

  // alocação atual
  const aloc = new Map(), addA = (k, v) => aloc.set(k, (aloc.get(k) || 0) + v);
  for (const r of pos['Tesouro Direto'] || []) addA('Tesouro Direto', r['Valor Atualizado']);
  for (const r of pos['Fundo de Investimento'] || []) addA('FII', r['Valor Atualizado']);
  for (const r of pos['Renda Fixa'] || []) addA(r['Produto'].startsWith('CFF') ? 'Fundo fechado' : 'Renda fixa privada', typeof r['Valor Atualizado CURVA'] === 'number' ? r['Valor Atualizado CURVA'] : 0);
  for (const [sh, rows] of Object.entries(pos)) { if (['Tesouro Direto', 'Fundo de Investimento', 'Renda Fixa'].includes(sh)) continue; for (const r of rows) if (typeof r['Valor Atualizado'] === 'number') addA(sh, r['Valor Atualizado']); }

  // posição atual detalhada
  const posicao = [];
  for (const r of pos['Tesouro Direto'] || []) posicao.push({ classe: 'Tesouro Direto', chave: r['Produto'], ativo: r['Produto'], nome: r['Indexador'], corretora: corretora(r['Instituição']), quantidade: r['Quantidade'],
    preco: r['Quantidade'] ? round(r['Valor Atualizado'] / r['Quantidade'], 2) : null, valor: r['Valor Atualizado'], aplicado: num(r['Valor Aplicado']), vencimento: r['Vencimento'] });
  for (const r of pos['Fundo de Investimento'] || []) { const t = r['Código de Negociação'], p = String(r['Produto']), i = p.indexOf(' - ');
    posicao.push({ classe: classe(t), chave: t, ativo: t, nome: title(i >= 0 ? p.slice(i + 3) : p), corretora: corretora(r['Instituição']), quantidade: r['Quantidade'], preco: num(r['Preço de Fechamento']), valor: r['Valor Atualizado'], aplicado: null, vencimento: null }); }
  for (const r of pos['Renda Fixa'] || []) {
    const cff = r['Produto'].startsWith('CFF');
    const v = num(r['Valor Atualizado CURVA']) || num(r['Valor Atualizado MTM']) || 0, pu = num(r['Preço Atualizado CURVA']) || num(r['Preço Atualizado MTM']);
    posicao.push({ classe: cff ? 'Fundo fechado' : 'Renda fixa privada', chave: r['Código'], ativo: cff ? (NOMES[r['Código']] ?? r['Código']) : r['Produto'].split(' - ')[0] + ' ' + r['Código'],
      nome: cff ? title(r['Emissor']) : `${title(r['Emissor'])} · ${r['Indexador']}`, corretora: corretora(r['Instituição']), quantidade: r['Quantidade'], preco: pu, valor: v, aplicado: null, vencimento: cff ? null : r['Vencimento'] });
  }
  for (const [sh, rows] of Object.entries(pos)) { if (['Tesouro Direto', 'Fundo de Investimento', 'Renda Fixa'].includes(sh)) continue;
    for (const r of rows) { const t = String(r['Código de Negociação'] || r['Produto']);
      posicao.push({ classe: sh, chave: t, ativo: t, nome: title(r['Produto'] ?? ''), corretora: corretora(r['Instituição']), quantidade: r['Quantidade'] ?? null, preco: num(r['Preço de Fechamento']), valor: num(r['Valor Atualizado']) || 0, aplicado: null, vencimento: null }); } }
  posicao.sort((a, b) => (b.valor || 0) - (a.valor || 0));

  // razão por ativo: preço médio, resultado realizado e em aberto
  const nomes = {};
  for (const mv of mov) { const k = chaveOf(mv.prod), parts = mv.prod.split(' - '); if (!(k in nomes) || parts[parts.length - 1].length > nomes[k].length) nomes[k] = parts.length > 1 ? title(parts[parts.length - 1].trim()) : mv.prod; }
  const L = new Map(), led = k => { if (!L.has(k)) L.set(k, { q: 0, custo: 0, investido: 0, recebido: 0, proventos: 0, realizado: 0, estimado: false, primeira: null, ultima: null }); return L.get(k); };
  const seq = ops.map(o => [o.data, 0, 'op', o]).concat(corp.map(([d, ...c]) => [isoOf(d), 1, 'corp', c]));
  seq.sort((a, b) => a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a[1] - b[1]);
  const BUY = new Set(['Compra', 'Subscrição', 'Aplicação']), SELL = new Set(['Venda', 'Vencimento', 'Resgate']), INC = new Set(['Rendimento', 'Juros', 'Resgate em dinheiro']);
  for (const [d, , kind, x] of seq) {
    if (kind === 'corp') {
      const [typ, k, old, qq] = x, a = led(k);
      if (typ === 'split') a.q += qq || 0;
      else if (typ === 'merge') { const o = led(old); for (const f of ['custo', 'investido', 'recebido', 'proventos', 'realizado']) { a[f] += o[f]; o[f] = 0; } a.q += qq || 0; o.q = 0; o.incorporado_em = k;
        const ps = [a.primeira, o.primeira].filter(Boolean); a.primeira = ps.length ? ps.sort()[0] : null; }
      else if (typ === 'fracao') { const novo = qq ? a.q - qq : Math.trunc(a.q + 1e-9); if (a.q > 0) a.custo *= Math.max(novo, 0) / a.q; a.q = Math.max(novo, 0); }
      continue;
    }
    const o = x, a = led(o.chave), v = o.valor || 0, qq = o.quantidade || 0;
    a.primeira = a.primeira || d; a.ultima = d; a.ativo = a.ativo || o.ativo; a.classe = o.classe;
    const rf = o.classe === 'Renda fixa privada' || o.classe === 'Fundo fechado';
    if (BUY.has(o.tipo)) { a.investido += v; a.custo += v; a.q += rf ? 0 : qq; if (o.estimado) a.estimado = true; }
    else if (SELL.has(o.tipo)) {
      a.recebido += v; let c;
      if ('custo' in o) c = o.custo;
      else { const pm = a.q > 1e-9 ? a.custo / a.q : 0; c = pm * qq; o.preco_medio = round(pm, 4); a.q -= qq; }
      if (a.custo > 0) c = Math.min(c, a.custo);
      a.custo -= c; a.realizado += v - c; o.custo = round(c, 2); o.resultado = round(v - c, 2);
    } else if (INC.has(o.tipo)) a.proventos += v;
    else if (o.tipo === 'Taxa') a.proventos -= v;
  }
  const alias = {}; for (const [k, a] of L) if (a.incorporado_em) alias[k] = a.incorporado_em;
  const resolve = k => { const seen = new Set(); while (k in alias && !seen.has(k)) { seen.add(k); k = alias[k]; } return k; };
  for (const o of ops) if (o.chave in alias) { o.ativo_original = o.ativo; o.chave = resolve(o.chave); }
  const posmap = {}; for (const p of posicao) posmap[p.chave] = p;
  const ativos = [];
  for (const [k, a] of L) {
    if (a.incorporado_em || (!a.investido && !a.proventos && !(k in posmap))) continue;
    const p = posmap[k], va = p ? p.valor : 0, aberto = p ? va - a.custo : 0, tot = a.realizado + a.proventos + aberto;
    let disp = p ? p.ativo : (!['Renda fixa privada', 'Fundo fechado'].includes(a.classe) ? k : (a.ativo ?? k));
    if (starts(disp, 'CDB - ', 'LCA - ')) disp = disp.split(' - ')[0] + ' ' + k;
    if (k in NOMES) disp = NOMES[k];
    ativos.push({ chave: k, ativo: disp, nome: p ? p.nome : (nomes[k] ?? ''), classe: p ? p.classe : (a.classe ?? ''), em_carteira: !!p, quantidade: p ? p.quantidade : 0, custo_atual: p ? round(a.custo, 2) : 0,
      preco_medio: p && a.q > 1e-9 ? round(a.custo / a.q, 4) : null, valor_atual: round(va, 2), investido: round(a.investido, 2), recebido: round(a.recebido, 2), proventos: round(a.proventos, 2),
      realizado: round(a.realizado, 2), aberto: round(aberto, 2), resultado: round(tot, 2), pct: a.investido ? round(tot / a.investido, 4) : null, estimado: a.estimado,
      incorporado_em: a.incorporado_em ?? null, primeira: a.primeira, ultima: a.ultima });
  }
  ativos.sort((a, b) => a.resultado - b.resultado);

  flows.sort((a, b) => a[0] - b[0]);
  const now = inp.agora || new Date(), pad = n => String(n).padStart(2, '0');
  const carteira = {
    gerado_em: `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}T${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`,
    fonte: `B3 Área do Investidor (movimentação desde ${isoOf(first)} e posição de ${isoOf(TODAY)}); preços Yahoo Finance, Tesouro Transparente, BCB SGS, ${inp.ifix ? 'B3 (IFIX)' : 'XFIX11 (IFIX aproximado)'}`,
    patrimonio: dates.map((d, i) => ({ data: isoOf(d), valor: patr[i] })),
    fluxos: flows.map(([d, v]) => ({ data: isoOf(d), valor: round(v, 2) })),
    benchmarks: bench,
    operacoes: [...ops].sort((a, b) => a.data < b.data ? -1 : a.data > b.data ? 1 : 0),
    posicao_data: isoOf(TODAY),
    posicao, ativos,
    alocacao: [...aloc].sort((a, b) => b[1] - a[1]).map(([classe, v]) => ({ classe, valor: round(v, 2) })),
  };
  const conferencia = [`Patrimônio reconstruído em ${isoOf(dates[dates.length - 1])}: ${brl(patr[patr.length - 1])}`, `Patrimônio segundo a posição da B3: ${brl(posTotal)}`,
    `Fluxos líquidos totais: ${brl(flows.reduce((s, f) => s + f[1], 0))}`, `Ativos sem série de preço (usado último preço negociado): ${[...missing].sort().join(', ') || 'nenhum'}`,
    'Quantidades que não batem com a posição da B3:', ...(chk.length ? chk : ['  nenhuma']), 'Observações:', ...log.map(l => '  ' + l)].join('\n') + '\n';
  return { carteira, conferencia, diferencas: chk.length, componentes: comp.map(([d, a, b, c]) => [isoOf(d), a, b, c]) };
}

// ---------- séries públicas de mercado ----------
const sleep = ms => new Promise(r => setTimeout(r, ms));
/** Baixa os fechamentos diários do Yahoo. base: URL até /chart/ (no site, o proxy /api/yahoo/). */
async function fetchYahoo(symbols, startDay, { base, headers = {}, onProgress = () => {} } = {}) {
  const p1 = startDay * 86400, p2 = Math.floor(Date.now() / 1000), out = {}, falhas = [];
  let i = 0;
  const worker = async () => { while (i < symbols.length) { const sym = symbols[i++];
    try {
      const r = await fetch(`${base}${encodeURIComponent(sym)}?interval=1d&period1=${p1}&period2=${p2}&events=split`, { headers });
      const res = r.ok && (await r.json()).chart?.result?.[0];
      if (res && res.timestamp) out[sym] = { t: res.timestamp, c: res.indicators.quote[0].close, ev: { splits: res.events?.splits || {} } }; else falhas.push(sym);
    } catch (e) { falhas.push(sym); }
    onProgress(Object.keys(out).length + falhas.length, symbols.length); await sleep(150); } };
  await Promise.all([worker(), worker(), worker()]);
  return { px: out, falhas };
}
/** CDI (12), IPCA (433) e PTAX (1) do SGS do Banco Central, agregados por mês. Índices começam em 1 no início do primeiro mês. */
async function fetchBcb(startDay, { base = 'https://api.bcb.gov.br/dados/serie/bcdata.sgs.' } = {}) {
  const br = n => { const [y, m, d] = ymdOf(n); return `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${y}`; };
  const [y0, m0] = ymdOf(startDay), s0 = ymd(y0, m0, 1), n = new Date(), today = ymd(n.getFullYear(), n.getMonth() + 1, n.getDate());
  const get = async code => { const out = []; for (let a = s0; a <= today; a += 3600) { const r = await fetch(`${base}${code}/dados?formato=json&dataInicial=${br(a)}&dataFinal=${br(Math.min(a + 3599, today))}`); if (!r.ok) throw new Error(`Banco Central respondeu ${r.status} na série ${code}`); out.push(...(await r.json())); } return out.map(x => [D(x.data), +x.valor]); };
  const [cdi, ipca, ptax] = [await get(12), await get(433), await get(1)];
  const meses = []; for (let [y, m] = [y0, m0]; ymd(y, m, 1) <= today; m === 12 ? (m = 1, y++) : m++) meses.push(`${y}-${String(m).padStart(2, '0')}`);
  const lastBy = rows => { const o = {}; for (const [d, v] of rows) o[ym(d)] = v; return o; };
  let acc = 1; const cdiBy = {}; for (const [d, v] of cdi) { acc *= 1 + v / 100; cdiBy[ym(d)] = acc; }
  acc = 1; const ipcaBy = {}; for (const [d, v] of ipca) { acc *= 1 + v / 100; ipcaBy[ym(d)] = acc; }
  const ptaxBy = lastBy(ptax), fill = by => { let last = null; return meses.map(m => (last = by[m] ?? last)); };
  return { meses, CDI_indice: fill(cdiBy).map(v => v ?? 1), IPCA_indice: fill(ipcaBy).map(v => v ?? 1), PTAX: fill(ptaxBy) };
}

/** Caminho completo do navegador: arquivos da B3 → carteira. */
async function fromFiles({ movBufs, posBuf, posName, ajustes, yahooBase = '/api/yahoo/', tesouroUrl = '/api/tesouro.csv', onStep = () => {} }) {
  onStep('Lendo os extratos');
  const movRows = mergeMov(await Promise.all(movBufs.map(readXlsx))), pos = await readXlsx(posBuf);
  if (!movRows.length) throw new Error('não achei linhas na movimentação. Confira se é o extrato de Movimentação em Excel.');
  const start = ymd(...ymdOf(firstDate(movRows)).slice(0, 2), 1) - 183;
  const syms = yahooSymbols(movRows);
  onStep(`Baixando cotações de ${syms.length} ativos e índices`);
  const [{ px, falhas }, bcb, tesouroCsv] = await Promise.all([
    fetchYahoo(syms, start, { base: yahooBase, onProgress: (a, b) => onStep(`Baixando cotações (${a} de ${b})`) }),
    fetchBcb(start),
    fetch(tesouroUrl).then(async r => { if (!r.ok) throw new Error('não consegui baixar os preços do Tesouro'); return new TextDecoder('latin1').decode(await r.arrayBuffer()); }),
  ]);
  onStep('Calculando');
  const res = build({ movRows, pos, posName, px, bcb, tesouroCsv, ajustes });
  if (falhas.length) res.conferencia += `Sem cotação no Yahoo (usado último preço negociado): ${falhas.join(', ')}\n`;
  return res;
}

const api = { build, readXlsx, mergeMov, yahooSymbols, fetchYahoo, fetchBcb, fromFiles, firstDate, _t: { title, D, ymd, isoOf, monthEnd, lastLE } };

// ---------- linha de comando ----------
async function cli() {
  const fs = require('fs'), path = require('path');
  const args = process.argv.slice(2), offline = args.includes('--mercado'), dir = path.resolve(args.find(a => !a.startsWith('--')) || '.');
  const P = (...a) => path.join(dir, ...a), ls = (sub, re) => fs.existsSync(P(sub)) ? fs.readdirSync(P(sub)).filter(f => re.test(f)).sort() : [];
  const movF = ls('b3-raw', /^movimentacao-.*\.xlsx$/), posF = ls('b3-raw', /^posicao-.*\.xlsx$/);
  if (!movF.length || !posF.length) { console.error(`Coloque os extratos em ${P('b3-raw')}: movimentacao-AAAA-MM-DD.xlsx (um ou mais) e posicao-AAAA-MM-DD.xlsx`); process.exit(1); }
  const posName = posF[posF.length - 1];
  const ajustes = fs.existsSync(P('manual', 'ajustes.json')) ? JSON.parse(fs.readFileSync(P('manual', 'ajustes.json'), 'utf8')) : {};
  const movRows = mergeMov(await Promise.all(movF.map(f => readXlsx(fs.readFileSync(P('b3-raw', f)))))), pos = await readXlsx(fs.readFileSync(P('b3-raw', posName)));
  let px, bcb, tesouroCsv, ifix, extra = '';
  if (offline) {
    const last = re => { const f = ls('mercado', re); if (!f.length) throw new Error(`faltou mercado/ ${re}`); return P('mercado', f[f.length - 1]); };
    px = JSON.parse(fs.readFileSync(last(/^precos-yahoo-.*\.json$/), 'utf8')); bcb = JSON.parse(fs.readFileSync(last(/^bcb-mensal\.json$/), 'utf8'));
    tesouroCsv = fs.readFileSync(last(/^PrecoTaxaTesouroDireto.*\.csv$/), 'latin1');
    if (fs.existsSync(P('mercado', 'ifix-b3-mensal.json'))) ifix = JSON.parse(fs.readFileSync(P('mercado', 'ifix-b3-mensal.json'), 'utf8'));
  } else {
    const start = ymd(...ymdOf(firstDate(movRows)).slice(0, 2), 1) - 183, syms = yahooSymbols(movRows);
    console.log(`Baixando cotações de ${syms.length} símbolos, CDI/IPCA/PTAX e preços do Tesouro…`);
    const y = await fetchYahoo(syms, start, { base: 'https://query1.finance.yahoo.com/v8/finance/chart/', headers: { 'User-Agent': 'Mozilla/5.0' } });
    px = y.px; if (y.falhas.length) extra = `Sem cotação no Yahoo (usado último preço negociado): ${y.falhas.join(', ')}\n`;
    bcb = await fetchBcb(start);
    const r = await fetch('https://www.tesourotransparente.gov.br/ckan/dataset/df56aa42-484a-4a59-8184-7676580c81e3/resource/796d2059-14e9-44e3-80c9-2d9e30b405c1/download/PrecoTaxaTesouroDireto.csv');
    tesouroCsv = Buffer.from(await r.arrayBuffer()).toString('latin1');
  }
  const res = build({ movRows, pos, posName, px, bcb, tesouroCsv, ifix, ajustes });
  fs.mkdirSync(P('dados'), { recursive: true });
  fs.writeFileSync(P('dados', 'carteira.json'), JSON.stringify(res.carteira));
  fs.writeFileSync(P('dados', 'conferencia.txt'), res.conferencia + extra);
  console.log(res.conferencia + extra + `\nGerado: ${P('dados', 'carteira.json')}`);
}

if (typeof module === 'object' && module.exports) { module.exports = api; if (require.main === module) cli().catch(e => { console.error('Erro:', e.message); process.exit(1); }); }
else root.RaioX = api;
})(typeof self !== 'undefined' ? self : this);
