/**
 * Minhas finanças — versão ligada à planilha do Google.
 * Cole este arquivo inteiro em Extensões → Apps Script (no lugar do Código.gs)
 * e implante como App da Web. Os dados ficam nas abas desta planilha.
 */

function doGet() {
  prepararAbas_();
  return HtmlService.createHtmlOutput(PAGINA)
    .setTitle('Minhas finanças')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes');
}

const ABAS = {
  tx: { nome: 'Lançamentos', cab: ['id', 'Mês', 'Tipo', 'Categoria', 'Forma', 'Fixa ou variável', 'Valor', 'Descrição', 'Parcela', 'Total de parcelas', 'Grupo', 'Registrado em'] },
  g:  { nome: 'Metas', cab: ['id', 'Nome', 'Valor da meta', 'Guardar por mês', 'Prazo', 'Criada em'] },
  d:  { nome: 'Movimentos das metas', cab: ['id', 'Meta id', 'Meta', 'Data', 'Valor', 'Conta ou dinheiro', 'Observação'] },
};
const TIPO = { in: 'Entrada', out: 'Saída', inv: 'Investimento' };
const TIPO_R = { 'Entrada': 'in', 'Saída': 'out', 'Investimento': 'inv' };
const BRL = '"R$" #,##0.00';

function aba_(k) {
  const ss = SpreadsheetApp.getActive();
  const a = ABAS[k];
  let s = ss.getSheetByName(a.nome);
  if (!s) {
    s = ss.insertSheet(a.nome);
    s.getRange(1, 1, 1, a.cab.length).setValues([a.cab])
      .setFontWeight('bold').setBackground('#1d2433').setFontColor('#ffffff');
    s.setFrozenRows(1);
    s.hideColumns(1);
    if (k === 'tx') {
      s.getRange('B:B').setNumberFormat('mm/yyyy');
      s.getRange('G:G').setNumberFormat(BRL);
      s.getRange('L:L').setNumberFormat('dd/mm/yyyy hh:mm');
      s.hideColumns(11);
    } else if (k === 'g') {
      s.getRange('C:D').setNumberFormat(BRL);
      s.getRange('E:E').setNumberFormat('mm/yyyy');
      s.getRange('F:F').setNumberFormat('dd/mm/yyyy');
    } else {
      s.hideColumns(2);
      s.getRange('D:D').setNumberFormat('dd/mm/yyyy hh:mm');
      s.getRange('E:E').setNumberFormat(BRL);
    }
    s.autoResizeColumns(2, a.cab.length - 1);
  }
  return s;
}

function prepararAbas_() {
  ['tx', 'g', 'd'].forEach(aba_);
  const ss = SpreadsheetApp.getActive();
  ['Página1', 'Sheet1', 'Planilha1'].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}

function linhas_(k) {
  const s = aba_(k), n = s.getLastRow(), c = ABAS[k].cab.length;
  return n < 2 ? [] : s.getRange(2, 1, n - 1, c).getValues();
}

const mesData_ = (y, m) => new Date(y, m, 15, 12);
const ms_ = v => v instanceof Date ? v.getTime() : (Number(v) || Date.now());

/* ---------- leitura ---------- */
function api_load() {
  // Lançamentos digitados direto na planilha ganham um id aqui.
  const s = aba_('tx');
  const L = linhas_('tx');
  const tx = [];
  L.forEach(function (r, i) {
    const kind = TIPO_R[r[2]];
    const amount = Number(r[6]);
    if (!kind || !(amount > 0) || !(r[1] instanceof Date)) return;
    if (!r[0]) { r[0] = Utilities.getUuid(); s.getRange(i + 2, 1).setValue(r[0]); }
    const t = { id: String(r[0]), kind: kind, cat: String(r[3] || ''), amount: amount, desc: String(r[7] || ''),
      y: r[1].getFullYear(), m: r[1].getMonth(), ts: ms_(r[11]) };
    if (r[4] === 'Conta') t.method = 'conta';
    if (r[4] === 'Dinheiro') t.method = 'dinheiro';
    if (r[5] === 'Fixa') t.fix = true;
    if (r[5] === 'Variável') t.fix = false;
    if (r[10]) { t.group = String(r[10]); t.pCur = Number(r[8]) || 1; t.pTot = Number(r[9]) || 1; }
    tx.push(t);
  });
  const deps = {};
  linhas_('d').forEach(function (r) {
    if (!r[1] || !Number(r[4])) return;
    (deps[r[1]] = deps[r[1]] || []).push({ id: String(r[0]), amount: Number(r[4]), ts: ms_(r[3]),
      method: r[5] === 'Dinheiro' ? 'dinheiro' : 'conta', note: String(r[6] || '') });
  });
  const metas = linhas_('g').filter(r => r[0] && r[1] && Number(r[2]) > 0).map(function (r) {
    return { id: String(r[0]), name: String(r[1]), target: Number(r[2]), plan: Number(r[3]) || 0,
      dl: r[4] instanceof Date ? r[4].getFullYear() * 12 + r[4].getMonth() : null,
      created: ms_(r[5]), deps: deps[r[0]] || [] };
  });
  return { tx: tx, metas: metas };
}

/* ---------- escrita ---------- */
function comTrava_(f) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return f(); } finally { l.releaseLock(); }
}

function linhaTx_(t) {
  return [t.id, mesData_(t.y, t.m), TIPO[t.kind] || '', t.cat || '',
    t.kind === 'inv' ? '' : (t.method === 'dinheiro' ? 'Dinheiro' : 'Conta'),
    t.kind === 'out' ? (t.fix ? 'Fixa' : 'Variável') : '',
    Number(t.amount) || 0, t.desc || '', t.pCur || '', t.pTot || '', t.group || '', new Date(t.ts || Date.now())];
}

function gravar_(k, ids, linhas) {
  const s = aba_(k), c = ABAS[k].cab.length, n = s.getLastRow();
  const atuais = n < 2 ? [] : s.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0]));
  const novas = [];
  ids.forEach(function (id, i) {
    const p = atuais.indexOf(id);
    if (p >= 0) s.getRange(p + 2, 1, 1, c).setValues([linhas[i]]);
    else novas.push(linhas[i]);
  });
  if (novas.length) s.getRange(s.getLastRow() + 1, 1, novas.length, c).setValues(novas);
}

function apagar_(k, col, valores) {
  const s = aba_(k), n = s.getLastRow();
  if (n < 2) return;
  const set = {};
  valores.forEach(v => set[String(v)] = 1);
  const vals = s.getRange(2, col, n - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (set[String(vals[i][0])]) s.deleteRow(i + 2);
}

function api_putTx(lista) {
  return comTrava_(function () {
    gravar_('tx', lista.map(t => String(t.id)), lista.map(linhaTx_));
    return true;
  });
}

function api_delTx(ids) {
  return comTrava_(function () { apagar_('tx', 1, ids); return true; });
}

function api_putGoal(g) {
  return comTrava_(function () {
    const prazo = Number.isInteger(g.dl) ? mesData_(Math.floor(g.dl / 12), g.dl % 12) : '';
    gravar_('g', [String(g.id)], [[g.id, g.name, Number(g.target) || 0, Number(g.plan) || '', prazo, new Date(g.created || Date.now())]]);
    apagar_('d', 2, [g.id]);
    const deps = (g.deps || []).map(d => [d.id, g.id, g.name, new Date(d.ts || Date.now()), Number(d.amount) || 0,
      d.method === 'dinheiro' ? 'Dinheiro' : 'Conta', d.note || '']);
    if (deps.length) { const s = aba_('d'); s.getRange(s.getLastRow() + 1, 1, deps.length, 7).setValues(deps); }
    return true;
  });
}

function api_delGoal(id) {
  return comTrava_(function () { apagar_('g', 1, [id]); apagar_('d', 2, [id]); return true; });
}
