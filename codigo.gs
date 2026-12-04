// ===== Planilha Simples / Presumido: servidor (Apps Script) =====
const IGNORAR = ['Geral', 'Controle', 'NFCe', 'Obs', 'MODELO'];
const IGN_UP = IGNORAR.map(s => s.toUpperCase());
const MESES = ['JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO',
  'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO'];
const LINHA_JAN = 5;   // janeiro está na linha 5 de cada aba de empresa
const MAX_COLS = 30;   // lê até a coluna AD
const TIPOS = { ent: 'num', sai: 'num', aliq: 'pct', cte: 'num', tom: 'num', pres: 'num',
  aliqs: 'pct', reinf: 'mix', pgdas: 'txt', sint: 'txt', nfce: 'num' };

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Planilha Simples / Presumido')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function planilha_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function norm_(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toUpperCase().replace(/[^A-Z0-9]/g, '');
}

// Descobre as colunas de cada aba pelos cabeçalhos (linhas 3 e 4).
// Assim funciona mesmo quando a empresa tem colunas em outra posição.
function mapa_(v) {
  const m = { aliqNf: [] };
  let fase = 'nf'; // alíquotas antes de TOM = NF-e/CTE/Recibo; depois = NFS-e
  for (let c = 1; c < v[2].length; c++) {
    const t = norm_(v[3][c] || v[2][c]);
    if (!t) continue;
    const col = c + 1;
    if (t.indexOf('ENT') === 0) m.ent = col;
    else if (t.indexOf('SAIDA') === 0) m.sai = col;
    else if (t.indexOf('RECIB') >= 0 || t.indexOf('CTE') >= 0) m.cte = col;
    else if (t.indexOf('TOM') === 0) { m.tom = col; fase = 'nfs'; }
    else if (t.indexOf('PRES') === 0) { m.pres = col; fase = 'nfs'; }
    else if (t.indexOf('ALIQ') === 0) { if (fase === 'nf') m.aliqNf.push(col); else if (!m.aliqS) m.aliqS = col; }
    else if (t.indexOf('SIMPLES') === 0) m.simples = col;
    else if (t.indexOf('REINF') === 0) m.reinf = col;
    else if (t.indexOf('PGDAS') === 0) m.pgdas = col;
    else if (t.indexOf('SINTEGRA') === 0) m.sint = col;
  }
  return m;
}

function lerMapa_(sh) {
  const nc = Math.min(MAX_COLS, sh.getMaxColumns());
  return mapa_(sh.getRange(1, 1, 4, nc).getValues());
}

// Procura a linha de uma empresa (pelo código) numa aba auxiliar
function linhaPorCod_(sh, cod, criar) {
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(cod)) return i + 1;
  if (!criar) return -1;
  sh.appendRow([cod]);
  return sh.getLastRow();
}

// ---- Aba "NFCe": saída NFC-e por empresa/mês (coluna N = "Sem NFC-e") ——
function nfce_(criar) {
  let sh = planilha_().getSheetByName('NFCe');
  if (!sh && criar) {
    sh = planilha_().insertSheet('NFCe');
    sh.appendRow(['Código'].concat(MESES.map(m => m.slice(0, 3))).concat(['Sem NFC-e']));
  }
  return sh;
}

// ---- Aba "Obs": observações editadas pelo site ——
function obs_(criar) {
  let sh = planilha_().getSheetByName('Obs');
  if (!sh && criar) {
    sh = planilha_().insertSheet('Obs');
    sh.appendRow(['Código', 'Observações']);
  }
  return sh;
}

// ---- Conversões ——
function numBR_(txt) {
  const s = String(txt).replace(/[R$\s%]/g, '');
  return s.indexOf(',') >= 0 ? Number(s.replace(/\./g, '').replace(',', '.')) : Number(s);
}

// "X" em campo de valor é aceito e grava X (não entra na soma)
function converter_(tipo, txt) {
  txt = String(txt == null ? '' : txt).trim();
  if (txt === '') return '';
  if (tipo === 'txt') return txt.toUpperCase();
  const n = numBR_(txt);
  if (isNaN(n)) {
    if (tipo === 'mix' || txt.toUpperCase() === 'X') return txt.toUpperCase();
    throw new Error('Valor inválido: ' + txt);
  }
  return tipo === 'pct' ? Math.round(n * 1e8) / 1e10 : n; // % com até 8 casas
}

// ---- Tela Geral ——
function getGeral() {
  const cache = CacheService.getScriptCache();
  const guardado = cache.get('empresas3');
  let emp = guardado ? JSON.parse(guardado) : null;
  if (!emp) {
    emp = [];
    planilha_().getSheets().forEach(sh => {
      const aba = sh.getName();
      if (IGN_UP.indexOf(aba.toUpperCase()) >= 0) return;
      if (sh.getMaxRows() < 18) return;
      const nc = Math.min(MAX_COLS, sh.getMaxColumns());
      const v = sh.getRange(1, 1, 18, nc).getDisplayValues();
      const cod = String(v[2][0]).trim();
      if (!/^\d+$/.test(cod) || String(v[4][0]).trim().toUpperCase() !== 'JANEIRO') return;
      const m = mapa_(v);
      const pega = (i, c) => c ? v[4 + i][c - 1] : '';
      emp.push({
        aba: aba, cod: cod, nome: v[0][0] || aba, cnpj: v[16][0],
        pgdas: MESES.map((_, i) => pega(i, m.pgdas)),
        sint: MESES.map((_, i) => pega(i, m.sint))
      });
    });
    emp.sort((a, b) => Number(a.cod) - Number(b.cod));
    cache.put('empresas3', JSON.stringify(emp), 300);
  }
  return { empresas: emp };
}

// ---- Tela da empresa ——
function getEmpresa(aba) {
  const sh = planilha_().getSheetByName(aba);
  const nc = Math.min(MAX_COLS, sh.getMaxColumns());
  const v = sh.getRange(1, 1, Math.min(27, sh.getMaxRows()), nc).getValues();
  const m = mapa_(v);
  const cod = String(v[2][0]).trim();

  const obs = [];
  for (let r = 19; r < v.length; r++) {
    const t = v[r].slice(0, 13).filter(x => x !== '').join('   ');
    if (t) obs.push(t);
  }

  let nfce = Array(12).fill('');
  let semNfce = false;
  const sn = nfce_(false);
  if (sn) {
    const r = linhaPorCod_(sn, cod, false);
    if (r > 0) {
      nfce = sn.getRange(r, 2, 1, 12).getValues()[0];
      semNfce = sn.getMaxColumns() >= 14 && sn.getRange(r, 14).getValue() === true;
    }
  }
  let obsEditada = null; // se já foi editada pelo site, vale este texto
  const so = obs_(false);
  if (so) {
    const r = linhaPorCod_(so, cod, false);
    if (r > 0) obsEditada = String(so.getRange(r, 2).getValue());
  }

  const pega = (r, c) => c ? r[c - 1] : '';
  const aliqDe = r => {
    for (const c of m.aliqNf) if (typeof r[c - 1] === 'number') return r[c - 1];
    const t = m.aliqNf.map(c => r[c - 1]).filter(x => x !== '');
    return t.length ? t[0] : '';
  };
  const ativo = c => !!c && !sh.isColumnHiddenByUser(c);
  return {
    aba: aba, nome: v[0][0] || aba, cod: cod, cnpj: String(v[16][0]),
    meses: MESES.map((_, i) => {
      const r = v[4 + i];
      return { ent: pega(r, m.ent), sai: pega(r, m.sai), aliq: aliqDe(r), cte: pega(r, m.cte),
        tom: pega(r, m.tom), pres: pega(r, m.pres), aliqs: pega(r, m.aliqS), simples: pega(r, m.simples),
        reinf: pega(r, m.reinf), pgdas: pega(r, m.pgdas), sint: pega(r, m.sint) };
    }),
    ativos: { ent: ativo(m.ent), sai: ativo(m.sai), cte: ativo(m.cte), tom: ativo(m.tom), pres: ativo(m.pres),
      reinf: ativo(m.reinf), pgdas: ativo(m.pgdas), sint: ativo(m.sint),
      aliq: m.aliqNf.some(ativo), aliqs: ativo(m.aliqS), nfce: !semNfce },
    nfce: nfce,
    obs: obs,
    obsEditada: obsEditada
  };
}

// Salva só os campos alterados e recalcula o Simples Nacional
function salvarMes(aba, mes, dados) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = planilha_().getSheetByName(aba);
    const m = lerMapa_(sh);
    const linha = LINHA_JAN + mes;
    const cod = String(sh.getRange('A3').getValue()).trim();
    const colunas = {
      ent: m.ent ? [m.ent] : [], sai: m.sai ? [m.sai] : [], cte: m.cte ? [m.cte] : [],
      tom: m.tom ? [m.tom] : [], pres: m.pres ? [m.pres] : [], reinf: m.reinf ? [m.reinf] : [],
      pgdas: m.pgdas ? [m.pgdas] : [], sint: m.sint ? [m.sint] : [],
      aliq: m.aliqNf, aliqs: m.aliqS ? [m.aliqS] : []
    };
    const novos = {};
    Object.keys(dados).forEach(k => { if (TIPOS[k]) novos[k] = converter_(TIPOS[k], dados[k]); });

    const pulados = [];
    Object.keys(novos).forEach(k => {
      if (k === 'nfce') {
        const s = nfce_(true), r = linhaPorCod_(s, cod, true);
        s.getRange(r, 2 + mes).setValue(novos[k]);
        return;
      }
      (colunas[k] || []).forEach(c => {
        const cel = sh.getRange(linha, c);
        if (cel.getFormula()) { pulados.push(cel.getA1Notation()); return; } // nunca apaga fórmula
        if (novos[k] === '') cel.clearContent(); else cel.setValue(novos[k]);
      });
    });

    // Simples = (saída NF-e + NFC-e + CTE/recibo) x alíquota + prestador x alíquota NFS-e
    // (texto como "X" vale 0 e não entra na soma)
    const r = sh.getRange(linha, 1, 1, sh.getMaxColumns()).getValues()[0];
    const n = x => typeof x === 'number' ? x : 0;
    const g = c => c ? n(r[c - 1]) : 0;
    let nfce = 0;
    const sn = nfce_(false);
    if (sn) {
      const lr = linhaPorCod_(sn, cod, false);
      if (lr > 0) nfce = n(sn.getRange(lr, 2 + mes).getValue());
    }
    let aliq = 0;
    for (const c of m.aliqNf) if (typeof r[c - 1] === 'number') { aliq = r[c - 1]; break; }
    const simples = Math.round(((g(m.sai) + nfce + g(m.cte)) * aliq + g(m.pres) * g(m.aliqS)) * 100) / 100;
    if (m.simples) {
      const cs = sh.getRange(linha, m.simples);
      if (cs.getFormula()) pulados.push(cs.getA1Notation()); else cs.setValue(simples);
    }

    CacheService.getScriptCache().remove('empresas3');
    return { pulados: pulados, simples: simples };
  } finally {
    lock.releaseLock();
  }
}

// Salva as observações editadas (aba "Obs")
function salvarObs(cod, texto) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = obs_(true);
    const r = linhaPorCod_(sh, cod, true);
    sh.getRange(r, 2).setNumberFormat('@').setValue(String(texto));
  } finally {
    lock.releaseLock();
  }
}

// Nova empresa: copia a aba MODELO e oculta as colunas dos tipos de nota que ela não emite
// (se o MODELO tiver nome/código/CNPJ em outras células, ajuste A1, A3 e A17 abaixo)
function criarEmpresa(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cod = String(d.cod || '').trim();
    const nome = String(d.nome || '').trim();
    if (!/^\d+$/.test(cod)) throw new Error('Código inválido');
    if (!nome) throw new Error('Informe o nome da empresa');
    const ss = planilha_();
    const abas = ss.getSheets();
    abas.forEach(s => {
      if (IGN_UP.indexOf(s.getName().toUpperCase()) >= 0) return;
      if (String(s.getRange('A3').getValue()).trim() === cod) throw new Error('Já existe empresa com o código ' + cod);
    });
    const modelo = abas.filter(s => s.getName().toUpperCase() === 'MODELO')[0];
    if (!modelo) throw new Error('Não encontrei a aba MODELO na planilha');

    let titulo = nome.replace(/[\[\]\*\?:\/\\]/g, ' ').trim().slice(0, 90);
    if (ss.getSheetByName(titulo)) titulo = titulo + ' ' + cod;
    const novo = modelo.copyTo(ss);
    novo.setName(titulo);
    novo.showSheet();
    novo.getRange('A1').setValue(nome);
    novo.getRange('A3').setValue(Number(cod));
    novo.getRange('A17').setNumberFormat('@').setValue(String(d.cnpj || '').replace(/\D/g, ''));

    const t = d.tipos || {};
    const m = lerMapa_(novo);
    ['ent', 'sai', 'cte', 'tom', 'pres', 'reinf', 'sint'].forEach(k => { if (!t[k] && m[k]) novo.hideColumns(m[k]); });
    if (!t.sai && !t.cte && !t.nfce) m.aliqNf.forEach(c => novo.hideColumns(c));
    if (!t.pres && m.aliqS) novo.hideColumns(m.aliqS);

    if (!t.nfce) {
      const sn = nfce_(true);
      if (sn.getMaxColumns() < 14) sn.insertColumnsAfter(sn.getMaxColumns(), 14 - sn.getMaxColumns());
      const r = linhaPorCod_(sn, cod, true);
      sn.getRange(r, 14).setValue(true);
    }
    if (String(d.obs || '').trim()) {
      const so = obs_(true);
      const r = linhaPorCod_(so, cod, true);
      so.getRange(r, 2).setNumberFormat('@').setValue(String(d.obs));
    }
    CacheService.getScriptCache().remove('empresas3');
    return { aba: novo.getName() };
  } finally {
    lock.releaseLock();
  }
}