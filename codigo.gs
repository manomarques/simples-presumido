// ===== Planilha Simples / Presumido 2027: servidor (Apps Script) =====
// Banco de dados: planilha FISCAL 2027 — uma linha por empresa por mês
// nas abas SIMPLES e PRESUMIDO; o cadastro vive na aba GERAL.
// (2026 usava uma aba por empresa; aqui não há mais aba por empresa.)
const ID_PLANILHA = '1-gw1W1BNCXcRVx0UASdWYDvfXv5kE1uvxKKtB4ljE_M';
const MESES = ['JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO',
  'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO'];
const MESES_LIT = '{"JANEIRO";"FEVEREIRO";"MARÇO";"ABRIL";"MAIO";"JUNHO";"JULHO";"AGOSTO";"SETEMBRO";"OUTUBRO";"NOVEMBRO";"DEZEMBRO"}';
// Mapa fixo SIMPLES (1-based): ano, mês, Código, Nome, CNPJ, entrada,
// saída SEM SUB, alíquota, saída COM SUB, alíquota, NFC-e, alíquota, CTE,
// alíquota, tomados, prestados, alíquota NFS-e, Simples, Reinf, Pgdas, Sintegra.
const S = { ano: 1, mes: 2, cod: 3, nome: 4, cnpj: 5, ent: 6, sai: 7, aliq: 8,
  sai2: 9, aliqSai2: 10, nfce: 11, aliqNfce: 12, cte: 13, aliqCte: 14,
  tom: 15, pres: 16, aliqS: 17, simples: 18, reinf: 19, pgdas: 20, sint: 21 };
// Mapa fixo PRESUMIDO (1-based): Ano, Mês, Código, Nome, CNPJ, entrada,
// saída, Nfce, Icms, Ibs, Cbs, IR, CSLL, DIME, SPED, EFD, IR/CSLL, MIT.
const P = { ano: 1, mes: 2, cod: 3, nome: 4, cnpj: 5, ent: 6, sai: 7, nfce: 8,
  icms: 9, ibs: 10, cbs: 11, ir: 12, csll: 13, dime: 14, sped: 15, efd: 16,
  ircsll: 17, mit: 18 };
const TIPOS = { ent: 'num', sai: 'num', aliq: 'pct', sai2: 'num', aliqSai2: 'pct',
  nfce: 'num', aliqnfce: 'pct', cte: 'num', aliqcte: 'pct', tom: 'num',
  pres: 'num', aliqs: 'pct', reinf: 'mix', pgdas: 'txt', sint: 'txt',
  ex0: 'num', exaliq0: 'pct' };
// Coluna de cada campo do Simples na aba SIMPLES (ex0/exaliq0 = COM SUB).
const COLS = { ent: S.ent, sai: S.sai, aliq: S.aliq, sai2: S.sai2, aliqSai2: S.aliqSai2,
  nfce: S.nfce, aliqnfce: S.aliqNfce, cte: S.cte, aliqcte: S.aliqCte,
  tom: S.tom, pres: S.pres, aliqs: S.aliqS, reinf: S.reinf, pgdas: S.pgdas,
  sint: S.sint, ex0: S.sai2, exaliq0: S.aliqSai2 };
const TIPOS_P = { ent: 'num', sai: 'num', nfce: 'num', icms: 'num', ibs: 'num',
  cbs: 'num', ir: 'mix', csll: 'mix', dime: 'txt', sped: 'txt', efd: 'txt',
  ircsll: 'txt', mit: 'txt' };
const COLS_P = { ent: P.ent, sai: P.sai, nfce: P.nfce, icms: P.icms, ibs: P.ibs,
  cbs: P.cbs, ir: P.ir, csll: P.csll, dime: P.dime, sped: P.sped, efd: P.efd,
  ircsll: P.ircsll, mit: P.mit };
// IR/CSLL só nos trimestres (meses 0-based: março, junho, setembro, dezembro).
const TRIMESTRE = [2, 5, 8, 11];
// 127 IGREJA: dados sempre em branco, 5 status com X o ano todo —
// nunca recebe os marcadores '---' do IR/CSLL.
const IGREJA = '127';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Planilha Simples / Presumido')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function planilha_() { return SpreadsheetApp.openById(ID_PLANILHA); }

// Ano de trabalho: B1 da GERAL (com dropdown 2027–2030); se inválido,
// vale o ano corrente.
function anoTrabalho_() {
  const g = planilha_().getSheetByName('GERAL');
  const a = Number(g.getRange(1, 2).getValue());
  return a >= 2000 && a <= 2100 ? a : new Date().getFullYear();
}

function disp_(x) { return x == null ? '' : String(x).trim(); }

// ---- Abas auxiliares (Obs e Prioridade vivem na FISCAL 2027) ——
// Procura a linha de uma empresa (pelo código) numa aba auxiliar
function linhaPorCod_(sh, cod, criar) {
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(cod)) return i + 1;
  if (!criar) return -1;
  sh.appendRow([cod]);
  return sh.getLastRow();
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
// Prioridade (Geral): marca/desmarca a empresa como prioritária, para
// destacar a linha no Geral. Fica na aba auxiliar Prioridade, criada se
// não existir — igual à aba Obs.
function prio_(criar) {
  let sh = planilha_().getSheetByName('Prioridade');
  if (!sh && criar) {
    sh = planilha_().insertSheet('Prioridade');
    sh.appendRow(['Código', 'Prioridade']);
  }
  return sh;
}
function marcarPrioridade(cod, ligar) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    cod = String(cod || '').trim();
    if (!/^\d+$/.test(cod)) throw new Error('Código inválido');
    const sh = prio_(true);
    const r = linhaPorCod_(sh, cod, true);
    sh.getRange(r, 2).setValue(!!ligar);
    CacheService.getScriptCache().remove('empresas3');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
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

// ---- Cadastro (aba GERAL) ——
// Simples em 3 blocos lado a lado (A–F, G–L, M–R), linhas 3–31;
// Presumido em A–I, linhas 35–51.
function cadastro_() {
  const v = planilha_().getSheetByName('GERAL').getDataRange().getValues();
  const simples = [];
  for (let r = 2; r <= 30; r++) {
    [0, 6, 12].forEach(c0 => {
      const cod = disp_(v[r] && v[r][c0]);
      if (/^\d+$/.test(cod)) simples.push({ cod: cod, nome: disp_(v[r][c0 + 1]), cnpj: disp_(v[r][c0 + 2]), linha: r + 1, colCod: c0 + 1 });
    });
  }
  const presumido = [];
  for (let r = 34; r <= 63; r++) {
    const cod = disp_(v[r] && v[r][0]);
    if (/^\d+$/.test(cod)) presumido.push({ cod: cod, nome: disp_(v[r][1]), cnpj: disp_(v[r][2]), linha: r + 1, colCod: 1 });
  }
  return { simples: simples, presumido: presumido };
}

// Observações e cidade da empresa (aba Obs, colunas B e C).
function obsEmpresa_(cod) {
  let obsEditada = null, cidade = '';
  const so = obs_(false);
  if (so) {
    const r = linhaPorCod_(so, cod, false);
    if (r > 0) {
      obsEditada = String(so.getRange(r, 2).getValue());
      cidade = String(so.getRange(r, 3).getValue() || '').trim();
    }
  }
  return { obsEditada: obsEditada, cidade: cidade };
}

// Valores de uma coluna da tabela, um por mês (ano e código dados).
function colMeses_(vals, ano, cod, col) {
  const out = Array(12).fill('');
  if (!vals) return out;
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][2]) !== String(cod)) continue;
    if (Number(vals[i][0]) !== ano) continue;
    const m = Number(vals[i][1]) - 1;
    if (m >= 0 && m < 12) out[m] = vals[i][col - 1] == null ? '' : vals[i][col - 1];
  }
  return out;
}

// ---- Tela Geral ——
function getGeral() {
  const cache = CacheService.getScriptCache();
  const guardado = cache.get('empresas3');
  let out = guardado ? JSON.parse(guardado) : null;
  if (!out) {
    const ano = anoTrabalho_();
    const cad = cadastro_();
    const prios = new Set();
    const ps = prio_(false);
    if (ps) ps.getDataRange().getValues().forEach((r, i) => { if (i > 0 && r[1] === true) prios.add(String(r[0])); });
    const ss = planilha_().getSheetByName('SIMPLES');
    const sVals = ss ? ss.getDataRange().getValues() : null;
    const pp = planilha_().getSheetByName('PRESUMIDO');
    const pVals = pp ? pp.getDataRange().getValues() : null;
    const simples = cad.simples.map(e => ({
      aba: e.cod, cod: e.cod, nome: e.nome, cnpj: e.cnpj, prio: prios.has(e.cod),
      pgdas: colMeses_(sVals, ano, e.cod, S.pgdas).map(disp_),
      sint: colMeses_(sVals, ano, e.cod, S.sint).map(disp_)
    }));
    simples.sort((a, b) => Number(a.cod) - Number(b.cod));
    const presumido = cad.presumido.map(e => {
      const dime = colMeses_(pVals, ano, e.cod, P.dime).map(disp_);
      const sped = colMeses_(pVals, ano, e.cod, P.sped).map(disp_);
      const efd = colMeses_(pVals, ano, e.cod, P.efd).map(disp_);
      const ircsll = colMeses_(pVals, ano, e.cod, P.ircsll).map(disp_);
      const mit = colMeses_(pVals, ano, e.cod, P.mit).map(disp_);
      const nst = MESES.map((_, i) => [dime[i], sped[i], efd[i], ircsll[i], mit[i]].filter(x => x !== '').length);
      const status = nst.map(n => n === 5 ? 'FEITO' : '');
      return { aba: e.cod, cod: e.cod, nome: e.nome, cnpj: e.cnpj, prio: prios.has(e.cod),
        dime: dime, sped: sped, efd: efd, ircsll: ircsll, mit: mit, status: status, nst: nst };
    });
    presumido.sort((a, b) => Number(a.cod) - Number(b.cod));
    out = { ano: ano, simples: simples, presumido: presumido };
    cache.put('empresas3', JSON.stringify(out), 300);
  }
  return out;
}

// ---- Tela da empresa ——
function getEmpresa(cod, regime) {
  cod = String(cod || '').trim();
  if (!/^\d+$/.test(cod)) throw new Error('Código inválido');
  const cad = cadastro_();
  let e = null, reg = regime;
  if (reg === 'presumido') e = cad.presumido.find(x => x.cod === cod);
  else if (reg === 'simples') e = cad.simples.find(x => x.cod === cod);
  else {
    e = cad.simples.find(x => x.cod === cod);
    if (e) reg = 'simples';
    else { e = cad.presumido.find(x => x.cod === cod); reg = 'presumido'; }
  }
  if (!e) throw new Error('Empresa não encontrada: ' + cod);
  const ano = anoTrabalho_();
  const obs = obsEmpresa_(cod);
  return reg === 'presumido' ? getEmpresaPres_(e, ano, obs) : getEmpresaSimples_(e, ano, obs);
}

function getEmpresaSimples_(e, ano, obs) {
  const ss = planilha_().getSheetByName('SIMPLES');
  const vals = ss ? ss.getDataRange().getValues() : null;
  const col = c => colMeses_(vals, ano, e.cod, c);
  const ent = col(S.ent), sai = col(S.sai), aliq = col(S.aliq), sai2 = col(S.sai2),
    aliqSai2 = col(S.aliqSai2), nfce = col(S.nfce), aliqNfce = col(S.aliqNfce),
    cte = col(S.cte), aliqCte = col(S.aliqCte), tom = col(S.tom), pres = col(S.pres),
    aliqS = col(S.aliqS), simples = col(S.simples), reinf = col(S.reinf),
    pgdas = col(S.pgdas), sint = col(S.sint);
  const temValor = arr => arr.some(x => disp_(x) !== '' && disp_(x).toUpperCase() !== 'X');
  const temSai2 = temValor(sai2);
  const temNfce = temValor(nfce);
  // Coluna com "X" nos 12 meses: não se aplica a esta empresa — o campo
  // fica desativado no formulário (ex.: 101 – UP CELL tem CTE, Tomador
  // e Prestador só com X).
  const todosX = arr => arr.length === 12 && arr.every(x => disp_(x).toUpperCase() === 'X');
  const ativo = arr => !todosX(arr);
  const n = x => typeof x === 'number' ? x : 0;
  const meses = MESES.map((_, i) => ({
    ent: ent[i], sai: sai[i], aliq: aliq[i], cte: cte[i], tom: tom[i],
    pres: pres[i], aliqs: aliqS[i], simples: simples[i], reinf: reinf[i],
    pgdas: pgdas[i], sint: sint[i], sai2: sai2[i], pres2: '',
    aliqcte: aliqCte[i], aliqnfce: aliqNfce[i],
    // extra: 2ª saída (COM SUB) — já somado aqui para o cálculo do
    // Simples no frontend não ficar abaixo do real.
    extra: Math.round(n(sai2[i]) * n(aliqSai2[i]) * 100) / 100
  }));
  const ativos = { ent: ativo(ent), sai: ativo(sai), cte: ativo(cte), tom: ativo(tom),
    pres: ativo(pres),
    // REINF e Sintegra são sempre preenchíveis em todas as empresas,
    // mesmo com X o ano todo — o X é só o valor padrão, não um bloqueio.
    reinf: true, pgdas: true, sint: true,
    aliq: ativo(aliq) || ativo(aliqSai2) || ativo(aliqNfce) || ativo(aliqCte),
    aliqs: ativo(aliqS), nfce: temNfce };
  if (temSai2) { ativos.ex0 = ativo(sai2); ativos.exaliq0 = ativo(sai2); }
  ativos.aliqcte = ativo(cte);
  ativos.aliqnfce = ativo(nfce);
  const extras = temSai2 ? [{ rotulo: 'NFe saída COM SUB', col: S.sai2, grupo: 'nf',
    chave: 'sai2', valores: sai2, aliqVal: aliqSai2 }] : [];
  return {
    aba: e.cod, regime: 'simples', nome: e.nome, cod: e.cod, cnpj: e.cnpj,
    cidade: obs.cidade,
    // Com COM SUB, a principal leva o rótulo real em vez de "Saídas".
    rotSai: temSai2 ? 'NFe saída SEM SUB' : '',
    meses: meses, ativos: ativos, nfce: nfce, extras: extras,
    obs: [], obsEditada: obs.obsEditada
  };
}

function getEmpresaPres_(e, ano, obs) {
  const pp = planilha_().getSheetByName('PRESUMIDO');
  const vals = pp ? pp.getDataRange().getValues() : null;
  const col = c => colMeses_(vals, ano, e.cod, c);
  const ent = col(P.ent), sai = col(P.sai), nfce = col(P.nfce), icms = col(P.icms),
    ibs = col(P.ibs), cbs = col(P.cbs), ir = col(P.ir), csll = col(P.csll),
    dime = col(P.dime), sped = col(P.sped), efd = col(P.efd),
    ircsll = col(P.ircsll), mit = col(P.mit);
  const todosX = arr => arr.length === 12 && arr.every(x => disp_(x).toUpperCase() === 'X');
  const meses = MESES.map((_, i) => ({
    ent: ent[i], sai: sai[i], nfce: nfce[i], icms: icms[i], ibs: ibs[i],
    cbs: cbs[i], ir: ir[i], csll: csll[i], dime: dime[i], sped: sped[i],
    efd: efd[i], ircsll: ircsll[i], mit: mit[i]
  }));
  const nst = MESES.map((_, i) => [dime[i], sped[i], efd[i], ircsll[i], mit[i]]
    .filter(x => disp_(x) !== '').length);
  const status = nst.map(n => n === 5 ? 'FEITO' : '');
  return {
    aba: e.cod, regime: 'presumido', nome: e.nome, cod: e.cod, cnpj: e.cnpj,
    cidade: obs.cidade, meses: meses,
    // Valores com X o ano todo desativam o campo; status sempre ativos.
    ativos: { ent: !todosX(ent), sai: !todosX(sai), nfce: !todosX(nfce),
      icms: !todosX(icms), ibs: !todosX(ibs), cbs: !todosX(cbs),
      ir: !todosX(ir), csll: !todosX(csll),
      dime: true, sped: true, efd: true, ircsll: true, mit: true },
    status: status, nst: nst, obs: [], obsEditada: obs.obsEditada
  };
}

// Localiza a linha (ano, mês, código) numa tabela; -1 se não existe.
function linhaTabela_(vals, ano, mesNum, cod) {
  for (let i = 1; i < vals.length; i++) {
    if (Number(vals[i][0]) === ano && Number(vals[i][1]) === mesNum &&
        String(vals[i][2]) === String(cod)) return i + 1; // linha 1-based
  }
  return -1;
}

// Salva só os campos alterados e recalcula o Simples Nacional
function salvarMes(cod, mes, dados) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    cod = String(cod || '').trim();
    const ano = anoTrabalho_();
    const mesNum = mes + 1;
    const sh = planilha_().getSheetByName('SIMPLES');
    let vals = sh.getDataRange().getValues();
    let linha = linhaTabela_(vals, ano, mesNum, cod);
    if (linha < 0) {
      const cad = cadastro_();
      const e = cad.simples.find(x => x.cod === cod);
      if (!e) throw new Error('Empresa não encontrada: ' + cod);
      const nova = Array(21).fill('');
      nova[0] = ano; nova[1] = mesNum; nova[2] = Number(cod);
      nova[3] = e.nome; nova[4] = e.cnpj;
      sh.appendRow(nova);
      linha = sh.getLastRow();
      sh.getRange(linha, S.cnpj).setNumberFormat('@').setValue(e.cnpj);
      vals = sh.getDataRange().getValues();
    }
    const formulas = sh.getRange(linha, 1, 1, 21).getFormulas()[0];
    const novos = {};
    Object.keys(dados).forEach(k => { const tipo = TIPOS[k]; if (tipo) novos[k] = converter_(tipo, dados[k]); });

    // B1: puladosCampos diz ao frontend QUAL campo foi pulado por ter
    // fórmula, para ele não marcar o campo como salvo.
    const pulados = [];
    const puladosCampos = [];
    Object.keys(novos).forEach(k => {
      const c = COLS[k];
      if (!c) return;
      const cel = sh.getRange(linha, c);
      if (formulas[c - 1]) { pulados.push(cel.getA1Notation()); puladosCampos.push(k); return; } // nunca apaga fórmula
      if (novos[k] === '') cel.clearContent(); else cel.setValue(novos[k]);
    });

    // Simples = soma de cada componente de valor × sua alíquota:
    // saída SEM SUB + saída COM SUB + NFC-e + CTE + prestador NFS-e.
    // (texto como "X" vale 0 e não entra na soma)
    const r = sh.getRange(linha, 1, 1, 21).getValues()[0];
    const n = x => typeof x === 'number' ? x : 0;
    const g = c => n(r[c - 1]);
    const termo = (col, aliqCol) => g(col) * (aliqCol ? n(r[aliqCol - 1]) : 0);
    const simples = Math.round((termo(S.sai, S.aliq) + termo(S.sai2, S.aliqSai2)
      + termo(S.nfce, S.aliqNfce) + termo(S.cte, S.aliqCte)
      + termo(S.pres, S.aliqS)) * 100) / 100;
    if (formulas[S.simples - 1]) { pulados.push(sh.getRange(linha, S.simples).getA1Notation()); puladosCampos.push('simples'); }
    else sh.getRange(linha, S.simples).setValue(simples);

    CacheService.getScriptCache().remove('empresas3');
    return { pulados: pulados, puladosCampos: puladosCampos, simples: simples };
  } finally {
    lock.releaseLock();
  }
}

// Salva o mês do Presumido (sem total calculado; IR/CSLL só no trimestre).
function salvarMesPresumido(cod, mes, dados) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    cod = String(cod || '').trim();
    const ano = anoTrabalho_();
    const mesNum = mes + 1;
    const sh = planilha_().getSheetByName('PRESUMIDO');
    let vals = sh.getDataRange().getValues();
    let linha = linhaTabela_(vals, ano, mesNum, cod);
    const trim = TRIMESTRE.indexOf(mes) >= 0;
    const igreja = cod === IGREJA;
    if (linha < 0) {
      const cad = cadastro_();
      const e = cad.presumido.find(x => x.cod === cod);
      if (!e) throw new Error('Empresa não encontrada: ' + cod);
      const nova = Array(18).fill('');
      nova[0] = ano; nova[1] = mesNum; nova[2] = Number(cod);
      nova[3] = e.nome; nova[4] = e.cnpj;
      // Mês fora do trimestre: IR/CSLL nascem '---' e o status X
      // (exceto a 127, que fica tudo em branco).
      if (!trim && !igreja) { nova[11] = '---'; nova[12] = '---'; nova[16] = 'X'; }
      sh.appendRow(nova);
      linha = sh.getLastRow();
      sh.getRange(linha, P.cnpj).setNumberFormat('@').setValue(e.cnpj);
      vals = sh.getDataRange().getValues();
    }
    const formulas = sh.getRange(linha, 1, 1, 18).getFormulas()[0];
    const novos = {};
    Object.keys(dados).forEach(k => { const tipo = TIPOS_P[k]; if (tipo) novos[k] = converter_(tipo, dados[k]); });
    // Normalização trimestral: fora do trimestre, IR/CSLL vazios viram
    // '---' e o status vazio vira X (exceto a 127).
    if (!trim && !igreja) {
      if ('ir' in novos && novos.ir === '') novos.ir = '---';
      if ('csll' in novos && novos.csll === '') novos.csll = '---';
      if ('ircsll' in novos && novos.ircsll === '') novos.ircsll = 'X';
    }

    const pulados = [];
    const puladosCampos = [];
    Object.keys(novos).forEach(k => {
      const c = COLS_P[k];
      if (!c) return;
      const cel = sh.getRange(linha, c);
      if (formulas[c - 1]) { pulados.push(cel.getA1Notation()); puladosCampos.push(k); return; }
      if (novos[k] === '') cel.clearContent(); else cel.setValue(novos[k]);
    });

    CacheService.getScriptCache().remove('empresas3');
    return { pulados: pulados, puladosCampos: puladosCampos };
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

// Cidade da empresa: campo próprio, guardado na aba "Obs" (coluna C),
// separado do texto das observações.
function salvarCidade(cod, cidade) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = obs_(true);
    if (!sh.getRange(1, 3).getValue()) sh.getRange(1, 3).setValue('Cidade');
    const r = linhaPorCod_(sh, cod, true);
    sh.getRange(r, 3).setNumberFormat('@').setValue(String(cidade || '').trim().toUpperCase());
  } finally {
    lock.releaseLock();
  }
}

// Nova empresa (2027): não copia mais aba MODELO — só entra com uma
// linha na GERAL (o app já ordena por código) e passa a existir quando
// o primeiro mês for lançado. O código tem de ser único nos dois regimes.
function criarEmpresa(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cod = String(d.cod || '').trim();
    const nome = String(d.nome || '').trim();
    if (!/^\d+$/.test(cod)) throw new Error('Código inválido');
    if (!nome) throw new Error('Informe o nome da empresa');
    const regime = d.regime === 'presumido' ? 'presumido' : 'simples';
    const ss = planilha_();
    const cad = cadastro_();
    if (cad.simples.some(x => x.cod === cod) || cad.presumido.some(x => x.cod === cod))
      throw new Error('Já existe empresa com o código ' + cod);
    const g = ss.getSheetByName('GERAL');
    const gv = g.getDataRange().getValues();
    const cnpj = String(d.cnpj || '').replace(/\D/g, '');
    if (regime === 'simples') {
      let slot = null;
      for (let r = 2; r <= 30 && !slot; r++) {
        for (const c0 of [0, 6, 12]) {
          if (disp_(gv[r] && gv[r][c0]) === '') { slot = { linha: r + 1, c0: c0 }; break; }
        }
      }
      if (!slot) throw new Error('Sem espaço na GERAL para mais empresas do Simples');
      const letraCod = String.fromCharCode(65 + slot.c0); // A, G ou M
      const letraNome = String.fromCharCode(65 + slot.c0 + 1); // B, H ou N
      const r = slot.linha;
      const filtro = '=IFERROR(INDEX(FILTER(SIMPLES!$COL:$COL;SIMPLES!$C:$C=$' + letraCod + r +
        ';SIMPLES!$B:$B=MATCH($A$1;' + MESES_LIT + ';0);SIMPLES!$A:$A=$B$1);1);"")';
      g.getRange(r, slot.c0 + 1).setValue(Number(cod));
      g.getRange(r, slot.c0 + 2).setValue(nome);
      g.getRange(r, slot.c0 + 3).setNumberFormat('@').setValue(cnpj);
      g.getRange(r, slot.c0 + 4).setFormula(filtro.replace(/\$COL/g, '$T'));
      g.getRange(r, slot.c0 + 5).setFormula(filtro.replace(/\$COL/g, '$U'));
      g.getRange(r, slot.c0 + 6).setFormula('=' + letraCod + r + '&" - "&' + letraNome + r);
    } else {
      let linha = -1;
      for (let r = 34; r <= 63; r++) {
        if (disp_(gv[r] && gv[r][0]) === '') { linha = r + 1; break; }
      }
      if (linha < 0) throw new Error('Sem espaço na GERAL para mais empresas do Presumido');
      const cols = ['N', 'O', 'P', 'Q', 'R'];
      g.getRange(linha, 1).setValue(Number(cod));
      g.getRange(linha, 2).setValue(nome);
      g.getRange(linha, 3).setNumberFormat('@').setValue(cnpj);
      cols.forEach((colLetra, i) => {
        g.getRange(linha, 4 + i).setFormula('=IF($A' + linha + '="";"";IFERROR(INDEX(FILTER(PRESUMIDO!$' +
          colLetra + ':$' + colLetra + ';PRESUMIDO!$C:$C=$A' + linha + ';PRESUMIDO!$B:$B=MATCH($A$1;' +
          MESES_LIT + ';0);PRESUMIDO!$A:$A=$B$1);1);""))');
      });
      g.getRange(linha, 9).setFormula('=IF($A' + linha + '="";"";IF(COUNTBLANK(D' + linha + ':H' + linha + ')=0;"FEITO";""))');
    }
    if (String(d.obs || '').trim()) {
      const so = obs_(true);
      const r = linhaPorCod_(so, cod, true);
      so.getRange(r, 2).setNumberFormat('@').setValue(String(d.obs));
    }
    CacheService.getScriptCache().remove('empresas3');
    return { cod: cod, regime: regime };
  } finally {
    lock.releaseLock();
  }
}

// Exclui a empresa: apaga a linha na GERAL, todas as linhas dela nas
// tabelas SIMPLES e PRESUMIDO e as entradas nas abas auxiliares.
// Limpa o cache do Geral.
function excluirEmpresa(cod) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    cod = String(cod || '').trim();
    if (!/^\d+$/.test(cod)) throw new Error('Código inválido');
    const ss = planilha_();
    ['Obs', 'Prioridade'].forEach(nome => {
      const s = ss.getSheetByName(nome);
      if (!s) return;
      const r = linhaPorCod_(s, cod, false);
      if (r > 0) s.deleteRow(r);
    });
    const g = ss.getSheetByName('GERAL');
    if (g) {
      const v = g.getDataRange().getValues();
      for (let i = 2; i <= 30; i++) {
        [0, 6, 12].forEach(c0 => {
          if (disp_(v[i] && v[i][c0]) === cod) g.getRange(i + 1, c0 + 1, 1, 6).clearContent();
        });
      }
      for (let i = 34; i <= 63; i++) {
        if (disp_(v[i] && v[i][0]) === cod) g.getRange(i + 1, 1, 1, 9).clearContent();
      }
    }
    ['SIMPLES', 'PRESUMIDO'].forEach(nome => {
      const sh = ss.getSheetByName(nome);
      if (!sh) return;
      const v = sh.getDataRange().getValues();
      for (let i = v.length - 1; i >= 1; i--) {
        if (String(v[i][2]) === cod) sh.deleteRow(i + 1);
      }
    });
    CacheService.getScriptCache().remove('empresas3');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}
