// ===== Planilha Simples / Presumido: servidor (Apps Script) =====
const IGNORAR = ['Geral', 'Controle', 'NFCe', 'Obs', 'MODELO', 'Prioridade'];
const IGN_UP = IGNORAR.map(s => s.toUpperCase());
const MESES = ['JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO',
  'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO'];
const LINHA_JAN = 5;   // janeiro está na linha 5 de cada aba de empresa
const MAX_COLS = 30;   // lê até a coluna AD
const TIPOS = { ent: 'num', sai: 'num', aliq: 'pct', cte: 'num', tom: 'num', pres: 'num',
  aliqs: 'pct', reinf: 'mix', pgdas: 'txt', sint: 'txt', nfce: 'num', aliqcte: 'pct' };
for (let i = 0; i < 10; i++) TIPOS['exaliq' + i] = 'pct'; // alíquota de cada extra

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
// Abas adaptadas (auditoria 2026-12-04, planilha SIMPLES 2026):
// - COM SUB / SEM SUB dividem a saída NF-e em dois componentes (145, 182, 178, 192);
// - SEM (139) e MAQ. (101) são valores NF-e que entram na base do Simples;
// - COM RET. / SEM RET. (82) e COM (139) são prestador NFS-e;
// - RECIBOS (74, 76) é o CTE, com alíquota própria.
// Cada componente de valor tem sua alíquota: a coluna ALIQUOTA seguinte a
// ele; sem alíquota própria, vale a alíquota do último componente do grupo
// (é o caso do layout padrão, em que uma só alíquota F vale para
// SAIDA + NFCE + CTE). Colunas não reconhecidas na área de valores entram
// como componentes extras em vez de serem ignoradas em silêncio.
function mapa_(v) {
  const m = { aliqNf: [], nfExtras: [] };
  const cab = c => norm_(v[3][c] || v[2][c]); // linha 4, senão linha 3
  const cab4 = c => norm_(v[3][c]);           // só linha 4
  const ncols = v[2].length;
  // Pass 1: classificar as colunas. kind: ent, sai, nfce, cte, tom, pres,
  // extra (valor NF-e sem nome conhecido), simples, reinf, pgdas, sint.
  // `sub` marca COM SUB / SEM SUB (a alíquota pode vir logo depois, mesmo
  // com o cabeçalho NFCE — é o caso da 192).
  const valores = [];
  const aliqs = [];
  for (let c = 1; c < ncols; c++) {
    const t = cab(c);
    if (!t) continue;
    const col = c + 1;
    if (t.indexOf('SIMPLES') === 0) { m.simples = col; valores.push({ col, kind: 'simples' }); }
    else if (t.indexOf('REINF') === 0) { m.reinf = col; valores.push({ col, kind: 'reinf' }); }
    else if (t.indexOf('PGDAS') === 0) { m.pgdas = col; valores.push({ col, kind: 'pgdas' }); }
    else if (t.indexOf('SINTEGRA') === 0) { m.sint = col; valores.push({ col, kind: 'sint' }); }
    else if (t.indexOf('ENT') === 0) { m.ent = col; valores.push({ col, kind: 'ent' }); }
    else if (t.indexOf('SAIDA') === 0 || t.indexOf('COMSUB') === 0 || t.indexOf('SEMSUB') === 0) {
      valores.push({ col, kind: 'sai', sub: t.indexOf('COMSUB') === 0 || t.indexOf('SEMSUB') === 0 });
    }
    else if (t === 'NFCE') { valores.push({ col, kind: 'nfce' }); }
    else if (t.indexOf('RECIB') >= 0 || t.indexOf('CTE') >= 0) { valores.push({ col, kind: 'cte' }); }
    else if (t.indexOf('TOM') === 0) { m.tom = col; valores.push({ col, kind: 'tom' }); }
    else if (t.indexOf('PRES') === 0 || t === 'COM' || t === 'COMRET' || t === 'SEMRET') { valores.push({ col, kind: 'pres' }); }
    else if (t.indexOf('ALIQ') === 0) { aliqs.push(col); }
    else if (cab4(c)) { valores.push({ col, kind: 'extra' }); }
    // (cabeçalho só na linha 3, fora da área de valores, é ignorado)
  }
  // A coluna logo depois de um componente COM SUB / SEM SUB é a alíquota
  // dele, mesmo que o cabeçalho diga NFCE (192 – NSR MECANICA).
  for (let i = valores.length - 1; i >= 0; i--) {
    const vc = valores[i];
    if (vc.kind === 'sai' && vc.sub) {
      const prox = valores.find(x => x.col === vc.col + 1);
      if (prox && prox.kind === 'nfce') {
        valores.splice(valores.indexOf(prox), 1);
        aliqs.push(prox.col);
      }
    }
  }
  // Pass 2: campos principais. Pres principal = o que está depois de TOM.
  const deKind = k => valores.filter(x => x.kind === k);
  const sais = deKind('sai');
  if (sais[0]) m.sai = sais[0].col;
  if (sais[1]) m.sai2 = sais[1].col;
  const nfces = deKind('nfce');
  if (nfces[0]) m.nfce = nfces[0].col;
  const ctes = deKind('cte');
  if (ctes[0]) m.cte = ctes[0].col;
  const press = deKind('pres');
  if (press.length) {
    const aposTom = m.tom ? press.filter(x => x.col > m.tom) : [];
    const principal = aposTom[0] || press[0];
    m.pres = principal.col;
    const outro = press.find(x => x !== principal);
    if (outro) m.pres2 = outro.col;
  }
  // Pass 3: cada alíquota pertence ao componente de valor mais próximo
  // à esquerda. Alíquota sem componente de valor é ignorada.
  const pares = {}; // col do componente -> col da alíquota
  aliqs.sort((a, b) => a - b).forEach(a => {
    let alvo = null;
    for (let i = valores.length - 1; i >= 0; i--) {
      if (valores[i].col < a) { alvo = valores[i]; break; }
    }
    if (!alvo) return;
    if (['ent', 'tom', 'simples', 'reinf', 'pgdas', 'sint'].indexOf(alvo.kind) >= 0) return;
    if (!(alvo.col in pares)) pares[alvo.col] = a;
  });
  // Pass 4: alíquota de cada componente (a própria, ou a do último
  // componente do grupo com alíquota — o "padrão" do grupo).
  const ehNf = k => k === 'sai' || k === 'nfce' || k === 'cte' || k === 'extra';
  const padrao = kinds => {
    let p = 0;
    valores.filter(x => kinds.indexOf(x.kind) >= 0).forEach(x => { if (pares[x.col]) p = pares[x.col]; });
    return p;
  };
  const padraoNf = padrao(['sai', 'nfce', 'cte', 'extra']);
  const padraoNfs = padrao(['pres']);
  const aliqDe = x => (x && (pares[x.col] || (ehNf(x.kind) ? padraoNf : padraoNfs))) || 0;
  const porCol = col => valores.find(x => x.col === col);
  if (m.sai) m.aliqSai = aliqDe(porCol(m.sai)) || undefined;
  if (m.sai2) m.aliqSai2 = aliqDe(porCol(m.sai2)) || undefined;
  if (m.cte) m.aliqCte = aliqDe(porCol(m.cte)) || undefined;
  if (m.nfce) m.aliqNfce = aliqDe(porCol(m.nfce)) || undefined;
  if (m.pres) { m.aliqS = aliqDe(porCol(m.pres)) || undefined; }
  if (m.pres2) m.aliqPres2 = aliqDe(porCol(m.pres2)) || undefined;
  m.aliqNf = [];
  valores.filter(x => ehNf(x.kind)).forEach(x => {
    if (pares[x.col] && m.aliqNf.indexOf(pares[x.col]) < 0) m.aliqNf.push(pares[x.col]);
  });
  m.aliqNf.sort((a, b) => a - b);
  m.nfExtras = deKind('extra').map(x => ({ col: x.col, aliq: aliqDe(x) || 0 }));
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

// ---- Tela Geral ——
function getGeral() {
  const cache = CacheService.getScriptCache();
  const guardado = cache.get('empresas3');
  let emp = guardado ? JSON.parse(guardado) : null;
  if (!emp) {
    emp = [];
    const prios = new Set();
    const ps = prio_(false);
    if (ps) ps.getDataRange().getValues().forEach((r, i) => { if (i > 0 && r[1] === true) prios.add(String(r[0])); });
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
        prio: prios.has(cod),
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
// B2: aba inexistente (renomeada/excluída) — erro claro em vez de TypeError.
function getEmpresa(aba) {
  const sh = planilha_().getSheetByName(aba);
  if (!sh) throw new Error('Aba não encontrada: ' + aba);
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
  let auxNfce = false;
  const sn = nfce_(false);
  if (sn) {
    const r = linhaPorCod_(sn, cod, false);
    if (r > 0) {
      auxNfce = true;
      semNfce = sn.getMaxColumns() >= 14 && sn.getRange(r, 14).getValue() === true;
      if (!m.nfce) nfce = sn.getRange(r, 2, 1, 12).getValues()[0];
    }
  }
  if (m.nfce) {
    // NFC-e na própria aba (coluna D no layout padrão): é a fonte que a
    // fórmula do Simples da planilha usa. A aba auxiliar só vale quando
    // a aba não tem coluna de NFC-e (compatibilidade com o modelo antigo).
    nfce = MESES.map((_, i) => { const val = v[4 + i][m.nfce - 1]; return val == null ? '' : val; });
  }
  let obsEditada = null; // se já foi editada pelo site, vale este texto
  let cidade = '';
  const so = obs_(false);
  if (so) {
    const r = linhaPorCod_(so, cod, false);
    if (r > 0) {
      obsEditada = String(so.getRange(r, 2).getValue());
      cidade = String(so.getRange(r, 3).getValue() || '').trim();
    }
  }
  if (!cidade) { // compatibilidade: cidade ainda na linha "CIDADE: ..." das observações
    const t = obsEditada != null ? obsEditada : obs.join('\n');
    const m = t.match(/CIDADE:\s*([^\n\r]+)/i);
    if (m) cidade = m[1].trim();
  }

  const pega = (r, c) => c ? r[c - 1] : '';
  const numVal = x => typeof x === 'number' ? x : 0;
  const termo = (r, col, aliqCol) => col ? numVal(r[col - 1]) * (aliqCol ? numVal(r[aliqCol - 1]) : 0) : 0;
  const aliqDe = r => {
    if (m.aliqSai && typeof r[m.aliqSai - 1] === 'number') return r[m.aliqSai - 1];
    for (const c of m.aliqNf) if (typeof r[c - 1] === 'number') return r[c - 1];
    const t = m.aliqNf.map(c => r[c - 1]).filter(x => x !== '');
    return t.length ? t[0] : '';
  };
  // Coluna com "X" nos 12 meses: não se aplica a esta empresa — o campo
  // fica desativado no formulário (ex.: 101 – UP CELL tem CTE, Tomador,
  // Prestador, Alíquota NFS-e e REINF só com X, enquanto o NFC-e dela
  // nem existe como coluna).
  const todosX = c => { if (!c) return false; for (let i = 0; i < 12; i++) { if (String(v[4 + i][c - 1]).trim().toUpperCase() !== 'X') return false; } return true; };
  const ativo = c => !!c && !sh.isColumnHiddenByUser(c) && !todosX(c);
  const ativos = { ent: ativo(m.ent), sai: ativo(m.sai), cte: ativo(m.cte), tom: ativo(m.tom), pres: ativo(m.pres),
    // REINF é sempre preenchível em todas as empresas, mesmo com X o ano
    // todo — o X é só o valor padrão, não um bloqueio.
    reinf: !!m.reinf && !sh.isColumnHiddenByUser(m.reinf), pgdas: ativo(m.pgdas),
    // Sintegra é sempre preenchível, como o REINF — o X é só o valor padrão,
    // não um bloqueio (214 – PEGASO: X em 9 meses e FEITO em out/nov).
    sint: !!m.sint && !sh.isColumnHiddenByUser(m.sint),
    aliq: m.aliqNf.some(ativo), aliqs: ativo(m.aliqS),
    nfce: !semNfce && (m.nfce ? !sh.isColumnHiddenByUser(m.nfce) : auxNfce) };
  m.nfExtras.forEach((e, i) => ativos['ex' + i] = ativo(e.col));
  // Alíquota de cada extra desativa junto com o componente; a alíquota
  // do CTE desativa junto com o CTE. Ordem dos extras: NF-e, 2ª saída, 2º prestador.
  m.nfExtras.forEach((e, i) => ativos['exaliq' + i] = ativo(e.col));
  if (m.sai2) ativos['exaliq' + m.nfExtras.length] = ativo(m.sai2);
  if (m.pres2) ativos['exaliq' + (m.nfExtras.length + (m.sai2 ? 1 : 0))] = ativo(m.pres2);
  ativos['aliqcte'] = ativo(m.cte);
  return {
    aba: aba, nome: v[0][0] || aba, cod: cod, cnpj: String(v[16][0]), cidade: cidade,
    // Rótulo real da saída principal (na 192 é COM SUB, na 182 é SEM SUB);
    // com duas saídas, a tabela e o formulário usam ele em vez de "Saídas".
    rotSai: m.sai ? String(v[3][m.sai - 1] || v[2][m.sai - 1] || '') : '',
    meses: MESES.map((_, i) => {
      const r = v[4 + i];
      // extra: componentes que o formulário não edita (2ª saída, 2º
      // prestador, valores NF-e extras como SEM/MAQ.) — já somados aqui
      // para o cálculo do Simples no frontend não ficar abaixo do real.
      const extra = Math.round((termo(r, m.sai2, m.aliqSai2)
        + m.nfExtras.reduce((s, e) => s + termo(r, e.col, e.aliq), 0)
        + termo(r, m.pres2, m.aliqPres2)) * 100) / 100;
      return { ent: pega(r, m.ent), sai: pega(r, m.sai), aliq: aliqDe(r), cte: pega(r, m.cte),
        tom: pega(r, m.tom), pres: pega(r, m.pres), aliqs: pega(r, m.aliqS), simples: pega(r, m.simples),
        reinf: pega(r, m.reinf), pgdas: pega(r, m.pgdas), sint: pega(r, m.sint),
        sai2: pega(r, m.sai2), pres2: pega(r, m.pres2), aliqcte: pega(r, m.aliqCte), extra: extra };
    }),
    ativos: ativos,
    nfce: nfce,
    // Componentes que a tabela e o formulário mostravam só somados no
    // Simples: extras NF-e (ex.: MAQ. na 101), 2ª saída (ex.: COM SUB
    // na 182) e 2º prestador (ex.: COM RET. na 82). Cada um vira uma
    // coluna na tabela e um campo no formulário, com sua alíquota.
    // Ordem fixa: extras NF-e, 2ª saída, 2º prestador — o salvarMes usa
    // a mesma ordem para gravar cada campo na coluna certa.
    extras: (() => {
      const rot = c => String(v[3][c - 1] || v[2][c - 1] || 'Extra');
      const val = (c, aliq) => ({ valores: MESES.map((_, i) => pega(v[4 + i], c)), aliqVal: MESES.map((_, i) => { const x = aliq ? v[4 + i][aliq - 1] : 0; return typeof x === 'number' ? x : 0; }) });
      const lista = m.nfExtras.map(e => Object.assign({ rotulo: rot(e.col), col: e.col, grupo: 'nf', chave: 'extra' }, val(e.col, e.aliq)));
      if (m.sai2) lista.push(Object.assign({ rotulo: rot(m.sai2), col: m.sai2, grupo: 'nf', chave: 'sai2' }, val(m.sai2, m.aliqSai2)));
      if (m.pres2) lista.push(Object.assign({ rotulo: rot(m.pres2), col: m.pres2, grupo: 'nfs', chave: 'pres2' }, val(m.pres2, m.aliqPres2)));
      return lista;
    })(),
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
    if (!sh) throw new Error('Aba não encontrada: ' + aba); // B2
    const m = lerMapa_(sh);
    const linha = LINHA_JAN + mes;
    const cod = String(sh.getRange('A3').getValue()).trim();
    const colunas = {
      ent: m.ent ? [m.ent] : [], sai: m.sai ? [m.sai] : [], cte: m.cte ? [m.cte] : [],
      tom: m.tom ? [m.tom] : [], pres: m.pres ? [m.pres] : [], reinf: m.reinf ? [m.reinf] : [],
      pgdas: m.pgdas ? [m.pgdas] : [], sint: m.sint ? [m.sint] : [],
      aliq: m.aliqSai ? [m.aliqSai] : [], aliqs: m.aliqS ? [m.aliqS] : [],
      aliqcte: m.aliqCte ? [m.aliqCte] : []
    };
    // Mesma ordem dos extras do getEmpresa: extras NF-e, 2ª saída, 2º prestador.
    m.nfExtras.map(e => e.col).concat(m.sai2 ? [m.sai2] : [], m.pres2 ? [m.pres2] : []).forEach((c, i) => colunas['ex' + i] = [c]);
    // Alíquotas dos extras, na mesma ordem.
    m.nfExtras.map(e => e.aliq).concat(m.sai2 ? [m.aliqSai2] : [], m.pres2 ? [m.aliqPres2] : []).forEach((c, i) => colunas['exaliq' + i] = c ? [c] : []);
    const novos = {};
    Object.keys(dados).forEach(k => { const tipo = TIPOS[k] || (k.indexOf('ex') === 0 ? 'num' : null); if (tipo) novos[k] = converter_(tipo, dados[k]); });

    // B1: puladosCampos diz ao frontend QUAL campo foi pulado por ter
    // fórmula, para ele não marcar o campo como salvo. 'simples' indica
    // que a célula do Simples tem fórmula e o valor calculado não foi
    // gravado (a fórmula da planilha vale e não é alterada).
    const pulados = [];
    const puladosCampos = [];
    Object.keys(novos).forEach(k => {
      if (k === 'nfce') {
        if (m.nfce) {
          // NFC-e na própria aba (coluna D no layout padrão): é lá que a
          // fórmula do Simples da planilha lê. A aba auxiliar só é usada
          // quando a aba não tem coluna de NFC-e — e nunca é criada aqui.
          const cel = sh.getRange(linha, m.nfce);
          if (cel.getFormula()) { pulados.push(cel.getA1Notation()); puladosCampos.push('nfce'); return; }
          if (novos[k] === '') cel.clearContent(); else cel.setValue(novos[k]);
        } else {
          const s = nfce_(false);
          if (s) {
            const r = linhaPorCod_(s, cod, false);
            if (r > 0) s.getRange(r, 2 + mes).setValue(novos[k]);
          }
        }
        return;
      }
      (colunas[k] || []).forEach(c => {
        const cel = sh.getRange(linha, c);
        if (cel.getFormula()) { pulados.push(cel.getA1Notation()); puladosCampos.push(k); return; } // nunca apaga fórmula
        if (novos[k] === '') cel.clearContent(); else cel.setValue(novos[k]);
      });
    });

    // Simples = soma de cada componente de valor × sua alíquota:
    // saída NF-e (e 2ª saída, ex.: SEM SUB / COM SUB) + NFC-e (coluna D)
    // + CTE/recibo, com a alíquota de cada um, + prestador NFS-e (e 2º
    // prestador, ex.: COM RET.) × alíquota NFS-e + extras NF-e (SEM, MAQ.).
    // No layout padrão todas as alíquotas NF-e são a mesma coluna (F),
    // então o resultado é idêntico ao cálculo anterior.
    // (texto como "X" vale 0 e não entra na soma)
    const r = sh.getRange(linha, 1, 1, sh.getMaxColumns()).getValues()[0];
    const n = x => typeof x === 'number' ? x : 0;
    const g = c => c ? n(r[c - 1]) : 0;
    const termo = (col, aliqCol) => col ? g(col) * (aliqCol ? n(r[aliqCol - 1]) : 0) : 0;
    let nfce = 0;
    if (m.nfce) {
      nfce = g(m.nfce);
    } else {
      const sn = nfce_(false);
      if (sn) {
        const lr = linhaPorCod_(sn, cod, false);
        if (lr > 0) nfce = n(sn.getRange(lr, 2 + mes).getValue());
      }
    }
    const simples = Math.round((termo(m.sai, m.aliqSai) + termo(m.sai2, m.aliqSai2)
      + nfce * (m.aliqNfce ? n(r[m.aliqNfce - 1]) : 0) + termo(m.cte, m.aliqCte)
      + m.nfExtras.reduce((s, e) => s + termo(e.col, e.aliq), 0)
      + termo(m.pres, m.aliqS) + termo(m.pres2, m.aliqPres2)) * 100) / 100;
    if (m.simples) {
      const cs = sh.getRange(linha, m.simples);
      if (cs.getFormula()) { pulados.push(cs.getA1Notation()); puladosCampos.push('simples'); } else cs.setValue(simples);
    }

    CacheService.getScriptCache().remove('empresas3');
    return { pulados: pulados, puladosCampos: puladosCampos, simples: simples };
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

// Nova empresa: copia a aba MODELO e oculta as colunas dos tipos de nota que ela não emite
// (se o MODELO tiver nome/código/CNPJ em outras células, ajuste A1, A3 e A17 abaixo)
// Exclui a empresa: apaga a aba, as linhas auxiliares por código
// (Obs, Prioridade) e limpa as células dela na aba GERAL (3 blocos lado
// a lado — procura o código nas colunas A, G e M e limpa o bloco da linha,
// senão o PGDAS/Sintegra fica com #REF!). Limpa o cache do Geral.
function excluirEmpresa(aba) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = planilha_();
    if (IGN_UP.indexOf(String(aba || '').toUpperCase()) >= 0) throw new Error('Não é possível excluir essa aba');
    const sh = ss.getSheetByName(aba);
    if (!sh) throw new Error('Aba não encontrada: ' + aba);
    const cod = String(sh.getRange('A3').getValue()).trim();
    ['Obs', 'Prioridade'].forEach(nome => {
      const s = ss.getSheetByName(nome);
      if (!s) return;
      const r = linhaPorCod_(s, cod, false);
      if (r > 0) s.deleteRow(r);
    });
    const g = ss.getSheetByName('GERAL');
    if (g && cod) {
      const v = g.getDataRange().getValues();
      for (let i = 2; i < v.length; i++) {
        [0, 6, 12].forEach(c0 => {
          if (String(v[i][c0]).trim() === cod) g.getRange(i + 1, c0 + 1, 1, 6).clearContent();
        });
      }
    }
    ss.deleteSheet(sh);
    CacheService.getScriptCache().remove('empresas3');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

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
    if (!t.sai && m.sai2) novo.hideColumns(m.sai2);
    if (!t.pres && m.pres2) novo.hideColumns(m.pres2);
    if (!t.nfce && m.nfce) novo.hideColumns(m.nfce);
    if (!t.sai && !t.cte && !t.nfce) m.aliqNf.forEach(c => novo.hideColumns(c));
    if (!t.pres && m.aliqS) novo.hideColumns(m.aliqS);

    // Sem NFC-e: a coluna de NFC-e da própria aba já foi oculta acima.
    // A aba auxiliar NFCe não é criada — só se marca o flag nela caso
    // ela já exista (compatibilidade com o modelo antigo).
    if (!t.nfce && !m.nfce) {
      const sn = nfce_(false);
      if (sn) {
        const r = linhaPorCod_(sn, cod, false);
        if (r > 0) {
          if (sn.getMaxColumns() < 14) sn.insertColumnsAfter(sn.getMaxColumns(), 14 - sn.getMaxColumns());
          sn.getRange(r, 14).setValue(true);
        }
      }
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