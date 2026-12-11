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
// saída, Nfce, NFSe tomados, NFSe prestados, Icms, Ibs, Cbs, IR, CSLL,
// DIME, SPED, EFD, IR/CSLL, MIT.
const P = { ano: 1, mes: 2, cod: 3, nome: 4, cnpj: 5, ent: 6, sai: 7, nfce: 8,
  tom: 9, pres: 10, icms: 11, ibs: 12, cbs: 13, ir: 14, csll: 15, dime: 16,
  sped: 17, efd: 18, ircsll: 19, mit: 20 };
const TIPOS = { ent: 'num', sai: 'num', aliq: 'pct', sai2: 'num', aliqSai2: 'pct',
  nfce: 'num', aliqnfce: 'pct', cte: 'num', aliqcte: 'pct', tom: 'num',
  pres: 'num', aliqs: 'pct', reinf: 'mix', pgdas: 'txt', sint: 'txt',
  ex0: 'num', exaliq0: 'pct' };
// Coluna de cada campo do Simples na aba SIMPLES (ex0/exaliq0 = COM SUB).
const COLS = { ent: S.ent, sai: S.sai, aliq: S.aliq, sai2: S.sai2, aliqSai2: S.aliqSai2,
  nfce: S.nfce, aliqnfce: S.aliqNfce, cte: S.cte, aliqcte: S.aliqCte,
  tom: S.tom, pres: S.pres, aliqs: S.aliqS, reinf: S.reinf, pgdas: S.pgdas,
  sint: S.sint, ex0: S.sai2, exaliq0: S.aliqSai2 };
const TIPOS_P = { ent: 'num', sai: 'num', nfce: 'num', tom: 'num', pres: 'num',
  icms: 'num', ibs: 'num', cbs: 'num', ir: 'mix', csll: 'mix', dime: 'txt',
  sped: 'txt', efd: 'txt', ircsll: 'txt', mit: 'txt' };
const COLS_P = { ent: P.ent, sai: P.sai, nfce: P.nfce, tom: P.tom, pres: P.pres,
  icms: P.icms, ibs: P.ibs, cbs: P.cbs, ir: P.ir, csll: P.csll, dime: P.dime,
  sped: P.sped, efd: P.efd, ircsll: P.ircsll, mit: P.mit };
// ---- Módulos por empresa ——
// Simples: 3 grupos com cor na tela. O módulo 1 (NF-e) é UMA escolha
// entre 3 variantes (radio): 'simples' (NF Entrada + NF Saída),
// 'nfce' (NF Entrada + NF Saída + NFC-e) ou 'comsub' (NF Entrada + NF
// SEM SUB + NF COM SUB, sem NFC-e — a NFC-e fica englobada nas saídas).
// COM SUB e NFC-e são mutuamente exclusivos: não há coluna NFC-e na
// variante COM SUB nem coluna COM SUB na variante NFC-e. O módulo 2 é
// CTE / Recibo (liga/desliga) e o módulo 3 é NFS-e (Tomador +
// Prestador, com UMA alíquota compartilhada; liga/desliga). O Presumido
// continua por campo (não muda). Os demais campos são sempre visíveis:
// Simples calculado, REINF, PGDAS, Sintegra; Icms/Ibs/Cbs/IR/CSLL e os
// 5 status do Presumido.
// A config do Simples é: m1 = variante ('simples'|'nfce'|'comsub'),
// m2/m3 = TRUE/FALSE. O frontend recebe o mapa por campo resolvido
// (ent/sai/sai2/nfce/cte/tom/pres), então a lógica de ativos/extras/
// cálculo não muda de forma.
const MODULOS = {
  simples: [
    { chave: 'm1', rotulo: 'Módulo 1 — NF-e', variante: true },
    { chave: 'm2', rotulo: 'Módulo 2 — CTE / Recibo' },
    { chave: 'm3', rotulo: 'Módulo 3 — NFS-e' }
  ],
  presumido: [
    { chave: 'ent', rotulo: 'Entradas', cols: [P.ent] },
    { chave: 'sai', rotulo: 'Saídas', cols: [P.sai] },
    { chave: 'nfce', rotulo: 'NFC-e', cols: [P.nfce] },
    { chave: 'tom', rotulo: 'Tomados', cols: [P.tom] },
    { chave: 'pres', rotulo: 'Prestados', cols: [P.pres] }
  ]
};
// Variantes do módulo 1 do Simples. A alíquota é implícita: cada saída
// tem a sua coluna de alíquota na tabela e no formulário — por isso a
// tela de configuração mostra só os nomes dos campos, sem "(ALIQUOTA)".
const VARIANTES_M1 = {
  simples: { rotulo: 'NF Entrada + NF Saída' },
  nfce: { rotulo: 'NF Entrada + NF Saída + NFC-e' },
  comsub: { rotulo: 'NF Entrada + NF Sem Sub + NF Com Sub' }
};
// Colunas da tabela de cada campo de valor (para o backfill de 'X' e a
// linha nova).
const COLS_MODULO = {
  simples: { ent: [S.ent], sai: [S.sai, S.aliq], sai2: [S.sai2, S.aliqSai2],
    nfce: [S.nfce, S.aliqNfce], cte: [S.cte, S.aliqCte], tom: [S.tom],
    pres: [S.pres, S.aliqS] },
  presumido: { ent: [P.ent], sai: [P.sai], nfce: [P.nfce], tom: [P.tom], pres: [P.pres] }
};
// Colunas da aba Modulos (união das chaves dos dois regimes). m1 guarda
// a variante ('simples'|'nfce'|'comsub'); m2/m3 e as colunas do
// Presumido guardam TRUE/FALSE. A coluna 'nfce' é do Presumido — no
// Simples a NFC-e é decidida pela variante (campo m1).
const MODULOS_COLS = { m1: 2, m2: 3, m3: 4, ent: 5, sai: 6, nfce: 7, tom: 8, pres: 9 };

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
    sh.appendRow(['Código', 'Observações', 'Cidade', 'ICMS', 'IBS', 'CBS', 'PRESUNÇÃO']);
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

// ---- Aba "Modulos": módulos de valor de cada empresa ——
// Criada se não existir — igual a Obs/Prioridade. Cabeçalho: Código +
// m1 (variante do Simples) + m2 + m3 + as chaves do Presumido. Sem
// linha para a empresa, os módulos são deduzidos dos dados
// (comportamento de hoje).
function modulos_(criar) {
  let sh = planilha_().getSheetByName('Modulos');
  if (!sh && criar) {
    sh = planilha_().insertSheet('Modulos');
    sh.appendRow(['Código', 'm1', 'm2', 'm3', 'ent', 'sai', 'nfce', 'tom', 'pres']);
  }
  return sh;
}
// Config de módulos da empresa (só as chaves do regime) ou null quando
// nunca foi configurada. Uma linha no formato antigo (por campo, com
// 'ent' na coluna B, ou com variante inválida em m1) vale como sem
// config — o comportamento legado. No Simples, m1 vazio é config válida:
// módulo 1 DESLIGADO (empresa só de serviço, sem NF-e).
function lerModulos_(cod, regime) {
  const sh = modulos_(false);
  if (!sh) return null;
  const cab = sh.getRange(1, 1, 1, 9).getValues()[0];
  if (String(cab[1] || '') !== 'm1') return null; // formato antigo: sem config
  const r = linhaPorCod_(sh, cod, false);
  if (r < 0) return null;
  const v = sh.getRange(r, 1, 1, 9).getValues()[0];
  const cfg = {};
  if (regime === 'simples') {
    const variante = String(v[MODULOS_COLS.m1 - 1] || '').trim();
    if (variante !== '' && !VARIANTES_M1[variante]) return null; // variante inválida: sem config
    cfg.m1 = variante === '' ? null : variante; // m1 vazio = módulo 1 desligado
    cfg.m2 = v[MODULOS_COLS.m2 - 1] === true;
    cfg.m3 = v[MODULOS_COLS.m3 - 1] === true;
  } else {
    MODULOS[regime].forEach(m => { cfg[m.chave] = v[MODULOS_COLS[m.chave] - 1] === true; });
  }
  return cfg;
}
// Grava a linha da empresa na aba Modulos (sem backfill). Se a aba ainda
// estiver no formato antigo (por campo), o cabeçalho é reescrito para o
// novo — a funcionalidade anterior não foi publicada, então não há
// config real para migrar.
function gravarModulos_(cod, regime, cfg) {
  const sh = modulos_(true);
  const cab = sh.getRange(1, 1, 1, 9).getValues()[0];
  if (String(cab[1] || '') !== 'm1') {
    sh.getRange(1, 1, 1, 9).setValues([['Código', 'm1', 'm2', 'm3', 'ent', 'sai', 'nfce', 'tom', 'pres']]);
  }
  const r = linhaPorCod_(sh, cod, true);
  if (regime === 'simples') {
    sh.getRange(r, MODULOS_COLS.m1).setValue(cfg && VARIANTES_M1[cfg.m1] ? cfg.m1 : ''); // '' = módulo 1 desligado
    sh.getRange(r, MODULOS_COLS.m2).setValue(cfg && cfg.m2 === true);
    sh.getRange(r, MODULOS_COLS.m3).setValue(cfg && cfg.m3 === true);
  } else {
    Object.keys(MODULOS_COLS).forEach(k => {
      sh.getRange(r, MODULOS_COLS[k]).setValue(cfg && cfg[k] === true);
    });
  }
  return cfg;
}
// Módulos resolvidos (por campo, como o frontend usa): a config tem
// prioridade; sem config, vale o deduzido dos dados (o comportamento de
// hoje). No Simples, o módulo 1 é OPCIONAL: desligado (m1 null), nenhum
// campo de NF-e aparece (ent/sai/sai2/nfce desligados); ligado, a
// variante decide os campos: 'comsub' liga sai2, 'nfce' liga nfce,
// 'simples' não liga nenhum dos dois. m2 liga cte, m3 liga tom/pres.
function resolverModulos_(regime, cfg, deduzido) {
  if (regime === 'simples') {
    if (!cfg) return deduzido;
    if (!cfg.m1) return { ent: false, sai: false, sai2: false, nfce: false,
      cte: !!cfg.m2, tom: !!cfg.m3, pres: !!cfg.m3 };
    return {
      ent: true, sai: true,
      sai2: cfg.m1 === 'comsub',
      nfce: cfg.m1 === 'nfce',
      cte: !!cfg.m2,
      tom: !!cfg.m3, pres: !!cfg.m3
    };
  }
  const out = {};
  MODULOS[regime].forEach(m => {
    out[m.chave] = cfg ? !!cfg[m.chave] : !!deduzido[m.chave];
  });
  return out;
}
// Salva os módulos da empresa e preenche com 'X' as células em branco
// dos módulos desativados nas linhas dela (qualquer ano). Valores
// existentes nunca são apagados — se o módulo voltar, eles reaparecem.
// O backfill usa os módulos resolvidos (por campo): trocar a variante
// do módulo 1 marca 'X' nos brancos das colunas fora da variante nova
// (ex.: de 'nfce' para 'comsub', os brancos de NFC-e viram X).
function salvarModulos(cod, regime, mods) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    cod = String(cod || '').trim();
    if (!/^\d+$/.test(cod)) throw new Error('Código inválido');
    const reg = regime === 'presumido' ? 'presumido' : 'simples';
    const cfg = {};
    if (reg === 'simples') {
      cfg.m1 = mods && mods.m1 === null ? null : (mods && VARIANTES_M1[mods.m1] ? mods.m1 : 'simples');
      cfg.m2 = mods && mods.m2 === true;
      cfg.m3 = mods && mods.m3 === true;
    } else {
      MODULOS[reg].forEach(m => { cfg[m.chave] = mods && mods[m.chave] === true; });
    }
    gravarModulos_(cod, reg, cfg);
    const nomeTabela = reg === 'presumido' ? 'PRESUMIDO' : 'SIMPLES';
    const tsh = planilha_().getSheetByName(nomeTabela);
    if (tsh) {
      const vals = tsh.getDataRange().getValues();
      const letras = 'ABCDEFGHIJKLMNOPQRSTU';
      const resolvidos = resolverModulos_(reg, cfg, null);
      const a1 = [];
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][2]) !== cod) continue;
        Object.keys(COLS_MODULO[reg]).forEach(ch => {
          if (resolvidos[ch] !== false) return;
          COLS_MODULO[reg][ch].forEach(c => {
            if (disp_(vals[i][c - 1]) === '') a1.push(letras[c - 1] + (i + 1));
          });
        });
      }
      if (a1.length) tsh.getRangeList(a1).setValue('X');
    }
    CacheService.getScriptCache().remove('empresas3');
    return { ok: true, modulos: cfg };
  } finally {
    lock.releaseLock();
  }
}
// Linha nova (primeiro lançamento do mês): já nasce com 'X' nas colunas
// dos módulos desativados — só quando há config; sem config, nasce em
// branco como hoje. Usa os módulos resolvidos (por campo), então trocar
// a variante marca 'X' também nas colunas fora da variante nova.
function preencherXNovaLinha_(sh, linha, regime, cfg) {
  if (!cfg) return;
  const resolvidos = resolverModulos_(regime, cfg, null);
  Object.keys(COLS_MODULO[regime]).forEach(ch => {
    if (resolvidos[ch] !== false) return;
    COLS_MODULO[regime][ch].forEach(c => sh.getRange(linha, c).setValue('X'));
  });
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

// Observações, cidade, procuração e parâmetros da empresa (aba Obs: B, C, H, D–G).
function obsEmpresa_(cod) {
  let obsEditada = null, cidade = '', procuracao = '';
  const parametros = { icms: '', ibs: '', cbs: '', presuncao: '' };
  const so = obs_(false);
  if (so) {
    const r = linhaPorCod_(so, cod, false);
    if (r > 0) {
      obsEditada = String(so.getRange(r, 2).getValue());
      cidade = String(so.getRange(r, 3).getValue() || '').trim();
      procuracao = String(so.getRange(r, 8).getValue() || '').trim();
      // Parâmetros (fração, ex.: 0,12 = 12%) ou '' quando vazio.
      const chaves = ['icms', 'ibs', 'cbs', 'presuncao'];
      chaves.forEach((k, i) => {
        const v = so.getRange(r, 4 + i).getValue();
        parametros[k] = typeof v === 'number' ? v : (disp_(v) === '' ? '' : v);
      });
    }
  }
  return { obsEditada: obsEditada, cidade: cidade, procuracao: procuracao, parametros: parametros };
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

// Índice (ano-mês -> linha) de uma tabela, para o histórico.
function mapaTabela_(vals, cod) {
  const mapa = {};
  if (!vals) return mapa;
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][2]) !== String(cod)) continue;
    mapa[Number(vals[i][0]) + '-' + Number(vals[i][1])] = vals[i];
  }
  return mapa;
}
// Histórico de 36 meses (ano-1, ano, ano+1) para a janela deslizante da
// tela da empresa: 5 meses antes do selecionado, o selecionado no centro
// (6ª linha), 6 depois. Meses sem linha na planilha saem em branco.
// Cada registro traz ano, mes (0-based) e os mesmos campos do mês.
function historicoSimples_(vals, ano, cod, modulos) {
  const mapa = mapaTabela_(vals, cod);
  const n = x => typeof x === 'number' ? x : 0;
  const out = [];
  for (let a = ano - 1; a <= ano + 1; a++) for (let m = 1; m <= 12; m++) {
    const row = mapa[a + '-' + m];
    const g = c => row ? (row[c - 1] == null ? '' : row[c - 1]) : '';
    out.push({ ano: a, mes: m - 1, ent: g(S.ent), sai: g(S.sai), aliq: g(S.aliq),
      sai2: g(S.sai2), aliqSai2: g(S.aliqSai2), nfce: g(S.nfce), aliqNfce: g(S.aliqNfce),
      cte: g(S.cte), aliqCte: g(S.aliqCte), tom: g(S.tom), pres: g(S.pres),
      aliqs: g(S.aliqS), simples: g(S.simples), reinf: g(S.reinf),
      pgdas: g(S.pgdas), sint: g(S.sint),
      // extra: igual ao do getEmpresaSimples_ — 0 quando o módulo COM SUB
      // está desativado na config.
      extra: (modulos && modulos.sai2 === false) ? 0 : Math.round(n(g(S.sai2)) * n(g(S.aliqSai2)) * 100) / 100 });
  }
  return out;
}
function historicoPres_(vals, ano, cod) {
  const mapa = mapaTabela_(vals, cod);
  const out = [];
  for (let a = ano - 1; a <= ano + 1; a++) for (let m = 1; m <= 12; m++) {
    const row = mapa[a + '-' + m];
    const g = c => row ? (row[c - 1] == null ? '' : row[c - 1]) : '';
    out.push({ ano: a, mes: m - 1, ent: g(P.ent), sai: g(P.sai), nfce: g(P.nfce),
      tom: g(P.tom), pres: g(P.pres), icms: g(P.icms), ibs: g(P.ibs),
      cbs: g(P.cbs), ir: g(P.ir), csll: g(P.csll), dime: g(P.dime),
      sped: g(P.sped), efd: g(P.efd), ircsll: g(P.ircsll), mit: g(P.mit) });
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
  // Módulos resolvidos: a config (aba Modulos) tem prioridade; sem ela,
  // vale o deduzido dos dados (o comportamento de hoje).
  const cfgMod = lerModulos_(e.cod, 'simples');
  // Sem config, o módulo 1 é deduzido dos dados: ligado só quando há
  // valor (não-X, não-branco) em NF-e entrada, saída SEM SUB ou saída
  // COM SUB no ano de trabalho. Valores só na NFC-e NÃO ligam o
  // módulo 1 (ex.: 82 ALIANÇA é só prestadora de serviço; a NFC-e
  // dela — COM RET. — era só para cálculo antigamente e fica escondida,
  // nunca apagada). Com o módulo 1 ligado, a variante é derivada
  // (COM SUB -> 3, NFC-e -> 2, senão 1).
  const temNfe = temValor(ent) || temValor(sai) || temValor(sai2);
  const modulos = resolverModulos_('simples', cfgMod, {
    ent: temNfe, sai: temNfe, sai2: temValor(sai2), nfce: temNfe && temValor(nfce),
    cte: true, tom: true, pres: true });
  const temSai2 = modulos.sai2;
  const temNfce = modulos.nfce;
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
    // Simples no frontend não ficar abaixo do real. Módulo COM SUB
    // desativado na config: entra como 0.
    extra: modulos.sai2 ? Math.round(n(sai2[i]) * n(aliqSai2[i]) * 100) / 100 : 0
  }));
  // Com config, o módulo ativo fica editável mesmo com X o ano todo; sem
  // config, vale a regra do all-X (campo desativado quando a coluna é só X).
  // `modulos` já é o mapa por campo resolvido (variante -> campos), então
  // é ele que manda aqui — a config bruta é por grupo (m1/m2/m3).
  const at = (ch, arr) => cfgMod ? !!modulos[ch] : ativo(arr);
  const ativos = { ent: at('ent', ent), sai: at('sai', sai), cte: at('cte', cte),
    tom: at('tom', tom), pres: at('pres', pres),
    // REINF e Sintegra são sempre preenchíveis em todas as empresas,
    // mesmo com X o ano todo — o X é só o valor padrão, não um bloqueio.
    reinf: true, pgdas: true, sint: true,
    aliq: cfgMod ? !!modulos.sai : (ativo(aliq) || ativo(aliqSai2) || ativo(aliqNfce) || ativo(aliqCte)),
    aliqs: cfgMod ? !!modulos.pres : ativo(aliqS),
    nfce: cfgMod ? !!modulos.nfce : temNfce };
  if (temSai2) { ativos.ex0 = cfgMod ? !!modulos.sai2 : ativo(sai2); ativos.exaliq0 = cfgMod ? !!modulos.sai2 : ativo(sai2); }
  ativos.aliqcte = at('cte', cte);
  ativos.aliqnfce = at('nfce', nfce);
  const extras = temSai2 ? [{ rotulo: 'NFe saída COM SUB', col: S.sai2, grupo: 'nf',
    chave: 'sai2', valores: sai2, aliqVal: aliqSai2 }] : [];
  return {
    aba: e.cod, regime: 'simples', nome: e.nome, cod: e.cod, cnpj: e.cnpj,
    cidade: obs.cidade, procuracao: obs.procuracao, ano: ano, historico: historicoSimples_(vals, ano, e.cod, modulos),
    // Com COM SUB, a principal leva o rótulo real em vez de "Saídas".
    rotSai: temSai2 ? 'NFe saída SEM SUB' : '',
    // Módulos resolvidos e se a empresa já foi configurada (sem config,
    // a tela continua deduzindo dos dados, como hoje).
    modulos: modulos, temConfig: !!cfgMod,
    meses: meses, ativos: ativos, nfce: nfce, extras: extras,
    obs: [], obsEditada: obs.obsEditada
  };
}

function getEmpresaPres_(e, ano, obs) {
  const pp = planilha_().getSheetByName('PRESUMIDO');
  const vals = pp ? pp.getDataRange().getValues() : null;
  const col = c => colMeses_(vals, ano, e.cod, c);
  const ent = col(P.ent), sai = col(P.sai), nfce = col(P.nfce),
    tom = col(P.tom), pres = col(P.pres), icms = col(P.icms),
    ibs = col(P.ibs), cbs = col(P.cbs), ir = col(P.ir), csll = col(P.csll),
    dime = col(P.dime), sped = col(P.sped), efd = col(P.efd),
    ircsll = col(P.ircsll), mit = col(P.mit);
  const todosX = arr => arr.length === 12 && arr.every(x => disp_(x).toUpperCase() === 'X');
  const meses = MESES.map((_, i) => ({
    ent: ent[i], sai: sai[i], nfce: nfce[i], tom: tom[i], pres: pres[i],
    icms: icms[i], ibs: ibs[i], cbs: cbs[i], ir: ir[i], csll: csll[i],
    dime: dime[i], sped: sped[i], efd: efd[i], ircsll: ircsll[i], mit: mit[i]
  }));
  const nst = MESES.map((_, i) => [dime[i], sped[i], efd[i], ircsll[i], mit[i]]
    .filter(x => disp_(x) !== '').length);
  const status = nst.map(n => n === 5 ? 'FEITO' : '');
  // Módulos resolvidos: a config (aba Modulos) tem prioridade; sem ela,
  // vale o deduzido dos dados (o comportamento de hoje).
  const cfgMod = lerModulos_(e.cod, 'presumido');
  const modulos = resolverModulos_('presumido', cfgMod, {
    ent: true, sai: true, nfce: true, tom: true, pres: true });
  // Com config, o módulo ativo fica editável mesmo com X o ano todo; sem
  // config, vale a regra do all-X.
  const at = (ch, arr) => cfgMod ? !!cfgMod[ch] : !todosX(arr);
  return {
    aba: e.cod, regime: 'presumido', nome: e.nome, cod: e.cod, cnpj: e.cnpj,
    cidade: obs.cidade, procuracao: obs.procuracao, ano: ano, historico: historicoPres_(vals, ano, e.cod), meses: meses, parametros: obs.parametros,
    // Módulos resolvidos e se a empresa já foi configurada.
    modulos: modulos, temConfig: !!cfgMod,
    // Valores com X o ano todo desativam o campo; status sempre ativos.
    ativos: { ent: at('ent', ent), sai: at('sai', sai), nfce: at('nfce', nfce),
      tom: at('tom', tom), pres: at('pres', pres),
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
    const cfgMod = lerModulos_(cod, 'simples');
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
      // Linha nova já nasce com 'X' nas colunas dos módulos desativados.
      preencherXNovaLinha_(sh, linha, 'simples', cfgMod);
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
    // A NFC-e usa a alíquota da saída (é uma alíquota só — a coluna L
    // não é lida nem gravada). A alíquota do CTE é a guardada na coluna
    // N, mesmo quando a coluna está escondida na tela (só aparece
    // quando difere da saída: 74, 76 e 182); alíquota legada gravada
    // como texto ("11,80%" na 145) é interpretada sem ser alterada.
    // (texto como "X" vale 0 e não entra na soma; módulo desativado na
    // config também entra como 0)
    const r = sh.getRange(linha, 1, 1, 21).getValues()[0];
    const n = x => typeof x === 'number' ? x : 0;
    const g = c => n(r[c - 1]);
    const aliqCelula = c => {
      const x = r[c - 1];
      if (typeof x === 'number') return x;
      if (typeof x === 'string' && /%\s*$/.test(x.trim())) {
        const v = numBR_(x) / 100;
        return isNaN(v) ? 0 : v;
      }
      return 0;
    };
    const termo = (col, aliqCol) => g(col) * (aliqCol ? aliqCelula(aliqCol) : 0);
    // Módulo desativado na config entra como 0 — resolvido por campo
    // (a config bruta é por grupo: m1/m2/m3).
    const mod = cfgMod ? resolverModulos_('simples', cfgMod, null) : null;
    const tm = (ch, col, aliqCol) => (!mod || mod[ch] !== false) ? termo(col, aliqCol) : 0;
    const simples = Math.round((tm('sai', S.sai, S.aliq) + tm('sai2', S.sai2, S.aliqSai2)
      + tm('nfce', S.nfce, S.aliq) + tm('cte', S.cte, S.aliqCte)
      + tm('pres', S.pres, S.aliqS)) * 100) / 100;
    if (formulas[S.simples - 1]) { pulados.push(sh.getRange(linha, S.simples).getA1Notation()); puladosCampos.push('simples'); }
    else sh.getRange(linha, S.simples).setValue(simples);

    CacheService.getScriptCache().remove('empresas3');
    return { pulados: pulados, puladosCampos: puladosCampos, simples: simples };
  } finally {
    lock.releaseLock();
  }
}

// Escreve um valor calculado respeitando fórmula na célula: com fórmula,
// registra em pulados e não sobrescreve.
function gravarCalc_(sh, linha, formulas, col, chave, valor, pulados, puladosCampos) {
  if (formulas[col - 1]) { pulados.push(sh.getRange(linha, col).getA1Notation()); puladosCampos.push(chave); return; }
  const cel = sh.getRange(linha, col);
  if (valor === '' || valor == null) cel.clearContent(); else cel.setValue(valor);
}

// Somas do trimestre (3 meses) de SAIDA e PRESTADOS, lidas da tabela.
// X/branco vale 0. mes é 0-based; o trimestre é o do mês dado.
function somasTrimestre_(sh, ano, cod, mes, cfgMod) {
  const vals = sh.getDataRange().getValues();
  const ini = Math.floor(mes / 3) * 3; // 0, 3, 6 ou 9
  let qSai = 0, qPres = 0;
  for (let m = ini; m < ini + 3; m++) {
    const lin = linhaTabela_(vals, ano, m + 1, cod);
    if (lin < 0) continue;
    const row = vals[lin - 1];
    // Módulo desativado na config entra como 0 na soma do trimestre.
    qSai += (cfgMod && cfgMod.sai === false) ? 0 : (typeof row[P.sai - 1] === 'number' ? row[P.sai - 1] : 0);
    qPres += (cfgMod && cfgMod.pres === false) ? 0 : (typeof row[P.pres - 1] === 'number' ? row[P.pres - 1] : 0);
  }
  return { qSai: qSai, qPres: qPres };
}

// Recalcula e grava os campos calculados do Presumido numa linha.
// ICMS = saída × taxa ICMS (padrão 12%); 'X' quando a saída é 'X',
// em branco quando a saída está em branco (igual ao histórico migrado).
// IBS/CBS = (saída + prestados − ICMS) × taxa: o ICMS é creditado,
// deduzido da base antes de aplicar a taxa; em branco quando a taxa está
// vazia ou quando saída e prestados são ambos não-numéricos (X/branco
// vale 0, e o crédito é 0 quando o ICMS é X/em branco).
// IR/CSLL só em mês de trimestre e com PRESUNÇÃO preenchida (exceto a 127):
// base IR = (SAIDA trim × 8%) + (PRES trim × PRESUNÇÃO);
// IR = base IR × 15% + 10% sobre o que passar de 60.000;
// base CSLL = (SAIDA trim × 12%) + (PRES trim × 32% — fixo);
// CSLL = base CSLL × 9%. Arredonda só no fim, com precisão total no meio.
// soIrCsll=true grava só IR/CSLL (propagação para o fechamento do trimestre).
// Devolve os valores calculados.
function recalcularPresumido_(sh, linha, formulas, params, presuncao, mes, igreja, pulados, puladosCampos, soIrCsll, cfgMod) {
  const out = {};
  // 127 IGREJA: dados sempre em branco — nunca recalcula nada.
  if (igreja) return out;
  const r = sh.getRange(linha, 1, 1, 20).getValues()[0];
  const nn = x => typeof x === 'number' ? x : 0;
  const isNum = x => typeof x === 'number';
  // Módulo desativado na config entra como vazio (0 nos cálculos).
  const saiV = (cfgMod && cfgMod.sai === false) ? '' : r[P.sai - 1];
  const presV = (cfgMod && cfgMod.pres === false) ? '' : r[P.pres - 1];
  if (!soIrCsll) {
    const taxaIcms = typeof params.icms === 'number' ? params.icms : 0.12;
    // ICMS: 'X' quando a saída é 'X'; em branco quando a saída está em
    // branco (igual ao histórico migrado); número nos demais casos.
    const icms = isNum(saiV) ? Math.round(saiV * taxaIcms * 100) / 100
      : (String(saiV).toUpperCase() === 'X' ? 'X' : '');
    out.icms = icms;
    gravarCalc_(sh, linha, formulas, P.icms, 'icms', icms, pulados, puladosCampos);
    // Crédito de ICMS: o ICMS calculado é deduzido da base de IBS/CBS
    // (ICMS 'X'/em branco vale 0 de crédito).
    const creditoIcms = typeof icms === 'number' ? icms : 0;
    ['ibs', 'cbs'].forEach(k => {
      const t = typeof params[k] === 'number' ? params[k] : null;
      let v = '';
      if (t != null && (isNum(saiV) || isNum(presV))) v = Math.round((nn(saiV) + nn(presV) - creditoIcms) * t * 100) / 100;
      out[k] = v;
      gravarCalc_(sh, linha, formulas, P[k], k, v, pulados, puladosCampos);
    });
  }
  const trim = TRIMESTRE.indexOf(mes) >= 0;
  if (trim && presuncao != null && !igreja) {
    const ano = Number(r[P.ano - 1]);
    const cod = String(r[P.cod - 1]);
    const s = somasTrimestre_(sh, ano, cod, mes, cfgMod);
    const baseIR = s.qSai * 0.08 + s.qPres * presuncao;
    const ir = Math.round((baseIR * 0.15 + Math.max(0, baseIR - 60000) * 0.10) * 100) / 100;
    // CSLL: SAIDA × 12% + PRESTADOS × 32% (fixo — verificado na 169:
    // IR usa 16% nos prestados, CSLL usa 32%), × 9%.
    const baseCSLL = s.qSai * 0.12 + s.qPres * 0.32;
    const csll = Math.round(baseCSLL * 0.09 * 100) / 100;
    out.ir = ir; out.csll = csll;
    gravarCalc_(sh, linha, formulas, P.ir, 'ir', ir, pulados, puladosCampos);
    gravarCalc_(sh, linha, formulas, P.csll, 'csll', csll, pulados, puladosCampos);
  }
  return out;
}

// Salva o mês do Presumido: ICMS/IBS/CBS e (no trimestre, com PRESUNÇÃO)
// IR/CSLL são recalculados no backend; o frontend só mostra a prévia.
function salvarMesPresumido(cod, mes, dados) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    cod = String(cod || '').trim();
    const ano = anoTrabalho_();
    const mesNum = mes + 1;
    const cfgMod = lerModulos_(cod, 'presumido');
    const sh = planilha_().getSheetByName('PRESUMIDO');
    let vals = sh.getDataRange().getValues();
    let linha = linhaTabela_(vals, ano, mesNum, cod);
    const trim = TRIMESTRE.indexOf(mes) >= 0;
    const igreja = cod === IGREJA;
    if (linha < 0) {
      const cad = cadastro_();
      const e = cad.presumido.find(x => x.cod === cod);
      if (!e) throw new Error('Empresa não encontrada: ' + cod);
      const nova = Array(20).fill('');
      nova[0] = ano; nova[1] = mesNum; nova[2] = Number(cod);
      nova[3] = e.nome; nova[4] = e.cnpj;
      // Mês fora do trimestre: IR/CSLL nascem '---' e o status X
      // (exceto a 127, que fica tudo em branco).
      if (!trim && !igreja) { nova[13] = '---'; nova[14] = '---'; nova[18] = 'X'; }
      sh.appendRow(nova);
      linha = sh.getLastRow();
      sh.getRange(linha, P.cnpj).setNumberFormat('@').setValue(e.cnpj);
      // Linha nova já nasce com 'X' nas colunas dos módulos desativados.
      preencherXNovaLinha_(sh, linha, 'presumido', cfgMod);
      vals = sh.getDataRange().getValues();
    }
    const formulas = sh.getRange(linha, 1, 1, 20).getFormulas()[0];
    const params = obsEmpresa_(cod).parametros || {};
    const presuncao = typeof params.presuncao === 'number' ? params.presuncao : null;
    const novos = {};
    Object.keys(dados).forEach(k => { const tipo = TIPOS_P[k]; if (tipo) novos[k] = converter_(tipo, dados[k]); });
    // Campos calculados nunca vêm do payload: o backend é a fonte da verdade.
    delete novos.icms; delete novos.ibs; delete novos.cbs;
    // Com PRESUNÇÃO e no trimestre, IR/CSLL também são calculados.
    if (trim && presuncao != null && !igreja) { delete novos.ir; delete novos.csll; }
    // Normalização trimestral: fora do trimestre, IR/CSLL são '---' e o
    // status vazio vira X (exceto a 127).
    if (!trim && !igreja) {
      novos.ir = '---'; novos.csll = '---';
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

    // Recálculo no backend (ICMS/IBS/CBS sempre; IR/CSLL no trimestre).
    const calc = recalcularPresumido_(sh, linha, formulas, params, presuncao, mes, igreja, pulados, puladosCampos, false, cfgMod);

    // Propagação: ao salvar qualquer mês, se o fechamento do trimestre já
    // tiver linha, recalcula o IR/CSLL dele (a correção de um mês não
    // deixa o fechamento desatualizado). Exceto a 127.
    if (presuncao != null && !igreja) {
      const fech = TRIMESTRE.find(t => Math.floor(t / 3) === Math.floor(mes / 3));
      if (fech != null && fech !== mes) {
        const v2 = sh.getDataRange().getValues();
        const linF = linhaTabela_(v2, ano, fech + 1, cod);
        if (linF > 0) {
          const formF = sh.getRange(linF, 1, 1, 20).getFormulas()[0];
          recalcularPresumido_(sh, linF, formF, params, presuncao, fech, igreja, pulados, puladosCampos, true, cfgMod);
        }
      }
    }

    CacheService.getScriptCache().remove('empresas3');
    return { pulados: pulados, puladosCampos: puladosCampos, calc: calc };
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

// Procuração da empresa: campo próprio, guardado na aba "Obs" (coluna H),
// igual à Cidade (coluna C): salva ao sair do campo.
function salvarProcuracao(cod, procuracao) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = obs_(true);
    if (!sh.getRange(1, 8).getValue()) sh.getRange(1, 8).setValue('Procuração');
    const r = linhaPorCod_(sh, cod, true);
    sh.getRange(r, 8).setNumberFormat('@').setValue(String(procuracao || '').trim().toUpperCase());
  } finally {
    lock.releaseLock();
  }
}

// Parâmetros do Presumido (ICMS, IBS, CBS, PRESUNÇÃO): um por empresa,
// guardados na aba "Obs" (colunas D–G), salvos ao sair do campo como a
// Cidade. Só grava as chaves presentes em p. Tolera Obs antiga só com
// A–C (cria os cabeçalhos D–G se faltarem).
function salvarParametros(cod, p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = obs_(true);
    ['ICMS', 'IBS', 'CBS', 'PRESUNÇÃO'].forEach((h, i) => {
      if (!sh.getRange(1, 4 + i).getValue()) sh.getRange(1, 4 + i).setValue(h);
    });
    const r = linhaPorCod_(sh, cod, true);
    ['icms', 'ibs', 'cbs', 'presuncao'].forEach((k, i) => {
      if (!(k in p)) return;
      const cel = sh.getRange(r, 4 + i);
      const v = converter_('pct', p[k]);
      if (v === '') cel.clearContent(); else cel.setValue(v);
    });
    return { ok: true };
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
      const cols = ['P', 'Q', 'R', 'S', 'T'];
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
    // Módulos escolhidos na criação (quando informados): gravados na aba
    // Modulos; a primeira linha do mês já nasce com 'X' nos desativados.
    // No Simples, m1 é a variante ('simples'|'nfce'|'comsub') ou null
    // (módulo 1 desligado — empresa só de serviço, sem NF-e).
    if (d.modulos) {
      const cfg = {};
      if (regime === 'simples') {
        cfg.m1 = d.modulos.m1 === null ? null : (VARIANTES_M1[d.modulos.m1] ? d.modulos.m1 : 'simples');
        cfg.m2 = d.modulos.m2 === true;
        cfg.m3 = d.modulos.m3 === true;
      } else {
        MODULOS[regime].forEach(m => { cfg[m.chave] = d.modulos[m.chave] === true; });
      }
      gravarModulos_(cod, regime, cfg);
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
    ['Obs', 'Prioridade', 'Modulos'].forEach(nome => {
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
