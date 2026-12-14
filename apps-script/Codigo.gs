// ============================================================
// COOPANEST-PE — Painel do Fluxo SES
// Codigo.gs — Web App (API JSON) + login por código no e-mail
// ============================================================
// INSTALAÇÃO (detalhes no README.md):
// 1. Planilha nova (conta Google institucional) > Extensões > Apps Script
// 2. Cole Prazos.gs e Codigo.gs; execute instalar() UMA VEZ
// 3. Implantar > Nova implantação > App da Web
//    - Executar como: Eu   - Quem pode acessar: Qualquer pessoa
// 4. Cole a URL em app/config.js (APPS_URL)
// ============================================================

var ABAS = {
  Processos: ['id', 'unidade', 'competencia', 'tipo', 'valorInicial', 'valorLiberado', 'valorPago', 'recibo', 'revisar', 'obs', 'criadoEm'],
  Etapas:    ['id', 'cod', 'data', 'sei', 'valor', 'obs', 'por', 'em'],
  Unidades:  ['sigla', 'nome', 'contato', 'tipos', 'ativa'],
  Config:    ['chave', 'valor'],
  Feriados:  ['data', 'descricao'],
  Usuarios:  ['email', 'nome', 'papel'],
  Sessoes:   ['token', 'email', 'expira']
};
var ABAS_EXTRAS = { Importacao: null }; // cabeçalho definido em IMPORT_CAB
var CONFIG_PADRAO = { alerta: 5, recibo: 1, atesto: 5, envioRecibo: 1, complemento: 15, prazoRecurso: 15 }; // recibo e envioRecibo em dias ÚTEIS
var TIPOS = ['PISO E PRODUCAO DO PLANTAO', 'PISO E PRODUCAO DO PLANTAO COMPLEMENTO', 'ELETIVAS', 'ELETIVAS COMPLEMENTO'];
var COL_VALOR = { 2: 5, 3: 6, 7: 7 };     // etapa → coluna (base 1) em Processos
var SESSAO_DIAS = 30, CODIGO_MIN = 10, CODIGO_TENTATIVAS = 5, CODIGO_INTERVALO_S = 60, FALHAS_MAX = 10, BLOQUEIO_MIN = 60;

// ── entrada HTTP ─────────────────────────────────────────────
function doGet(e) {
  var p = (e && e.parameter) || {}, req;
  try { req = p.payload ? JSON.parse(p.payload) : p; }
  catch (err) { return _json({ ok: false, erro: 'payload' }); }
  var out;
  try { out = rotear(req, new Date()); }
  catch (err) { out = { ok: false, erro: 'interno', msg: String(err && err.message || err) }; }
  return _json(out);
}
function doPost(e) { return doGet({ parameter: { payload: e && e.postData && e.postData.contents } }); }

function _json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function rotear(req, agora) {
  switch (req.action) {
    case 'cooperados':  return acaoCooperados(agora);
    case 'pedirCodigo': return acaoPedirCodigo(req.email, agora);
    case 'entrar':      return acaoEntrar(req.email, req.codigo, agora);
  }
  var usuario = _sessao(req.token, agora);
  if (!usuario) return { ok: false, erro: 'sessao' };
  switch (req.action) {
    case 'dados':             return acaoDados(agora);
    case 'registrarLote':     return acaoRegistrarLote(req.itens || [], usuario, agora);
    case 'criarProcesso':     return acaoCriarProcesso(req, agora);
    case 'atualizarProcesso': return acaoAtualizarProcesso(req);
    case 'sair':              return acaoSair(req.token);
  }
  return { ok: false, erro: 'acao' };
}

// ── leitura da planilha ─────────────────────────────────────
function _aba(nome) {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName(nome);
  if (!s) throw new Error('Aba "' + nome + '" não encontrada — execute instalar()');
  return s;
}
function _linhas(nome) { return _aba(nome).getDataRange().getValues().slice(1); }
function _email(v) { return String(v || '').trim().toLowerCase(); }
function _txt(v) { return v == null ? '' : String(v).trim(); }
function _num(v) {
  if (v === '' || v == null) return null;
  if (typeof v === 'number') return v;
  var s = String(v).replace(/R\$|\s/g, '');
  if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
  var n = Number(s); return isNaN(n) ? null : n;
}
function _data(v) {
  if (!v) return null;
  if (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? null : new Date(v.getFullYear(), v.getMonth(), v.getDate());
  var s = String(v).trim(), m;
  var y, mo, d;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else if ((m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/))) { y = +m[3]; mo = +m[2]; d = +m[1]; }
  else return null;
  var r = new Date(y, mo - 1, d);
  return r.getMonth() === mo - 1 && r.getDate() === d ? r : null;   // recusa 31/02 etc.
}
function _comp(v) {
  if (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]') return _iso(v).slice(0, 7);
  var s = _txt(v), m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})/))) return m[1] + '-' + ('0' + m[2]).slice(-2);
  if ((m = s.match(/^(\d{1,2})\/(\d{4})/))) return m[2] + '-' + ('0' + m[1]).slice(-2);
  return s;
}
function _isoOuNull(d) { return d ? _iso(d) : null; }

function _config() {
  var c = {}; for (var k in CONFIG_PADRAO) c[k] = CONFIG_PADRAO[k];
  _linhas('Config').forEach(function (l) { var n = _num(l[1]); if (l[0] && n != null) c[_txt(l[0])] = n; });
  return c;
}
function _feriados() {
  var s = new Set();
  _linhas('Feriados').forEach(function (l) { var d = _data(l[0]); if (d) s.add(_iso(d)); });
  return s;
}
function _processos() {
  return _linhas('Processos').map(function (l, i) {
    return { linha: i + 2, id: _txt(l[0]), unidade: _txt(l[1]).toUpperCase(), competencia: _comp(l[2]), tipo: _txt(l[3]).toUpperCase(),
             valorInicial: _num(l[4]), valorLiberado: _num(l[5]), valorPago: _num(l[6]), recibo: _txt(l[7]),
             revisar: /^s/i.test(_txt(l[8])), obs: _txt(l[9]) };
  }).filter(function (p) { return p.id; });
}
// registros por processo: { id: { atual: {cod: reg}, historico: [...] } }
function _registros() {
  var por = {};
  _linhas('Etapas').forEach(function (l) {
    var id = _txt(l[0]), cod = Number(l[1]); if (!id || !(cod >= 1 && cod <= 8)) return;
    var semData = /^sem data$/i.test(_txt(l[2]));
    var r = { cod: cod, data: _data(l[2]), semData: semData, sei: _txt(l[3]), valor: _num(l[4]), obs: _txt(l[5]), por: _txt(l[6]), em: l[7] };
    (por[id] = por[id] || { atual: {}, historico: [] }).historico.push(r);
    por[id].atual[cod] = r; // linhas em ordem de gravação → vale a mais recente; data vazia = desfeito
  });
  return por;
}
function _montar(agora) {
  var cfg = _config(), fer = _feriados(), regs = _registros();
  return _processos().map(function (p) {
    var r = regs[p.id] || { atual: {}, historico: [] };
    var atuais = {}; for (var c in r.atual) if (r.atual[c].data || r.atual[c].semData) atuais[c] = r.atual[c];
    p.etapas = calcularEtapas(p, atuais, cfg, fer, agora);
    p.resumo = resumoProcesso(p.etapas);
    p.historico = r.historico;
    return p;
  });
}

// ── ações públicas ──────────────────────────────────────────
function acaoCooperados(agora) {
  var limite = _iso(new Date(agora.getFullYear() - 1, agora.getMonth(), 1)).slice(0, 7);
  var linhas = _montar(agora).filter(function (p) { return p.competencia >= limite && !p.revisar; }).map(function (p) {
    return visaoCooperado(p, p.etapas);
  });
  var unidades = _linhas('Unidades').filter(function (l) { return l[0] && !/^n/i.test(_txt(l[4])); })
    .map(function (l) { return { sigla: _txt(l[0]).toUpperCase(), nome: _txt(l[1]) }; });
  return { ok: true, atualizado: agora.toISOString(), unidades: unidades, linhas: linhas };
}

function acaoPedirCodigo(email, agora) {
  email = _email(email);
  var u = _usuario(email), cache = CacheService.getScriptCache();
  if (!u || _bloqueado(email, agora)) return { ok: true };            // resposta igual: não revela quem é usuário
  var ult = Number(cache.get('ult_' + email) || 0);
  if (agora.getTime() - ult < CODIGO_INTERVALO_S * 1000) return { ok: true };
  var codigo = ('00000' + Math.floor(Math.random() * 1e6)).slice(-6);
  try {
    MailApp.sendEmail(email, 'Código de acesso — Painel do Fluxo SES',
      'Olá, ' + (u.nome || '') + '.\n\nSeu código de acesso ao Painel do Fluxo SES da COOPANEST-PE é: ' + codigo +
      '\n\nEle vale por ' + CODIGO_MIN + ' minutos. Se você não pediu este código, ignore este e-mail.');
  } catch (err) { return { ok: true }; }                               // sem e-mail enviado, nenhum código guardado
  cache.put('cod_' + email, JSON.stringify({ c: codigo, exp: agora.getTime() + CODIGO_MIN * 60000, t: 0 }), CODIGO_MIN * 60);
  cache.put('ult_' + email, String(agora.getTime()), CODIGO_MIN * 60);
  return { ok: true };
}

// Falhas acumuladas por e-mail (não zeram ao pedir código novo): 10 erros → bloqueio de 1 hora
function _bloqueado(email, agora) {
  var f = JSON.parse(CacheService.getScriptCache().get('falhas_' + email) || '{"n":0,"ate":0}');
  return f.ate > agora.getTime();
}
function _registrarFalha(email, agora) {
  var cache = CacheService.getScriptCache(), k = 'falhas_' + email;
  var f = JSON.parse(cache.get(k) || '{"n":0,"ate":0}');
  if (f.ate && f.ate <= agora.getTime()) f = { n: 0, ate: 0 };
  f.n++;
  if (f.n >= FALHAS_MAX) { f.ate = agora.getTime() + BLOQUEIO_MIN * 60000; cache.remove('cod_' + email); }
  cache.put(k, JSON.stringify(f), 6 * 3600);
}

function acaoEntrar(email, codigo, agora) {
  email = _email(email);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var cache = CacheService.getScriptCache(), k = 'cod_' + email, raw = cache.get(k);
    var u = _usuario(email);
    if (!u || _bloqueado(email, agora)) return { ok: false, erro: 'codigo' };
    if (!raw) { _registrarFalha(email, agora); return { ok: false, erro: 'codigo' }; }
    var reg = JSON.parse(raw);
    if (agora.getTime() > reg.exp || reg.t >= CODIGO_TENTATIVAS) { cache.remove(k); return { ok: false, erro: 'codigo' }; }
    if (_txt(codigo) !== reg.c) {
      reg.t++; cache.put(k, JSON.stringify(reg), CODIGO_MIN * 60); _registrarFalha(email, agora);
      return { ok: false, erro: 'codigo' };
    }
    cache.remove(k); cache.remove('falhas_' + email);
    var token = Utilities.getUuid();
    _aba('Sessoes').appendRow([token, email, new Date(agora.getTime() + SESSAO_DIAS * 86400000)]);
    return { ok: true, token: token, nome: u.nome, email: email };
  } finally { lock.releaseLock(); }
}

function _usuario(email) {
  var achado = null;
  _linhas('Usuarios').forEach(function (l) { if (_email(l[0]) === email && email) achado = { email: email, nome: _txt(l[1]), papel: _txt(l[2]) }; });
  return achado;
}
function _sessao(token, agora) {
  if (!token) return null;
  var email = null;
  _linhas('Sessoes').forEach(function (l) {
    var exp = l[2] instanceof Date || Object.prototype.toString.call(l[2]) === '[object Date]' ? l[2] : new Date(l[2]);
    if (_txt(l[0]) === token && exp.getTime() > agora.getTime()) email = _email(l[1]);
  });
  return email ? _usuario(email) : null;
}
function acaoSair(token) {
  var s = _aba('Sessoes'), l = s.getDataRange().getValues();
  for (var i = 1; i < l.length; i++) if (_txt(l[i][0]) === token) s.getRange(i + 1, 3).setValue(new Date(0));
  return { ok: true };
}

// ── ações de gestão ─────────────────────────────────────────
function acaoDados(agora) {
  var unidades = _linhas('Unidades').filter(function (l) { return l[0]; }).map(function (l) {
    return { sigla: _txt(l[0]).toUpperCase(), nome: _txt(l[1]), contato: _txt(l[2]),
             tipos: _txt(l[3]).split(',').map(function (t) { return t.trim().toUpperCase(); }).filter(String),
             ativa: !/^n/i.test(_txt(l[4])) };
  });
  var processos = _montar(agora).map(function (p) {
    return { id: p.id, unidade: p.unidade, competencia: p.competencia, tipo: p.tipo,
             valorInicial: p.valorInicial, valorLiberado: p.valorLiberado, valorPago: p.valorPago, recibo: p.recibo,
             revisar: p.revisar, obs: p.obs, resumo: p.resumo,
             etapas: p.etapas.map(function (e) {
               return { cod: e.cod, prevista: _isoOuNull(e.prevista), real: _isoOuNull(e.real), status: e.status, dias: e.dias, resp: e.resp, sei: e.sei, valor: e.valor };
             }),
             historico: p.historico.map(function (h) {
               return { cod: h.cod, data: _isoOuNull(h.data), semData: h.semData, sei: h.sei, valor: h.valor, obs: h.obs, por: h.por,
                        em: h.em && h.em.toISOString ? h.em.toISOString() : _txt(h.em) };
             }) };
  });
  return { ok: true, hoje: _iso(agora), processos: processos, unidades: unidades, config: _config(),
           etapas: ETAPAS, tipos: TIPOS };
}

function acaoRegistrarLote(itens, usuario, agora) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var procs = {}; _processos().forEach(function (p) { procs[p.id] = p; });
    var regs = _registros(), hoje = _iso(agora), aba = _aba('Etapas'), abaP = _aba('Processos');
    var gravados = 0, erros = [];
    itens.forEach(function (it) {
      var cod = Number(it.cod), p = procs[_txt(it.id)];
      var erro = function (msg) { erros.push({ id: it.id, cod: cod, msg: msg }); };
      if (!p) return erro('Processo não encontrado');
      if (!(cod >= 1 && cod <= 8)) return erro('Etapa inválida');
      var limpar = !_txt(it.data), d = limpar ? null : _data(it.data);
      if (!limpar && !d) return erro('Data inválida');
      if (d && _iso(d) > hoje) return erro('Data no futuro');
      if (d) {
        var atual = (regs[p.id] || { atual: {} }).atual;
        for (var c = 1; c < cod; c++) if (atual[c] && atual[c].data && atual[c].data > d)
          return erro('Data anterior à etapa ' + c + ' (' + _iso(atual[c].data).split('-').reverse().join('/') + ')');
        for (var c2 = cod + 1; c2 <= 8; c2++) if (atual[c2] && atual[c2].data && atual[c2].data < d)
          return erro('Data posterior à etapa ' + c2 + ' (' + _iso(atual[c2].data).split('-').reverse().join('/') + ')');
      }
      var valor = _num(it.valor);
      aba.appendRow([p.id, cod, d || '', _txt(it.sei), valor == null ? '' : valor, _txt(it.obs), usuario.email, agora]);
      var r = { cod: cod, data: d, sei: _txt(it.sei), valor: valor };
      (regs[p.id] = regs[p.id] || { atual: {}, historico: [] }).atual[cod] = r;
      if (COL_VALOR[cod] && valor != null) abaP.getRange(p.linha, COL_VALOR[cod]).setValue(valor);
      if (cod === 4 && _txt(it.recibo)) abaP.getRange(p.linha, 8).setValue(_txt(it.recibo));
      if (cod === 3 && d) _avisarFinanceiro(p, valor, d);
      gravados++;
    });
    return { ok: true, gravados: gravados, erros: erros };
  } finally { lock.releaseLock(); }
}

// Relatório da SES registrado → pendência de emissão do recibo para quem tem papel "financeiro" na aba Usuarios
function _avisarFinanceiro(p, valor, data) {
  var dest = _linhas('Usuarios').filter(function (l) { return /financeiro/i.test(_txt(l[2])) && _email(l[0]); })
    .map(function (l) { return _email(l[0]); });
  if (!dest.length) return;
  var brl = function (v) { return v == null ? '(não informado)' : 'R$ ' + Number(v).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.'); };
  var comp = p.competencia.split('-').reverse().join('/');
  var tipo = { 'PISO E PRODUCAO DO PLANTAO': 'Plantão', 'ELETIVAS': 'Eletivas', 'ELETIVAS COMPLEMENTO': 'Eletivas complemento',
               'PISO E PRODUCAO DO PLANTAO COMPLEMENTO': 'Complemento do plantão' }[p.tipo] || p.tipo;
  try {
    MailApp.sendEmail(dest.join(','), 'Emitir recibo — ' + p.unidade + ' ' + comp + ' (' + tipo + ')',
      'Relatório da SES registrado em ' + _iso(data).split('-').reverse().join('/') + '.\n\n' +
      'Processo: ' + p.unidade + ' · competência ' + comp + ' · ' + tipo + '\n' +
      'Valor apresentado: ' + brl(p.valorInicial) + '\n' +
      'Valor aprovado pela SES: ' + brl(valor) + '\n\n' +
      'Prazo para enviar o recibo ao hospital: 1º dia útil seguinte.\n\n— Painel do Fluxo SES');
  } catch (err) { /* cota de e-mail: o registro continua valendo */ }
}

function acaoCriarProcesso(req, agora) {
  var unidade = _txt(req.unidade).toUpperCase(), comp = _comp(req.competencia), tipo = _txt(req.tipo).toUpperCase();
  var unidadeOk = _linhas('Unidades').some(function (l) { return _txt(l[0]).toUpperCase() === unidade && !/^n/i.test(_txt(l[4])); });
  if (!unidadeOk || !/^\d{4}-\d{2}$/.test(comp) || TIPOS.indexOf(tipo) < 0) return { ok: false, erro: 'campos' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var id = _criar(unidade, comp, tipo, _num(req.valorInicial), agora);
    return id ? { ok: true, id: id } : { ok: false, erro: 'duplicado' };
  } finally { lock.releaseLock(); }
}
function _criar(unidade, comp, tipo, valorInicial, agora) {
  var iguais = _processos().filter(function (p) { return p.unidade === unidade && p.competencia === comp && p.tipo === tipo; });
  if (iguais.length && !ehComplemento(tipo)) return null; // complementos podem se repetir
  var id = unidade + '-' + comp + '-' + tipo.replace(/[^A-Z]/g, '').slice(0, 12) + (iguais.length ? '-' + (iguais.length + 1) : '');
  _aba('Processos').appendRow([id, unidade, comp, tipo, valorInicial == null ? '' : valorInicial, '', '', '', '', '', agora]);
  return id;
}

function acaoAtualizarProcesso(req) {
  var p = _processos().filter(function (x) { return x.id === _txt(req.id); })[0];
  if (!p) return { ok: false, erro: 'processo' };
  var aba = _aba('Processos');
  if (req.revisar != null) aba.getRange(p.linha, 9).setValue(req.revisar ? 'SIM' : '');
  if (req.obs != null) aba.getRange(p.linha, 10).setValue(_txt(req.obs));
  return { ok: true };
}

// ── rotinas ─────────────────────────────────────────────────
// Gatilho mensal (dia 1): cria os processos da competência anterior
function criarCompetenciaAnterior(agora) {
  agora = agora && agora.getTime ? agora : new Date();
  var ant = new Date(agora.getFullYear(), agora.getMonth() - 1, 1), comp = _iso(ant).slice(0, 7), n = 0;
  _linhas('Unidades').forEach(function (l) {
    if (!l[0] || /^n/i.test(_txt(l[4]))) return;
    _txt(l[3]).split(',').map(function (t) { return t.trim().toUpperCase(); })
      .filter(function (t) { return t && !ehComplemento(t); })
      .forEach(function (t) { if (_criar(_txt(l[0]).toUpperCase(), comp, t, null, agora)) n++; });
  });
  return n;
}

function instalar() {
  var ss = SpreadsheetApp.getActive();
  for (var nome in ABAS) {
    var s = ss.getSheetByName(nome);
    if (!s) {
      s = ss.insertSheet(nome);
      s.getRange(1, 1, 1, ABAS[nome].length).setValues([ABAS[nome]]);
      s.getRange(1, 1, 1, ABAS[nome].length).setFontWeight('bold');
      s.setFrozenRows(1);
      if (nome === 'Processos') s.getRange(2, 3, 1000, 1).setNumberFormat('@'); // competência como texto
      if (nome === 'Config') for (var k in CONFIG_PADRAO) s.appendRow([k, CONFIG_PADRAO[k]]);
    }
  }
  if (!ss.getSheetByName('Importacao')) {
    var si = ss.insertSheet('Importacao');
    si.getRange(1, 1, 1, IMPORT_CAB.length).setValues([IMPORT_CAB]); si.getRange(1, 1, 1, IMPORT_CAB.length).setFontWeight('bold'); si.setFrozenRows(1);
  }
  var tem = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction && t.getHandlerFunction() === 'criarCompetenciaAnterior'; });
  if (!tem) ScriptApp.newTrigger('criarCompetenciaAnterior').timeBased().onMonthDay(1).atHour(6).create();
  return 'ok';
}

// ── IMPORTAÇÃO INICIAL ──────────────────────────────────────
// Preencha a aba "Importacao" (modelo: seed/Modelo_importacao_inicial.xlsx), uma linha por processo.
// 1) Execute simularImportacao(): confere tudo e escreve o resultado na aba "Importacao_resultado".
// 2) Sem erros, execute importarDefinitivo(): SUBSTITUI as abas Processos e Etapas pelo conteúdo importado.
var IMPORT_CAB = ['Unidade', 'Competência', 'Tipo', 'Valor apresentado à SES', '1. Entrega docs', '2. Envio à SES', 'SEI do envio',
  '3. Relatório SES', 'Valor aprovado', 'SEI do relatório', '4. Recibo ao hospital', 'Nº recibo', '5. Atesto devolvido',
  '6. Recibo à SES', 'SEI do recibo', '7. Pagamento SES', 'Valor recebido', '8. Repasse', 'Observação'];
// coluna (base 0) da data de cada etapa, e colunas de SEI/valor associadas
var IMPORT_ETAPAS = { 1: { d: 4 }, 2: { d: 5, sei: 6, v: 3 }, 3: { d: 7, sei: 9, v: 8 }, 4: { d: 10 }, 5: { d: 12 }, 6: { d: 13, sei: 14 }, 7: { d: 15, v: 16 }, 8: { d: 17 } };
var TIPO_ALIAS = {
  'PISO E PRODUCAO DO PLANTAO': 'PISO E PRODUCAO DO PLANTAO', 'PLANTAO': 'PISO E PRODUCAO DO PLANTAO', 'PLANTOES': 'PISO E PRODUCAO DO PLANTAO',
  'PISO': 'PISO E PRODUCAO DO PLANTAO', 'PISO DOS PLANTOES': 'PISO E PRODUCAO DO PLANTAO', 'PISO E PRODUCAO': 'PISO E PRODUCAO DO PLANTAO',
  'ELETIVAS': 'ELETIVAS', 'ELETIVA': 'ELETIVAS',
  'ELETIVAS COMPLEMENTO': 'ELETIVAS COMPLEMENTO', 'ELETIVA COMPLEMENTO': 'ELETIVAS COMPLEMENTO', 'COMPLEMENTO ELETIVAS': 'ELETIVAS COMPLEMENTO',
  'PISO E PRODUCAO DO PLANTAO COMPLEMENTO': 'PISO E PRODUCAO DO PLANTAO COMPLEMENTO', 'COMPLEMENTO DO PLANTAO': 'PISO E PRODUCAO DO PLANTAO COMPLEMENTO',
  'COMPLEMENTO PLANTAO': 'PISO E PRODUCAO DO PLANTAO COMPLEMENTO', 'PLANTAO COMPLEMENTO': 'PISO E PRODUCAO DO PLANTAO COMPLEMENTO'
};
var MESES_ABREV = { JAN: 1, FEV: 2, MAR: 3, ABR: 4, MAI: 5, JUN: 6, JUL: 7, AGO: 8, SET: 9, OUT: 10, NOV: 11, DEZ: 12 };

function _semAcento(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim(); }
function _compImport(v) {
  if (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]') return _iso(v).slice(0, 7);
  var s = _semAcento(v), m;
  if ((m = s.match(/^([A-Z]{3})[A-Z]*[\/\- ](\d{4})$/)) && MESES_ABREV[m[1]]) return m[2] + '-' + ('0' + MESES_ABREV[m[1]]).slice(-2);
  if ((m = s.match(/^(\d{1,2})[\/\-](\d{4})$/)) && +m[1] >= 1 && +m[1] <= 12) return m[2] + '-' + ('0' + m[1]).slice(-2);
  if ((m = s.match(/^(\d{4})-(\d{1,2})$/)) && +m[2] >= 1 && +m[2] <= 12) return m[1] + '-' + ('0' + m[2]).slice(-2);
  return null;
}

// Função pura (testada): linhas da aba Importacao (sem cabeçalho) → processos, etapas, erros, avisos
function lerImportacao(linhas, agora) {
  var unidades = {};
  _linhas('Unidades').forEach(function (l) { if (l[0] && !/^n/i.test(_txt(l[4]))) unidades[_txt(l[0]).toUpperCase()] = true; });
  var hoje = _iso(agora), processos = [], etapas = [], erros = [], avisos = [], chaves = {}, ids = {};
  linhas.forEach(function (l, i) {
    var n = i + 2, msgs = [];
    if (!l.some(function (v) { return _txt(v) !== ''; })) return;          // linha vazia
    var unidade = _txt(l[0]).toUpperCase(), comp = _compImport(l[1]), tipo = TIPO_ALIAS[_semAcento(l[2])];
    if (!unidades[unidade]) msgs.push('Unidade "' + _txt(l[0]) + '" não está na aba Unidades');
    if (!comp) msgs.push('Competência "' + _txt(l[1]) + '" inválida (use mm/aaaa ou OUT/2026)');
    if (!tipo) msgs.push('Tipo "' + _txt(l[2]) + '" desconhecido (Plantão, Eletivas, Eletivas complemento, Complemento do plantão)');
    var datas = {}, ultima = null, ultimaCod = 0;
    for (var cod = 1; cod <= 8; cod++) {
      var cel = l[IMPORT_ETAPAS[cod].d];
      if (_txt(cel) === '') continue;
      var d = _data(cel);
      if (!d) { msgs.push('Data da etapa ' + cod + ' inválida ("' + _txt(cel) + '")'); continue; }
      if (_iso(d) > hoje) msgs.push('Data da etapa ' + cod + ' está no futuro');
      if (ultima && d < ultima) msgs.push('Etapa ' + cod + ' (' + _iso(d).split('-').reverse().join('/') + ') é anterior à etapa ' + ultimaCod);
      datas[cod] = d; ultima = d; ultimaCod = cod;
    }
    var valores = {};
    [[3, 'valorInicial'], [8, 'valorLiberado'], [16, 'valorPago']].forEach(function (c) {
      if (_txt(l[c[0]]) === '') return;
      var v = _num(l[c[0]]);
      if (v == null) msgs.push(IMPORT_CAB[c[0]] + ' inválido ("' + _txt(l[c[0]]) + '")'); else valores[c[1]] = v;
    });
    if (unidade && comp && tipo) {
      var k = unidade + '|' + comp + '|' + tipo;
      if (chaves[k] && !ehComplemento(tipo)) msgs.push('Processo repetido (mesma unidade, competência e tipo da linha ' + chaves[k] + ')');
      chaves[k] = chaves[k] || n;
    }
    if (msgs.length) { msgs.forEach(function (m) { erros.push({ linha: n, msg: m }); }); return; }
    if (valores.valorLiberado != null && valores.valorInicial != null && valores.valorLiberado > valores.valorInicial)
      avisos.push({ linha: n, msg: 'Valor aprovado maior que o apresentado' });
    if (datas[3] && valores.valorLiberado == null) avisos.push({ linha: n, msg: 'Relatório da SES com data mas sem valor aprovado' });
    var base = unidade + '-' + comp + '-' + tipo.replace(/[^A-Z]/g, '').slice(0, 12), id = base, x = 1;
    while (ids[id]) id = base + '-' + (++x);
    ids[id] = true;
    processos.push({ id: id, unidade: unidade, competencia: comp, tipo: tipo, valorInicial: valores.valorInicial, valorLiberado: valores.valorLiberado,
                     valorPago: valores.valorPago, recibo: _txt(l[11]), obs: _txt(l[18]), linha: n });
    for (var c2 in datas) {
      var cfg = IMPORT_ETAPAS[c2];
      etapas.push({ id: id, cod: Number(c2), data: datas[c2], sei: cfg.sei != null ? _txt(l[cfg.sei]) : '',
                    valor: cfg.v != null && _txt(l[cfg.v]) !== '' ? _num(l[cfg.v]) : '' });
    }
  });
  return { processos: processos, etapas: etapas, erros: erros, avisos: avisos };
}

function _resultadoImportacao(r, gravado, agora) {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('Importacao_resultado') || ss.insertSheet('Importacao_resultado');
  var linhas = [['Linha', 'Situação', 'Mensagem']];
  r.erros.forEach(function (e) { linhas.push([e.linha, 'ERRO', e.msg]); });
  r.avisos.forEach(function (a) { linhas.push([a.linha, 'aviso', a.msg]); });
  linhas.push(['', r.erros.length ? 'NÃO IMPORTADO' : (gravado ? 'IMPORTADO' : 'PRONTO PARA IMPORTAR'),
    r.processos.length + ' processos, ' + r.etapas.length + ' etapas, ' + r.erros.length + ' erros, ' + r.avisos.length + ' avisos — ' + agora.toLocaleString()]);
  if (s.getLastRow() > 0) s.getRange(1, 1, s.getLastRow(), 3).clearContent();
  s.getRange(1, 1, linhas.length, 3).setValues(linhas);
}

function simularImportacao(agora) {
  agora = agora && agora.getTime ? agora : new Date();
  var r = lerImportacao(_linhas('Importacao'), agora);
  _resultadoImportacao(r, false, agora);
  return { ok: !r.erros.length, processos: r.processos.length, etapas: r.etapas.length, erros: r.erros.length, avisos: r.avisos.length };
}

function importarDefinitivo(agora) {
  agora = agora && agora.getTime ? agora : new Date();
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var r = lerImportacao(_linhas('Importacao'), agora);
    if (r.erros.length) { _resultadoImportacao(r, false, agora); return { ok: false, erros: r.erros.length }; }
    var subst = function (nome, linhas) {
      var s = _aba(nome), n = s.getLastRow(), cols = ABAS[nome].length;
      if (n > 1) s.getRange(2, 1, n - 1, cols).clearContent();
      if (linhas.length) s.getRange(2, 1, linhas.length, cols).setValues(linhas);
    };
    subst('Processos', r.processos.map(function (p) {
      return [p.id, p.unidade, p.competencia, p.tipo, p.valorInicial == null ? '' : p.valorInicial, p.valorLiberado == null ? '' : p.valorLiberado,
              p.valorPago == null ? '' : p.valorPago, p.recibo, '', p.obs, agora];
    }));
    subst('Etapas', r.etapas.map(function (e) { return [e.id, e.cod, e.data, e.sei, e.valor == null ? '' : e.valor, '', 'importação inicial', agora]; }));
    _resultadoImportacao(r, true, agora);
    return { ok: true, processos: r.processos.length, etapas: r.etapas.length, avisos: r.avisos.length };
  } finally { lock.releaseLock(); }
}
