// ============================================================
// COOPANEST-PE — Painel do Fluxo SES
// Prazos.gs — regras de prazo e status (sem APIs do Google;
// testado em Node: tests/prazos.test.js)
// ============================================================

var ETAPAS = [
  { cod: 1, nome: 'Documentação dos cooperados entregue', coop: 'Entrega da documentação pelos cooperados', resp: 'Cooperados' },
  { cod: 2, nome: 'Faturamento enviado à SES',            coop: 'Faturamento sendo enviado à SES',         resp: 'COOPANEST' },
  { cod: 3, nome: 'Relatório da SES recebido',            coop: 'Em análise na SES',                       resp: 'SES' },
  { cod: 4, nome: 'Recibo enviado para atesto',           coop: 'Recibo sendo enviado ao hospital',        resp: 'COOPANEST' },
  { cod: 5, nome: 'Recibo atestado devolvido (gestor e fiscal)', coop: 'Aguardando atesto do hospital',      resp: 'Hospital' },
  { cod: 6, nome: 'Recibo emitido e enviado à SES',       coop: 'Recibo sendo enviado à SES',              resp: 'COOPANEST' },
  { cod: 7, nome: 'Pagamento da SES recebido',            coop: 'Aguardando pagamento da SES',             resp: 'SES' },
  { cod: 8, nome: 'Repasse aos cooperados',               coop: 'Pago pela SES — repasse em preparação',   resp: 'COOPANEST' }
];

var TIPO_COMPLEMENTO = 'ELETIVAS COMPLEMENTO';
function ehComplemento(tipo) { return /COMPLEMENTO\s*$/.test(String(tipo).toUpperCase().trim()); }
var DIA_MS = 86400000;

function _d(y, m0, d) { return new Date(y, m0, d); }
function _somar(d, dias) { return _d(d.getFullYear(), d.getMonth(), d.getDate() + dias); }
function _iso(d) {
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}
function _hoje0(d) { return _d(d.getFullYear(), d.getMonth(), d.getDate()); }
function _diff(a, b) { return Math.round((_hoje0(a) - _hoje0(b)) / DIA_MS); } // a - b em dias corridos

function quintoDiaUtil(ano, mes1a12, feriados) {
  var d = _d(ano, mes1a12 - 1, 1), n = 0;
  while (true) {
    var w = d.getDay();
    if (w !== 0 && w !== 6 && !feriados.has(_iso(d))) { n++; if (n === 5) return d; }
    d = _somar(d, 1);
  }
}

// n dias úteis depois de d (pula fins de semana e feriados)
function somarDiasUteis(d, n, feriados) {
  var x = d, k = 0;
  while (k < n) { x = _somar(x, 1); var w = x.getDay(); if (w !== 0 && w !== 6 && !feriados.has(_iso(x))) k++; }
  return x;
}

function proximaFolha(data) {
  var y = data.getFullYear(), m = data.getMonth(), dia = data.getDate();
  var ultimo = _d(y, m + 1, 0).getDate();
  if (dia < 10) return _d(y, m, 10);
  if (dia < 20) return _d(y, m, 20);
  if (dia < ultimo) return _d(y, m, ultimo);
  return _d(y, m + 1, 10);
}

// proc: {competencia:'yyyy-mm', tipo}; regs: {cod: {data: Date, ...}}
function calcularEtapas(proc, regs, cfg, feriados, hoje) {
  var partes = String(proc.competencia).split('-');
  var ano = Number(partes[0]), mes = Number(partes[1]); // mês da competência
  var anoSeg = mes === 12 ? ano + 1 : ano, mesSeg = mes === 12 ? 1 : mes + 1;
  var complemento = ehComplemento(proc.tipo);
  hoje = _hoje0(hoje);

  var ultimaReal = 0;
  for (var c = 1; c <= 8; c++) if (regs[c] && (regs[c].data || regs[c].semData)) ultimaReal = c;

  var lista = [], base = null, abertaAchada = false, anteriorReal = null;
  for (var i = 0; i < 8; i++) {
    var cod = i + 1, prev;
    if (cod === 1) prev = complemento ? null : quintoDiaUtil(anoSeg, mesSeg, feriados);
    else if (cod === 2) prev = complemento ? (base ? _somar(base, cfg.complemento) : null) : _d(anoSeg, mesSeg - 1, 20);
    else if (!base) prev = null;
    else if (cod === 3) prev = _somar(base, 30);
    else if (cod === 4) prev = somarDiasUteis(base, cfg.recibo, feriados);      // 1º dia útil após o relatório
    else if (cod === 5) prev = _somar(base, cfg.atesto);
    else if (cod === 6) prev = somarDiasUteis(base, cfg.envioRecibo, feriados); // 1º dia útil após a devolução
    else if (cod === 7) prev = _somar(base, 30);
    else prev = proximaFolha(base);

    var reg = regs[cod], real = reg && reg.data ? _hoje0(reg.data) : null;
    // Prazo das etapas 3–8 depende da data da anterior: sem ela registrada, o atraso não é medido
    if (cod >= 3 && real && !anteriorReal) prev = null;
    var status, dias = 0;
    if (!real && reg && reg.semData) {
      status = 'sem_data';
    } else if (real) {
      dias = prev ? _diff(real, prev) : 0;
      status = dias > 0 ? 'ok_atraso' : 'ok';
      if (dias < 0) dias = 0;
    } else if (cod < ultimaReal) {
      status = 'sem_registro';
    } else if (!abertaAchada) {
      abertaAchada = true;
      if (!prev) status = 'aberta';
      else {
        dias = _diff(hoje, prev);
        status = dias > 0 ? 'atrasada' : (-dias <= cfg.alerta ? 'vence' : 'aberta');
      }
    } else {
      status = 'futura';
    }
    lista.push({ cod: cod, prevista: prev, real: real, status: status, dias: dias, resp: ETAPAS[i].resp,
                 sei: reg && reg.sei || '', valor: reg && reg.valor != null ? reg.valor : null });
    base = real || prev;
    anteriorReal = real;
  }
  return lista;
}

function resumoProcesso(etapas) {
  for (var i = 0; i < etapas.length; i++) {
    var e = etapas[i];
    if (e.status === 'aberta' || e.status === 'vence' || e.status === 'atrasada')
      return { etapaAtual: e.cod, status: e.status, dono: e.resp, dias: e.dias };
  }
  return { etapaAtual: null, status: 'concluido', dono: null, dias: 0 };
}

function visaoCooperado(proc, etapas) {
  var s = resumoProcesso(etapas);
  var fora = s.status === 'atrasada';
  return {
    unidade: proc.unidade,
    competencia: proc.competencia,
    tipo: proc.tipo,
    etapa: s.etapaAtual ? ETAPAS[s.etapaAtual - 1].coop : 'Repassado aos cooperados',
    passo: s.etapaAtual || 9,
    situacao: s.status === 'concluido' ? 'concluido' : (fora ? 'fora_prazo' : 'no_prazo'),
    comQuem: fora ? s.dono : null,
    dias: fora ? s.dias : 0
  };
}
