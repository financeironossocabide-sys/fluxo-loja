/**
 * RELATÓRIOS E RESUMO DIÁRIO · FLUXO DA LOJA
 *
 * Arquivo novo: não muda nada do app das consultoras.
 * - Página de relatórios: o mesmo link do app com ?p=relatorio no final.
 * - Resumo do dia por e-mail: rode uma vez a função instalarResumoDiario.
 */

// Senha da página de relatórios. Deixe '' (vazio) para não pedir senha.
var SENHA_RELATORIO = '';
// Quem recebe o resumo do dia. Vazio = o dono da planilha. Para várias pessoas: 'a@x.com,b@y.com'
var EMAIL_RESUMO = '';
// Hora em que o resumo é enviado (0 a 23).
var HORA_RESUMO = 20;

function paginaRelatorio_() {
  return HtmlService.createHtmlOutputFromFile('Relatorio')
    .setTitle('Relatórios · Fluxo da loja')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- datas ----------
function rYmd_(d) { return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2); }
function rDia_(ymd) { var p = ymd.split('-'); return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])); }
function rSoma_(ymd, dias) { var d = rDia_(ymd); d.setUTCDate(d.getUTCDate() + dias); return rYmd_(d); }

/** Início e fim do período e do período anterior, para comparar. */
function periodos_(periodo, hoje) {
  var mes = hoje.slice(0, 7), diaMes = +hoje.slice(8, 10);
  if (periodo === 'hoje') return { ini: hoje, fim: hoje, pIni: rSoma_(hoje, -7), pFim: rSoma_(hoje, -7), comp: 'mesmo dia da semana passada' };
  if (periodo === '7d') return { ini: rSoma_(hoje, -6), fim: hoje, pIni: rSoma_(hoje, -13), pFim: rSoma_(hoje, -7), comp: '7 dias anteriores' };
  var d = rDia_(mes + '-01'); d.setUTCMonth(d.getUTCMonth() - 1); var mesAnt = rYmd_(d).slice(0, 7);
  var ultAnt = rSoma_(mes + '-01', -1);
  if (periodo === 'mesPassado') {
    var d2 = rDia_(mesAnt + '-01'); d2.setUTCMonth(d2.getUTCMonth() - 1); var mesAnt2 = rYmd_(d2).slice(0, 7);
    return { ini: mesAnt + '-01', fim: ultAnt, pIni: mesAnt2 + '-01', pFim: rSoma_(mesAnt + '-01', -1), comp: 'mês anterior' };
  }
  // mês atual: compara com o mês passado até o mesmo dia
  var fimAnt = mesAnt + '-' + ('0' + Math.min(diaMes, +ultAnt.slice(8, 10))).slice(-2);
  return { ini: mes + '-01', fim: hoje, pIni: mesAnt + '-01', pFim: fimAnt, comp: 'mês passado até o dia ' + diaMes };
}

// ---------- leitura da aba ----------
/** Lê as linhas da aba "Fluxo da loja" como objetos simples. */
function linhas_() {
  var sh = aba_();
  var ult = sh.getLastRow();
  if (ult < PRIMEIRA_LINHA) return [];
  var ini = Math.max(PRIMEIRA_LINHA, ult - 11999); // as últimas 12 mil linhas bastam para 2 meses
  var n = ult - ini + 1;
  var rg = sh.getRange(ini, 1, n, COL_OUTRAS);
  var v = rg.getValues(), dv = rg.getDisplayValues();
  var out = [];
  for (var i = 0; i < n; i++) {
    var a = v[i];
    if (a[0] === '' || a[2] === '') continue;
    var data = '';
    var m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(dv[i][0]);
    if (m) data = m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    else if (typeof a[0] === 'number') data = rYmd_(new Date(Date.UTC(1899, 11, 30) + a[0] * 86400000));
    else if (a[0] instanceof Date) data = Utilities.formatDate(a[0], SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
    if (!data) continue;
    var g = String(a[6] || '');
    var at = /Atendimento:\s*([^·]+)/.exec(g), mo = /Motivo:\s*([^·]+)/.exec(g);
    var h = /^(\d{1,2}):/.exec(dv[i][COL_CHEGADA - 1]);
    out.push({
      data: data, loja: a[1], consultora: a[2], origem: a[3], comprou: a[4] === 'Sim', valor: +a[5] || 0,
      atend: at ? at[1].trim() : '', motivo: mo ? mo[1].trim() : '',
      cidade: a[COL_CIDADE - 1], faltou: a[COL_COR - 1], hora: h ? +h[1] : null,
      minutos: typeof a[COL_MIN - 1] === 'number' ? a[COL_MIN - 1] : null,
      ocasiao: a[COL_OCASIAO - 1], influ: a[COL_INFLU - 1]
    });
  }
  return out;
}

// ---------- contas ----------
function agregar_(rows, ini, fim) {
  var r = { total: 0, compraram: 0, valor: 0, comValor: 0, minSoma: 0, minN: 0,
    consultora: {}, loja: {}, origem: {}, influ: {}, atend: {}, cidade: {}, ocasiao: {},
    motivo: {}, faltou: {}, hora: {}, semana: {}, dia: {} };
  function soma(grp, k, x) {
    if (k === '' || k == null) return;
    var o = grp[k] || (grp[k] = { n: 0, c: 0, v: 0 });
    o.n++; if (x.comprou) { o.c++; o.v += x.valor; }
  }
  rows.forEach(function (x) {
    if (x.data < ini || x.data > fim) return;
    r.total++;
    if (x.comprou) { r.compraram++; r.valor += x.valor; if (x.valor > 0) r.comValor++; }
    if (x.minutos != null && x.minutos >= 0 && x.minutos <= 240) { r.minSoma += x.minutos; r.minN++; }
    soma(r.consultora, x.consultora, x); soma(r.loja, x.loja, x); soma(r.origem, x.origem, x);
    soma(r.influ, x.influ, x); soma(r.atend, x.atend, x); soma(r.cidade, x.cidade, x);
    soma(r.ocasiao, x.ocasiao, x); soma(r.hora, x.hora, x);
    soma(r.semana, rDia_(x.data).getUTCDay(), x); soma(r.dia, x.data, x);
    if (!x.comprou) {
      if (x.motivo) r.motivo[x.motivo] = (r.motivo[x.motivo] || 0) + 1;
      if (x.faltou) r.faltou[x.faltou] = (r.faltou[x.faltou] || 0) + 1;
    }
  });
  return r;
}

function hojeYmd_() { return Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }

/** Chamado pela página de relatórios. */
function relatorio(senha, periodo) {
  if (SENHA_RELATORIO && String(senha || '') !== String(SENHA_RELATORIO)) return { precisaSenha: true, errou: !!senha };
  periodo = ['hoje', '7d', 'mes', 'mesPassado'].indexOf(periodo) >= 0 ? periodo : 'mes';
  var hoje = hojeYmd_();
  var p = periodos_(periodo, hoje);
  var rows = linhas_();
  var atual = agregar_(rows, p.ini, p.fim);
  var ant = agregar_(rows, p.pIni, p.pFim);
  return {
    periodo: periodo, ini: p.ini, fim: p.fim, comp: p.comp, atual: atual,
    anterior: { total: ant.total, compraram: ant.compraram, valor: ant.valor, comValor: ant.comValor }
  };
}

// ---------- resumo do dia por e-mail ----------
function rMoeda_(v) { return 'R$ ' + Math.round(v).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function rPct_(c, n) { return n ? Math.round(c / n * 100) + '%' : '–'; }
function rEsc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

function tabela_(titulo, grp, ordem) {
  var ks = Object.keys(grp);
  if (!ks.length) return '';
  ks.sort(ordem || function (a, b) { return grp[b].n - grp[a].n; });
  var h = '<h3 style="font:600 16px Georgia,serif;margin:22px 0 6px;border-bottom:2px solid #FE5896;padding-bottom:4px">' + titulo + '</h3>'
    + '<table style="width:100%;border-collapse:collapse;font:14px Arial,sans-serif">'
    + '<tr style="color:#777;text-align:left"><th style="padding:4px 0">&nbsp;</th><th>Clientes</th><th>Compraram</th><th>Conversão</th><th>Vendido</th></tr>';
  ks.forEach(function (k) {
    var o = grp[k];
    h += '<tr style="border-top:1px solid #eee"><td style="padding:6px 0">' + rEsc_(k) + '</td><td>' + o.n + '</td><td>' + o.c + '</td><td><b>' + rPct_(o.c, o.n) + '</b></td><td>' + (o.v ? rMoeda_(o.v) : '–') + '</td></tr>';
  });
  return h + '</table>';
}

function listaSimples_(titulo, obj) {
  var ks = Object.keys(obj).sort(function (a, b) { return obj[b] - obj[a]; });
  if (!ks.length) return '';
  return '<h3 style="font:600 16px Georgia,serif;margin:22px 0 6px;border-bottom:2px solid #FE5896;padding-bottom:4px">' + titulo + '</h3>'
    + '<p style="font:14px Arial,sans-serif;margin:0">' + ks.map(function (k) { return rEsc_(k) + ': <b>' + obj[k] + '</b>'; }).join(' · ') + '</p>';
}

/** Monta e envia o resumo de hoje. O gatilho diário chama esta função. */
function resumoDoDia() {
  var hoje = hojeYmd_();
  var r = agregar_(linhas_(), hoje, hoje);
  if (!r.total) return; // dia sem registros: não manda e-mail
  var p = hoje.split('-');
  var dataBr = p[2] + '/' + p[1] + '/' + p[0];
  var ticket = r.comValor ? r.valor / r.comValor : 0;
  var link = ScriptApp.getService().getUrl();
  var html = '<div style="max-width:560px;margin:0 auto;color:#1A1A1A">'
    + '<div style="background:#F6E4E7;border-bottom:3px solid #FE5896;padding:14px;text-align:center">'
    + '<div style="font:600 22px Georgia,serif">Fluxo da loja · ' + dataBr + '</div></div>'
    + '<table style="width:100%;margin:16px 0;text-align:center;font:13px Arial,sans-serif"><tr>'
    + '<td><div style="font:600 26px Georgia,serif">' + r.total + '</div>clientes</td>'
    + '<td><div style="font:600 26px Georgia,serif">' + r.compraram + '</div>compraram</td>'
    + '<td><div style="font:600 26px Georgia,serif;color:#FE5896">' + rPct_(r.compraram, r.total) + '</div>conversão</td>'
    + '<td><div style="font:600 26px Georgia,serif">' + rMoeda_(r.valor) + '</div>vendido</td>'
    + '</tr></table>'
    + (ticket ? '<p style="font:14px Arial,sans-serif;text-align:center;margin:0">Ticket médio: <b>' + rMoeda_(ticket) + '</b>'
      + (r.minN ? ' · Tempo médio de atendimento: <b>' + Math.round(r.minSoma / r.minN) + ' min</b>' : '') + '</p>' : '')
    + tabela_('Por consultora', r.consultora, function (a, b) { return r.consultora[b].v - r.consultora[a].v || r.consultora[b].c - r.consultora[a].c; })
    + tabela_('Por loja', r.loja)
    + tabela_('Como chegou', r.origem)
    + tabela_('Influenciadoras', r.influ)
    + listaSimples_('Por que não comprou', r.motivo)
    + listaSimples_('O que faltou', r.faltou)
    + (link ? '<p style="text-align:center;margin:26px 0"><a href="' + link + '?p=relatorio" style="background:#1A1A1A;color:#fff;padding:12px 22px;border-radius:10px;text-decoration:none;font:600 14px Arial,sans-serif">Ver relatórios completos</a></p>' : '')
    + '</div>';
  var para = EMAIL_RESUMO || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({
    to: para,
    subject: 'Fluxo da loja ' + dataBr + ': ' + r.total + ' clientes, ' + rPct_(r.compraram, r.total) + ' de conversão, ' + rMoeda_(r.valor),
    htmlBody: html
  });
}

/** Rode esta função UMA vez (botão Executar) para o resumo chegar todo dia. */
function instalarResumoDiario() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'resumoDoDia') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('resumoDoDia').timeBased().everyDays(1).atHour(HORA_RESUMO).create();
}

/** Para parar o resumo diário. */
function desligarResumoDiario() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'resumoDoDia') ScriptApp.deleteTrigger(t);
  });
}
