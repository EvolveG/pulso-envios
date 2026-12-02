/**
 * Pulso — registo de acessos e submissões (Google Apps Script ligado a uma Google Sheet)
 * Cada geração de links (g) tem a sua lista, a sua chave e o seu próprio painel.
 *
 * Folhas criadas automaticamente na Sheet:
 *   Geracoes — g, criado, titulo, n.º de pessoas
 *   Pessoas  — g, id, linha, nome, unidade, empresa, link, motivo (vazio = tem acesso)
 *   Eventos  — data, tipo, g, id, link
 *
 * POST (corpo JSON, enviado como text/plain):
 *   {acao:'lista', g, chave, titulo, pessoas:[{i,linha,nome,unidade,empresa,link}]}       ← gerador
 *   {acao:'evento', tipo:'link_mostrado'|'abriu_formulario'|'sem_acesso'|'submeteu', g?, i?, link?}
 * GET:
 *   ?acao=painel&g=GERACAO&k=CHAVE  → dados do painel dessa geração (só com a chave certa)
 */
var P = PropertiesService.getScriptProperties();
var CAB = {
  Geracoes: ['g', 'criado', 'titulo', 'pessoas'],
  Pessoas: ['g', 'id', 'linha', 'nome', 'unidade', 'empresa', 'link', 'motivo'],
  Eventos: ['data', 'tipo', 'g', 'id', 'link']
};

function folha_(nome) {
  var ss = SpreadsheetApp.getActive();
  var s = ss.getSheetByName(nome);
  if (!s) { s = ss.insertSheet(nome); s.appendRow(CAB[nome]); s.setFrozenRows(1); }
  return s;
}
function saida_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function txt_(v, max) { return String(v == null ? '' : v).slice(0, max || 300); }

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return saida_({erro: 'json'}); }
  var trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    if (d.acao === 'lista') {
      var g = txt_(d.g, 40);
      if (!/^[a-z0-9]{6,40}$/i.test(g) || !d.chave) return saida_({erro: 'dados'});
      var chaveAtual = P.getProperty('chave_' + g);
      if (chaveAtual && chaveAtual !== d.chave) return saida_({erro: 'chave'});
      P.setProperty('chave_' + g, txt_(d.chave, 80));
      // substitui a lista desta geração (as outras gerações não são tocadas)
      var sp = folha_('Pessoas'), vals = sp.getDataRange().getValues(), manter = [vals[0]];
      for (var r = 1; r < vals.length; r++) if (String(vals[r][0]) !== g) manter.push(vals[r]);
      (d.pessoas || []).forEach(function (p) {
        manter.push([g, txt_(p.i, 40), p.linha || '', txt_(p.nome), txt_(p.unidade), txt_(p.empresa), txt_(p.link, 500), txt_(p.motivo, 120)]);
      });
      sp.clearContents();
      manter = manter.map(function (l) { while (l.length < 8) l.push(''); return l.slice(0, 8); });
      sp.getRange(1, 1, manter.length, 8).setValues(manter);
      folha_('Geracoes').appendRow([g, new Date(), txt_(d.titulo), (d.pessoas || []).length]);
      return saida_({ok: true, g: g, n: (d.pessoas || []).length});
    }
    if (d.acao === 'evento') {
      if (['link_mostrado', 'abriu_formulario', 'sem_acesso', 'submeteu'].indexOf(d.tipo) < 0) return saida_({erro: 'tipo'});
      folha_('Eventos').appendRow([new Date(), d.tipo, txt_(d.g, 40), txt_(d.i, 40), txt_(d.link, 500)]);
      return saida_({ok: true});
    }
    return saida_({erro: 'acao'});
  } finally {
    trava.releaseLock();
  }
}

function doGet(e) {
  var q = (e && e.parameter) || {};
  if (q.acao !== 'painel') return saida_({ok: true, servico: 'pulso'});
  var g = String(q.g || ''), chave = P.getProperty('chave_' + g);
  if (!chave || q.k !== chave) return saida_({erro: 'chave'});
  var titulo = '', criado = '';
  folha_('Geracoes').getDataRange().getValues().slice(1).forEach(function (r) {
    if (String(r[0]) === g) { titulo = r[2]; criado = r[1] instanceof Date ? r[1].toISOString() : String(r[1]); }
  });
  var porId = {}, lista = [];
  folha_('Pessoas').getDataRange().getValues().slice(1).forEach(function (r) {
    if (String(r[0]) !== g) return;
    var p = {i: String(r[1]), linha: r[2], nome: r[3], unidade: r[4], empresa: r[5], link: String(r[6]), motivo: String(r[7] || ''), mostrado: '', abriu: '', submeteu: '', acessos: 0};
    porId[p.i] = p; lista.push(p);
  });
  var semAcesso = [], eventos = [];
  folha_('Eventos').getDataRange().getValues().slice(1).forEach(function (ev) {
    var quando = ev[0] instanceof Date ? ev[0].toISOString() : String(ev[0]), tipo = ev[1], eg = String(ev[2]), id = String(ev[3]), link = String(ev[4]);
    var p = null;
    if (tipo === 'submeteu') p = (eg === g && porId[id]) || procurarPorLink_(lista, link);
    else if (eg !== g) return;
    if (tipo === 'sem_acesso') { semAcesso.push(quando); return; }
    if (!p) p = porId[id];
    if (!p) return;
    eventos.push({t: quando, tipo: tipo, i: p.i});
    if (tipo === 'link_mostrado') { p.acessos++; if (!p.mostrado) p.mostrado = quando; }
    if (tipo === 'abriu_formulario' && !p.abriu) p.abriu = quando;
    if (tipo === 'submeteu' && !p.submeteu) p.submeteu = quando;
  });
  lista.forEach(function (p) { delete p.link; });
  return saida_({g: g, titulo: titulo, criado: criado, agora: new Date().toISOString(), semAcesso: semAcesso, eventos: eventos, pessoas: lista});
}

// o formulário envia o seu próprio endereço: encontra a pessoa pelo link (ou pelo token do link)
function procurarPorLink_(lista, link) {
  if (!link) return null;
  var limpo = function (u) { return String(u).split('#')[0].replace(/\/+$/, ''); };
  var alvo = limpo(link);
  for (var i = 0; i < lista.length; i++) if (limpo(lista[i].link) === alvo) return lista[i];
  var tokens = (alvo.split('?')[1] || '').split('&').map(function (x) { try { return decodeURIComponent(x.split('=')[1] || ''); } catch (e) { return ''; } })
    .filter(function (t) { return t.length >= 4; });
  for (var j = 0; j < lista.length; j++)
    for (var t = 0; t < tokens.length; t++) if (lista[j].link.indexOf(tokens[t]) >= 0) return lista[j];
  return null;
}
