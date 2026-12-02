/**
 * Repertório das Giras — TEULO
 * Google Apps Script + Google Planilhas.
 *
 * Abas da planilha (criadas pelo setup):
 *   Pontos      banco de pontos (nome, entidade, linha, youtube, início, letra, fontes)
 *   Giras       calendário
 *   Repertorio  fluxo de cada gira (seção, ordem, ponto ou marcador)
 *   Envios      links enviados pelos membros + resultado do identificador
 *
 * Propriedades do script (Configurações do projeto > Propriedades do script):
 *   GEMINI_API_KEY   obrigatória p/ o identificador (grátis em aistudio.google.com)
 *   YOUTUBE_API_KEY  opcional: lê descrição e comentários do vídeo
 *   EDIT_PIN         senha de edição (sem ela, qualquer um edita)
 *   GEMINI_MODEL     opcional (padrão gemini-3.5-flash; se não existir, escolhe outro Flash)
 *   USE_GOOGLE_SEARCH  "sim" p/ o Gemini conferir letras na web (exige faturamento ativo)
 *   AUTO_APROVAR     "sim" p/ cadastrar sem revisão (não recomendado)
 *   PDU_LETRAS       "sim" só com autorização do pontosdeumbanda.com.br: traz a letra de lá p/ comparar
 */

const COLS = {
  Pontos: ['id', 'nome', 'entidade', 'linha', 'youtube', 'inicio', 'letra', 'fonte_letra', 'link_fonte', 'status', 'enviado_por', 'envio_id', 'criado_em', 'atualizado_em', 'obs'],
  Giras: ['id', 'data', 'titulo', 'obs'],
  Repertorio: ['id', 'gira_id', 'secao', 'ordem', 'ponto_id', 'rotulo', 'entidade'],
  Envios: ['id', 'url', 'video_id', 'titulo_video', 'enviado_por', 'obs', 'criado_em', 'status', 'resultado', 'erro', 'atualizado_em']
};
const SECOES = ['ab', 'ch', 'en', 'ms', 'fe'];
const LINHAS = ['Abertura e encerramento', 'Defumação', 'Exu', 'Pombagira', 'Malandros', 'Caboclos', 'Boiadeiros',
  'Pretos Velhos', 'Erês', 'Baianos', 'Marinheiros', 'Ciganos', 'Oxalá', 'Iemanjá', 'Oxum', 'Iansã', 'Nanã', 'Xangô',
  'Ogum', 'Oxóssi', 'Obaluaê', 'Oxumarê', 'Ossain', 'Outros'];
const PDU = 'https://www.pontosdeumbanda.com.br';
const TZ = 'America/Sao_Paulo';

/* ---------------- Web app ---------------- */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Repertório das Giras')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------------- Instalação ---------------- */

/** Rode uma vez pelo editor: cria as abas, migra as giras e liga a fila automática. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Abra o Apps Script pela planilha (Extensões > Apps Script) e rode de novo.');
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  Object.keys(COLS).forEach(aba_);
  const padrao = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (padrao && ss.getSheets().length > 1 && padrao.getLastRow() === 0) ss.deleteSheet(padrao);
  if (!ler_('Giras').length) seed_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'processarFila').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processarFila').timeBased().everyMinutes(10).create();
  Logger.log('Pronto. Agora: Implantar > Nova implantação > App da Web.');
}

function seed_() {
  const g = [
    ['g26set', '2026-09-26', 'Festa Beijada', [
      ['ab', 'Ponto de defumação', 'Defumação'], ['ab', 'Abertura da gira', 'Oxalá'],
      ['ch', 'Saudação a Cosme e Damião', 'Ibejis'], ['ch', 'Chamada dos Erês', 'Erês'],
      ['en', 'Chegada dos Erês', 'Erês'], ['en', 'Ponto dos doces', 'Erês'], ['en', 'Ponto de brincadeira', 'Erês'],
      ['ms', 'Mariazinha', 'Erê - Mariazinha da beija da praia'],
      ['fe', 'Subida dos Erês', 'Erês'], ['fe', 'Encerramento da gira', 'Oxalá']]],
    ['g26out', '2026-10-24', 'Festa do Sr. Zé', [
      ['ab', 'Ponto de defumação', 'Defumação'], ['ab', 'Abertura da gira', 'Oxalá'],
      ['ch', 'Saudação a Exu', 'Exu'], ['ch', 'Chamada dos Malandros', 'Malandros'],
      ['en', 'Chegada do Sr. Zé Pilintra', 'Zé Pilintra'], ['en', 'Ponto de malandragem', 'Malandros'], ['en', 'Ponto de sustentação', 'Zé Pilintra'],
      ['ms', 'Chegada do Sr. Zé da mãe de santo', 'Zé Pilintra'],
      ['fe', 'Subida dos Malandros', 'Malandros'], ['fe', 'Encerramento da gira', 'Oxalá']]],
    ['g26nov', '2026-11-28', 'Caboclo e Iansã', [
      ['ab', 'Ponto de defumação', 'Defumação'], ['ab', 'Abertura da gira', 'Oxalá'],
      ['ch', 'Saudação a Oxóssi', 'Oxóssi'], ['ch', 'Saudação a Iansã', 'Iansã'], ['ch', 'Chamada dos Caboclos', 'Caboclos'],
      ['en', 'Chegada dos Caboclos', 'Caboclos'], ['en', 'Ponto de Iansã', 'Iansã'], ['en', 'Sustentação de Caboclo', 'Caboclos'],
      ['ms', 'Chegada do Caboclo da mãe de santo', 'Caboclos'], ['ms', 'Ponto de Iansã da mãe de santo', 'Iansã'],
      ['fe', 'Subida dos Caboclos', 'Caboclos'], ['fe', 'Encerramento da gira', 'Oxalá']]],
    ['g26dez12', '2026-12-12', 'Sessão de Exu / Encerramento', [
      ['ab', 'Ponto de defumação', 'Defumação'], ['ab', 'Abertura da gira', 'Oxalá'],
      ['ch', 'Saudação a Exu', 'Exu'], ['ch', 'Chamada dos Exus e Pombagiras', 'Exus e Pombagiras'],
      ['en', 'Chegada dos Exus', 'Exu'], ['en', 'Chegada das Pombagiras', 'Pombagira'], ['en', 'Ponto de sustentação', 'Exu'],
      ['ms', 'Chegada do Exu da mãe de santo', 'Exu'],
      ['fe', 'Subida dos Exus', 'Exu'], ['fe', 'Encerramento do ano', 'Oxalá']]],
    ['g26dez13', '2026-12-13', 'Praia – Homenagem a Iemanjá', [
      ['ab', 'Ponto de defumação', 'Defumação'], ['ab', 'Abertura na praia', 'Oxalá'],
      ['ch', 'Saudação a Iemanjá', 'Iemanjá'], ['ch', 'Saudação ao povo do mar', 'Povo do mar'],
      ['en', 'Ponto de Iemanjá', 'Iemanjá'], ['en', 'Ponto da entrega das oferendas', 'Iemanjá'],
      ['ms', 'Ponto de Iemanjá da mãe de santo', 'Iemanjá'],
      ['fe', 'Encerramento na praia', 'Oxalá']]]
  ];
  const giras = [], rep = [];
  g.forEach(([id, data, titulo, itens]) => {
    giras.push({ id, data, titulo, obs: '' });
    const ord = {};
    itens.forEach(([secao, rotulo, entidade]) => {
      ord[secao] = (ord[secao] || 0) + 1;
      rep.push({ id: uid_(), gira_id: id, secao, ordem: ord[secao], ponto_id: '', rotulo, entidade });
    });
  });
  reescrever_('Giras', giras);
  reescrever_('Repertorio', rep);
}

/* ---------------- Planilha ---------------- */

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function ss_() {
  const id = prop_('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function aba_(nome) {
  const s = ss_();
  let sh = s.getSheetByName(nome);
  if (!sh) {
    sh = s.insertSheet(nome);
    const c = COLS[nome];
    sh.getRange('A:Z').setNumberFormat('@');
    sh.getRange(1, 1, 1, c.length).setValues([c]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function txt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}
function cel_(v) {
  let s = txt_(v);
  if (s.length > 49000) s = s.slice(0, 49000);
  return /^[=+@]/.test(s) ? "'" + s : s;
}
function ler_(nome) {
  const sh = aba_(nome), c = COLS[nome], n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, c.length).getValues()
    .filter(r => r[0] !== '')
    .map(r => { const o = {}; c.forEach((k, i) => { o[k] = txt_(r[i]); }); return o; });
}
function reescrever_(nome, linhas) {
  const sh = aba_(nome), c = COLS[nome], n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 1, n - 1, c.length).clearContent();
  if (linhas.length) sh.getRange(2, 1, linhas.length, c.length).setValues(linhas.map(o => c.map(k => cel_(o[k]))));
}
function upsert_(nome, obj) {
  const sh = aba_(nome), c = COLS[nome], n = sh.getLastRow();
  const vals = [c.map(k => cel_(obj[k]))];
  if (n > 1) {
    const ids = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(obj.id)) { sh.getRange(i + 2, 1, 1, c.length).setValues(vals); return; }
    }
  }
  sh.getRange(n + 1, 1, 1, c.length).setValues(vals);
}
function removerIds_(nome, ids) {
  const sh = aba_(nome), n = sh.getLastRow();
  if (n < 2) return;
  const col = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = col.length - 1; i >= 0; i--) if (ids.indexOf(String(col[i][0])) >= 0) sh.deleteRow(i + 2);
}
function comLock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(25000);
  try { return fn(); } finally { l.releaseLock(); }
}
function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function agora_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function exigePin_(pin) {
  const p = prop_('EDIT_PIN');
  if (p && String(pin || '') !== p) throw new Error('Senha de edição incorreta.');
}
function limpa_(s, max) { return String(s == null ? '' : s).trim().slice(0, max || 300); }

/* ---------------- Leitura ---------------- */

function getData() { return getData_(); }
function getData_() {
  const envios = ler_('Envios').map(e => {
    let n = 0;
    try { n = e.resultado ? (JSON.parse(e.resultado).pontos || []).length : 0; } catch (x) { }
    return { id: e.id, url: e.url, video_id: e.video_id, titulo_video: e.titulo_video, enviado_por: e.enviado_por, obs: e.obs, criado_em: e.criado_em, status: e.status, erro: e.erro, n };
  }).reverse().slice(0, 80);
  return {
    pontos: ler_('Pontos'), giras: ler_('Giras'), rep: ler_('Repertorio'), envios, linhas: LINHAS,
    cfg: { gemini: !!prop_('GEMINI_API_KEY'), youtube: !!prop_('YOUTUBE_API_KEY'), pin: !!prop_('EDIT_PIN'), pduLetras: prop_('PDU_LETRAS') === 'sim' }
  };
}
function checkPin(pin) { const p = prop_('EDIT_PIN'); return !p || String(pin || '') === p; }

/* ---------------- Pontos ---------------- */

function limparPonto_(p, antigo) {
  const vid = videoId_(p.youtube || '');
  return {
    id: antigo ? antigo.id : uid_(),
    nome: limpa_(p.nome, 200) || 'Ponto sem nome',
    entidade: limpa_(p.entidade, 120),
    linha: normLinha_(p.linha || p.entidade),
    youtube: vid ? 'https://www.youtube.com/watch?v=' + vid : '',
    inicio: String(Math.max(0, Math.round(Number(p.inicio) || 0))),
    letra: String(p.letra || '').replace(/\r/g, '').replace(/\s+$/, '').slice(0, 20000),
    fonte_letra: limpa_(p.fonte_letra, 60),
    link_fonte: /^https:\/\//.test(p.link_fonte || '') ? limpa_(p.link_fonte, 400) : '',
    status: 'aprovado',
    enviado_por: antigo ? antigo.enviado_por : limpa_(p.enviado_por, 60),
    envio_id: antigo ? antigo.envio_id : limpa_(p.envio_id, 20),
    criado_em: antigo ? antigo.criado_em : agora_(),
    atualizado_em: agora_(),
    obs: limpa_(p.obs, 500)
  };
}
function savePonto(pin, p) {
  exigePin_(pin);
  return comLock_(() => {
    const antigo = p.id ? ler_('Pontos').find(x => x.id === p.id) : null;
    upsert_('Pontos', limparPonto_(p, antigo));
    return getData_();
  });
}
function deletePonto(pin, id) {
  exigePin_(pin);
  return comLock_(() => {
    const ponto = ler_('Pontos').find(x => x.id === id);
    const rep = ler_('Repertorio');
    let mudou = false;
    rep.forEach(r => { if (r.ponto_id === id) { r.ponto_id = ''; r.rotulo = ponto ? ponto.nome : r.rotulo; mudou = true; } });
    if (mudou) reescrever_('Repertorio', rep);
    removerIds_('Pontos', [id]);
    return getData_();
  });
}

/* ---------------- Giras ---------------- */

function saveGira(pin, g, copiarDe) {
  exigePin_(pin);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(g.data || '')) throw new Error('Data inválida.');
  return comLock_(() => {
    const nova = !g.id;
    const gira = { id: g.id || 'g' + uid_(), data: g.data, titulo: limpa_(g.titulo, 120) || 'Gira', obs: limpa_(g.obs, 500) };
    upsert_('Giras', gira);
    if (nova) {
      const rep = ler_('Repertorio');
      let base = [];
      if (copiarDe === '-') base = [];
      else if (copiarDe) base = rep.filter(r => r.gira_id === copiarDe);
      else {
        const ult = ler_('Giras').filter(x => x.id !== gira.id).sort((a, b) => a.data < b.data ? 1 : -1)[0];
        if (ult) base = rep.filter(r => r.gira_id === ult.id && (r.secao === 'ab' || r.secao === 'fe'));
      }
      base.forEach(r => rep.push(Object.assign({}, r, { id: uid_(), gira_id: gira.id })));
      reescrever_('Repertorio', rep);
    }
    return Object.assign(getData_(), { giraId: gira.id });
  });
}
function deleteGira(pin, id) {
  exigePin_(pin);
  return comLock_(() => {
    removerIds_('Giras', [id]);
    reescrever_('Repertorio', ler_('Repertorio').filter(r => r.gira_id !== id));
    return getData_();
  });
}
/** Substitui o fluxo inteiro de uma gira. itens: [{secao, ponto_id, rotulo, entidade}] na ordem desejada. */
function saveRepertorio(pin, giraId, itens) {
  exigePin_(pin);
  return comLock_(() => {
    const ids = {}; ler_('Pontos').forEach(p => { ids[p.id] = 1; });
    const outros = ler_('Repertorio').filter(r => r.gira_id !== giraId);
    const ord = {};
    const novos = (itens || []).slice(0, 200).map(it => {
      const secao = SECOES.indexOf(it.secao) >= 0 ? it.secao : 'en';
      ord[secao] = (ord[secao] || 0) + 1;
      return { id: uid_(), gira_id: giraId, secao, ordem: ord[secao], ponto_id: ids[it.ponto_id] ? it.ponto_id : '', rotulo: limpa_(it.rotulo, 200), entidade: limpa_(it.entidade, 120) };
    });
    reescrever_('Repertorio', outros.concat(novos));
    return getData_();
  });
}

/* ---------------- Envios (links dos membros) ---------------- */

function videoId_(s) {
  s = String(s || '').trim();
  let m = s.match(/(?:youtu\.be\/|[?&]v=|\/shorts\/|\/embed\/|\/live\/)([A-Za-z0-9_-]{11})/);
  if (m) return m[1];
  m = s.match(/^([A-Za-z0-9_-]{11})$/);
  return m ? m[1] : '';
}
function extrairIds_(texto) {
  const out = [];
  String(texto || '').split(/[\s,;]+/).forEach(t => { const id = videoId_(t); if (id && out.indexOf(id) < 0) out.push(id); });
  return out;
}
function enviarLinks(texto, nome, obs) {
  const ids = extrairIds_(texto).slice(0, 10);
  if (!ids.length) throw new Error('Nenhum link do YouTube reconhecido.');
  return comLock_(() => {
    const envios = ler_('Envios');
    const umaHora = Utilities.formatDate(new Date(Date.now() - 3600e3), TZ, "yyyy-MM-dd'T'HH:mm:ss");
    if (envios.filter(e => e.criado_em > umaHora).length > 60) throw new Error('Muitos envios na última hora. Tente mais tarde.');
    const noBanco = {}; ler_('Pontos').forEach(p => { const v = videoId_(p.youtube); if (v) noBanco[v] = 1; });
    const novos = [], repetidos = [];
    ids.forEach(v => {
      const ja = envios.find(e => e.video_id === v && e.status !== 'erro' && e.status !== 'descartado');
      if (ja || noBanco[v]) { repetidos.push(v); return; }
      const e = { id: uid_(), url: 'https://www.youtube.com/watch?v=' + v, video_id: v, titulo_video: '', enviado_por: limpa_(nome, 60) || 'Anônimo', obs: limpa_(obs, 300), criado_em: agora_(), status: 'novo', resultado: '', erro: '', atualizado_em: agora_() };
      upsert_('Envios', e);
      novos.push(e.id);
    });
    return Object.assign(getData_(), { novos, repetidos });
  });
}
function getEnvio(id) {
  const e = ler_('Envios').find(x => x.id === id);
  if (!e) throw new Error('Envio não encontrado.');
  let r = null;
  try { r = e.resultado ? JSON.parse(e.resultado) : null; } catch (x) { }
  return Object.assign({}, e, { resultado: r });
}
/** Processa um envio. Membros podem processar envios novos ou com erro; reprocessar um já analisado exige senha. */
function processarEnvio(id, pin) {
  const e = ler_('Envios').find(x => x.id === id);
  if (!e) throw new Error('Envio não encontrado.');
  if (e.status === 'revisar' || e.status === 'concluido' || e.status === 'descartado') exigePin_(pin);
  if (e.status === 'processando' && minutosDesde_(e.atualizado_em) < 6) return getData_();
  processar_(e);
  return getData_();
}
function minutosDesde_(iso) {
  if (!iso) return 999;
  const d = new Date(iso.replace('T', ' ').replace(/-/g, '/'));
  return (Date.now() - d.getTime()) / 60000;
}
function processar_(e) {
  comLock_(() => { e.status = 'processando'; e.erro = ''; e.atualizado_em = agora_(); upsert_('Envios', e); });
  try {
    const r = identificar_(e);
    e.titulo_video = r.video.titulo || e.titulo_video;
    e.resultado = JSON.stringify(r);
    e.status = 'revisar';
    e.erro = '';
  } catch (err) {
    e.status = 'erro';
    e.erro = String(err && err.message || err).slice(0, 500);
  }
  e.atualizado_em = agora_();
  comLock_(() => upsert_('Envios', e));
  if (e.status === 'revisar' && prop_('AUTO_APROVAR') === 'sim') {
    const r = JSON.parse(e.resultado);
    aprovarEnvio(prop_('EDIT_PIN'), e.id, r.pontos.filter(p => !(p.banco && p.banco[0] && p.banco[0].score > 0.6)), null);
  }
}
/** Gatilho a cada 10 min: processa envios pendentes. */
function processarFila() {
  const t0 = Date.now();
  const fila = ler_('Envios').filter(e => e.status === 'novo' || (e.status === 'processando' && minutosDesde_(e.atualizado_em) > 15));
  for (const e of fila) {
    if (Date.now() - t0 > 4 * 60e3) break;
    processar_(e);
  }
}
function descartarEnvio(pin, id) {
  exigePin_(pin);
  return comLock_(() => {
    const e = ler_('Envios').find(x => x.id === id);
    if (e) { e.status = 'descartado'; e.atualizado_em = agora_(); upsert_('Envios', e); }
    return getData_();
  });
}
/**
 * Aprova pontos de um envio.
 * itens: [{nome, entidade, linha, inicio, letra, fonte_letra, link_fonte, mesclar_id?}]
 * gira: {gira_id, secao} opcional — já coloca os pontos no fluxo da gira.
 */
function aprovarEnvio(pin, envioId, itens, gira) {
  exigePin_(pin);
  return comLock_(() => {
    const e = ler_('Envios').find(x => x.id === envioId);
    if (!e) throw new Error('Envio não encontrado.');
    const pontos = ler_('Pontos');
    const criados = [];
    (itens || []).slice(0, 40).forEach(it => {
      const yt = 'https://www.youtube.com/watch?v=' + e.video_id;
      const alvo = it.mesclar_id ? pontos.find(p => p.id === it.mesclar_id) : null;
      if (alvo) {
        if (!alvo.youtube) { alvo.youtube = yt; alvo.inicio = String(Math.round(Number(it.inicio) || 0)); }
        if (!alvo.letra && it.letra) { alvo.letra = String(it.letra).slice(0, 20000); alvo.fonte_letra = limpa_(it.fonte_letra, 60); }
        if (!alvo.entidade && it.entidade) alvo.entidade = limpa_(it.entidade, 120);
        if (!alvo.link_fonte && /^https:\/\//.test(it.link_fonte || '')) alvo.link_fonte = it.link_fonte;
        alvo.atualizado_em = agora_();
        upsert_('Pontos', alvo);
        criados.push(alvo.id);
      } else {
        const p = limparPonto_(Object.assign({}, it, { youtube: yt, enviado_por: e.enviado_por, envio_id: e.id }), null);
        upsert_('Pontos', p);
        criados.push(p.id);
      }
    });
    if (gira && gira.gira_id && criados.length) {
      const rep = ler_('Repertorio');
      const secao = SECOES.indexOf(gira.secao) >= 0 ? gira.secao : 'en';
      let ordem = rep.filter(r => r.gira_id === gira.gira_id && r.secao === secao).length;
      criados.forEach(pid => rep.push({ id: uid_(), gira_id: gira.gira_id, secao, ordem: ++ordem, ponto_id: pid, rotulo: '', entidade: '' }));
      reescrever_('Repertorio', rep);
    }
    e.status = 'concluido';
    e.atualizado_em = agora_();
    upsert_('Envios', e);
    return Object.assign(getData_(), { aprovados: criados.length });
  });
}

/* ---------------- Identificador ---------------- */

function identificar_(e) {
  const url = 'https://www.youtube.com/watch?v=' + e.video_id;
  const meta = ytInfo_(e.video_id);
  const g = gemini_(url, meta, e.obs);
  const banco = ler_('Pontos');
  const pontos = (g.pontos || []).slice(0, 30).map(p => {
    const letra = String(p.letra || '').replace(/\r/g, '').trim().slice(0, 20000);
    const item = {
      nome: limpa_(p.nome, 200) || 'Ponto sem nome',
      entidade: limpa_(p.entidade, 120),
      linha: normLinha_(p.linha || p.entidade),
      tipo: limpa_(p.tipo, 40),
      inicio: Math.max(0, Math.round(Number(p.inicio_seg) || 0)),
      letra,
      fonte_letra: limpa_(p.fonte_letra, 40) || 'áudio',
      confianca: Math.max(0, Math.min(1, Number(p.confianca) || 0)),
      observacao: limpa_(p.observacao, 300)
    };
    item.banco = parecidos_(banco, item);
    try { item.pdu = pduMatch_(item); } catch (x) { item.pdu = []; }
    return item;
  });
  return {
    video: { id: e.video_id, url, titulo: meta.titulo, canal: meta.canal, tem_descricao: !!meta.descricao, comentarios_lidos: meta.comentarios.length },
    pontos, observacoes: limpa_(g.observacoes, 800), modelo: g._modelo, em: agora_()
  };
}

function busca_(url, opt) {
  const r = UrlFetchApp.fetch(url, Object.assign({ muteHttpExceptions: true, followRedirects: true }, opt || {}));
  return { code: r.getResponseCode(), text: r.getContentText() };
}

/** Título, canal, descrição e comentários (com YOUTUBE_API_KEY); sem a chave, só título e canal. */
function ytInfo_(vid) {
  const out = { titulo: '', canal: '', descricao: '', comentarios: [] };
  const key = prop_('YOUTUBE_API_KEY');
  if (key) {
    const v = busca_('https://www.googleapis.com/youtube/v3/videos?part=snippet&id=' + vid + '&key=' + encodeURIComponent(key));
    if (v.code === 200) {
      const it = (JSON.parse(v.text).items || [])[0];
      if (!it) throw new Error('Vídeo não encontrado ou privado.');
      out.titulo = it.snippet.title || '';
      out.canal = it.snippet.channelTitle || '';
      out.descricao = it.snippet.description || '';
    }
    const c = busca_('https://www.googleapis.com/youtube/v3/commentThreads?part=snippet&maxResults=60&order=relevance&textFormat=plainText&videoId=' + vid + '&key=' + encodeURIComponent(key));
    if (c.code === 200) {
      const todos = (JSON.parse(c.text).items || []).map(i => {
        const s = i.snippet.topLevelComment.snippet;
        return { texto: String(s.textDisplay || ''), curtidas: Number(s.likeCount) || 0 };
      });
      const comCaraDeLetra = todos.filter(x => (x.texto.match(/\n/g) || []).length >= 3 || x.texto.length > 160);
      const top = todos.slice(0, 15);
      const vistos = {};
      out.comentarios = comCaraDeLetra.concat(top).filter(x => { if (vistos[x.texto]) return false; vistos[x.texto] = 1; return true; }).slice(0, 30);
    }
  }
  if (!out.titulo) {
    const o = busca_('https://www.youtube.com/oembed?format=json&url=' + encodeURIComponent('https://www.youtube.com/watch?v=' + vid));
    if (o.code === 200) { const j = JSON.parse(o.text); out.titulo = j.title || ''; out.canal = j.author_name || ''; }
    else if (o.code === 404 || o.code === 401 || o.code === 403) throw new Error('Vídeo indisponível, privado ou não listado (o Gemini só lê vídeos públicos).');
  }
  return out;
}

function promptGemini_(meta, obs) {
  const coment = meta.comentarios.map((c, i) => '[' + (i + 1) + '] (' + c.curtidas + ' curtidas) ' + c.texto).join('\n---\n').slice(0, 9000);
  return [
    'Você é um ogã experiente de umbanda ajudando um terreiro a catalogar pontos cantados.',
    'Ouça o vídeo do YouTube anexado e identifique CADA ponto cantado, na ordem em que aparece.',
    '',
    'Para cada ponto, devolva:',
    '- nome: como o ponto é conhecido (normalmente o primeiro verso ou o refrão), curto.',
    '- entidade: o foco do ponto, o mais específico possível (ex.: "Exu Tranca Ruas", "Caboclo Sete Flechas", "Iansã", "Pretos Velhos").',
    '- linha: exatamente uma destas: ' + LINHAS.join(', ') + '.',
    '- tipo: abertura, defumação, saudação, chamada, chegada, sustentação, subida, encerramento ou outro.',
    '- inicio_seg: segundo do vídeo em que o ponto começa (número inteiro).',
    '- letra: a letra completa como foi cantada. Um verso por linha, estrofes separadas por linha em branco. Indique repetições com (2x) em vez de repetir. Trechos que você não entendeu: escreva [?]. NÃO invente versos.',
    '- fonte_letra: "descrição", "comentário" ou "áudio" — se a descrição ou um comentário trouxer a letra deste ponto, use-a (corrigindo pelo que você ouve) e indique a fonte.',
    '- confianca: de 0 a 1, o quanto você tem certeza da letra e da entidade.',
    '- observacao: algo útil para quem vai revisar (ex.: "refrão pouco audível").',
    '',
    'Se o vídeo não tiver pontos de umbanda, devolva a lista vazia e explique em observacoes.',
    'Responda SOMENTE com JSON no formato: {"pontos":[{...}],"observacoes":"..."}',
    '',
    'Contexto do vídeo:',
    'Título: ' + meta.titulo,
    'Canal: ' + meta.canal,
    obs ? 'Observação de quem enviou: ' + obs : '',
    'Descrição:\n' + (meta.descricao || '(sem descrição disponível)').slice(0, 6000),
    'Comentários selecionados:\n' + (coment || '(sem comentários disponíveis)')
  ].join('\n');
}

function gemini_(videoUrl, meta, obs) {
  const key = prop_('GEMINI_API_KEY');
  if (!key) throw new Error('Falta configurar GEMINI_API_KEY nas propriedades do script.');
  const busca = prop_('USE_GOOGLE_SEARCH') === 'sim';
  const body = {
    contents: [{ role: 'user', parts: [{ file_data: { file_uri: videoUrl } }, { text: promptGemini_(meta, obs) }] }],
    generationConfig: { temperature: 0.2 }
  };
  if (busca) {
    body.tools = [{ google_search: {} }];
    body.contents[0].parts[1].text += '\n\nUse a busca do Google para conferir as letras em sites de pontos (ex.: pontosdeumbanda.com.br, letras.mus.br) e corrija a transcrição quando encontrar a letra certa.';
  } else {
    body.generationConfig.responseMimeType = 'application/json';
  }
  let modelo = prop_('GEMINI_MODEL') || prop_('GEMINI_MODEL_AUTO') || 'gemini-3.5-flash';
  let r = chamaGemini_(modelo, body, key);
  if (r.code === 404) {
    const alt = escolheModelo_(key);
    if (alt && alt !== modelo) {
      modelo = alt;
      PropertiesService.getScriptProperties().setProperty('GEMINI_MODEL_AUTO', alt);
      r = chamaGemini_(modelo, body, key);
    }
  }
  if (r.code === 429) throw new Error('Limite gratuito do Gemini atingido. Tente de novo mais tarde.');
  if (r.code !== 200) {
    let msg = r.text.slice(0, 300);
    try { msg = JSON.parse(r.text).error.message; } catch (x) { }
    throw new Error('Gemini (' + r.code + '): ' + msg);
  }
  const j = JSON.parse(r.text);
  const cand = (j.candidates || [])[0];
  if (!cand || !cand.content) throw new Error('O Gemini não devolveu resposta (' + ((cand && cand.finishReason) || (j.promptFeedback && j.promptFeedback.blockReason) || 'sem motivo') + ').');
  const texto = (cand.content.parts || []).map(p => p.text || '').join('');
  const out = jsonDeTexto_(texto);
  out._modelo = modelo;
  return out;
}
function chamaGemini_(modelo, body, key) {
  return busca_('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(modelo) + ':generateContent', {
    method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body)
  });
}
function escolheModelo_(key) {
  const r = busca_('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': key } });
  if (r.code !== 200) return '';
  const nomes = (JSON.parse(r.text).models || [])
    .filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
    .map(m => String(m.name).replace(/^models\//, ''))
    .filter(n => /flash/.test(n) && !/lite|live|tts|image|audio|exp|omni/.test(n));
  const ver = n => { const m = n.match(/gemini-(\d+(?:\.\d+)?)/); return m ? parseFloat(m[1]) : 0; };
  nomes.sort((a, b) => (/preview/.test(a) - /preview/.test(b)) || ver(b) - ver(a));
  return nomes[0] || '';
}
function jsonDeTexto_(t) {
  t = String(t || '').replace(/```json|```/g, '').trim();
  const a = t.indexOf('{'), b = t.lastIndexOf('}');
  if (a < 0 || b < a) throw new Error('Resposta do Gemini sem JSON.');
  const o = JSON.parse(t.slice(a, b + 1));
  if (!Array.isArray(o.pontos)) o.pontos = [];
  return o;
}

/* ---------------- Comparação com o banco da casa ---------------- */

function norm_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\[\?\]|\(\s*\d+\s*x\s*\)/g, ' ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
}
function palavras_(s, n) {
  const pare = { e: 1, o: 1, a: 1, de: 1, da: 1, do: 1, que: 1, eu: 1, no: 1, na: 1, os: 1, as: 1, um: 1, uma: 1, ele: 1, ela: 1, se: 1, me: 1, la: 1, ai: 1, oi: 1 };
  return norm_(s).split(' ').filter(w => w.length > 1 && !pare[w]).slice(0, n || 60);
}
function similaridade_(a, b) {
  const A = {}, B = {};
  palavras_(a).forEach(w => { A[w] = 1; });
  palavras_(b).forEach(w => { B[w] = 1; });
  const ka = Object.keys(A), kb = Object.keys(B);
  if (!ka.length || !kb.length) return 0;
  const inter = ka.filter(w => B[w]).length;
  return inter / (ka.length + kb.length - inter);
}
function parecidos_(banco, p) {
  return banco.map(b => {
    const sl = p.letra && b.letra ? similaridade_(p.letra, b.letra) : 0;
    const sn = similaridade_(p.nome, b.nome);
    return { id: b.id, nome: b.nome, entidade: b.entidade || b.linha, score: Math.round(Math.max(sl, sn * 0.9) * 100) / 100 };
  }).filter(x => x.score >= 0.35).sort((a, b) => b.score - a.score).slice(0, 3);
}
function normLinha_(s) {
  const n = norm_(s);
  if (!n) return 'Outros';
  const exata = LINHAS.find(l => norm_(l) === n);
  if (exata) return exata;
  const mapa = [[/tranca|tiriri|marabo|sete encruz|veludo|caveira|exu/, 'Exu'], [/pomba|maria padilha|maria mulambo|rosa caveira/, 'Pombagira'],
    [/ze pilintra|malandr/, 'Malandros'], [/caboc|cabocla|sete flechas|pena branca|jurema/, 'Caboclos'], [/boiadeir/, 'Boiadeiros'],
    [/pret[oa]s? velh|vovo|pai joaquim|vo maria|vo catarina/, 'Pretos Velhos'], [/\beres?\b|crianca|ibeji|cosme|beijada|ibeijada/, 'Erês'],
    [/baian/, 'Baianos'], [/marinheir|povo do mar/, 'Marinheiros'], [/cigan/, 'Ciganos'], [/defum/, 'Defumação'],
    [/abertura|encerramento|fechamento|bater cabeca/, 'Abertura e encerramento'], [/oxala/, 'Oxalá'], [/iemanja|janaina/, 'Iemanjá'],
    [/oxum/, 'Oxum'], [/iansa|oya/, 'Iansã'], [/nana/, 'Nanã'], [/xango/, 'Xangô'], [/ogum/, 'Ogum'], [/oxossi/, 'Oxóssi'],
    [/obaluae|omulu|abaluai/, 'Obaluaê'], [/oxumare/, 'Oxumarê'], [/ossain|ossaim/, 'Ossain']];
  for (const [re, l] of mapa) if (re.test(n)) return l;
  return 'Outros';
}

/* ---------------- pontosdeumbanda.com.br ---------------- */

function pduCats_() {
  const c = CacheService.getScriptCache();
  const hit = c.get('pdu:cats');
  if (hit) return JSON.parse(hit);
  const mapa = {};
  for (let page = 1; page <= 3; page++) {
    const r = busca_(PDU + '/wp-json/wp/v2/categories?per_page=100&_fields=id,name&page=' + page);
    if (r.code !== 200) break;
    const arr = JSON.parse(r.text);
    arr.forEach(x => { mapa[x.id] = decodifica_(x.name); });
    if (arr.length < 100) break;
  }
  c.put('pdu:cats', JSON.stringify(mapa), 21600);
  return mapa;
}
function decodifica_(s) {
  return String(s || '').replace(/<[^>]+>/g, ' ')
    .replace(/&#(\d+);/g, (m, n) => String.fromCharCode(Number(n)))
    .replace(/&#x([0-9a-f]+);/gi, (m, n) => String.fromCharCode(parseInt(n, 16)))
    .replace(/&([a-zA-Z])(acute|grave|circ|tilde|uml|cedil);/g, (m, l, k) => (l + { acute: '\u0301', grave: '\u0300', circ: '\u0302', tilde: '\u0303', uml: '\u0308', cedil: '\u0327' }[k]).normalize('NFC'))
    .replace(/&ndash;/g, '–').replace(/&mdash;/g, '—').replace(/&hellip;/g, '…').replace(/&[lr]squo;/g, "'").replace(/&[lr]dquo;/g, '"')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/[ \t]+/g, ' ').trim();
}
function pduBusca_(q) {
  q = String(q || '').trim();
  if (q.length < 3) return [];
  const c = CacheService.getScriptCache();
  const k = 'pdu:q:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, q.toLowerCase()));
  const hit = c.get(k);
  if (hit) return JSON.parse(hit);
  const letras = prop_('PDU_LETRAS') === 'sim';
  const r = busca_(PDU + '/wp-json/wp/v2/posts?per_page=5&search=' + encodeURIComponent(q) + '&_fields=id,title,link,categories' + (letras ? ',content' : ''));
  if (r.code !== 200) return [];
  const cats = pduCats_();
  const out = JSON.parse(r.text).map(p => {
    const o = { titulo: decodifica_(p.title && p.title.rendered), link: /^https:\/\//.test(p.link) ? p.link : '', linha: (p.categories || []).map(id => cats[id]).filter(Boolean).join(', ') };
    if (letras && p.content) o.letra = decodifica_(String(p.content.rendered).replace(/<br\s*\/?>/gi, '\n').replace(/<\/p>/gi, '\n\n')).replace(/\n[ \t]+/g, '\n').replace(/\n{3,}/g, '\n\n').slice(0, 5000);
    return o;
  });
  c.put(k, JSON.stringify(out).slice(0, 90000), 21600);
  return out;
}
function pduMatch_(p) {
  const versos = String(p.letra || '').split('\n').filter(l => l.trim() && !/\[\?\]/.test(l));
  const w = palavras_(versos.slice(0, 2).join(' '), 12);
  const tentativas = [w.slice(0, 6).join(' '), w.slice(0, 3).join(' '), palavras_(p.nome, 5).join(' ')];
  const feitas = {};
  for (const q of tentativas) {
    if (!q || feitas[q]) continue;
    feitas[q] = 1;
    const r = pduBusca_(q);
    if (r.length) return r.slice(0, 3).map(x => Object.assign(x, { busca: q }));
  }
  return [];
}
/** Busca livre no pontosdeumbanda.com.br (aba Banco). */
function buscarExterno(q) {
  q = limpa_(q, 100);
  if (q.length < 3) throw new Error('Digite pelo menos 3 letras.');
  return pduBusca_(q);
}
