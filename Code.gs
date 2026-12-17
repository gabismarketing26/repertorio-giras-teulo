/**
 * Repertório das Giras — TEULO
 * Google Apps Script + Google Planilhas.
 *
 * Abas da planilha (criadas/atualizadas pelo setup):
 *   Pontos      banco de pontos (nome, entidade, linha, youtube, início, letra, fontes, autoria)
 *   Giras       calendário
 *   Repertorio  fluxo de cada gira (seção, ordem, ponto ou marcador)
 *   Envios      links enviados pelos membros + estado do identificador
 *   Resultados  pontos encontrados em cada envio (um por linha)
 *   Membros     quem entrou com Google e o papel de cada um (membro, editor, admin)
 *   Historico   registro de quem fez cada alteração
 *
 * Propriedades do script (Configurações do projeto > Propriedades do script):
 *   GEMINI_API_KEY   obrigatória p/ o identificador (grátis em aistudio.google.com)
 *   YOUTUBE_API_KEY  opcional: descrição, comentários, duração, PLAYLISTS e links do SPOTIFY
 *   LOGIN_URL        link do app auxiliar "TEULO Login" (ativa o login com Google)
 *   LOGIN_AUD        preenchida sozinha no 1º login de um administrador (identifica o app de login)
 *   ADMIN_EMAILS     e-mails de administradores, separados por vírgula
 *   EDIT_PIN         senha de edição usada só enquanto o login não estiver ativo
 *   GEMINI_MODEL     opcional (padrão gemini-3.5-flash; se não existir, escolhe outro Flash)
 *   USE_GOOGLE_SEARCH  "sim" p/ o Gemini conferir letras na web (exige faturamento ativo)
 *   AUTO_APROVAR     padrão: ligado. Pontos novos com confiança >= AUTO_MIN entram direto no banco como "A conferir".
 *                    Use "nao" para revisar tudo manualmente.
 *   AUTO_MIN         confiança mínima para entrar sozinho (padrão 0.6)
 *   CASA_NOME, CASA_ENDERECO, CASA_CONTATO  aparecem na agenda pública da assistência
 *   GOOGLE_CLIENT_ID ID do cliente OAuth (botão “Entrar com Google” do app no GitHub Pages)
 *   PAPEL_PADRAO     papel de quem entra com Google: "editor" (padrão) ou "membro" (só envia links)
 *   PDU_LETRAS       "sim" só com autorização do pontosdeumbanda.com.br
 */

const COLS = {
  Pontos: ['id', 'nome', 'entidade', 'linha', 'youtube', 'inicio', 'letra', 'fonte_letra', 'link_fonte', 'status', 'enviado_por', 'envio_id', 'criado_em', 'atualizado_em', 'obs', 'criado_por', 'atualizado_por'],
  Giras: ['id', 'data', 'titulo', 'obs', 'atualizado_por', 'hora', 'publica', 'atendimento', 'doacoes', 'aviso'],
  Repertorio: ['id', 'gira_id', 'secao', 'ordem', 'ponto_id', 'rotulo', 'entidade'],
  Envios: ['id', 'url', 'video_id', 'titulo_video', 'enviado_por', 'obs', 'criado_em', 'status', 'resultado', 'erro', 'atualizado_em', 'email', 'progresso', 'duracao'],
  Resultados: ['id', 'envio_id', 'ordem', 'json'],
  Membros: ['email', 'nome', 'papel', 'criado_em', 'ultimo_acesso'],
  Historico: ['id', 'quando', 'email', 'nome', 'acao', 'detalhe'],
  Versoes: ['id', 'gira_id', 'quando', 'email', 'nome', 'n', 'json'],
  Config: ['chave', 'valor']
};
const SECOES = ['ab', 'ch', 'en', 'ms', 'fe'];
const LINHAS = ['Abertura e encerramento', 'Defumação', 'Exu', 'Pombagira', 'Malandros', 'Caboclos', 'Boiadeiros',
  'Pretos Velhos', 'Erês', 'Baianos', 'Marinheiros', 'Ciganos', 'Oxalá', 'Iemanjá', 'Oxum', 'Iansã', 'Nanã', 'Xangô',
  'Ogum', 'Oxóssi', 'Obaluaê', 'Oxumarê', 'Ossain', 'Outros'];
const PAPEIS = ['membro', 'editor', 'admin'];
const PDU = 'https://www.pontosdeumbanda.com.br';
const TZ = 'America/Sao_Paulo';
const JANELA = 1800;          // vídeos longos: analisa em trechos de 30 min
const LIMITE_UNICO = 2400;    // até 40 min: uma análise só
const MAX_PLAYLIST = 100;

/* ---------------- Web app ---------------- */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Repertório das Giras')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * API para o app hospedado fora do Google (GitHub Pages). O navegador chama por fetch, sem cookies,
 * então não sofre o erro de várias contas Google logadas (/u/1/).
 * Corpo: {"fn": "getData", "a": [...]}  Resposta: {"r": ...} ou {"err": "mensagem"}
 */
function api_() {
  return { getData, entrar, setNome, setPapel, checkPin, savePonto, deletePonto, saveGira, deleteGira,
    saveRepertorio, getVersoes, restaurarVersao, getAgenda, saveAgendaCfg, enviarLinks, getEnvio, processarEnvio, descartarEnvio, aprovarEnvio, removerEnvios, buscarExterno };
}
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const f = Object.prototype.hasOwnProperty.call(api_(), b.fn) ? api_()[b.fn] : null;
    if (!f) throw new Error('Função desconhecida.');
    out = { r: f.apply(null, Array.isArray(b.a) ? b.a : []) };
  } catch (err) {
    out = { err: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Instalação ---------------- */

/** Rode pelo editor: cria/atualiza as abas, migra as giras na 1ª vez e liga a fila automática (a cada 5 min). */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Abra o Apps Script pela planilha (Extensões > Apps Script) e rode de novo.');
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  Object.keys(COLS).forEach(aba_);
  const padrao = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (padrao && ss.getSheets().length > 1 && padrao.getLastRow() === 0) ss.deleteSheet(padrao);
  if (!ler_('Giras').length) seed_();
  migraResultados_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'processarFila').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processarFila').timeBased().everyMinutes(5).create();
  Logger.log('Pronto.');
}

/** Envios antigos guardavam os pontos dentro da coluna "resultado"; passa para a aba Resultados. */
function migraResultados_() {
  const envios = ler_('Envios');
  let mudou = false;
  envios.forEach(e => {
    let r = null;
    try { r = e.resultado ? JSON.parse(e.resultado) : null; } catch (x) { }
    if (r && Array.isArray(r.pontos) && r.pontos.length) {
      salvaResultados_(e.id, r.pontos);
      delete r.pontos;
      e.resultado = JSON.stringify(r);
      mudou = true;
    }
  });
  if (mudou) reescrever_('Envios', envios);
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
const ABAS_OK_ = {};
function aba_(nome) {
  const s = ss_();
  let sh = s.getSheetByName(nome);
  const c = COLS[nome];
  if (!sh) {
    sh = s.insertSheet(nome);
    sh.getRange('A:Z').setNumberFormat('@');
    sh.getRange(1, 1, 1, c.length).setValues([c]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (!ABAS_OK_[nome]) {
    const h = sh.getRange(1, 1, 1, c.length).getValues()[0].map(String);
    if (h.join('|') !== c.join('|')) {
      sh.getRange('A:Z').setNumberFormat('@');
      sh.getRange(1, 1, 1, c.length).setValues([c]).setFontWeight('bold');
    }
  }
  ABAS_OK_[nome] = 1;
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
function anexar_(nome, linhas) {
  if (!linhas.length) return;
  const sh = aba_(nome), c = COLS[nome], n = sh.getLastRow();
  sh.getRange(n + 1, 1, linhas.length, c.length).setValues(linhas.map(o => c.map(k => cel_(o[k]))));
}
/** Atualiza a linha cuja 1ª coluna (id ou email) coincide; senão acrescenta. */
function upsert_(nome, obj) {
  const sh = aba_(nome), c = COLS[nome], n = sh.getLastRow();
  const chave = String(obj[c[0]]);
  const vals = [c.map(k => cel_(obj[k]))];
  if (n > 1) {
    const ids = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === chave) { sh.getRange(i + 2, 1, 1, c.length).setValues(vals); return; }
    }
  }
  sh.getRange(n + 1, 1, 1, c.length).setValues(vals);
}
function removerOnde_(nome, col, valores) {
  const sh = aba_(nome), n = sh.getLastRow();
  if (n < 2) return;
  const idx = COLS[nome].indexOf(col) + 1;
  const v = sh.getRange(2, idx, n - 1, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (valores.indexOf(String(v[i][0])) >= 0) sh.deleteRow(i + 2);
}
function removerIds_(nome, ids) { removerOnde_(nome, COLS[nome][0], ids); }
function comLock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(25000);
  try { return fn(); } finally { l.releaseLock(); }
}
function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function agora_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function limpa_(s, max) { return String(s == null ? '' : s).trim().slice(0, max || 300); }

/* ---------------- Login, papéis e histórico ---------------- */

function loginAtivo_() { return !!(prop_('LOGIN_URL') || prop_('GOOGLE_CLIENT_ID')); }
/** Segredo das sessões: criado sozinho na 1ª vez e guardado nas propriedades. Ninguém precisa copiá-lo. */
function segredoSessao_() {
  let k = prop_('SESSION_SECRET');
  if (!k) {
    k = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + Date.now())).replace(/=+$/, '');
    PropertiesService.getScriptProperties().setProperty('SESSION_SECRET', k);
  }
  return k;
}
function assina_(payload) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, segredoSessao_())).replace(/=+$/, '');
}
/** Sessão = base64({e, t:'s', x}).assinatura */
function verifica_(tok, tipo) {
  const partes = String(tok || '').split('.');
  if (partes.length !== 2) return null;
  if (assina_(partes[0]) !== partes[1].replace(/=+$/, '')) return null;
  let o = null;
  try { o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(partes[0])).getDataAsString()); } catch (x) { return null; }
  if (!o || !o.e || o.t !== tipo || !(Number(o.x) > Date.now())) return null;
  return o;
}
/**
 * Confere com o Google o comprovante (ID token) emitido pelo app TEULO Login.
 * O "aud" do app de login é gravado no 1º login de um administrador; depois só tokens desse app são aceitos.
 */
function confereGoogle_(idToken) {
  if (!/^[A-Za-z0-9_\-]+\.[A-Za-z0-9_\-]+\.[A-Za-z0-9_\-]+$/.test(String(idToken || ''))) return null;
  const r = busca_('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken));
  if (r.code !== 200) return null;
  const j = JSON.parse(r.text);
  const iss = String(j.iss || '');
  if (iss !== 'accounts.google.com' && iss !== 'https://accounts.google.com') return null;
  if (!(Number(j.exp) * 1000 > Date.now())) return null;
  if (String(j.email_verified) !== 'true' || !j.email) return null;
  const email = String(j.email).toLowerCase();
  const aud = String(j.aud || '');
  if (prop_('GOOGLE_CLIENT_ID') && aud === prop_('GOOGLE_CLIENT_ID')) return { e: email };
  const esperado = prop_('LOGIN_AUD');
  if (esperado) { if (aud !== esperado) return null; }
  else {
    if (admins_().indexOf(email) < 0) throw new Error('O login está aguardando o primeiro acesso de um administrador.');
    PropertiesService.getScriptProperties().setProperty('LOGIN_AUD', aud);
  }
  return { e: email };
}
function admins_() { return prop_('ADMIN_EMAILS').toLowerCase().split(/[\s,;]+/).filter(Boolean); }
/** Papel de quem entra pela 1ª vez com Google. Padrão: editor (monta giras e envia pontos). */
function papelPadrao_() { const p = prop_('PAPEL_PADRAO'); return PAPEIS.indexOf(p) >= 0 && p !== 'admin' ? p : 'editor'; }
/** Uma vez só: quem já tinha entrado como membro passa a editor. */
function liberaMembros_() {
  const P = PropertiesService.getScriptProperties();
  if (P.getProperty('MEMBROS_LIBERADOS') || papelPadrao_() !== 'editor') return;
  P.setProperty('MEMBROS_LIBERADOS', agora_());
  const L = ler_('Membros');
  let n = 0;
  L.forEach(m => { if (m.papel === 'membro') { m.papel = 'editor'; n++; } });
  if (n) reescrever_('Membros', L);
}
function membroPorEmail_(email) {
  liberaMembros_();
  email = String(email || '').toLowerCase();
  const m = ler_('Membros').find(x => x.email.toLowerCase() === email);
  if (m && admins_().indexOf(email) >= 0) m.papel = 'admin';
  return m || null;
}
function membro_(cred) {
  const o = verifica_(cred, 's');
  return o ? membroPorEmail_(o.e) : null;
}
/** Quem está agindo. Com login ativo exige sessão; sem login, aceita a senha (EDIT_PIN) para edição. */
function exigeMembro_(cred) {
  if (!loginAtivo_()) return { email: '', nome: '', papel: 'membro' };
  const m = membro_(cred);
  if (!m) throw new Error('Faça login com sua conta Google.');
  return m;
}
function exigeEd_(cred) {
  if (!loginAtivo_()) {
    const p = prop_('EDIT_PIN');
    if (p && String(cred || '') !== p) throw new Error('Senha de edição incorreta.');
    return { email: '', nome: 'Editor (senha)', papel: 'editor' };
  }
  const m = exigeMembro_(cred);
  if (m.papel !== 'editor' && m.papel !== 'admin') throw new Error('Seu acesso é de membro: peça a um administrador para liberar a edição.');
  return m;
}
function exigeAdmin_(cred) {
  const m = exigeEd_(cred);
  if (loginAtivo_() && m.papel !== 'admin') throw new Error('Só administradores podem fazer isso.');
  return m;
}
function autor_(m) { return m.email || m.nome || ''; }
function log_(m, acao, detalhe) {
  try { anexar_('Historico', [{ id: uid_(), quando: agora_(), email: m.email || '', nome: m.nome || '', acao, detalhe: limpa_(detalhe, 400) }]); } catch (x) { }
}
/** Recebe o comprovante do app de login e devolve uma sessão de 60 dias. */
function entrar(tokenLogin) {
  if (!loginAtivo_()) throw new Error('O login ainda não foi configurado.');
  const o = confereGoogle_(tokenLogin);
  if (!o) throw new Error('Login expirado ou inválido. Tente entrar de novo.');
  const email = String(o.e).toLowerCase();
  return comLock_(() => {
    let m = membroPorEmail_(email);
    const novo = !m;
    if (!m) m = { email, nome: email.split('@')[0], papel: admins_().indexOf(email) >= 0 ? 'admin' : papelPadrao_(), criado_em: agora_() };
    m.ultimo_acesso = agora_();
    upsert_('Membros', m);
    if (novo) log_(m, 'entrou pela 1ª vez', email);
    const p = Utilities.base64EncodeWebSafe(JSON.stringify({ e: email, t: 's', x: Date.now() + 60 * 864e5 })).replace(/=+$/, '');
    return Object.assign(getData_(m), { sess: p + '.' + assina_(p) });
  });
}
function setNome(cred, nome) {
  const m = exigeMembro_(cred);
  nome = limpa_(nome, 60);
  if (!nome) throw new Error('Escreva um nome.');
  return comLock_(() => { const antigo = m.nome; m.nome = nome; upsert_('Membros', m); log_(m, 'mudou o nome', antigo + ' → ' + nome); return getData_(m); });
}
function setPapel(cred, email, papel) {
  const a = exigeAdmin_(cred);
  if (PAPEIS.indexOf(papel) < 0) throw new Error('Papel inválido.');
  return comLock_(() => {
    const m = membroPorEmail_(email);
    if (!m) throw new Error('Membro não encontrado.');
    if (admins_().indexOf(m.email.toLowerCase()) >= 0) throw new Error('Este administrador é fixo (ADMIN_EMAILS).');
    m.papel = papel;
    upsert_('Membros', m);
    log_(a, 'mudou papel', m.email + ' → ' + papel);
    return getData_(a);
  });
}

/* ---------------- Leitura ---------------- */

function getData(cred) {
  const m = loginAtivo_() ? membro_(cred) : null;
  return getData_(m);
}
function getData_(me) {
  const contagem = {};
  const shR = aba_('Resultados'), nR = shR.getLastRow();
  if (nR > 1) shR.getRange(2, 2, nR - 1, 1).getValues().forEach(r => { const k = String(r[0]); if (k) contagem[k] = (contagem[k] || 0) + 1; });
  const envios = ler_('Envios').filter(e => e.status !== 'removido').map(e => ({
    id: e.id, url: e.url, video_id: e.video_id, titulo_video: e.titulo_video, enviado_por: e.enviado_por, obs: e.obs,
    criado_em: e.criado_em, status: e.status, erro: e.erro, progresso: e.progresso, n: contagem[e.id] || 0,
    meu: !!(me && me.email && String(e.email || '').toLowerCase() === String(me.email).toLowerCase())
  })).reverse().slice(0, 120);
  const ed = me && (me.papel === 'editor' || me.papel === 'admin');
  const out = {
    pontos: ler_('Pontos'), giras: ler_('Giras'), rep: ler_('Repertorio'), envios, linhas: LINHAS,
    me: me ? { email: me.email, nome: me.nome, papel: me.papel } : null, agenda: agendaCfg_(),
    cfg: { login: loginAtivo_(), loginUrl: prop_('LOGIN_URL'), clientId: prop_('GOOGLE_CLIENT_ID'), gemini: !!prop_('GEMINI_API_KEY'), youtube: !!prop_('YOUTUBE_API_KEY'), pin: !!prop_('EDIT_PIN'), pduLetras: prop_('PDU_LETRAS') === 'sim' }
  };
  if (ed || (!loginAtivo_())) out.historico = ler_('Historico').slice(-80).reverse();
  if (me && me.papel === 'admin') out.membros = ler_('Membros').map(x => Object.assign(x, { papel: admins_().indexOf(x.email.toLowerCase()) >= 0 ? 'admin' : x.papel, fixo: admins_().indexOf(x.email.toLowerCase()) >= 0 }));
  return out;
}
function checkPin(pin) { const p = prop_('EDIT_PIN'); return !p || String(pin || '') === p; }
function dados_(m) { return getData_(loginAtivo_() ? m : null); }

/* ---------------- Pontos ---------------- */

function limparPonto_(p, antigo, autor) {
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
    status: p._status === 'automatico' ? 'automatico' : 'aprovado',
    enviado_por: antigo ? antigo.enviado_por : limpa_(p.enviado_por, 60),
    envio_id: antigo ? antigo.envio_id : limpa_(p.envio_id, 20),
    criado_em: antigo ? antigo.criado_em : agora_(),
    atualizado_em: agora_(),
    obs: limpa_(p.obs, 500),
    criado_por: antigo ? (antigo.criado_por || autor) : autor,
    atualizado_por: autor
  };
}
function savePonto(cred, p) {
  const m = exigeEd_(cred);
  return comLock_(() => {
    const antigo = p.id ? ler_('Pontos').find(x => x.id === p.id) : null;
    const novo = limparPonto_(p, antigo, autor_(m));
    upsert_('Pontos', novo);
    log_(m, antigo ? 'editou ponto' : 'criou ponto', novo.nome);
    return dados_(m);
  });
}
function deletePonto(cred, id) {
  const m = exigeEd_(cred);
  return comLock_(() => {
    const ponto = ler_('Pontos').find(x => x.id === id);
    const rep = ler_('Repertorio');
    let mudou = false;
    rep.forEach(r => { if (r.ponto_id === id) { r.ponto_id = ''; r.rotulo = ponto ? ponto.nome : r.rotulo; mudou = true; } });
    if (mudou) reescrever_('Repertorio', rep);
    removerIds_('Pontos', [id]);
    log_(m, 'excluiu ponto', ponto ? ponto.nome : id);
    return dados_(m);
  });
}

/* ---------------- Giras ---------------- */

function saveGira(cred, g, copiarDe) {
  const m = exigeEd_(cred);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(g.data || '')) throw new Error('Data inválida.');
  return comLock_(() => {
    const nova = !g.id;
    const hora = /^\d{1,2}:\d{2}$/.test(String(g.hora || '')) ? g.hora : '19:00';
    const gira = { id: g.id || 'g' + uid_(), data: g.data, titulo: limpa_(g.titulo, 120) || 'Gira', obs: limpa_(g.obs, 500), atualizado_por: autor_(m),
      hora, publica: g.publica === false || g.publica === 'nao' ? 'nao' : 'sim', atendimento: limpa_(g.atendimento, 300), doacoes: limpa_(g.doacoes, 500), aviso: limpa_(g.aviso, 500) };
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
    log_(m, nova ? 'criou gira' : 'editou gira', gira.data + ' ' + gira.titulo);
    return Object.assign(dados_(m), { giraId: gira.id });
  });
}
function deleteGira(cred, id) {
  const m = exigeEd_(cred);
  return comLock_(() => {
    const g = ler_('Giras').find(x => x.id === id);
    removerIds_('Giras', [id]);
    reescrever_('Repertorio', ler_('Repertorio').filter(r => r.gira_id !== id));
    log_(m, 'excluiu gira', g ? g.data + ' ' + g.titulo : id);
    return dados_(m);
  });
}
/** Substitui o fluxo inteiro de uma gira. itens: [{secao, ponto_id, rotulo, entidade}] na ordem desejada. */
function saveRepertorio(cred, giraId, itens, opc) {
  const m = exigeEd_(cred);
  opc = opc || {};
  return comLock_(() => {
    salvaFluxo_(m, giraId, itens || [], opc.esvaziar, opc.acao || 'alterou o fluxo da gira');
    return dados_(m);
  });
}
/** Grava o fluxo da gira guardando antes uma cópia (versão) do que havia. Recusa zerar sem confirmação. */
function salvaFluxo_(m, giraId, itens, esvaziar, acao) {
  const ids = {}; ler_('Pontos').forEach(p => { ids[p.id] = p.nome; });
  const todos = ler_('Repertorio');
  const outros = todos.filter(r => r.gira_id !== giraId);
  const atuais = todos.filter(r => r.gira_id === giraId);
  if (!itens.length && atuais.length > 1 && !esvaziar)
    throw new Error('A gira ficaria vazia. Nada foi apagado: recarregue a página e tente de novo.');
  if (atuais.length) guardaVersao_(m, giraId, atuais);
  const ord = {};
  const novos = itens.slice(0, 200).map(it => {
    const secao = SECOES.indexOf(it.secao) >= 0 ? it.secao : 'en';
    ord[secao] = (ord[secao] || 0) + 1;
    return { id: uid_(), gira_id: giraId, secao, ordem: ord[secao], ponto_id: ids[it.ponto_id] ? it.ponto_id : '', rotulo: limpa_(it.rotulo, 200), entidade: limpa_(it.entidade, 120) };
  });
  reescrever_('Repertorio', outros.concat(novos));
  const g = ler_('Giras').find(x => x.id === giraId);
  log_(m, acao, (g ? g.data + ' ' + g.titulo : giraId) + ' (' + atuais.length + ' → ' + novos.length + ' itens)');
}
function guardaVersao_(m, giraId, atuais) {
  const ord = atuais.slice().sort((a, b) => (SECOES.indexOf(a.secao) - SECOES.indexOf(b.secao)) || (+a.ordem - +b.ordem))
    .map(r => ({ secao: r.secao, ponto_id: r.ponto_id, rotulo: r.rotulo, entidade: r.entidade }));
  const json = JSON.stringify(ord);
  const vs = ler_('Versoes');
  const minhas = vs.filter(v => v.gira_id === giraId).reverse().sort((a, b) => String(b.quando).localeCompare(String(a.quando)));
  if (minhas.length && minhas[0].json === json) return;
  anexar_('Versoes', [{ id: uid_(), gira_id: giraId, quando: agora_(), email: m.email || '', nome: m.nome || '', n: String(ord.length), json }]);
  const sobra = minhas.slice(39).map(v => v.id);
  if (sobra.length) removerIds_('Versoes', sobra);
}
/** Versões anteriores do fluxo de uma gira (mais recentes primeiro). */
function getVersoes(cred, giraId) {
  exigeEd_(cred);
  return ler_('Versoes').filter(v => v.gira_id === giraId).reverse()
    .sort((a, b) => String(b.quando).localeCompare(String(a.quando))).slice(0, 40)
    .map(v => {
      let nomes = [];
      try { const P = {}; ler_('Pontos').forEach(p => { P[p.id] = p.nome; }); nomes = JSON.parse(v.json).slice(0, 4).map(i => P[i.ponto_id] || i.rotulo); } catch (e) {}
      return { id: v.id, quando: v.quando, nome: v.nome || v.email, n: +v.n || 0, amostra: nomes };
    });
}
function restaurarVersao(cred, versaoId) {
  const m = exigeEd_(cred);
  return comLock_(() => {
    const v = ler_('Versoes').find(x => x.id === versaoId);
    if (!v) throw new Error('Versão não encontrada.');
    salvaFluxo_(m, v.gira_id, JSON.parse(v.json), true, 'restaurou uma versão do fluxo');
    const out = dados_(m); out.giraId = v.gira_id; return out;
  });
}

/* ---------------- Agenda pública (para a assistência) ---------------- */
/** Só datas, horários, atendimento, doações e avisos das giras abertas. Nada de pontos nem nomes de quem mexeu. Não exige login. */
function getAgenda() {
  const hoje = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
  const ini = hoje.slice(0, 4) + '-01-01', fim = (Number(hoje.slice(0, 4)) + 1) + '-12-31';
  const giras = ler_('Giras').filter(g => g.data >= ini && g.data <= fim && g.publica !== 'nao')
    .sort((a, b) => (a.data + (a.hora || '')).localeCompare(b.data + (b.hora || ''))).slice(0, 400)
    .map(g => ({ data: g.data, hora: g.hora || '19:00', titulo: g.titulo, atendimento: g.atendimento || '', doacoes: g.doacoes || '', aviso: g.aviso || '' }));
  return Object.assign(agendaCfg_(), { hoje, giras });
}

/** Informações gerais da agenda (editáveis no app): nome da casa, endereço, contato, doações de sempre e aviso geral. */
const AG_CHAVES = ['casa', 'endereco', 'mapa', 'contato', 'doacoes', 'aviso'];
function agendaCfg_() {
  const m = {}; ler_('Config').forEach(r => { m[r.chave] = r.valor; });
  return {
    casa: m.casa || prop_('CASA_NOME') || 'TEULO · Tenda Espírita e Umbandista Luz de Oxum',
    endereco: m.endereco != null ? m.endereco : (prop_('CASA_ENDERECO') || ''),
    mapa: m.mapa != null ? m.mapa : 'https://maps.app.goo.gl/VQPMviyt7fvBC1ZM6',
    contato: m.contato != null ? m.contato : (prop_('CASA_CONTATO') || ''),
    doacoes: m.doacoes || '', aviso: m.aviso || ''
  };
}
function saveAgendaCfg(cred, c) {
  const m = exigeEd_(cred);
  c = c || {};
  return comLock_(() => {
    if (c.mapa && !/^https:\/\/[^\s]+$/.test(String(c.mapa).trim())) throw new Error('O link do Maps precisa começar com https://');
    const lim = { casa: 120, endereco: 200, mapa: 300, contato: 120, doacoes: 500, aviso: 500 };
    const L = ler_('Config').filter(r => AG_CHAVES.indexOf(r.chave) < 0);
    AG_CHAVES.forEach(k => L.push({ chave: k, valor: limpa_(c[k], lim[k]) }));
    reescrever_('Config', L);
    log_(m, 'editou as informações da agenda', '');
    return dados_(m);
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
/** Playlists de verdade (ignora mixes automáticos RD…, "curtidos" LL e "assistir depois" WL). */
function extrairPlaylists_(texto) {
  const out = [];
  String(texto || '').split(/[\s,;]+/).forEach(t => {
    const m = t.match(/[?&]list=([A-Za-z0-9_-]{10,})/);
    if (m && !/^(RD|UL|LL|WL)/.test(m[1]) && out.indexOf(m[1]) < 0) out.push(m[1]);
  });
  return out;
}
function expandePlaylist_(pl) {
  const key = prop_('YOUTUBE_API_KEY');
  if (!key) throw new Error('Para enviar playlists, configure a YOUTUBE_API_KEY.');
  const ids = [];
  let page = '';
  for (let i = 0; i < Math.ceil(MAX_PLAYLIST / 50); i++) {
    const r = busca_('https://www.googleapis.com/youtube/v3/playlistItems?part=contentDetails,status&maxResults=50&playlistId=' + encodeURIComponent(pl) + (page ? '&pageToken=' + page : '') + '&key=' + encodeURIComponent(key));
    if (r.code !== 200) {
      if (i === 0) throw new Error('Não consegui abrir a playlist (privada ou inexistente?).');
      break;
    }
    const j = JSON.parse(r.text);
    (j.items || []).forEach(it => {
      const v = it.contentDetails && it.contentDetails.videoId;
      const pub = !it.status || it.status.privacyStatus === 'public';
      if (v && pub && ids.indexOf(v) < 0) ids.push(v);
    });
    page = j.nextPageToken || '';
    if (!page || ids.length >= MAX_PLAYLIST) break;
  }
  return ids.slice(0, MAX_PLAYLIST);
}
/* ---------------- Spotify: acha a mesma gravação no YouTube ---------------- */

/** Ids de faixas do Spotify (open.spotify.com/…/track/ID, spotify:track:ID e links curtos spotify.link). */
function extrairSpotify_(texto) {
  const out = [];
  String(texto || '').split(/[\s,;]+/).forEach(t => {
    let id = (t.match(/spotify\.com\/(?:[a-z-]+\/)?(?:embed\/)?track\/([A-Za-z0-9]{22})/) || t.match(/spotify:track:([A-Za-z0-9]{22})/) || [])[1];
    if (!id && /^(https?:\/\/)?(spotify\.link|spotify\.app\.link)\//i.test(t)) id = spotifyCurto_(t);
    if (id && out.indexOf(id) < 0) out.push(id);
  });
  return out.slice(0, 30);
}
function spotifyCurto_(url) {
  let u = /^https?:/i.test(url) ? url : 'https://' + url;
  for (let i = 0; i < 4; i++) {
    try {
      const r = UrlFetchApp.fetch(u, { muteHttpExceptions: true, followRedirects: false });
      const h = r.getAllHeaders(), loc = h.Location || h.location;
      const txt = loc ? '' : r.getContentText();
      const alvo = loc || (txt.match(/open\.spotify\.com\/(?:[a-z-]+\/)?track\/[A-Za-z0-9]{22}/) || [])[0];
      if (!alvo) return '';
      const id = (String(alvo).match(/track\/([A-Za-z0-9]{22})/) || [])[1];
      if (id) return id;
      u = String(alvo);
    } catch (x) { return ''; }
  }
  return '';
}
function desescapa_(s) {
  return String(s || '').replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#39;|&#x27;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/\\u([0-9a-fA-F]{4})/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}
/** Nome da faixa e artista, pelas páginas públicas do Spotify (sem login). */
function infoSpotify_(id) {
  const url = 'https://open.spotify.com/track/' + id;
  let titulo = '', artista = '';
  try {
    const o = busca_('https://open.spotify.com/oembed?url=' + encodeURIComponent(url));
    if (o.code === 200) titulo = JSON.parse(o.text).title || '';
  } catch (x) { }
  try {
    const em = busca_('https://open.spotify.com/embed/track/' + id, { headers: { 'User-Agent': 'Mozilla/5.0 (compatible; TEULO)' } });
    if (em.code === 200) {
      artista = desescapa_((em.text.match(/"artists":\[\{[^}]*?"name":"([^"]+)"/) || [])[1] || '');
      if (!titulo) titulo = desescapa_((em.text.match(/"title":"([^"]+)"/) || [])[1] || '');
    }
  } catch (x) { }
  if (!artista || !titulo) try {
    const p = busca_(url, { headers: { 'User-Agent': 'Mozilla/5.0 (compatible; TEULO)', 'Accept-Language': 'pt-BR' } });
    if (p.code === 200) {
      const og = (re) => desescapa_((p.text.match(re) || [])[1] || '');
      if (!titulo) titulo = og(/<meta[^>]+property="og:title"[^>]+content="([^"]*)"/);
      const desc = og(/<meta[^>]+property="og:description"[^>]+content="([^"]*)"/);
      if (desc) artista = desc.split(' · ')[0];
      if (!artista) artista = og(/<meta[^>]+name="music:musician_description"[^>]+content="([^"]*)"/);
      if (!artista) artista = og(/"artists":\[\{[^}]*?"name":"([^"]+)"/);
      if (!artista) { const t = og(/<title>([^<]*)<\/title>/); const mm = t.match(/(?:by|de|por)\s+(.+?)\s*\|\s*Spotify/i); if (mm) artista = mm[1]; }
    }
  } catch (x) { }
  return { id, url, titulo: titulo.trim(), artista: artista.trim() };
}
/** Busca o vídeo do YouTube que mais combina com a faixa; '' se nenhum parecer o mesmo ponto. */
function achaNoYouTube_(info) {
  const key = prop_('YOUTUBE_API_KEY');
  if (!key || !info.titulo) return null;
  const q = info.titulo + (info.artista ? ' ' + info.artista : '');
  const r = busca_('https://www.googleapis.com/youtube/v3/search?part=snippet&type=video&maxResults=6&q=' + encodeURIComponent(q) + '&key=' + encodeURIComponent(key));
  if (r.code !== 200) return null;
  const alvo = norm_(info.titulo).split(' ').filter(w => w.length > 2);
  const art = norm_(info.artista).split(' ').filter(w => w.length > 2);
  let melhor = null;
  (JSON.parse(r.text).items || []).forEach((it, i) => {
    const v = it.id && it.id.videoId; if (!v) return;
    const t = norm_(desescapa_(it.snippet.title) + ' ' + desescapa_(it.snippet.channelTitle));
    const tem = w => (' ' + t + ' ').indexOf(' ' + w + ' ') >= 0;
    const cob = alvo.length ? alvo.filter(tem).length / alvo.length : 0;
    const pts = cob * 10 + (art.length && art.some(tem) ? 3 : 0) - i * 0.3;
    if (cob >= 0.6 && (!melhor || pts > melhor.pts)) melhor = { v, pts, titulo: desescapa_(it.snippet.title) };
  });
  return melhor;
}

/** Assinatura mantida: (cred, texto, nome, obs). Com login ativo, o nome vem da conta Google. */
function enviarLinks(cred, texto, nome, obs) {
  const m = exigeMembro_(cred);
  let ids = extrairIds_(texto);
  const pls = extrairPlaylists_(texto);
  let daPlaylist = 0;
  pls.forEach(pl => { expandePlaylist_(pl).forEach(v => { if (ids.indexOf(v) < 0) { ids.push(v); daPlaylist++; } }); });
  const sp = extrairSpotify_(texto);
  if (sp.length && !prop_('YOUTUBE_API_KEY')) throw new Error('Para links do Spotify, configure a YOUTUBE_API_KEY.');
  const doSpotify = {}, naoAchados = [], spNoBanco = [];
  const nomesBanco = {}; if (sp.length) ler_('Pontos').forEach(p => { const n = norm_(p.nome); if (n) nomesBanco[n] = p.nome; });
  sp.forEach(sid => {
    const info = infoSpotify_(sid);
    const rot = info.titulo ? info.titulo + (info.artista ? ' – ' + info.artista : '') : 'música do Spotify';
    if (info.titulo && nomesBanco[norm_(info.titulo)]) { spNoBanco.push(rot); return; }
    const yt = achaNoYouTube_(info);
    if (!yt) { naoAchados.push(rot); return; }
    doSpotify[yt.v] = rot;
    if (ids.indexOf(yt.v) < 0) ids.push(yt.v);
  });
  ids = ids.slice(0, MAX_PLAYLIST + 10);
  if (!ids.length && !sp.length) throw new Error('Nenhum link do YouTube ou do Spotify reconhecido.');
  if (!ids.length) return Object.assign(dados_(m), { novos: [], repetidos: spNoBanco, daPlaylist: 0, spotify: { achados: 0, naoAchados } });
  return comLock_(() => {
    const envios = ler_('Envios');
    const umaHora = Utilities.formatDate(new Date(Date.now() - 3600e3), TZ, "yyyy-MM-dd'T'HH:mm:ss");
    if (envios.filter(e => e.criado_em > umaHora).length + ids.length > 300) throw new Error('Muitos envios na última hora. Tente mais tarde.');
    const noBanco = {}; ler_('Pontos').forEach(p => { const v = videoId_(p.youtube); if (v) noBanco[v] = 1; });
    const novos = [], repetidos = [], linhas = [];
    const quem = loginAtivo_() ? (m.nome || m.email) : (limpa_(nome, 60) || 'Anônimo');
    ids.forEach(v => {
      const ja = envios.find(e => e.video_id === v && e.status !== 'erro' && e.status !== 'descartado' && e.status !== 'removido');
      if (ja || noBanco[v]) { repetidos.push(v); return; }
      const obsE = doSpotify[v] ? limpa_('Do Spotify: ' + doSpotify[v] + (obs ? ' · ' + obs : ''), 300) : limpa_(obs, 300);
      const e = { id: uid_(), url: 'https://www.youtube.com/watch?v=' + v, video_id: v, titulo_video: '', enviado_por: quem, obs: obsE, criado_em: agora_(), status: 'novo', resultado: '', erro: '', atualizado_em: agora_(), email: m.email || '', progresso: 'Na fila', duracao: '' };
      linhas.push(e);
      novos.push(e.id);
    });
    anexar_('Envios', linhas);
    if (novos.length) log_(Object.assign({}, m, { nome: quem }), 'enviou links', novos.length + ' vídeo(s)' + (pls.length ? ' de ' + pls.length + ' playlist(s)' : ''));
    return Object.assign(dados_(m), { novos, repetidos: repetidos.concat(spNoBanco), daPlaylist, spotify: { achados: Object.keys(doSpotify).length, naoAchados } });
  });
}
function lerResultados_(envioId) {
  return ler_('Resultados').filter(r => r.envio_id === envioId).sort((a, b) => Number(a.ordem) - Number(b.ordem))
    .map(r => { try { return JSON.parse(r.json); } catch (x) { return null; } }).filter(Boolean);
}
function salvaResultados_(envioId, pontos) {
  removerOnde_('Resultados', 'envio_id', [envioId]);
  anexar_('Resultados', pontos.map((p, i) => ({ id: uid_(), envio_id: envioId, ordem: i, json: JSON.stringify(p) })));
}
function getEnvio(id) {
  const e = ler_('Envios').find(x => x.id === id);
  if (!e) throw new Error('Envio não encontrado.');
  let r = null;
  try { r = e.resultado ? JSON.parse(e.resultado) : null; } catch (x) { }
  r = r || {};
  r.pontos = lerResultados_(id);
  return Object.assign({}, e, { resultado: r });
}
/** Processa (ou continua) um envio. Reprocessar um já analisado exige edição. */
function processarEnvio(id, cred, forcar) {
  const e = ler_('Envios').find(x => x.id === id);
  if (!e) throw new Error('Envio não encontrado.');
  let m = null;
  if (e.status === 'revisar' || e.status === 'concluido' || e.status === 'descartado' || e.status === 'duplicado') {
    m = exigeEd_(cred);
    e.resultado = '';
    e._forcar = true;
    log_(m, e.status === 'duplicado' ? 'mandou analisar um envio marcado como repetido' : 'reanalisou envio', e.titulo_video || e.url);
  } else if (loginAtivo_()) m = membro_(cred);
  if (e.status === 'processando' && minutosDesde_(e.atualizado_em) < 8) return dados_(m);
  processar_(e, Date.now() + 4 * 60e3);
  return dados_(m);
}
function minutosDesde_(iso) {
  if (!iso) return 999;
  const d = new Date(iso.replace('T', ' ').replace(/-/g, '/'));
  return (Date.now() - d.getTime()) / 60000;
}
function fmtT_(s) { s = Math.max(0, Math.round(s)); const h = Math.floor(s / 3600), mm = Math.floor(s % 3600 / 60), ss = s % 60; return (h ? h + ':' + String(mm).padStart(2, '0') : mm) + ':' + String(ss).padStart(2, '0'); }
function salvaEnvio_(e) {
  e.atualizado_em = agora_();
  comLock_(() => {
    const atual = ler_('Envios').find(x => x.id === e.id);
    if (atual && atual.status === 'removido') { e.status = 'removido'; return; }
    upsert_('Envios', e);
  });
}

/**
 * Vídeos de até 40 min: uma análise. Mais longos: trechos de 30 min, um por chamada, retomando de onde parou.
 * O estado fica em e.resultado: {feitas, total, video, observacoes, modelo}. Os pontos ficam na aba Resultados.
 */
function processar_(e, prazo) {
  let st = null;
  try { st = e.resultado ? JSON.parse(e.resultado) : null; } catch (x) { }
  const continuar = st && st.total && st.feitas < st.total;
  e.status = 'processando'; e.erro = '';
  salvaEnvio_(e);
  try {
    const meta = ytInfo_(e.video_id);
    if (!continuar) {
      const dur = meta.duracao || 0;
      const total = dur > LIMITE_UNICO && prop_('GEMINI_SIMPLES') !== 'sim' ? Math.ceil(dur / JANELA) : 1;
      st = { feitas: 0, total, video: { id: e.video_id, url: 'https://www.youtube.com/watch?v=' + e.video_id, titulo: meta.titulo, canal: meta.canal, duracao: dur, tem_descricao: !!meta.descricao, comentarios_lidos: meta.comentarios.length }, observacoes: '', modelo: '' };
      e.titulo_video = meta.titulo || e.titulo_video;
      e.duracao = dur ? fmtT_(dur) : '';
      salvaResultados_(e.id, []);
      // Checagem barata (só YouTube): vídeo curto de um ponto que a casa já tem não gasta Gemini.
      const dup = e._forcar ? null : preDuplicado_(e, meta);
      if (dup) {
        e.status = 'duplicado';
        e.progresso = 'Parece repetido: ' + dup.nome + (dup.tipo === 'banco' ? ' (já no banco)' : ' (já enviado)');
        e.erro = '';
        st.duplicado_de = dup;
        e.resultado = JSON.stringify(st);
        // Ponto do banco ainda sem vídeo: ganha este link sem gastar análise.
        if (dup.tipo === 'banco' && prop_('AUTO_APROVAR') !== 'nao') comLock_(() => {
          const alvo = ler_('Pontos').find(x => x.id === dup.id);
          if (alvo && !alvo.youtube) {
            alvo.youtube = 'https://www.youtube.com/watch?v=' + e.video_id; alvo.inicio = '0';
            alvo.atualizado_em = agora_(); alvo.atualizado_por = e.email || e.enviado_por;
            upsert_('Pontos', alvo);
            e.progresso += ' · link do vídeo adicionado ao ponto';
            log_({ email: '', nome: 'Identificador automático (envio de ' + e.enviado_por + ')' }, 'adicionou link a ponto existente', alvo.nome);
          }
        });
        salvaEnvio_(e);
        return;
      }
    }
    while (st.feitas < st.total) {
      if (st.feitas > 0 && Date.now() > prazo) break;
      const ini = st.total > 1 ? st.feitas * JANELA : null;
      const fim = st.total > 1 ? Math.min((st.feitas + 1) * JANELA, st.video.duracao) : null;
      e.progresso = st.total > 1 ? 'Analisando parte ' + (st.feitas + 1) + ' de ' + st.total : 'Analisando';
      salvaEnvio_(e);
      const ja = st.feitas > 0 ? lerResultados_(e.id).map(p => p.nome + ' (' + fmtT_(p.inicio) + ')') : [];
      const g = gemini_(st.video.url, meta, e.obs, ini, fim, ja);
      const achados = (g.pontos || []).slice(0, 40).map(limpaAchado_).filter(p => ini === null || (p.inicio >= ini - 30 && p.inicio < fim + 30));
      if (achados.length) anexar_('Resultados', achados.map((p, i) => ({ id: uid_(), envio_id: e.id, ordem: st.feitas * 1000 + i, json: JSON.stringify(p) })));
      if (g.observacoes) st.observacoes = (st.observacoes ? st.observacoes + ' ' : '') + (st.total > 1 ? '[parte ' + (st.feitas + 1) + '] ' : '') + limpa_(g.observacoes, 300);
      st.modelo = g._modelo;
      st.feitas++;
      e.resultado = JSON.stringify(st);
      salvaEnvio_(e);
    }
    if (st.feitas < st.total) {
      e.status = 'novo';
      e.progresso = 'Parte ' + st.feitas + ' de ' + st.total + ' pronta; continua na fila';
    } else {
      const pts = finaliza_(e.id);
      const novos = pts.filter(p => !p.repetido).length;
      if (pts.length && !novos) { e.status = 'duplicado'; e.progresso = 'Todos os ' + pts.length + ' pontos já estão no banco ou em outro envio'; }
      else { e.status = 'revisar'; e.progresso = pts.length && novos < pts.length ? (pts.length - novos) + ' de ' + pts.length + ' pontos já existiam' : ''; }
    }
  } catch (err) {
    const msg = String(err && err.message || err);
    if (/limite gratuito/i.test(msg)) { e.status = 'novo'; e.progresso = 'Aguardando o limite gratuito do Gemini liberar'; }
    else if (temporario_(msg)) { e.status = 'novo'; e.progresso = 'Gemini ocupado: tenta de novo sozinho em alguns minutos'; }
    else { e.status = 'erro'; e.progresso = ''; }
    e.erro = msg.slice(0, 500);
    if (st) e.resultado = JSON.stringify(st);
  }
  salvaEnvio_(e);
  if ((e.status === 'revisar' || e.status === 'duplicado') && prop_('AUTO_APROVAR') !== 'nao') {
    try { comLock_(() => autoAprova_(e)); } catch (x) { }
  }
}
/**
 * Fila que anda sozinha: depois da análise,
 *  - ponto novo com confiança >= AUTO_MIN entra no banco como "A conferir" (status automatico);
 *  - ponto que já está no banco só ganha o link do vídeo, se ainda não tiver;
 *  - ponto que está em outro envio pendente é ignorado aqui;
 *  - o que tiver pouca confiança fica para revisão manual.
 */
function autoAprova_(e) {
  const minimo = Number(prop_('AUTO_MIN')) || 0.6;
  const pts = lerResultados_(e.id);
  const banco = ler_('Pontos');
  const aceitar = [], sobra = [];
  let novos = 0, links = 0;
  pts.forEach(p => {
    const b0 = p.banco && p.banco[0];
    if (b0 && b0.score >= 0.75) {
      const alvo = banco.find(x => x.id === b0.id);
      if (alvo && !alvo.youtube) { aceitar.push(Object.assign({}, p, { mesclar_id: b0.id })); links++; }
    } else if (p.outro_envio) {
      // já está pendente em outro envio
    } else if ((Number(p.confianca) || 0) >= minimo && p.letra) {
      aceitar.push(Object.assign({}, p, { _status: 'automatico', link_fonte: (p.pdu && p.pdu[0] && p.pdu[0].link) || '' }));
      novos++;
    } else sobra.push(p);
  });
  if (!aceitar.length && !sobra.length && e.status === 'duplicado') return;
  const robo = { email: '', nome: 'Identificador automático (envio de ' + e.enviado_por + ')', papel: 'editor' };
  if (aceitar.length) aprova_(robo, e.id, aceitar, null);
  const env = ler_('Envios').find(x => x.id === e.id);
  if (!env || env.status === 'removido') return;
  if (sobra.length) {
    salvaResultados_(e.id, sobra);
    env.status = 'revisar';
    env.progresso = (novos ? novos + ' adicionado(s) automaticamente; ' : '') + sobra.length + ' com pouca certeza para revisar';
  } else {
    env.status = aceitar.length ? 'concluido' : 'duplicado';
    env.progresso = novos || links ? [novos ? novos + ' ponto(s) novo(s) no banco' : '', links ? links + ' link(s) adicionados a pontos existentes' : ''].filter(Boolean).join(' · ') : env.progresso;
  }
  env.atualizado_em = agora_();
  upsert_('Envios', env);
  Object.assign(e, env);
}
function limpaAchado_(p) {
  return {
    nome: limpa_(p.nome, 200) || 'Ponto sem nome',
    entidade: limpa_(p.entidade, 120),
    linha: normLinha_(p.linha || p.entidade),
    tipo: limpa_(p.tipo, 40),
    inicio: Math.max(0, Math.round(Number(p.inicio_seg) || 0)),
    letra: String(p.letra || '').replace(/\r/g, '').trim().slice(0, 20000),
    fonte_letra: limpa_(p.fonte_letra, 40) || 'áudio',
    confianca: Math.max(0, Math.min(1, Number(p.confianca) || 0)),
    observacao: limpa_(p.observacao, 300)
  };
}
/** Junta os trechos: remove pontos repetidos (mesmo ponto cantado de novo), compara com o banco e com o pontosdeumbanda. */
function finaliza_(envioId) {
  const todos = lerResultados_(envioId).sort((a, b) => a.inicio - b.inicio);
  const unicos = [];
  todos.forEach(p => {
    const igual = unicos.find(u => mesmoPonto_(u, p));
    if (igual) {
      if ((p.letra || '').length > (igual.letra || '').length && p.confianca >= igual.confianca) { igual.letra = p.letra; igual.fonte_letra = p.fonte_letra; }
      igual.observacao = limpa_((igual.observacao ? igual.observacao + ' ' : '') + 'Repete em ' + fmtT_(p.inicio) + '.', 300);
    } else unicos.push(p);
  });
  const banco = ler_('Pontos');
  // Pontos de outros envios ainda esperando revisão (evita aprovar o mesmo ponto duas vezes).
  const pendentes = {};
  ler_('Envios').filter(x => x.id !== envioId && x.status === 'revisar').forEach(x => { pendentes[x.id] = x.titulo_video || x.url; });
  const outros = ler_('Resultados').filter(r => pendentes[r.envio_id]).map(r => { try { return Object.assign(JSON.parse(r.json), { _envio: r.envio_id }); } catch (x) { return null; } }).filter(Boolean);
  unicos.forEach(p => {
    p.banco = parecidos_(banco, p);
    const b0 = p.banco[0];
    const o = outros.find(x => mesmoPonto_(x, p));
    if (o) p.outro_envio = { id: o._envio, titulo: pendentes[o._envio], nome: o.nome };
    p.repetido = !!((b0 && b0.score >= 0.75) || o);
    if (b0 && b0.score >= 0.75) p.observacao = limpa_('Já está no banco como "' + b0.nome + '". ' + (p.observacao || ''), 300);
    else if (o) p.observacao = limpa_('Também está no envio "' + pendentes[o._envio] + '". ' + (p.observacao || ''), 300);
    // Só consulta o pontosdeumbanda para o que é novo.
    if (p.repetido) p.pdu = [];
    else { try { p.pdu = pduMatch_(p); } catch (x) { p.pdu = []; } }
  });
  salvaResultados_(envioId, unicos);
  return unicos;
}

/**
 * Antes do Gemini: vídeo curto (até 15 min) cujo título/descrição bate com um ponto do banco
 * ou com o título de outro envio é marcado como repetido. Lives e vídeos longos sempre são analisados.
 */
function preDuplicado_(e, meta) {
  if (meta.duracao && meta.duracao > 900) return null;
  const titulo = tituloLimpo_(meta.titulo);
  if (palavras_(titulo).length < 2) return null;
  const letraDesc = (String(meta.descricao || '').match(/\n/g) || []).length >= 3 ? meta.descricao.slice(0, 1500) : '';
  let melhor = null;
  ler_('Pontos').forEach(p => {
    const st = similaridade_(titulo, p.nome + ' ' + (p.entidade || ''));
    const sl = letraDesc && p.letra ? similaridade_(letraDesc, p.letra) : 0;
    const s = Math.max(st, sl);
    if ((st >= 0.7 || sl >= 0.55) && (!melhor || s > melhor.score)) melhor = { tipo: 'banco', id: p.id, nome: p.nome, score: Math.round(s * 100) / 100 };
  });
  if (melhor) return melhor;
  ler_('Envios').forEach(x => {
    if (x.id === e.id || x.video_id === e.video_id || ['erro', 'descartado', 'novo'].indexOf(x.status) >= 0 || !x.titulo_video) return;
    const s = similaridade_(titulo, tituloLimpo_(x.titulo_video));
    if (s >= 0.8 && (!melhor || s > melhor.score)) melhor = { tipo: 'envio', id: x.id, nome: x.titulo_video, score: Math.round(s * 100) / 100 };
  });
  return melhor;
}
function tituloLimpo_(t) {
  return norm_(String(t || '').split(/\s[|•]\s/)[0])
    .replace(/\b(pontos?|cantados?|umbanda|candomble|letra|legendado|oficial|video|clipe|ao vivo|live|com|part|feat|curimba|atabaque|toque|hd|4k)\b/g, ' ')
    .replace(/\s+/g, ' ').trim();
}
/** Gatilho a cada 5 min: processa envios pendentes e continua vídeos longos. */
/** Erros passageiros do Gemini (servidor cheio): voltam para a fila em vez de parar. */
function temporario_(msg) { return /Gemini ocupado|Gemini \((500|503|504)\)|high demand|overloaded|try again later/i.test(String(msg || '')); }
function processarFila() {
  const prazo = Date.now() + 4 * 60e3;
  const fila = ler_('Envios').filter(e => e.status === 'novo' || (e.status === 'processando' && minutosDesde_(e.atualizado_em) > 8) ||
    (e.status === 'erro' && temporario_(e.erro) && minutosDesde_(e.atualizado_em) > 10));
  for (const e of fila) {
    if (Date.now() > prazo - 60e3) break;
    if (/limite gratuito/i.test(e.progresso || '') && minutosDesde_(e.atualizado_em) < 30) continue;
    if (/Gemini ocupado/i.test(e.progresso || '') && minutosDesde_(e.atualizado_em) < 10) continue;
    processar_(e, prazo);
  }
}
function descartarEnvio(cred, id) {
  const m = exigeEd_(cred);
  return comLock_(() => {
    const e = ler_('Envios').find(x => x.id === id);
    if (e) { e.status = 'descartado'; e.atualizado_em = agora_(); upsert_('Envios', e); log_(m, 'descartou envio', e.titulo_video || e.url); }
    return dados_(m);
  });
}
/**
 * Tira envios da fila (não apaga pontos que já entraram no banco).
 * Editores removem qualquer um; membros só os que eles mesmos enviaram.
 */
function removerEnvios(cred, ids) {
  ids = [].concat(ids || []).map(String);
  let m;
  if (loginAtivo_()) m = exigeMembro_(cred);
  else m = exigeEd_(cred);
  const ed = m.papel === 'editor' || m.papel === 'admin';
  return comLock_(() => {
    const todos = ler_('Envios');
    let n = 0;
    todos.forEach(e => {
      if (ids.indexOf(e.id) < 0 || e.status === 'removido') return;
      const dono = m.email && String(e.email || '').toLowerCase() === m.email.toLowerCase();
      if (!ed && !dono) return;
      e.status = 'removido'; e.atualizado_em = agora_(); upsert_('Envios', e); n++;
      log_(m, 'tirou da fila', e.titulo_video || e.url);
    });
    if (!n) throw new Error('Nada removido: só quem enviou ou um editor pode tirar da fila.');
    const out = dados_(m); out.removidos = n; return out;
  });
}
/**
 * Aprova pontos de um envio.
 * itens: [{nome, entidade, linha, inicio, letra, fonte_letra, link_fonte, mesclar_id?}]
 * gira: {gira_id, secao} opcional — já coloca os pontos no fluxo da gira.
 */
function aprovarEnvio(cred, envioId, itens, gira) {
  const m = exigeEd_(cred);
  return comLock_(() => aprova_(m, envioId, itens, gira));
}
function aprova_(m, envioId, itens, gira) {
  const e = ler_('Envios').find(x => x.id === envioId);
  if (!e) throw new Error('Envio não encontrado.');
  const pontos = ler_('Pontos');
  const criados = [];
  (itens || []).slice(0, 60).forEach(it => {
    const yt = 'https://www.youtube.com/watch?v=' + e.video_id;
    const alvo = it.mesclar_id ? pontos.find(p => p.id === it.mesclar_id) : null;
    if (alvo) {
      if (!alvo.youtube) { alvo.youtube = yt; alvo.inicio = String(Math.round(Number(it.inicio) || 0)); }
      if (!alvo.letra && it.letra) { alvo.letra = String(it.letra).slice(0, 20000); alvo.fonte_letra = limpa_(it.fonte_letra, 60); }
      if (!alvo.entidade && it.entidade) alvo.entidade = limpa_(it.entidade, 120);
      if (!alvo.link_fonte && /^https:\/\//.test(it.link_fonte || '')) alvo.link_fonte = it.link_fonte;
      alvo.atualizado_em = agora_();
      alvo.atualizado_por = autor_(m);
      upsert_('Pontos', alvo);
      criados.push(alvo.id);
    } else {
      const p = limparPonto_(Object.assign({}, it, { youtube: yt, enviado_por: e.enviado_por, envio_id: e.id }), null, autor_(m));
      p.criado_por = e.email || e.enviado_por;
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
  log_(m, 'aprovou pontos', criados.length + ' de "' + (e.titulo_video || e.url) + '" (enviado por ' + e.enviado_por + ')');
  return Object.assign(dados_(m), { aprovados: criados.length });
}

/* ---------------- Identificador ---------------- */

function busca_(url, opt) {
  const r = UrlFetchApp.fetch(url, Object.assign({ muteHttpExceptions: true, followRedirects: true }, opt || {}));
  return { code: r.getResponseCode(), text: r.getContentText() };
}
function duracaoIso_(s) {
  const m = String(s || '').match(/P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?/);
  return m ? (Number(m[1] || 0) * 86400 + Number(m[2] || 0) * 3600 + Number(m[3] || 0) * 60 + Number(m[4] || 0)) : 0;
}

/** Título, canal, duração, descrição e comentários (com YOUTUBE_API_KEY); sem a chave, só título e canal. */
function ytInfo_(vid) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('yt:' + vid);
  if (hit) return JSON.parse(hit);
  const out = { titulo: '', canal: '', descricao: '', comentarios: [], duracao: 0 };
  const key = prop_('YOUTUBE_API_KEY');
  if (key) {
    const v = busca_('https://www.googleapis.com/youtube/v3/videos?part=snippet,contentDetails&id=' + vid + '&key=' + encodeURIComponent(key));
    if (v.code === 200) {
      const it = (JSON.parse(v.text).items || [])[0];
      if (!it) throw new Error('Vídeo não encontrado ou privado.');
      out.titulo = it.snippet.title || '';
      out.canal = it.snippet.channelTitle || '';
      out.descricao = it.snippet.description || '';
      out.duracao = duracaoIso_(it.contentDetails && it.contentDetails.duration);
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
  try { cache.put('yt:' + vid, JSON.stringify(out).slice(0, 95000), 3600); } catch (x) { }
  return out;
}

function promptGemini_(meta, obs, ini, fim, ja) {
  const coment = meta.comentarios.map((c, i) => '[' + (i + 1) + '] (' + c.curtidas + ' curtidas) ' + c.texto).join('\n---\n').slice(0, 9000);
  const trecho = ini === null || ini === undefined ? '' : [
    '',
    'IMPORTANTE: este vídeo é longo e está sendo analisado em partes. Analise SOMENTE o trecho entre ' + fmtT_(ini) + ' e ' + fmtT_(fim) + '.',
    'Liste apenas os pontos que COMEÇAM dentro desse trecho (um ponto que começou antes pertence à parte anterior).',
    'inicio_seg é contado a partir do começo do vídeo inteiro.',
    ja && ja.length ? 'Pontos JÁ identificados nas partes anteriores (não transcreva de novo; se forem cantados outra vez neste trecho, ignore): ' + ja.slice(0, 60).join('; ') + '.' : ''
  ].join('\n');
  return [
    'Você é um ogã experiente de umbanda ajudando um terreiro a catalogar pontos cantados.',
    'Ouça o vídeo do YouTube anexado e identifique CADA ponto cantado, na ordem em que aparece. Vídeos de gira, live ou coletânea costumam ter muitos pontos seguidos: separe cada um.',
    'Se o mesmo ponto for cantado de novo mais adiante, liste só a primeira vez e diga em observacao "repete em mm:ss".',
    'Se a descrição tiver marcações de tempo (capítulos, ex.: "12:30 Ponto de Ogum"), use-as para localizar e nomear os pontos.',
    trecho,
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
    'Se o trecho não tiver pontos de umbanda, devolva a lista vazia e explique em observacoes.',
    'Responda SOMENTE com JSON no formato: {"pontos":[{...}],"observacoes":"..."}',
    '',
    'Contexto do vídeo:',
    'Título: ' + meta.titulo,
    'Canal: ' + meta.canal,
    meta.duracao ? 'Duração: ' + fmtT_(meta.duracao) : '',
    obs ? 'Observação de quem enviou: ' + obs : '',
    'Descrição:\n' + (meta.descricao || '(sem descrição disponível)').slice(0, 6000),
    'Comentários selecionados:\n' + (coment || '(sem comentários disponíveis)')
  ].join('\n');
}

function corpoGemini_(videoUrl, prompt, ini, fim, simples) {
  const video = { file_data: { file_uri: videoUrl } };
  const body = { contents: [{ role: 'user', parts: [video, { text: prompt }] }], generationConfig: { temperature: 0.2 } };
  if (!simples) {
    // O que importa é o áudio: poucos quadros e baixa resolução economizam a cota gratuita.
    video.video_metadata = { fps: 0.5 };
    if (ini !== null && ini !== undefined) { video.video_metadata.start_offset = Math.floor(ini) + 's'; video.video_metadata.end_offset = Math.ceil(fim) + 's'; }
    body.generationConfig.media_resolution = 'MEDIA_RESOLUTION_LOW';
  }
  if (prop_('USE_GOOGLE_SEARCH') === 'sim') {
    body.tools = [{ google_search: {} }];
    body.contents[0].parts[1].text += '\n\nUse a busca do Google para conferir as letras em sites de pontos (ex.: pontosdeumbanda.com.br, letras.mus.br) e corrija a transcrição quando encontrar a letra certa.';
  } else body.generationConfig.responseMimeType = 'application/json';
  return body;
}

function gemini_(videoUrl, meta, obs, ini, fim, ja) {
  const key = prop_('GEMINI_API_KEY');
  if (!key) throw new Error('Falta configurar GEMINI_API_KEY nas propriedades do script.');
  let simples = prop_('GEMINI_SIMPLES') === 'sim';
  const prompt = promptGemini_(meta, obs, ini, fim, ja);
  let modelo = prop_('GEMINI_MODEL') || prop_('GEMINI_MODEL_AUTO') || 'gemini-3.5-flash';
  let r = chamaGemini_(modelo, corpoGemini_(videoUrl, prompt, ini, fim, simples), key);
  if (r.code === 404) {
    const alt = escolheModelo_(key);
    if (alt && alt !== modelo) {
      modelo = alt;
      PropertiesService.getScriptProperties().setProperty('GEMINI_MODEL_AUTO', alt);
      r = chamaGemini_(modelo, corpoGemini_(videoUrl, prompt, ini, fim, simples), key);
    }
  }
  if (r.code === 400 && !simples && /video_metadata|videoMetadata|fps|offset|media_resolution|mediaResolution/i.test(r.text)) {
    // Modelo sem suporte a recorte/fps: passa a mandar o vídeo inteiro, sem ajustes.
    PropertiesService.getScriptProperties().setProperty('GEMINI_SIMPLES', 'sim');
    simples = true;
    r = chamaGemini_(modelo, corpoGemini_(videoUrl, prompt, null, null, true), key);
  }
  if (r.code === 429) throw new Error('Limite gratuito do Gemini atingido. A fila tenta de novo sozinha mais tarde.');
  if (r.code === 500 || r.code === 503 || r.code === 504) throw new Error('Gemini ocupado no momento (' + r.code + '). A fila tenta de novo sozinha em alguns minutos.');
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
  const pare = { ponto: 1, pontos: 1, e: 1, o: 1, a: 1, de: 1, da: 1, do: 1, que: 1, eu: 1, no: 1, na: 1, os: 1, as: 1, um: 1, uma: 1, ele: 1, ela: 1, se: 1, me: 1, la: 1, ai: 1, oi: 1 };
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
function temLetra_(l) { return palavras_(l).length >= 4; }
/** Mesmo ponto? Com letra dos dois lados compara a letra; senão compara o nome. */
function mesmoPonto_(a, b) {
  if (temLetra_(a.letra) && temLetra_(b.letra)) return similaridade_(a.letra, b.letra) >= 0.6;
  return !!norm_(a.nome) && norm_(a.nome) === norm_(b.nome);
}
function parecidos_(banco, p) {
  return banco.map(b => {
    const ambas = temLetra_(p.letra) && temLetra_(b.letra);
    const sl = ambas ? similaridade_(p.letra, b.letra) : 0;
    const sn = similaridade_(p.nome, b.nome);
    // Com as duas letras disponíveis, quem decide é a letra: nome parecido sozinho ("Ponto de Ogum") não basta.
    const score = ambas ? Math.max(sl, Math.min(sn * 0.9, 0.5)) : sn * 0.9;
    return { id: b.id, nome: b.nome, entidade: b.entidade || b.linha, score: Math.round(score * 100) / 100 };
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
