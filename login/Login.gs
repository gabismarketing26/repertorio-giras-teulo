/**
 * TEULO Login — identifica quem acessa o Repertório das Giras.
 *
 * Projeto separado de propósito: roda como a pessoa que acessa e só pede permissão
 * para ver o e-mail dela. Gera um token assinado (válido por 10 min) e devolve ao app.
 *
 * Propriedades do script:
 *   APP_URL       link do app "Repertório das Giras" (termina em /exec)
 *   LOGIN_SECRET  o mesmo segredo configurado no projeto do Repertório
 */
function doGet() {
  const props = PropertiesService.getScriptProperties();
  const app = props.getProperty('APP_URL') || '';
  const segredo = props.getProperty('LOGIN_SECRET') || '';
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!app || !segredo) return pagina_('Login ainda não configurado', 'Falta configurar APP_URL e LOGIN_SECRET no projeto TEULO Login.', '');
  if (!email) return pagina_('Não consegui ver sua conta', 'Entre com uma conta Google e autorize o acesso ao seu e-mail.', '');
  const payload = Utilities.base64EncodeWebSafe(JSON.stringify({ e: email, t: 'l', x: Date.now() + 10 * 60 * 1000 })).replace(/=+$/, '');
  const assinatura = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, segredo)).replace(/=+$/, '');
  const destino = app + '?login=' + encodeURIComponent(payload + '.' + assinatura);
  return pagina_('Você entrou como', email, destino);
}

function pagina_(titulo, texto, destino) {
  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const html = '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<style>body{margin:0;font:17px/1.5 system-ui,sans-serif;background:#1f3a93;color:#fff;display:grid;place-items:center;min-height:100vh;text-align:center;padding:24px}' +
    'b{display:block;font-size:20px;margin:6px 0 22px;word-break:break-all}a{display:inline-block;background:#fff;color:#1f3a93;font-weight:700;text-decoration:none;padding:14px 26px;border-radius:14px}</style></head><body><div>' +
    '<div>' + esc(titulo) + '</div><b>' + esc(texto) + '</b>' +
    (destino ? '<a href="' + esc(destino) + '" target="_top">Voltar ao Repertório</a>' : '') +
    '</div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('TEULO Login').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
