/**
 * TEULO Login — identifica quem acessa o Repertório das Giras.
 *
 * Projeto separado de propósito: roda como a pessoa que acessa e só pede permissão
 * para ver o e-mail dela. Pede ao Google um comprovante de identidade (ID token, válido ~1 h)
 * e devolve ao app principal, que confere o comprovante direto com o Google.
 * Não há segredo para copiar entre os projetos.
 *
 * Propriedade do script:
 *   APP_URL   link do app "Repertório das Giras" (termina em /exec)
 */
function doGet() {
  const app = PropertiesService.getScriptProperties().getProperty('APP_URL') || '';
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!app) return pagina_('Login ainda não configurado', 'Falta configurar APP_URL no projeto TEULO Login.', '');
  if (!email) return pagina_('Não consegui ver sua conta', 'Entre com uma conta Google e autorize o acesso ao seu e-mail.', '');
  const token = ScriptApp.getIdentityToken();
  if (!token) return pagina_('Não consegui confirmar sua conta', 'Tente sair e entrar de novo.', '');
  return pagina_('Você entrou como', email, app + '?login=' + encodeURIComponent(token));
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
