"""Gera docs/index.html (site no GitHub Pages) a partir de Index.html (Apps Script)."""
API = "https://script.google.com/macros/s/AKfycbz_cLPZLPjKE_7BfPelGNod_hPFtd2PXfY7QAOTQdMnlB55XTDTuGyX_dHKBgUBpo7z/exec"
s = open('Index.html', encoding='utf-8').read()
s = s.replace('<base target="_top">\n', '', 1)
head = ('<head>\n<title>Repertório das Giras · TEULO</title>\n<meta name="theme-color" content="#1f3a93">\n'
        '<link rel="manifest" href="manifest.webmanifest">\n<link rel="icon" href="icon-app-192.png">\n'
        '<link rel="apple-touch-icon" href="icon-app-180.png">\n<meta name="apple-mobile-web-app-capable" content="yes">\n'
        '<meta name="mobile-web-app-capable" content="yes">\n<meta name="apple-mobile-web-app-title" content="TEULO">\n'
        '<meta name="apple-mobile-web-app-status-bar-style" content="default">\n'
        '<script>window.TEULO_API="' + API + '"</script>')
s = s.replace('<head>', head, 1)
open('docs/index.html', 'w', encoding='utf-8').write(s)
print('docs/index.html', len(s))
