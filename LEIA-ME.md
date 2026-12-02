# Repertório das Giras — instalação

App para celular com giras, banco de pontos, buscador e identificador de pontos a partir de links do YouTube. Tudo roda de graça numa conta Google: Google Planilhas guarda os dados, o Apps Script publica o app e o Gemini ouve os vídeos.

**Arquivos**
- `Code.gs`: servidor (banco, giras, identificador)
- `Index.html`: o app
- `appsscript.json`: configurações do projeto

As 5 giras atuais (setembro a dezembro) já vêm cadastradas, com seus marcadores.

---

## 1. Criar a planilha e o projeto (10 min)

1. Entre na **conta Google da casa** e crie uma planilha nova em sheets.new. Dê o nome de *Repertório TEULO*.
2. Na planilha, abra **Extensões → Apps Script**.
3. No arquivo `Código.gs`, apague tudo e cole o conteúdo de **Code.gs**.
4. Clique em **＋ → HTML**, dê o nome **Index** (exatamente assim) e cole o conteúdo de **Index.html**.
5. Abra **⚙ Configurações do projeto** e marque *"Mostrar arquivo de manifesto appsscript.json no editor"*. Volte ao editor, abra `appsscript.json` e substitua o conteúdo pelo do arquivo **appsscript.json**.
6. Salve tudo (Ctrl+S).
7. No topo do editor, escolha a função **setup** e clique em **Executar**.
   - O Google vai pedir autorização. Clique em *Avançado → Acessar projeto (não seguro)*. O aviso aparece porque o app é da própria casa e não passou por verificação do Google.
   - O setup cria as abas `Pontos`, `Giras`, `Repertorio` e `Envios`, cadastra as giras e liga a fila automática, que roda a cada 10 minutos.

## 2. Chaves e senha (5 min)

Em **⚙ Configurações do projeto → Propriedades do script → Adicionar propriedade**:

| Propriedade | Valor | Obrigatória? |
|---|---|---|
| `GEMINI_API_KEY` | Chave grátis criada em **aistudio.google.com → Get API key → Create API key** | Sim, para o identificador |
| `EDIT_PIN` | Uma senha numérica para quem monta giras e aprova pontos (ex.: curimba e mãe de santo) | Recomendada |
| `YOUTUBE_API_KEY` | Chave para ler a descrição e os comentários dos vídeos (veja abaixo) | Opcional |

**Como criar a `YOUTUBE_API_KEY` (grátis, 10.000 consultas/dia):**
1. Acesse console.cloud.google.com e crie um projeto (ou use o que o AI Studio criou).
2. Em **APIs e serviços → Biblioteca**, procure *YouTube Data API v3* e clique em **Ativar**.
3. Em **Credenciais → Criar credenciais → Chave de API**, copie a chave.
4. Recomendado: edite a chave e restrinja o uso só à *YouTube Data API v3*.

Sem essa chave, o identificador funciona do mesmo jeito, mas não lê a descrição nem os comentários.

**Opcionais**
- `GEMINI_MODEL`: força um modelo específico. Sem ela, o app usa `gemini-3.5-flash` e, se esse modelo não existir mais, escolhe sozinho outro Flash disponível.
- `USE_GOOGLE_SEARCH` = `sim`: o Gemini confere as letras na web (Letras, pontosdeumbanda etc.). Exige faturamento ativado no AI Studio, mas há 5.000 buscas grátis por mês.
- `AUTO_APROVAR` = `nao`: desliga a aprovação automática, e tudo passa pela revisão manual. Por padrão ela fica ligada.
- `AUTO_MIN`: confiança mínima para um ponto entrar sozinho no banco (padrão `0.6`).
- `PDU_LETRAS` = `sim`: traz a letra do pontosdeumbanda.com.br para comparar e usar. **Só ative com autorização do site.** Sem ela, o app usa de lá apenas o nome, a entidade e o link.

## 3. Publicar o app (2 min)

1. Clique em **Implantar → Nova implantação**. Em ⚙ *Selecionar tipo*, escolha **App da Web**.
2. Preencha:
   - **Executar como:** Eu
   - **Quem pode acessar:** Qualquer pessoa
3. Clique em **Implantar** e copie o **URL do app da Web**. Esse é o link para mandar no grupo da casa.
4. No celular, abra o link e use *Adicionar à tela inicial*. Ele passa a funcionar como um app.

**Para atualizar o código depois:** vá em **Implantar → Gerenciar implantações → ✎ → Versão: Nova versão → Implantar**. O link continua o mesmo.

---

## Login com Google (quem enviou, quem alterou)

O login usa um segundo projeto pequeno, o **TEULO Login** (pasta `login/`). Ele roda como a pessoa que acessa e pede permissão **só para ver o e-mail**. O app principal continua rodando na sua conta, e ninguém precisa dar acesso às próprias planilhas.

**Como funciona para o filho da casa:**
1. Ele toca em **Entrar com Google**.
2. Escolhe a conta e autoriza ver o e-mail (só na primeira vez).
3. Toca em **Voltar ao Repertório**. A sessão dura 60 dias no aparelho.

**Papéis** (aba *Membros* da planilha, ou em *Revisar → Membros* no app, para administradores):
- **Membro:** vê tudo e envia links. É o padrão para quem entra.
- **Editor:** também monta giras, edita pontos e aprova envios.
- **Administrador:** também muda o papel dos outros. Os e-mails em `ADMIN_EMAILS` são administradores fixos.

Toda alteração fica registrada na aba **Historico** e em *Revisar → Histórico de alterações*: quem, quando e o quê. Os pontos guardam `criado_por` e `atualizado_por`, e os envios guardam o e-mail de quem enviou.

**Configuração (uma vez):**
1. Crie o projeto **TEULO Login** em script.google.com com `Login.gs` e `appsscript.json` da pasta `login/`. Nas propriedades dele, coloque `APP_URL` (o link do app, terminando em /exec).
2. Publique o TEULO Login como **App da Web**, com *Executar como: usuário que acessa* e *Quem pode acessar: qualquer pessoa com Conta do Google*.
3. No projeto principal, coloque `LOGIN_URL` (o link do TEULO Login) e `ADMIN_EMAILS` (o seu e-mail) e publique uma nova versão.
4. **O primeiro login tem que ser de um administrador.** Esse primeiro acesso registra qual é o app de login da casa (`LOGIN_AUD`). A partir daí, os outros membros conseguem entrar.

Não existe segredo para copiar entre os projetos. O app de login entrega um comprovante assinado pelo Google, e o app principal confere esse comprovante direto com o Google. As sessões são assinadas com uma chave que o app cria sozinho.

Enquanto `LOGIN_URL` não existir, o app continua usando a senha `EDIT_PIN`.

## Vídeos com vários pontos, lives e playlists

- **Vários pontos num vídeo:** cada ponto vira um item separado, com o segundo em que começa. Se o mesmo ponto é cantado de novo, entra uma vez só, com a observação "repete em mm:ss".
- **Lives e vídeos longos** (mais de 40 min): são analisados em **trechos de 30 minutos**. Cada trecho roda numa execução, e a fila continua sozinha a cada 5 minutos, mostrando "parte 2 de 6". Para economizar a cota grátis, o vídeo é mandado com poucos quadros por segundo e em baixa resolução, já que o que importa é o áudio.
- **Playlists:** cole o link da playlist e cada vídeo público dela, até 100, vira um envio separado. Isso exige a `YOUTUBE_API_KEY`. Mixes automáticos do YouTube (links `list=RD…`) são ignorados.
- **Fila que anda sozinha:** é o comportamento padrão. Depois da análise:
  - ponto novo com confiança de 60% ou mais entra **direto no banco** como **"A conferir"**. No Banco, o filtro "A conferir" lista esses pontos, e editar e salvar o ponto marca como conferido;
  - ponto que já existe no banco só **ganha o link do vídeo**, se ainda não tiver um;
  - **só os pontos com pouca certeza** vão para a aba Revisar.
  Com o app aberto, todos os links enviados são processados em sequência. Com o app fechado, a fila automática continua a cada 5 minutos.
- **Repetidos, para poupar cota:**
  1. **Antes de chamar o Gemini:** em vídeos de até 15 minutos, o título e a letra da descrição são comparados com o banco e com os títulos de outros envios. Se baterem, o envio vira **Repetido** sem gastar análise. Títulos genéricos como "Ponto de Ogum" nunca são pulados. Quem é editor pode tocar em **Analisar mesmo assim**.
  2. **Em lives longas:** cada parte recebe a lista dos pontos já achados nas partes anteriores, e o Gemini não transcreve de novo.
  3. **Na revisão:** pontos que já estão no banco ou em outro envio pendente vêm **desmarcados**, com a etiqueta "Repetido", e não são pesquisados no pontosdeumbanda. Se todos os pontos de um vídeo forem repetidos, o envio inteiro vira **Repetido**.
  4. **Como se decide se é o mesmo ponto:** quando os dois lados têm letra, quem decide é a letra. O nome sozinho só conta quando falta a letra.
- **Limite grátis do Gemini:** se o limite estourar no meio, o envio volta para a fila e continua de onde parou, sem perder as partes prontas.

---

## Endereço do app

**https://gabismarketing26.github.io/repertorio-giras-teulo/**

O app fica no GitHub Pages (pasta `docs/`) e conversa com o Apps Script pela API (`doPost`). Assim ele abre mesmo em navegadores com várias contas Google logadas. O link antigo do `script.google.com` continua funcionando, mas falha quando a pessoa tem mais de uma conta Google no navegador.

O login usa o botão “Entrar com Google” (Google Identity Services). O ID do cliente OAuth fica na propriedade `GOOGLE_CLIENT_ID` (projeto do Google Cloud “TEULO Repertorio”, origem autorizada `https://gabismarketing26.github.io`). Para atualizar o site, gere `docs/index.html` a partir de `Index.html` (com `window.TEULO_API` apontando para a URL `/exec`).

## Como a casa usa

- **Giras:** calendário no topo e pontos em ordem (abertura → chamada → entidades → mãe de santo por último → encerramento). Toque num ponto para ver a letra, ou no ▶ para ouvir o vídeo dentro do app, já no segundo em que o ponto começa. O **Modo gira** abre em tela cheia e passa de ponto em ponto deslizando o dedo para o lado.
- **Montar a gira (editores):** toque em **Editar fluxo** e segure o ⠿ para arrastar os pontos, inclusive de um momento para outro. **+ Do banco** (ou o botão de cada momento) abre a busca no banco com filtro por linha e entidade, prévia da letra e do áudio, e permite marcar vários pontos de uma vez. A gira só usa pontos do banco; pontos novos entram pela aba **Enviar**. Tudo é salvo na hora.
- **Banco:** busca por nome, entidade ou trecho da letra. Os pontos aparecem agrupados por linha (Exu, Pombagira, Caboclos, orixás…); ao tocar numa linha aparecem as entidades dela para filtrar. Também dá para ordenar de A a Z ou pelos mais recentes. O filtro **A conferir** mostra os pontos que entraram sozinhos, com os botões “Está certo”, “Corrigir” e “Tirar do banco”.
- **Enviar:** qualquer membro cola links do YouTube, um ou vários. O app lê a descrição e os comentários, ouve o vídeo com o Gemini, separa cada ponto, escreve a letra, identifica a entidade, pula repetidos e coloca no banco sozinho quando tem certeza.
- **Fila:** mostra o que está chegando ao banco (para revisar, na fila, com erro, repetidos). Quem enviou pode tirar o próprio envio da fila no botão “Remover”; editores tiram qualquer um e podem limpar de uma vez os com erro ou repetidos. Se o Gemini estiver ocupado (erro 503), o envio volta sozinho para a fila e é tentado de novo em alguns minutos.
- **Quem pode o quê:** todo mundo que entra com Google já monta e organiza giras, edita pontos e envia links (papel “Editor”). Um administrador pode limitar alguém a “Só envia links” na tela da conta. Para voltar ao modo antigo (novos logins só enviam), crie a propriedade `PAPEL_PADRAO` = `membro`.
- **Conta** (botão no topo): nome, sair e, para administradores, os papéis dos membros e o histórico de alterações.
- O app guarda uma cópia no celular: abre na hora e atualiza em segundo plano.

## Limites e cuidados

- O Gemini só lê **vídeos públicos**. Vídeos privados ou não listados dão erro. O plano grátis aceita cerca de 8 horas de vídeo por dia, e no plano grátis o Google pode usar os dados para melhorar os produtos dele.
- Cada análise pode levar de 1 a 2 minutos. O Apps Script para qualquer execução que passe de 6 minutos, então prefira vídeos de até uns 20 minutos.
- O atabaque atrapalha a transcrição. Trechos que o Gemini não entendeu aparecem como `[?]`. A revisão humana é o que garante a letra certa.
- Para fazer backup, use **Arquivo → Fazer uma cópia** na planilha.

## Problemas comuns

| Mensagem | O que fazer |
|---|---|
| "Falta configurar GEMINI_API_KEY" | Siga o passo 2. |
| "Limite gratuito do Gemini atingido" | Espere algumas horas e toque em *Tentar de novo*. |
| "Gemini (403)" ou "API key not valid" | Gere a chave de novo no AI Studio e substitua a propriedade. |
| "Vídeo indisponível, privado ou não listado" | Use um vídeo público. |
| Ficou "Analisando" por muito tempo | A fila automática tenta de novo depois de 15 minutos. |
| Mudei o código e nada mudou | Publique uma *Nova versão* em Gerenciar implantações. |
