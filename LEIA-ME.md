# App «KPI Armazém» para o telemóvel

App web instalável (PWA). Abre-se no telemóvel como uma app normal, pede a conta Microsoft da Armasul e mostra:

- **Pendentes**: o resumo ao vivo que o Painel de Pendentes grava de minuto a minuto (`dados/pendentes_resumo.json`), com linhas, documentos, faturação automática, linha mais antiga, próximo cut-off, tabela por piso, pessoas sugeridas e alerta de etiquetas paradas.
- **Ecrãs KPI**: as imagens `KPI_01…KPI_08` da pasta «KPI Telemovel» (toque numa imagem para ampliar).

Atualiza sozinha de minuto a minuto enquanto está aberta. Se o portátil deixar de gravar, aparece um aviso a laranja.

## Porque é segura

- No GitHub fica **só o código** (esta pasta). Nenhum número da empresa vai para o GitHub.
- Os números ficam no OneDrive da Armasul. A app lê-os diretamente da Microsoft, no telemóvel, depois de a pessoa iniciar sessão.
- A app só pede autorização para **ler** ficheiros (Files.Read). Não escreve, não apaga e não envia nada para outro sítio.
- Quem não tiver conta da Armasul (e acesso à pasta) não vê nada.

## Passo 1. Registar a app no Microsoft 365 (gratuito, cerca de 5 min)

Pode fazê-lo sozinho se a Armasul deixar os funcionários registar apps (é o normal).

1. No portátil, abra https://entra.microsoft.com e entre com a conta da Armasul.
2. **Aplicações → Registos de aplicações → Novo registo**.
3. Nome: `KPI Armazém`.
4. Tipos de conta suportados: **Contas apenas neste diretório organizacional (Armasul — inquilino único)**.
5. URI de redirecionamento: escolha a plataforma **Aplicação de página única (SPA)** e escreva
   `https://CONTA.github.io/REPOSITORIO/redirect.html`
   (troque CONTA e REPOSITORIO pelos do passo 2, por exemplo `https://lynsergic2.github.io/kpi-armazem/redirect.html`).
6. Clique em **Registar**.
7. No ecrã que abre, copie o **ID da aplicação (cliente)** e o **ID do diretório (inquilino)**. Cole-os no ficheiro `config.js`.
8. Menu **Permissões de API**: já lá está `User.Read`. Clique **Adicionar uma permissão → Microsoft Graph → Permissões delegadas → Files.Read → Adicionar**.
   Não precisa de clicar em «Conceder consentimento de administrador». Cada pessoa aceita a primeira vez que entra.

**Se o botão «Novo registo» estiver bloqueado**, ou se ao entrar na app aparecer «Precisa da aprovação do administrador», então a Armasul fechou essa opção e só o informático a pode abrir (é o passo 1 acima, feito por ele, ou só o clique «Conceder consentimento de administrador para Armasul»). Até lá, continue a ver as imagens na app OneDrive.

## Passo 2. Publicar no GitHub Pages (gratuito)

1. Em https://github.com crie um repositório **novo**, por exemplo `kpi-armazem`. No plano gratuito tem de ser **público**. Não faz mal: só leva o código, nunca dados.
2. Envie para lá **todos os ficheiros desta pasta** (Add file → Upload files), já com o `config.js` preenchido.
3. Settings → Pages → Source: **Deploy from a branch**, Branch: `main`, pasta `/ (root)` → Save.
4. Ao fim de 1 ou 2 minutos fica em `https://CONTA.github.io/REPOSITORIO/`.

## Passo 3. Instalar no telemóvel

- **Android (Chrome ou Edge)**: abra o link → menu ⋮ → **Instalar app** (ou «Adicionar ao ecrã principal»).
- **iPhone (Safari)**: abra o link → botão Partilhar → **Adicionar ao ecrã principal**.

Na primeira vez carregue em «Entrar com a conta da empresa» e aceite a permissão de leitura de ficheiros. Depois fica com a sessão iniciada.

## Colegas a ver os KPI

A pasta «KPI Telemovel» está no OneDrive do gcoelho. Para outra pessoa ver:

1. No OneDrive, partilhe a pasta com essa pessoa (só leitura) e copie o link de partilha.
2. Cole o link em `linkPartilha` no `config.js` e volte a enviar o ficheiro para o GitHub.
   Neste caso a app pede `Files.Read.All` em vez de `Files.Read`. Junte essa permissão no passo 1.8.

## Ficheiros

| Ficheiro | Para quê |
|---|---|
| index.html, app.js | a app |
| config.js | IDs do registo e nome da pasta (não são segredos) |
| redirect.html, msal-redirect-bridge.min.js | regresso do início de sessão Microsoft |
| msal-browser.min.js | biblioteca oficial da Microsoft para iniciar sessão (MSAL 5.31.1, licença MIT em LICENSE-msal.txt) |
| manifest.webmanifest, sw.js, icon-*.png | o que torna a página instalável como app |
