# Guarial

Formatação de texto em Arial 16, direto no navegador. Não precisa "acordar" servidor.

- **Versão web:** `https://jfguatura.github.io/Guarial/` (GitHub Pages)
- Versão Streamlit (antiga, continua funcionando): https://guarial.streamlit.app/

## O que faz

1. **Origem do texto:** cole uma URL de notícia/artigo e clique em *Extrair texto*, ou cole/digite o texto direto no editor.
   - O conteúdo principal é extraído com o [Mozilla Readability](https://github.com/mozilla/readability), o mesmo motor que o bot do Telegram usa via `readabilipy`.
   - A extração corrige uma limitação da Readability, que descarta parágrafos com muitos links (no G1 chegavam a sumir 8 de 24, inclusive o primeiro).
   - Ela também tira legendas, créditos de foto, barras de compartilhamento e chamadas ("Agora no g1", "Leia também"…).
   - Com **Incluir subtítulo, autor, veículo e data** ligado, entram abaixo do título o subtítulo (em itálico) e a linha `Por … | Veículo | dd/mm/aaaa às hh h mm`.
2. **🔬 Análise da extração (barra lateral):**
   - Mostra **todos os blocos de texto da página**: o que entrou no documento, o que ficou de fora e **por quê** (removido na limpeza, chamada do site, crédito de foto, bloco de compartilhamento/relacionados, curto demais, fora do corpo da matéria…).
   - Cada bloco traz uma amostra, o número de caracteres e vírgulas, a proporção de links, a pontuação estimada pela fórmula da Readability, o peso da classe e a classe do elemento.
   - Mostra também os dados da matéria (título, subtítulo, autor, veículo, data) e **de onde** cada um veio.
   - Você marca e desmarca blocos e dados e clica em **Aplicar ao editor**. **Seleção automática** volta ao original.
3. **Revisar e lapidar:** um editor que imita a folha do Word, com:
   - **Fonte e tamanho do documento** (padrão Arial 16; ↺ volta ao padrão);
   - **Fonte e tamanho do trecho selecionado**, que valem sobre o padrão do documento;
   - negrito, itálico, sublinhado, desfazer/refazer;
   - *Unir linhas quebradas* (texto copiado de PDF, inclusive palavras hifenizadas), *Remover vazios* e *Localizar e substituir*.
   
   O rascunho, com as fontes, fica salvo no navegador.
4. **Exportar:** *Baixar .docx*, *Compartilhar…* (no celular, manda direto para Gmail, WhatsApp, Drive etc.) ou *Enviar por e-mail*.
5. **Cópia de segurança:** cada arquivo baixado, compartilhado ou enviado é guardado numa pasta do Google Drive do administrador, registrado numa planilha e listado num **resumo diário por e-mail**.
6. **Tema claro/escuro:** 🌓/🌙/☀️ no topo (automático, escuro, claro).

O .docx sai como no app antigo e no bot:
- papel A4, margens de 3 cm nas laterais e 2,54 cm em cima e embaixo;
- justificado, 12 pt antes e depois de cada parágrafo, título em negrito, número de página no rodapé;
- fonte e tamanho do documento (padrão Arial 16; o estilo Normal do Word também fica assim) e as exceções de trecho;
- negrito, itálico e sublinhado mantidos;
- nome do arquivo: `Título - DDMMAAAA.docx` (editável), só com letras, números, espaço, hífen e sublinhado.

## Como funciona

| Parte | Onde roda |
|---|---|
| Editor, extração (Readability), análise, geração do .docx ([docx.js](https://github.com/dolanmiu/docx)), QR codes | **No navegador** (GitHub Pages, site estático) |
| Buscar o HTML de outro site, enviar e-mail, backup no Drive, pedidos de acesso, administração | **Google Apps Script** (`backend/Code.gs`), na conta Google do administrador |

As bibliotecas estão copiadas em `assets/vendor/` (sem CDN). Versões em `assets/vendor/VERSOES.txt`.

## Publicar a página (GitHub Pages)

1. No repositório: **Settings → Pages → Build and deployment → Source: Deploy from a branch**.
2. Branch `main`, pasta `/ (root)` → **Save**.

## Backend (Google Apps Script)

### Primeira instalação

1. Acesse https://script.google.com → **Novo projeto** → nome `Guarial backend`.
2. Apague o conteúdo de `Código.gs`, cole o de [`backend/Code.gs`](backend/Code.gs) e salve.
3. Escolha a função **`configurarETestar`** → **▶ Executar** → autorize o que for pedido: e-mail, URLs externas, Drive, Planilhas e gatilhos. Ela:
   - cria a `CHAVE_ACESSO` (a sua chave de administrador);
   - cria a pasta **Guarial - backup** e a planilha **Guarial - registro** no seu Drive;
   - agenda o resumo diário (20 h, para o seu e-mail).
4. Em **⚙️ Configurações do projeto → Propriedades do script**, copie o valor de `CHAVE_ACESSO`.
5. **Implantar → Nova implantação → ⚙️ App da Web**:
   - *Executar como:* **Eu**;
   - *Quem pode acessar:* **Qualquer pessoa**;
   - copie a URL (termina em `/exec`).
6. No Guarial: **⚙️ Configurações → 🔌 Conexão**, cole a URL e a chave, **Testar conexão** → **Salvar**.

### Atualizar de uma versão anterior (2.x → 3.0)

1. No editor do Apps Script, substitua todo o código pelo novo `backend/Code.gs` e salve.
2. Rode **`configurarETestar`** de novo e **autorize as novas permissões** (Drive, Planilhas e gatilhos). A chave atual e os destinatários são mantidos.
3. **Implantar → Gerenciar implantações → ✏️ Editar → Versão: Nova versão → Implantar.** A URL continua a mesma.

Os navegadores já configurados continuam funcionando, sem refazer nada.

## Acesso de outras pessoas

1. **Convidar:** em **⚙️ Configurações → ✉️ Convidar alguém → Mostrar convite**, mande o QR ou o link. O convite tem **só a URL do backend, sem a sua chave**.
2. **Pedir:** a pessoa abre o convite, preenche nome e e-mail e clica em **Enviar pedido**.
3. **Aprovar:** você recebe um e-mail com **Abrir para aprovar ou recusar**. Também dá para decidir em **⚙️ Configurações → 🛡️ Administração**.
4. **Usar:** ao aprovar, a pessoa recebe por e-mail um link que configura o Guarial sozinho, com uma **chave só dela**.

Em **🛡️ Administração** você também:
- vê quem tem acesso, desde quando e o último uso, e **revoga** com um clique;
- define os **destinatários liberados para envio**, para todos. Cada pessoa sempre pode enviar para o próprio e-mail;
- liga ou desliga o **backup**, muda o e-mail e a hora do **resumo diário**, abre a pasta e a planilha e manda um resumo na hora.

Você é o administrador porque usa a `CHAVE_ACESSO`. As seções de convite e administração só aparecem para essa chave.

## Configurar outros dispositivos com QR code

**⚙️ Configurações → 📱 Adicionar outro dispositivo → Mostrar QR code.** Aponte a câmera do celular, abra o link e toque em **Configurar e testar**.

O link (`…#cfg=…`) leva a **sua** chave:
- o trecho depois do `#` nunca é enviado a servidor nenhum;
- ele é apagado da barra de endereço assim que a página abre;
- nada é salvo sem a sua confirmação;
- o QR some em 2 minutos.

Não fotografe nem compartilhe esse QR. Para outras pessoas, use o **convite**.

## Segurança

- **Formatação local:** o texto é formatado e o .docx é gerado **no navegador**. Para o backend vão só a URL a extrair e os arquivos exportados (para o e-mail e para o backup).
- **Chaves:** a do administrador fica nas *Propriedades do script*. As das outras pessoas são guardadas só como **hash SHA-256**, então nem quem abre as propriedades vê a chave. Revogar invalida a chave na hora.
- **Funções internas protegidas:** todas terminam com `_`. O Apps Script não permite chamá-las de fora; as poucas públicas fazem a própria verificação. A aprovação pelo link exige um token secreto, de uso único.
- **Sem relé de spam:**
  - e-mail só para os destinos liberados (ou o próprio e-mail de quem envia);
  - anexo só se for um .docx;
  - limite de chamadas por minuto e de pedidos de acesso por hora;
  - bloqueio de 15 minutos após 10 chaves erradas.
- **Páginas extraídas não executam código:** o HTML é lido num documento inerte, e o painel de análise mostra o texto da página como texto, nunca como HTML. O rascunho passa pelo DOMPurify, e a página tem Content-Security-Policy restritiva (sem estilo nem script inline).
- **Privacidade do backup:** as cópias de **todas as pessoas com acesso** ficam no Drive do administrador. Isso é avisado na tela de pedido de acesso. Para conteúdo sigiloso, desligue o backup em Administração.

## Limites conhecidos

- **Extração:** sites com paywall rígido, bloqueio anti-robô ou conteúdo carregado só por JavaScript podem não ser extraídos. Use o painel 🔬 para ver o que veio.
- **Cota de e-mail:** cerca de 100 destinatários/dia (conta Google gratuita), somando envios, avisos de acesso e o resumo diário.
- **Prévia das fontes:** depende de a fonte estar instalada no aparelho. No .docx, o nome da fonte é gravado do mesmo jeito.
- **Localizar e substituir:** não encontra um termo cuja formatação muda no meio da palavra.

## Depuração

- **Na página:** o painel **🪵 Log de depuração** registra cada etapa (extração, contagem por status, fontes, chamadas ao backend, backup, tempos e erros), com opção de copiar. O mesmo log aparece no console (F12) com o prefixo `[Guarial]`.
- **No backend:** os logs ficam em **Execuções** no editor do Apps Script.

## Versão Streamlit (antiga)

`app.py` + `requirements.txt` continuam no repositório e no Streamlit Cloud: `pip install -r requirements.txt` e `streamlit run app.py`.
