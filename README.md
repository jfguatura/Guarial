# Guarial

Formatação de texto em Arial 16, direto no navegador. Não precisa "acordar" servidor.

- **Versão web (nova):** `https://jfguatura.github.io/Guarial/` (GitHub Pages, depois de ativar; veja abaixo)
- Versão Streamlit (antiga, continua funcionando): https://guarial.streamlit.app/

## O que faz

1. **Origem do texto:** cole uma URL de notícia/artigo e clique em *Extrair texto*. O conteúdo principal é extraído com o [Mozilla Readability](https://github.com/mozilla/readability), o mesmo motor que o bot do Telegram usa via `readabilipy`. Também dá para colar ou digitar o texto no editor.
   A extração corrige uma limitação da Readability, que descarta parágrafos com muitos links (no G1 chegavam a sumir 8 de 24, inclusive o primeiro). Ela também tira legendas, créditos de foto e chamadas ("Agora no g1", "Leia também"…). Com a opção **Incluir subtítulo, autor, veículo e data** ligada, entram abaixo do título o subtítulo (em itálico) e a linha `Por … | Veículo | dd/mm/aaaa às hh h mm`.
2. **Revisar e lapidar:** um editor que imita a folha do Word, com negrito, itálico, sublinhado, desfazer/refazer, *Unir linhas quebradas* (para texto copiado de PDF, inclusive palavras hifenizadas), *Remover vazios* e *Localizar e substituir*. O rascunho fica salvo no navegador.
3. **Exportar:** *Baixar .docx*, *Compartilhar…* (no celular, manda direto para Gmail, WhatsApp, Drive etc.) ou *Enviar por e-mail*.
4. **Tema claro/escuro:** o botão 🌓/🌙/☀️ no topo alterna entre *automático* (segue o sistema), *escuro* e *claro*. A escolha fica salva no navegador.

O .docx sai igual ao do app antigo e do bot:
- papel A4, margens de 3 cm nas laterais e 2,54 cm em cima e embaixo;
- Arial 16, justificado, 12 pt antes e depois de cada parágrafo (o estilo padrão do documento também é Arial 16);
- primeira linha (título) em negrito, e o negrito, itálico e sublinhado aplicados no editor são mantidos;
- número de página no rodapé, à direita, em cinza;
- nome do arquivo: `Título - DDMMAAAA.docx` (editável antes de exportar), só com letras, números, espaço, hífen e sublinhado. `; , : ! ? " ( ) / & #`, emojis etc. são removidos para não dar problema no Windows, OneDrive, SEI ou em anexos.

## Como funciona (e por que não precisa de Python)

| Parte | Onde roda | Por quê |
|---|---|---|
| Editor, extração do artigo (Readability) e geração do .docx ([docx.js](https://github.com/dolanmiu/docx)) | **No seu navegador** (GitHub Pages, site estático) | É tudo JavaScript, sem servidor para "acordar" |
| Buscar o HTML de outro site | Backend no **Google Apps Script** (`backend/Code.gs`) | O navegador bloqueia ler páginas de outros domínios (CORS) |
| Enviar o e-mail com o anexo | Backend no **Google Apps Script** | Um site estático não envia e-mail sozinho, e a credencial não pode ficar no código público |

As bibliotecas estão copiadas em `assets/vendor/` (sem CDN). Versões e como atualizar estão em `assets/vendor/VERSOES.txt`.

## Publicar a página (GitHub Pages)

1. No repositório: **Settings → Pages → Build and deployment → Source: Deploy from a branch**.
2. Branch `main`, pasta `/ (root)` → **Save**.
3. Em 1 a 2 minutos a página fica em `https://jfguatura.github.io/Guarial/`.

Sem o backend, a página já formata, edita, baixa e compartilha. O backend só é necessário para **extrair de URL** e **enviar por e-mail**.

## Configurar o backend (Google Apps Script), uma vez

1. Acesse https://script.google.com → **Novo projeto** → dê o nome `Guarial backend`.
2. Apague o conteúdo de `Código.gs` e cole o conteúdo de [`backend/Code.gs`](backend/Code.gs). Salve.
3. No seletor de funções, escolha **`configurarETestar`** e clique em **▶ Executar**. Autorize o acesso (envio de e-mail e acesso a URLs externas). Isso faz duas coisas:
   - cria uma `CHAVE_ACESSO` aleatória;
   - libera o seu próprio e-mail em `DESTINATARIOS_PERMITIDOS`.
4. Em **⚙️ Configurações do projeto → Propriedades do script**:
   - copie o valor de `CHAVE_ACESSO`;
   - se quiser, acrescente outros destinos em `DESTINATARIOS_PERMITIDOS`, separados por vírgula.
5. **Implantar → Nova implantação → ⚙️ Tipo: App da Web**:
   - *Executar como:* **Eu**;
   - *Quem pode acessar:* **Qualquer pessoa** (a proteção é a chave; sem ela o backend recusa tudo);
   - copie a **URL do app da Web** (termina em `/exec`).
6. Na página do Guarial, abra **⚙️ Configurações**, cole a URL e a chave, informe o e-mail padrão e clique em **Testar conexão** → **Salvar**.

### Configurar outros dispositivos com QR code

Depois de configurar um navegador (por exemplo, o do computador), não é preciso digitar URL e chave nos outros:

1. No navegador já configurado, abra **⚙️ Configurações → 📱 Adicionar outro dispositivo → Mostrar QR code**.
2. Aponte a câmera do celular/tablet para o QR code e abra o link.
3. Confira o backend exibido e toque em **Configurar e testar**. Pronto.

Como funciona: o link tem o formato `…/Guarial/#cfg=…`. Tudo depois do `#` **nunca é enviado a servidor nenhum** (nem ao GitHub); a página lê esse trecho, pede confirmação, salva no navegador e o apaga da barra de endereço na hora. O QR code é gerado no próprio navegador (biblioteca em `assets/vendor/qrcode.min.js`, sem serviço externo), some sozinho em 2 minutos ou ao fechar as configurações. **O QR code funciona como uma senha**: não fotografe nem compartilhe. Se vazar, troque a `CHAVE_ACESSO` no Apps Script e gere um QR novo.

> Ao alterar o `Code.gs` depois, use **Implantar → Gerenciar implantações → ✏️ Editar → Versão: Nova versão** para a URL continuar a mesma.

## Segurança

- **O texto não sai do navegador** para formatar ou gerar o .docx. Só saem a URL a extrair e o arquivo enviado por e-mail, e os dois vão para o **seu** Apps Script, que roda na **sua** conta Google e não grava nada.
- **Nenhum segredo no GitHub:** a URL do backend e a chave ficam só no `localStorage` do navegador em que você configurou. A chave fica nas *Propriedades do script*, não no código.
- **QR code / link de configuração:** a chave viaja só no trecho `#` do link (não chega a servidor nenhum), é apagada da barra de endereço assim que a página abre e só é salva depois que você confirma. Links com backend fora de `script.google.com/macros/s/…/exec` são recusados.
- **Sem relé de spam:** o backend só envia para endereços em `DESTINATARIOS_PERMITIDOS`, só aceita anexo que seja um .docx (assinatura ZIP) e tem limite de 30 chamadas/minuto, além de bloqueio de 15 minutos após 10 chaves erradas.
- **Páginas extraídas não executam código:** o HTML baixado é lido num documento inerte (`DOMParser`), e só o texto vai para o editor. O rascunho restaurado passa pelo DOMPurify, e a página tem Content-Security-Policy restritiva.
- **Cuidado:** qualquer pessoa com a chave consegue usar o seu backend (dentro desses limites). Se ela vazar, troque o valor de `CHAVE_ACESSO` nas propriedades do script.
- Para conteúdo sigiloso, prefira **Baixar .docx** em vez do e-mail. O e-mail passa pela sua conta Google como qualquer outro.

## Limites conhecidos

- Sites com paywall rígido, bloqueio anti-robô ou conteúdo carregado só por JavaScript podem não ser extraídos. O pedido sai dos servidores do Google, como acontecia no bot a partir do seu PC.
- Cota de e-mail do Google: cerca de 100 destinatários/dia em conta gratuita.
- *Localizar e substituir* não encontra um termo que tenha formatação mudando no meio da palavra.

## Depuração

O painel **🪵 Log de depuração**, no fim da página, mostra cada etapa (extração, geração, chamadas ao backend, tempos e erros), com opção de copiar. O mesmo log aparece no console do navegador (F12) com o prefixo `[Guarial]`. No backend, os logs ficam em **Execuções** no editor do Apps Script.

## Versão Streamlit (antiga)

`app.py` + `requirements.txt` continuam no repositório e no Streamlit Cloud. Para rodar localmente: `pip install -r requirements.txt` e `streamlit run app.py`.
