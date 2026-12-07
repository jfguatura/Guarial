# Guarial

Formatação de texto em Arial 16: https://guarial.streamlit.app/

Cole um texto e baixe um Word (.docx) com:
- papel A4, margens de 3 cm nas laterais e 2,54 cm em cima e embaixo;
- Arial 16, justificado, 12 pt antes e depois de cada parágrafo;
- primeira linha (título) em negrito;
- número de página no rodapé, à direita;
- nome do arquivo: `Título - DDMMAAAA.docx` (título limitado a 80 caracteres).

Cada linha não vazia vira um parágrafo; linhas em branco são ignoradas.

Para rodar localmente: `pip install -r requirements.txt` e `streamlit run app.py`.
