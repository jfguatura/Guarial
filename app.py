import html
import re
from datetime import datetime
from io import BytesIO

import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

FONTE = 'Arial'
TAMANHO = Pt(16)
MARGEM_LATERAL = Inches(1.18)   # ~3 cm
MARGEM_VERTICAL = Inches(1)     # 2,54 cm
LARGURA_A4, ALTURA_A4 = Cm(21), Cm(29.7)
LIMITE_NOME_ARQUIVO = 80        # caracteres do título usados no nome do arquivo

st.set_page_config(page_title="Formatar Arial 16 - Guatura", page_icon="📝")

st.title("📝 Formatar Arial 16 - Guatura")
st.subheader("Ferramenta de formatação rápida para textos")

st.markdown(
    """
    👉 **Passos:**
    1️⃣ Cole seu texto bruto abaixo.
    2️⃣ Clique em **'Aplicar Formatação'** para visualizar.
    3️⃣ Ou clique direto em **'Baixar como .DOCX'** se quiser gerar sem visualizar.

    _Atenção: O nome do arquivo será salvo com a primeira linha do documento, seguido_
    _da data do dia._
    _Exemplo: "Título - 08112019.docx"_
    """
)

texto = st.text_area("✍️ Cole aqui seu texto bruto", height=300)


def extrair_paragrafos(texto_bruto):
    """Cada linha não vazia vira um parágrafo; linhas em branco são descartadas."""
    return [linha.strip() for linha in texto_bruto.splitlines() if linha.strip()]


def nome_do_arquivo(titulo, data):
    """Nome seguro para Windows/macOS: sem caracteres proibidos e com tamanho limitado."""
    seguro = re.sub(r'[\\/:*?"<>|()\x00-\x1f]+', '-', titulo)
    seguro = re.sub(r'\s+', ' ', seguro).strip()
    if len(seguro) > LIMITE_NOME_ARQUIVO:
        corte = seguro[:LIMITE_NOME_ARQUIVO]
        # Corta na última palavra inteira, se houver espaço suficiente
        if ' ' in corte[LIMITE_NOME_ARQUIVO // 2:]:
            corte = corte[:corte.rfind(' ')]
        seguro = corte
    seguro = seguro.strip(' .-') or "Texto_Formatado"
    return f"{seguro} - {data}.docx"


def definir_fonte_do_estilo(doc):
    """Arial 16 também no estilo Normal: o que for digitado depois no Word sai igual."""
    estilo = doc.styles['Normal']
    estilo.font.name = FONTE
    estilo.font.size = TAMANHO
    rpr = estilo.element.get_or_add_rPr()
    fontes = rpr.find(qn('w:rFonts'))
    if fontes is None:
        fontes = OxmlElement('w:rFonts')
        rpr.append(fontes)
    for atributo in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        fontes.set(qn(atributo), FONTE)


def add_page_number(paragraph):
    run = paragraph.add_run()
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')

    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = "PAGE"

    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')

    r_element = run._r
    r_element.append(fldChar1)
    r_element.append(instrText)
    r_element.append(fldChar2)

    font = run.font
    font.size = Pt(10)
    font.name = FONTE
    font.color.rgb = RGBColor(150, 150, 150)


def gerar_documento(paragrafos):
    doc = Document()
    definir_fonte_do_estilo(doc)

    for section in doc.sections:
        # O modelo padrão do python-docx é Carta (EUA); o documento sai em A4
        section.page_width = LARGURA_A4
        section.page_height = ALTURA_A4
        section.top_margin = MARGEM_VERTICAL
        section.bottom_margin = MARGEM_VERTICAL
        section.left_margin = MARGEM_LATERAL
        section.right_margin = MARGEM_LATERAL

    for idx, p in enumerate(paragrafos):
        par = doc.add_paragraph()
        run = par.add_run(p)
        run.font.name = FONTE
        run.font.size = TAMANHO
        if idx == 0:
            run.bold = True
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        par.paragraph_format.space_before = Pt(12)
        par.paragraph_format.space_after = Pt(12)
        par.paragraph_format.line_spacing = 1.0

    # Rodapé: número da página alinhado à direita, usando o parágrafo que já existe
    footer_paragraph = doc.sections[0].footer.paragraphs[0]
    footer_paragraph.clear()
    add_page_number(footer_paragraph)
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    return doc


def html_visualizacao(paragrafos):
    """Visualização igual ao Word: texto escapado, sem interpretação de Markdown."""
    blocos = []
    for idx, p in enumerate(paragrafos):
        negrito = "font-weight: bold;" if idx == 0 else ""
        blocos.append(
            f"<p style='font-family: Arial, sans-serif; font-size: 16px; text-align: justify; "
            f"margin: 12px 0; line-height: 1.2; {negrito}'>{html.escape(p)}</p>"
        )
    return "<div>" + "".join(blocos) + "</div>"


# 🔥 Processa o texto sempre que houver algo digitado
paragrafos = extrair_paragrafos(texto)

if paragrafos:
    data_atual = datetime.now().strftime("%d%m%Y")
    nome_arquivo = nome_do_arquivo(paragrafos[0], data_atual)

    doc = gerar_documento(paragrafos)
    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    col1, col2 = st.columns([1, 1])

    with col1:
        if st.button("✅ Aplicar Formatação"):
            st.session_state["mostrar_visualizacao"] = True

    with col2:
        st.download_button(
            label="📥 Baixar como .DOCX",
            data=buffer,
            file_name=nome_arquivo,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    # A visualização fica aberta (e acompanha o texto) mesmo depois de baixar o arquivo
    if st.session_state.get("mostrar_visualizacao"):
        st.markdown("### 🎨 Texto Formatado (Visualização):")
        st.caption(f"Arquivo: {nome_arquivo}")
        st.html(html_visualizacao(paragrafos))

else:
    st.session_state["mostrar_visualizacao"] = False
    st.info("ℹ️ Insira um texto acima para visualizar ou gerar o documento.")


st.markdown("---")
st.markdown("💡 **Observação:** O documento sai em A4, com número de página automático no rodapé (campo do Word). Se o número não aparecer, pressione 'F9' no Word para atualizar os campos.")
