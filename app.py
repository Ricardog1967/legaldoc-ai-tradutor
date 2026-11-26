import io
import os
import re
import time
import fitz
import streamlit as st
from docx import Document
from google import genai
from google.genai import types

MODELOS_PREFERIDOS = [
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-omni-1.2-flash",
    "gemini-4-hydrogen",
]

st.set_page_config(
    page_title="LegalDoc AI | Tradução & Triagem Jurídica",
    page_icon="⚖️",
    layout="wide",
)

st.markdown("""
    <style>
    .main-header {
        background: linear-gradient(90deg, #0F2027 0%, #203A43 50%, #2C5364 100%);
        padding: 1.5rem;
        border-radius: 12px;
        color: white;
        margin-bottom: 1.5rem;
    }
    .main-header h1 {
        color: #FFFFFF;
        margin: 0;
        font-size: 1.8rem;
    }
    .main-header p {
        color: #D0E1E9;
        margin: 0.4rem 0 0 0;
        font-size: 0.95rem;
    }
    .stButton>button {
        border-radius: 8px;
        font-weight: 600;
    }
    </style>
""", unsafe_allow_html=True)

def limpar_caracteres_pdf(texto: str) -> str:
    substituicoes = {
        "•": "-",
        "": "-",
        "▪": "-",
        "–": "-",
        "—": "-",
        "“": '"',
        "”": '"',
        "‘": "'",
        "’": "'",
        "\ufffe": "",
        "\ufffd": "",
    }
    for antigo, novo in substituicoes.items():
        texto = texto.replace(antigo, novo)
    texto = re.sub(r"-\s*\n\s*", "- ", texto)
    return texto

def obter_cliente_gemini(api_key: str):
    if not api_key:
        return None
    return genai.Client(api_key=api_key)

def gerar_resposta_ia(client, prompt: str, temperatura: float = 0.1) -> str:
    ultimo_erro = None
    for modelo in MODELOS_PREFERIDOS:
        for tentativa in range(3):
            try:
                response = client.models.generate_content(
                    model=modelo,
                    contents=prompt,
                    config=types.GenerateContentConfig(temperature=temperatura),
                )
                return response.text.strip() if response.text else ""
            except Exception as e:
                ultimo_erro = e
                erro_str = str(e)
                if "404" in erro_str or "NOT_FOUND" in erro_str:
                    break
                if "429" in erro_str or "RESOURCE_EXHAUSTED" in erro_str or "503" in erro_str:
                    time.sleep(5 * (tentativa + 1))
                    continue
                raise e
    raise ultimo_erro

def traduzir_lote_blocos(client, lista_textos: list[str], idioma_origem: str, idioma_destino: str) -> list[str]:
    if not lista_textos:
        return []

    pacote = ""
    for idx, txt in enumerate(lista_textos):
        pacote += f"[[BLOCO_{idx}]]\n{txt}\n[[FIM_{idx}]]\n\n"

    prompt = (
        f"Você é um tradutor jurídico sênior especializado em Direito Internacional e Ações Coletivas (Brasil/Reino Unido). "
        f"Traduza cada bloco numerado abaixo de {idioma_origem} para {idioma_destino}. "
        f"REGRAS ESTRITAS:\n"
        f"1. Retorne APENAS o texto final traduzido dentro das tags [[BLOCO_X]] e [[FIM_X]].\n"
        f"2. NUNCA inclua o texto original, explicações, setas '->' ou observações.\n"
        f"3. Mantenha '- item' na mesma linha sem quebrar após o hífen.\n\n"
        f"{pacote}"
    )

    resposta = gerar_resposta_ia(client, prompt, temperatura=0.1)
    resultados = list(lista_textos)

    for idx in range(len(lista_textos)):
        padrao = rf"\[\[BLOCO_{idx}\]\]\s*(.*?)\s*\[\[FIM_{idx}\]\]"
        match = re.search(padrao, resposta, re.DOTALL)
        if match:
            resultados[idx] = match.group(1).strip()

    return resultados
def processar_docx(client, arquivo_bytes: bytes, origem: str, destino: str) -> bytes:
    doc = Document(io.BytesIO(arquivo_bytes))
    paragrafos_alvo = []
    textos_originais = []

    for p in doc.paragraphs:
        if p.text.strip():
            paragrafos_alvo.append(p)
            textos_originais.append(p.text)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.text.strip():
                        paragrafos_alvo.append(p)
                        textos_originais.append(p.text)

    for section in doc.sections:
        for header in [section.header, section.first_page_header]:
            if header:
                for p in header.paragraphs:
                    if p.text.strip():
                        paragrafos_alvo.append(p)
                        textos_originais.append(p.text)
        for footer in [section.footer, section.first_page_footer]:
            if footer:
                for p in footer.paragraphs:
                    if p.text.strip():
                        paragrafos_alvo.append(p)
                        textos_originais.append(p.text)

    if textos_originais:
        traduzidos = traduzir_lote_blocos(client, textos_originais, origem, destino)
        for p, novo_texto in zip(paragrafos_alvo, traduzidos):
            if p.runs:
                p.runs[0].text = novo_texto
                for run in p.runs[1:]:
                    run.text = ""
            else:
                p.text = novo_texto

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output.getvalue()

def processar_pdf(client, arquivo_bytes: bytes, origem: str, destino: str) -> bytes:
    doc = fitz.open(stream=arquivo_bytes, filetype="pdf")
    
    for page in doc:
        blocks = page.get_text("dict")["blocks"]
        metadados_blocos = []
        textos_pagina = []

        for b in blocks:
            if b["type"] == 0:
                rect = fitz.Rect(b["bbox"])
                texto_bloco = ""
                tamanho_fonte = 10.0
                cor_texto = (0, 0, 0)

                for line in b["lines"]:
                    linha_txt = "".join([span["text"] for span in line["spans"]]).strip()
                    for span in line["spans"]:
                        if span["text"].strip():
                            tamanho_fonte = span["size"]
                            c = span["color"]
                            cor_texto = (
                                ((c >> 16) & 255) / 255.0,
                                ((c >> 8) & 255) / 255.0,
                                (c & 255) / 255.0,
                            )
                    if linha_txt:
                        texto_bloco += linha_txt + "\n"

                texto_limpo = limpar_caracteres_pdf(texto_bloco.strip())
                if texto_limpo:
                    metadados_blocos.append((rect, tamanho_fonte, cor_texto))
                    textos_pagina.append(texto_limpo)
                    page.add_redact_annot(rect, fill=(1, 1, 1))

        if textos_pagina:
            traduzidos = traduzir_lote_blocos(client, textos_pagina, origem, destino)
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)

            for (rect, fsize, color), texto_trad in zip(metadados_blocos, traduzidos):
                texto_seguro = limpar_caracteres_pdf(texto_trad)
                rect_ajustado = fitz.Rect(rect.x0, rect.y0, rect.x1 + 6, rect.y1 + 4)
                tamanho_atual = fsize
                inserido = False

                while tamanho_atual >= 5.0:
                    sobra = page.insert_textbox(
                        rect_ajustado,
                        texto_seguro,
                        fontsize=tamanho_atual,
                        fontname="helv",
                        color=color,
                        align=fitz.TEXT_ALIGN_LEFT,
                    )
                    if sobra >= 0:
                        inserido = True
                        break
                    tamanho_atual -= 0.4

                if not inserido:
                    rect_expandido = fitz.Rect(rect.x0, rect.y0, page.rect.width - 36, rect.y1 + 12)
                    page.insert_textbox(
                        rect_expandido,
                        texto_seguro,
                        fontsize=max(5.5, fsize - 2.0),
                        fontname="helv",
                        color=color,
                        align=fitz.TEXT_ALIGN_LEFT,
                    )

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output.getvalue()

def extrair_texto_completo(arquivo_bytes: bytes, extensao: str) -> str:
    if extensao == "docx":
        doc = Document(io.BytesIO(arquivo_bytes))
        return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
    elif extensao == "pdf":
        doc = fitz.open(stream=arquivo_bytes, filetype="pdf")
        return "\n".join([page.get_text() for page in doc])
    return ""

def analisar_elegibilidade(client, texto_doc: str, criterios: str) -> str:
    prompt = (
        "Você é um Analista de Dados Jurídicos Sênior especializado em triagem de clientes para Ações Coletivas (Class Actions / Litígios de Massa).\n"
        "Analise o documento do cliente abaixo frente aos critérios exigidos pelo departamento jurídico.\n\n"
        f"CRITÉRIOS DE ELEGIBILIDADE:\n{criterios}\n\n"
        f"CONTEÚDO DO DOCUMENTO:\n{texto_doc[:15000]}\n\n"
        "Forneça um parecer estruturado em Português contendo:\n"
        "1. **Veredito de Triagem:** (APROVADO / PENDENTE DE DOCUMENTAÇÃO / REPROVADO)\n"
        "2. **Dados Extraídos do Cliente:** (Nome, datas relevantes, valores, contrato/ID se houver)\n"
        "3. **Análise Critério a Critério:** (Checklist objetivo)\n"
        "4. **Pontos de Atenção / Riscos:**"
    )
    return gerar_resposta_ia(client, prompt, temperatura=0.2)
st.markdown("""
    <div class="main-header">
        <h1>⚖️ LegalDoc AI — Tradução Documental & Triagem Jurídica</h1>
        <p>Preservação integral de layout (.PDF e .DOCX) e validação automatizada de critérios para Ações Coletivas</p>
    </div>
""", unsafe_allow_html=True)

try:
    api_key_cloud = st.secrets.get("GEMINI_API_KEY", "")
except Exception:
    api_key_cloud = os.getenv("GEMINI_API_KEY", "")

with st.sidebar:
    st.header("⚙️ Status do Sistema")
    if api_key_cloud:
        api_key_final = api_key_cloud
        st.success("✅ Motor IA Conectado (Cloud Secrets)")
    else:
        api_key_final = st.text_input(
            "Chave da API Google Gemini",
            type="password",
            help="Insira sua chave do Google AI Studio para teste local."
        )
    st.divider()
    st.info(
        "**Arquitetura & Compliance:**\n"
        "- Preservação de logotipos, tabelas e coordenadas originais.\n"
        "- Processamento em memória sem retenção de dados sensíveis (LGPD / UK GDPR)."
    )

client = obter_cliente_gemini(api_key_final)

aba_traducao, aba_triagem = st.tabs([
    "🌐 Tradutor com Preservação de Layout",
    "📋 Triagem de Elegibilidade (Ações Coletivas)"
])

with aba_traducao:
    col1, col2 = st.columns(2)
    with col1:
        idioma_origem = st.selectbox("Idioma de Origem", ["Inglês", "Português"], index=0)
    with col2:
        idioma_destino = st.selectbox("Idioma de Destino", ["Português", "Inglês"], index=0)

    arquivo_upload = st.file_uploader(
        "Envie o documento original (.pdf ou .docx)",
        type=["pdf", "docx"],
        key="upload_traducao"
    )

    if arquivo_upload is not None:
        extensao = arquivo_upload.name.split(".")[-1].lower()
        st.success(f"Arquivo carregado: **{arquivo_upload.name}** ({round(arquivo_upload.size / 1024, 1)} KB)")

        if st.button("🚀 Traduzir Mantendo Layout Original", type="primary", use_container_width=True):
            if not client:
                st.error("Por favor, insira sua Chave da API do Gemini na barra lateral esquerda.")
            else:
                with st.spinner("Processando estrutura do documento e traduzindo com precisão jurídica..."):
                    try:
                        bytes_originais = arquivo_upload.getvalue()
                        if extensao == "docx":
                            bytes_traduzidos = processar_docx(client, bytes_originais, idioma_origem, idioma_destino)
                            mime_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        else:
                            bytes_traduzidos = processar_pdf(client, bytes_originais, idioma_origem, idioma_destino)
                            mime_type = "application/pdf"

                        nome_saida = f"TRADUZIDO_{arquivo_upload.name}"
                        st.success("Tradução concluída com sucesso! O layout original foi preservado.")
                        st.download_button(
                            label=f"📥 Baixar {nome_saida}",
                            data=bytes_traduzidos,
                            file_name=nome_saida,
                            mime=mime_type,
                            use_container_width=True
                        )
                    except Exception as e:
                        st.error(f"Erro durante o processamento: {e}")

with aba_triagem:
    st.subheader("Validação Automatizada de Requisitos do Cliente")
    criterios_padrao = (
        "- O cliente deve comprovar vínculo contratual ou relação de consumo com a empresa ré.\n"
        "- A data do ocorrido ou assinatura deve estar entre Janeiro de 2020 e Dezembro de 2025.\n"
        "- O documento deve conter identificação clara do titular (nome completo ou documento)."
    )
    criterios_usuario = st.text_area(
        "Critérios Jurídicos da Ação Coletiva (edite conforme a tese do escritório):",
        value=criterios_padrao,
        height=120
    )

    arquivo_triagem = st.file_uploader(
        "Envie o documento do candidato (.pdf ou .docx)",
        type=["pdf", "docx"],
        key="upload_triagem"
    )

    if arquivo_triagem is not None:
        if st.button("🔍 Analisar Elegibilidade do Cliente", type="primary", use_container_width=True):
            if not client:
                st.error("Por favor, insira sua Chave da API do Gemini na barra lateral esquerda.")
            else:
                with st.spinner("Analisando dados do documento contra os critérios jurídicos..."):
                    try:
                        ext = arquivo_triagem.name.split(".")[-1].lower()
                        texto_extraido = extrair_texto_completo(arquivo_triagem.getvalue(), ext)
                        parecer = analisar_elegibilidade(client, texto_extraido, criterios_usuario)
                        st.markdown("### 📊 Parecer Técnico da Triagem")
                        st.markdown(parecer)
                    except Exception as e:
                        st.error(f"Erro na análise: {e}")
