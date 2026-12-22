import streamlit as st
import pandas as pd
import json
import io
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

st.set_page_config(page_title="Transcritor de Históricos - CTPM", layout="wide")

st.title("📄 Transcritor Inteligente de Históricos Escolares")
st.markdown("Faça o upload do histórico antigo (Fotos JPG/PNG frente e verso, PDF ou DOCX), revise os dados na tela e baixe o modelo oficial preenchido.")

with st.sidebar:
    st.header("🔑 Configuração")
    api_key = st.secrets.get("GEMINI_API_KEY", "")
    if not api_key:
        api_key = st.text_input("Cole sua Chave de API do Gemini:", type="password")
    st.info("Dica: Você pode selecionar várias fotos (frente e verso) de uma só vez.")

DISCIPLINAS_EM = [
    "Língua Portuguesa", "Arte", "Literatura (ênfase brasileira)", "L.E.M. Inglês",
    "História", "Geografia", "Matemática", "Física", "Química", "Biologia",
    "Biologia e Programas de Saúde", "Programas de Saúde", "Educação Artística",
    "Ensino Religioso", "Educação Física", "L.E.M. Inglês (Div)", "Literatura",
    "Redação e Expressão", "Filosofia", "Sociologia"
]

DISCIPLINAS_EF_1_4 = [
    "Português", "Matemática", "Estudos Sociais", "Ciências e PS",
    "Programas de Saúde", "Educação Artística", "Ensino Religioso",
    "Educação Física", "Redação e Expressão"
]

DISCIPLINAS_EF_5_8 = [
    "Português", "Matemática", "Geografia", "História",
    "Ciências Físicas e Biol", "Programas de Saúde", "Ciênc. Fís. Biol. e PS",
    "Educação Artística", "Ensino Religioso", "Educação Física",
    "Redação", "L.E.M. Inglês", "Ed. Soc. e Desenvolv.", "Desenho"
]
def escrever_celula_compacta(cell, texto, tamanho_fonte=8.5):
    texto = str(texto).strip()
    if not texto or texto in ["None", "nan"]:
        return
    if cell.paragraphs:
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 0.95
        if p.runs:
            p.runs[0].text = texto
            p.runs[0].font.size = Pt(tamanho_fonte)
            for r in p.runs[1:]:
                r.text = ""
        else:
            run = p.add_run(texto)
            run.font.size = Pt(tamanho_fonte)
    else:
        cell.text = texto

def compactar_tabela(tabela, tamanho_fonte=8.0):
    for row in tabela.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 0.95
                for r in p.runs:
                    r.font.size = Pt(tamanho_fonte)

def ajustar_largura_total(tabela):
    tblPr = tabela._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is not None:
        tblPr.remove(tblW)
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), '5000')
    tblW.set(qn('w:type'), 'pct')
    tblPr.append(tblW)

def preencher_docx(dados_aluno, df_em, df_ef14, df_ef58, df_est_em, df_est_ef):
    doc = Document("modelo.docx")
    
    for section in doc.sections:
        section.top_margin = Cm(0.8)
        section.bottom_margin = Cm(0.8)

    for p in doc.paragraphs:
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        if "Certificamos que" in p.text:
            texto = p.text
            substituicoes = [
                ("xxxxxxx", dados_aluno.get("nome", "")),
                ("xxx", dados_aluno.get("naturalidade", "")),
                ("xxxx", dados_aluno.get("estado_nat", "")),
                ("xxxx", dados_aluno.get("sexo", "")),
                ("xx", dados_aluno.get("dia_nasc", "")),
                ("xxx", dados_aluno.get("mes_nasc", "")),
                ("xxxx", dados_aluno.get("ano_nasc", "")),
                ("xxxxx", dados_aluno.get("pai", "")),
                ("xxxxx", dados_aluno.get("mae", "")),
                ("xxxxx", dados_aluno.get("rg", "")),
                ("xxxxx", dados_aluno.get("orgao_exp", "")),
                ("xx", dados_aluno.get("uf_rg", "")),
                ("2001", dados_aluno.get("ano_conclusao", "")),
            ]
            for alvo, valor in substituicoes:
                if valor:
                    texto = texto.replace(alvo, str(valor), 1)
            p.text = texto

    def preencher_tabela_notas(tabela, df, series_cols, tamanho_fonte=8.5):
        ajustar_largura_total(tabela)
        compactar_tabela(tabela, tamanho_fonte)
        mapa_df = {str(row["disciplina"]).strip().lower(): row for _, row in df.iterrows()}
        
        col_inicio = 2
        for r_idx in range(min(4, len(tabela.rows))):
            for c_idx, cell in enumerate(tabela.rows[r_idx].cells):
                if cell.text.strip().lower() == "nota":
                    col_inicio = c_idx
                    break
            else:
                continue
            break

        for row in tabela.rows:
            nome_celula = ""
            for idx in range(col_inicio):
                txt = row.cells[idx].text.strip()
                if txt and txt not in ["Base Nacional Comum", "Parte Diversificada", "Componente Curricular", "Conteúdos Específicos"]:
                    nome_celula = txt
                    break
            
            chave = nome_celula.lower()
            if chave in mapa_df:
                dados_linha = mapa_df[chave]
                col_idx = col_inicio
                for s in series_cols:
                    for campo in [f"nota_{s}", f"ch_{s}", f"faltas_{s}"]:
                        if col_idx < len(row.cells):
                            escrever_celula_compacta(row.cells[col_idx], dados_linha.get(campo, ""), tamanho_fonte)
                        col_idx += 1

    def preencher_tabela_estudos(tabela, df_est, tamanho_fonte=8.0):
        ajustar_largura_total(tabela)
        compactar_tabela(tabela, tamanho_fonte)
        for i, (_, r) in enumerate(df_est.iterrows()):
            if i + 1 < len(tabela.rows):
                row_cells = tabela.rows[i + 1].cells
                escrever_celula_compacta(row_cells[1], r.get("ano", ""), tamanho_fonte)
                escrever_celula_compacta(row_cells[2], r.get("escola", ""), tamanho_fonte)
                escrever_celula_compacta(row_cells[3], r.get("municipio", ""), tamanho_fonte)
                escrever_celula_compacta(row_cells[4], r.get("uf", ""), tamanho_fonte)

    for tabela in doc.tables:
        texto_cabecalho = " ".join([c.text.strip() for r in tabela.rows[:3] for c in r.cells])
        
        if "Histórico Escolar – Ensino Médio" in texto_cabecalho or "Componente Curricular" in texto_cabecalho:
            preencher_tabela_notas(tabela, df_em, ["1", "2", "3"], tamanho_fonte=9.0)
        elif "Histórico Escolar – Ensino Fundamental" in texto_cabecalho and "1ª Série" in texto_cabecalho:
            preencher_tabela_notas(tabela, df_ef14, ["1", "2", "3", "4"], tamanho_fonte=8.0)
        elif "Histórico Escolar – Ensino Fundamental" in texto_cabecalho and "5ª Série" in texto_cabecalho:
            preencher_tabela_notas(tabela, df_ef58, ["5", "6", "7", "8"], tamanho_fonte=8.0)
        elif "Estabelecimento" in texto_cabecalho and len(tabela.rows) <= 5:
            preencher_tabela_estudos(tabela, df_est_em, tamanho_fonte=8.5)
        elif "Estabelecimento" in texto_cabecalho and len(tabela.rows) >= 8:
            preencher_tabela_estudos(tabela, df_est_ef, tamanho_fonte=8.0)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer
arquivos = st.file_uploader(
    "1️⃣ Envie o Histórico Escolar (Fotos JPG/PNG frente e verso, PDF ou DOCX)",
    type=["pdf", "docx", "jpg", "jpeg", "png"],
    accept_multiple_files=True
)

if arquivos:
    if not api_key:
        st.warning("⚠️ Por favor, insira sua Chave de API do Gemini na barra lateral esquerda para iniciar a leitura.")
    else:
        if st.button("🔍 Ler e Extrair Dados do Histórico", type="primary"):
            with st.spinner("A IA está analisando as imagens/documentos e organizando as disciplinas..."):
                try:
                    client = genai.Client(api_key=api_key)
                    conteudos = []
                    
                    for arq in arquivos:
                        nome = arq.name.lower()
                        if nome.endswith(".pdf"):
                            conteudos.append(types.Part.from_bytes(data=arq.getvalue(), mime_type="application/pdf"))
                        elif nome.endswith((".jpg", ".jpeg")):
                            conteudos.append(types.Part.from_bytes(data=arq.getvalue(), mime_type="image/jpeg"))
                        elif nome.endswith(".png"):
                            conteudos.append(types.Part.from_bytes(data=arq.getvalue(), mime_type="image/png"))
                        elif nome.endswith(".docx"):
                            doc_in = Document(arq)
                            texto_docx = "\n".join([p.text for p in doc_in.paragraphs])
                            for t in doc_in.tables:
                                for r in t.rows:
                                    texto_docx += "\n" + " | ".join([c.text.strip() for c in r.cells])
                            conteudos.append(texto_docx)

                    prompt_instrucao = f"""
                    Você é um especialista em paleografia e registros escolares antigos de Minas Gerais (Colégio Tiradentes da PMMG - Lavras/MG).
                    Analise todas as páginas/imagens enviadas deste histórico escolar e consolide os dados em um único JSON estrito.

                    ATENÇÃO À GEOMETRIA DO FORMULÁRIO ANTIGO:
                    1. Frente: 1ª, 2ª e 3ª Séries do Ensino Médio. Verso: 1ª a 8ª Séries do Ensino Fundamental.
                    2. Dentro de cada bloco de série, as disciplinas ficam nas COLUNAS (escritas na vertical) e os valores descem em 3 LINHAS:
                       - Linha 1: Nota / Aproveitamento (cuidado: não confunda o '7' cortado com '1').
                       - Linha 2: C.H. Curricular.
                       - Linha 3: Faltas / Horas.
                    3. Na Parte Diversificada, leia os nomes escritos à mão na vertical para associar cada coluna à matéria certa.
                    4. Não duplique L.E.M. Inglês na Base Nacional Comum e na Parte Diversificada.

                    Padronize os nomes das disciplinas para baterem EXATAMENTE com estas listas:
                    - Ensino Médio: {DISCIPLINAS_EM}
                    - Fundamental 1ª a 4ª série: {DISCIPLINAS_EF_1_4}
                    - Fundamental 5ª a 8ª série: {DISCIPLINAS_EF_5_8}

                    Retorne APENAS um JSON válido com esta estrutura exata (use "" para campos vazios):
                    {{
                      "aluno": {{
                        "nome": "", "naturalidade": "", "estado_nat": "", "sexo": "",
                        "dia_nasc": "", "mes_nasc": "", "ano_nasc": "", "pai": "", "mae": "",
                        "rg": "", "orgao_exp": "", "uf_rg": "", "ano_conclusao": ""
                      }},
                      "ensino_medio": [
                        {{"disciplina": "Língua Portuguesa", "nota_1": "", "ch_1": "", "faltas_1": "", "nota_2": "", "ch_2": "", "faltas_2": "", "nota_3": "", "ch_3": "", "faltas_3": ""}}
                      ],
                      "fundamental_1_4": [
                        {{"disciplina": "Português", "nota_1": "", "ch_1": "", "faltas_1": "", "nota_2": "", "ch_2": "", "faltas_2": "", "nota_3": "", "ch_3": "", "faltas_3": "", "nota_4": "", "ch_4": "", "faltas_4": ""}}
                      ],
                      "fundamental_5_8": [
                        {{"disciplina": "Português", "nota_5": "", "ch_5": "", "faltas_5": "", "nota_6": "", "ch_6": "", "faltas_6": "", "nota_7": "", "ch_7": "", "faltas_7": "", "nota_8": "", "ch_8": "", "faltas_8": ""}}
                      ],
                      "estudos_em": [
                        {{"serie": "1ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "2ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "3ª", "ano": "", "escola": "", "municipio": "", "uf": ""}}
                      ],
                      "estudos_ef": [
                        {{"serie": "1ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "2ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "3ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "4ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "5ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "6ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "7ª", "ano": "", "escola": "", "municipio": "", "uf": ""}},
                        {{"serie": "8ª", "ano": "", "escola": "", "municipio": "", "uf": ""}}
                      ]
                    }}
                    """
                    conteudos.append(prompt_instrucao)

                    modelos_para_tentar = [
                        "gemini-3.5-flash-lite",
                        "gemini-2.5-flash",
                        "gemini-2.5-pro",
                        "gemini-2.0-flash"
                    ]
                    response = None
                    ultimo_erro = None
                    for nome_modelo in modelos_para_tentar:
                        try:
                            response = client.models.generate_content(
                                model=nome_modelo,
                                contents=conteudos,
                                config=types.GenerateContentConfig(
                                    response_mime_type="application/json",
                                    temperature=0.0
                                )
                            )
                            break
                        except Exception as err:
                            ultimo_erro = err
                            continue
                    
                    if response is None:
                        raise ultimo_erro

                    st.session_state["dados_extraidos"] = json.loads(response.text)
                    st.success("✅ Leitura concluída! Confira e edite os campos abaixo antes de gerar o arquivo final.")
                except Exception as e:
                    st.error(f"Erro ao processar os arquivos: {e}")
if "dados_extraidos" in st.session_state:
    dados = st.session_state["dados_extraidos"]
    
    st.subheader("2️⃣ Dados Pessoais do Aluno")
    aluno = dados.get("aluno", {})
    col1, col2, col3 = st.columns(3)
    with col1:
        aluno["nome"] = st.text_input("Nome Completo", aluno.get("nome", ""))
        aluno["pai"] = st.text_input("Nome do Pai", aluno.get("pai", ""))
        aluno["mae"] = st.text_input("Nome da Mãe", aluno.get("mae", ""))
    with col2:
        aluno["naturalidade"] = st.text_input("Naturalidade", aluno.get("naturalidade", ""))
        aluno["estado_nat"] = st.text_input("Estado (UF)", aluno.get("estado_nat", ""))
        aluno["sexo"] = st.text_input("Sexo", aluno.get("sexo", ""))
    with col3:
        aluno["rg"] = st.text_input("Identidade (RG)", aluno.get("rg", ""))
        aluno["orgao_exp"] = st.text_input("Órgão Expedidor", aluno.get("orgao_exp", ""))
        aluno["ano_conclusao"] = st.text_input("Ano de Conclusão", aluno.get("ano_conclusao", ""))

    st.subheader("3️⃣ Conferência e Edição das Notas (Clique nas células para editar)")
    aba1, aba2, aba3, aba4 = st.tabs([
        "📘 Ensino Médio (1ª a 3ª)",
        "📗 Fundamental (1ª a 4ª)",
        "📙 Fundamental (5ª a 8ª)",
        "🏫 Escolas Anteriores"
    ])

    with aba1:
        df_em = pd.DataFrame(dados.get("ensino_medio", []))
        df_em_editado = st.data_editor(df_em, num_rows="dynamic", use_container_width=True)

    with aba2:
        df_ef14 = pd.DataFrame(dados.get("fundamental_1_4", []))
        df_ef14_editado = st.data_editor(df_ef14, num_rows="dynamic", use_container_width=True)

    with aba3:
        df_ef58 = pd.DataFrame(dados.get("fundamental_5_8", []))
        df_ef58_editado = st.data_editor(df_ef58, num_rows="dynamic", use_container_width=True)

    with aba4:
        st.markdown("**Ensino Médio**")
        df_est_em_editado = st.data_editor(pd.DataFrame(dados.get("estudos_em", [])), use_container_width=True)
        st.markdown("**Ensino Fundamental**")
        df_est_ef_editado = st.data_editor(pd.DataFrame(dados.get("estudos_ef", [])), use_container_width=True)

    st.divider()
    if st.button("📥 Gerar Histórico no Modelo Padrão (.docx)", type="primary"):
        try:
            arquivo_final = preencher_docx(
                aluno, df_em_editado, df_ef14_editado, df_ef58_editado, df_est_em_editado, df_est_ef_editado
            )
            nome_saida = f"Historico_{aluno.get('nome', 'Aluno').replace(' ', '_')}.docx"
            st.download_button(
                label="⬇️ Clique aqui para baixar o arquivo Word pronto",
                data=arquivo_final,
                file_name=nome_saida,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        except FileNotFoundError:
            st.error("❌ Arquivo 'modelo.docx' não encontrado no repositório do GitHub. Certifique-se de que o nome está exatamente 'modelo.docx'.")
        except Exception as e:
            st.error(f"Erro ao gerar o documento: {e}")
