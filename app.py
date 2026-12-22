import streamlit as st
import pandas as pd
import json
import io
import re
import time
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
    st.info("Dica: Os subtotais, totais de carga horária e '--' nos campos vazios são preenchidos automaticamente.")

DISCIPLINAS_EM_BNC = [
    "Língua Portuguesa", "Arte", "Literatura (ênfase brasileira)", "L.E.M. Inglês",
    "História", "Geografia", "Matemática", "Física", "Química", "Biologia",
    "Biologia e Programas de Saúde", "Programas de Saúde", "Educação Artística",
    "Ensino Religioso", "Educação Física"
]

DISCIPLINAS_EM_DIV = [
    "L.E.M. Inglês", "Literatura", "Redação e Expressão", "Filosofia", "Sociologia"
]

DISCIPLINAS_EF_1_4 = [
    "Português", "Matemática", "Estudos Sociais", "Ciências e PS",
    "Programas de Saúde", "Educação Artística", "Ensino Religioso",
    "Educação Física", "Redação e Expressão"
]

DISCIPLINAS_EF_5_8_BNC = [
    "Português", "Matemática", "Geografia", "História",
    "Ciências Físicas e Biol", "Programas de Saúde", "Ciênc. Fís. Biol. e PS",
    "Educação Artística", "Ensino Religioso", "Educação Física"
]

DISCIPLINAS_EF_5_8_DIV = [
    "Redação", "L.E.M. Inglês", "Ed. Soc. e Desenvolv.", "Desenho"
]
def somar_cargas_horarias(lista_valores):
    total_minutos = 0
    tem_formato_hora = False
    for val in lista_valores:
        s = str(val).strip()
        if not s or s in ["-", "--", "None", "nan"]:
            continue
        if ":" in s:
            tem_formato_hora = True
            partes = s.split(":")
            try:
                h = int(re.sub(r"\D", "", partes[0]) or 0)
                m = int(re.sub(r"\D", "", partes[1]) or 0)
                total_minutos += h * 60 + m
            except ValueError:
                pass
        else:
            try:
                num = float(s.replace(",", "."))
                total_minutos += int(round(num * 60))
            except ValueError:
                pass
    if total_minutos == 0:
        return ""
    horas = total_minutos // 60
    minutos = total_minutos % 60
    if tem_formato_hora or minutos > 0:
        return f"{horas}:{minutos:02d}"
    return str(horas)

def escrever_celula_compacta(cell, texto, tamanho_fonte=8.5, preencher_vazio=False):
    texto = str(texto).strip()
    if not texto or texto in ["None", "nan", "-"]:
        if preencher_vazio:
            texto = "--"
        else:
            return
    fonte_final = tamanho_fonte - 0.5 if len(texto) >= 5 and ":" in texto else tamanho_fonte
    if cell.paragraphs:
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 0.95
        if p.runs:
            p.runs[0].text = texto
            p.runs[0].font.size = Pt(fonte_final)
            for r in p.runs[1:]:
                r.text = ""
        else:
            run = p.add_run(texto)
            run.font.size = Pt(fonte_final)
    else:
        cell.text = texto

def compactar_tabela(tabela, tamanho_fonte=8.0):
    tblPr = tabela._tbl.tblPr
    tblCellMar = tblPr.find(qn('w:tblCellMar'))
    if tblCellMar is not None:
        tblPr.remove(tblCellMar)
    tblCellMar = OxmlElement('w:tblCellMar')
    for lado, val in [('left', '35'), ('right', '35'), ('top', '15'), ('bottom', '15')]:
        node = OxmlElement(f'w:{lado}')
        node.set(qn('w:w'), val)
        node.set(qn('w:type'), 'dxa')
        tblCellMar.append(node)
    tblPr.append(tblCellMar)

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
def preencher_docx(dados_aluno, df_em, df_ef14, df_ef58, df_est_em, df_est_ef, df_res_em, df_res_ef, obs_em, obs_ef):
    doc = Document("modelo.docx")
    
    for section in doc.sections:
        section.top_margin = Cm(0.75)
        section.bottom_margin = Cm(0.75)
        section.left_margin = Cm(0.8)
        section.right_margin = Cm(0.8)

    obs_preenchidas = 0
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
        elif p.text.strip().startswith("Observações:"):
            if obs_preenchidas == 0 and obs_em:
                p.text = f"Observações: {obs_em}"
            elif obs_preenchidas == 1 and obs_ef:
                p.text = f"Observações: {obs_ef}"
            obs_preenchidas += 1

    def preencher_tabela_notas(tabela, df, series_cols, df_resumo, tamanho_fonte=8.5, bnc_lista=None, div_lista=None):
        ajustar_largura_total(tabela)
        compactar_tabela(tabela, tamanho_fonte)
        
        col_inicio = 2
        for r_idx in range(min(4, len(tabela.rows))):
            for c_idx, cell in enumerate(tabela.rows[r_idx].cells):
                if cell.text.strip().lower() == "nota":
                    col_inicio = c_idx
                    break
            else:
                continue
            break

        colunas_faltas_mescladas = set()
        for idx_s in range(len(series_cols)):
            c_falta = col_inicio + idx_s * 3 + 2
            if len(tabela.rows) > 6 and c_falta < len(tabela.rows[4].cells) and c_falta < len(tabela.rows[5].cells):
                if tabela.rows[4].cells[c_falta]._tc is tabela.rows[5].cells[c_falta]._tc:
                    colunas_faltas_mescladas.add(c_falta)

        mapa_bnc = {}
        mapa_div = {}
        for _, row in df.iterrows():
            disc = str(row.get("disciplina", "")).strip().lower()
            bloco = str(row.get("bloco", "")).strip().lower()
            if "div" in bloco:
                mapa_div[disc] = row
            else:
                mapa_bnc[disc] = row

        bloco_atual = "bnc"
        subtotal_count = 0

        for row in tabela.rows:
            texto_linha = " ".join([c.text.strip() for c in row.cells[:col_inicio]]).lower()
            if "parte diversificada" in texto_linha:
                bloco_atual = "div"

            nome_celula = ""
            for idx in range(col_inicio):
                txt = row.cells[idx].text.strip()
                if txt and txt not in ["Base Nacional Comum", "Parte Diversificada", "Componente Curricular", "Conteúdos Específicos"]:
                    nome_celula = txt
                    break
            
            chave = nome_celula.lower()

            if "subtotal em horas" in chave:
                subtotal_count += 1
                for idx_s, s in enumerate(series_cols):
                    c_ch = col_inicio + idx_s * 3 + 1
                    if subtotal_count == 1 and bnc_lista:
                        vals = [r.get(f"ch_{s}", "") for _, r in df.iterrows() if str(r.get("disciplina", "")).strip() in bnc_lista and "div" not in str(r.get("bloco", "")).lower()]
                        escrever_celula_compacta(row.cells[c_ch], somar_cargas_horarias(vals), tamanho_fonte, preencher_vazio=True)
                    elif subtotal_count == 2 and div_lista:
                        vals = [r.get(f"ch_{s}", "") for _, r in df.iterrows() if str(r.get("disciplina", "")).strip() in div_lista or "div" in str(r.get("bloco", "")).lower()]
                        escrever_celula_compacta(row.cells[c_ch], somar_cargas_horarias(vals), tamanho_fonte, preencher_vazio=True)
                continue

            if "total da carga horária" in chave or "total carga horária" in chave:
                for idx_s, s in enumerate(series_cols):
                    c_nota = col_inicio + idx_s * 3
                    vals = [r.get(f"ch_{s}", "") for _, r in df.iterrows()]
                    total_str = somar_cargas_horarias(vals)
                    if not total_str and idx_s < len(df_resumo):
                        total_str = str(df_resumo.iloc[idx_s].get("carga_horaria_total", ""))
                    escrever_celula_compacta(row.cells[c_nota], total_str, tamanho_fonte, preencher_vazio=True)
                continue

            if "dias letivos" in chave:
                for idx_s in range(min(len(series_cols), len(df_resumo))):
                    c_nota = col_inicio + idx_s * 3
                    escrever_celula_compacta(row.cells[c_nota], df_resumo.iloc[idx_s].get("dias_letivos", ""), tamanho_fonte, preencher_vazio=True)
                continue

            if "mínimo para promoção" in chave:
                for idx_s in range(min(len(series_cols), len(df_resumo))):
                    c_nota = col_inicio + idx_s * 3
                    escrever_celula_compacta(row.cells[c_nota], df_resumo.iloc[idx_s].get("minimo_promocao", ""), tamanho_fonte, preencher_vazio=True)
                continue

            if "resultado final" in chave:
                for idx_s in range(min(len(series_cols), len(df_resumo))):
                    c_nota = col_inicio + idx_s * 3
                    escrever_celula_compacta(row.cells[c_nota], df_resumo.iloc[idx_s].get("resultado_final", ""), tamanho_fonte, preencher_vazio=True)
                continue

            if not chave or chave in ["nota", "c.h.", "faltas", "aproveitamento global"] or "histórico escolar" in chave or "série" in chave:
                continue

            mapa_alvo = mapa_div if bloco_atual == "div" else mapa_bnc
            if chave not in mapa_alvo and bloco_atual == "div" and chave in mapa_bnc and chave != "l.e.m. inglês":
                mapa_alvo = mapa_bnc

            dados_linha = mapa_alvo.get(chave, {})
            col_idx = col_inicio
            for idx_s, s in enumerate(series_cols):
                for offset, campo in enumerate([f"nota_{s}", f"ch_{s}", f"faltas_{s}"]):
                    if col_idx < len(row.cells):
                        if offset == 2 and col_idx in colunas_faltas_mescladas:
                            if idx_s < len(df_resumo):
                                freq = str(df_resumo.iloc[idx_s].get("frequencia", "")).strip()
                                if freq:
                                    escrever_celula_compacta(row.cells[col_idx], f"Freqüência: {freq}", tamanho_fonte)
                        else:
                            val = dados_linha.get(campo, "") if isinstance(dados_linha, dict) or hasattr(dados_linha, "get") else ""
                            escrever_celula_compacta(row.cells[col_idx], val, tamanho_fonte, preencher_vazio=True)
                    col_idx += 1

    def preencher_tabela_estudos(tabela, df_est, tamanho_fonte=8.0):
        ajustar_largura_total(tabela)
        compactar_tabela(tabela, tamanho_fonte)
        for i, (_, r) in enumerate(df_est.iterrows()):
            if i + 1 < len(tabela.rows):
                row_cells = tabela.rows[i + 1].cells
                escrever_celula_compacta(row_cells[1], r.get("ano", ""), tamanho_fonte, preencher_vazio=True)
                escrever_celula_compacta(row_cells[2], r.get("escola", ""), tamanho_fonte, preencher_vazio=True)
                escrever_celula_compacta(row_cells[3], r.get("municipio", ""), tamanho_fonte, preencher_vazio=True)
                escrever_celula_compacta(row_cells[4], r.get("uf", ""), tamanho_fonte, preencher_vazio=True)

    for tabela in doc.tables:
        texto_cabecalho = " ".join([c.text.strip() for r in tabela.rows[:3] for c in r.cells])
        if "Histórico Escolar – Ensino Médio" in texto_cabecalho or "Componente Curricular" in texto_cabecalho:
            preencher_tabela_notas(tabela, df_em, ["1", "2", "3"], df_res_em, tamanho_fonte=8.5, bnc_lista=DISCIPLINAS_EM_BNC, div_lista=DISCIPLINAS_EM_DIV)
        elif "Histórico Escolar – Ensino Fundamental" in texto_cabecalho and "1ª Série" in texto_cabecalho:
            preencher_tabela_notas(tabela, df_ef14, ["1", "2", "3", "4"], df_res_ef.iloc[:4], tamanho_fonte=7.5)
        elif "Histórico Escolar – Ensino Fundamental" in texto_cabecalho and "5ª Série" in texto_cabecalho:
            preencher_tabela_notas(tabela, df_ef58, ["5", "6", "7", "8"], df_res_ef.iloc[4:8], tamanho_fonte=7.5)
        elif "Estabelecimento" in texto_cabecalho and len(tabela.rows) <= 5:
            preencher_tabela_estudos(tabela, df_est_em, tamanho_fonte=8.0)
        elif "Estabelecimento" in texto_cabecalho and len(tabela.rows) >= 8:
            preencher_tabela_estudos(tabela, df_est_ef, tamanho_fonte=7.5)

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
            with st.spinner("A IA está analisando as imagens/documentos e organizando todas as notas e totais..."):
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
                    Você é um especialista em registros escolares de Minas Gerais (Colégio Tiradentes da PMMG - Lavras/MG).
                    Analise todas as páginas/imagens enviadas deste histórico escolar e consolide os dados em um único JSON estrito.

                    REGRAS DE LEITURA:
                    1. Extraia TODAS as notas, cargas horárias (C.H.) e faltas de cada disciplina por série.
                    2. Separe corretamente o campo "bloco": use "BNC" para Base Nacional Comum e "DIV" para Parte Diversificada.
                       - No Ensino Médio, a Parte Diversificada inclui: {DISCIPLINAS_EM_DIV} (se Inglês estiver na Parte Diversificada, marque bloco="DIV" e NÃO repita em BNC).
                       - No Ensino Fundamental (5ª a 8ª), a Parte Diversificada inclui: {DISCIPLINAS_EF_5_8_DIV}.
                    3. Extraia também, para cada série, os dados de fechamento: dias_letivos (ex: 200, 180), minimo_promocao (ex: 60, 50), resultado_final (ex: APROVADO), frequencia (ex: 94,3%) e carga_horaria_total (caso a série não tenha notas detalhadas, como 1ª a 4ª série).
                    4. Padronize os nomes das disciplinas para baterem EXATAMENTE com:
                       - EM BNC: {DISCIPLINAS_EM_BNC}
                       - EM DIV: {DISCIPLINAS_EM_DIV}
                       - EF 1-4: {DISCIPLINAS_EF_1_4}
                       - EF 5-8 BNC: {DISCIPLINAS_EF_5_8_BNC}
                       - EF 5-8 DIV: {DISCIPLINAS_EF_5_8_DIV}

                    Retorne APENAS um JSON válido com esta estrutura exata:
                    {{
                      "aluno": {{
                        "nome": "", "naturalidade": "", "estado_nat": "", "sexo": "",
                        "dia_nasc": "", "mes_nasc": "", "ano_nasc": "", "pai": "", "mae": "",
                        "rg": "", "orgao_exp": "", "uf_rg": "", "ano_conclusao": ""
                      }},
                      "ensino_medio": [
                        {{"bloco": "BNC", "disciplina": "Língua Portuguesa", "nota_1": "", "ch_1": "", "faltas_1": "", "nota_2": "", "ch_2": "", "faltas_2": "", "nota_3": "", "ch_3": "", "faltas_3": ""}}
                      ],
                      "fundamental_1_4": [
                        {{"bloco": "BNC", "disciplina": "Português", "nota_1": "", "ch_1": "", "faltas_1": "", "nota_2": "", "ch_2": "", "faltas_2": "", "nota_3": "", "ch_3": "", "faltas_3": "", "nota_4": "", "ch_4": "", "faltas_4": ""}}
                      ],
                      "fundamental_5_8": [
                        {{"bloco": "BNC", "disciplina": "Português", "nota_5": "", "ch_5": "", "faltas_5": "", "nota_6": "", "ch_6": "", "faltas_6": "", "nota_7": "", "ch_7": "", "faltas_7": "", "nota_8": "", "ch_8": "", "faltas_8": ""}}
                      ],
                      "resumo_em": [
                        {{"serie": "1ª", "dias_letivos": "200", "minimo_promocao": "60", "resultado_final": "APROVADO", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "2ª", "dias_letivos": "200", "minimo_promocao": "60", "resultado_final": "APROVADO", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "3ª", "dias_letivos": "200", "minimo_promocao": "60", "resultado_final": "APROVADO", "frequencia": "", "carga_horaria_total": ""}}
                      ],
                      "resumo_ef": [
                        {{"serie": "1ª", "dias_letivos": "", "minimo_promocao": "", "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "2ª", "dias_letivos": "", "minimo_promocao": "", "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "3ª", "dias_letivos": "", "minimo_promocao": "", "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "4ª", "dias_letivos": "", "minimo_promocao": "", "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "5ª", "dias_letivos": "", "minimo_promocao": "", "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "6ª", "dias_letivos": "", "minimo_promocao": "", "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "7ª", "dias_letivos": "", "minimo_promocao": "", "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
                        {{"serie": "8ª", "dias_letivos": "", "minimo_promocao": "", "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}}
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
                      ],
                      "obs_em": "",
                      "obs_ef": ""
                    }}
                    """
                    conteudos.append(prompt_instrucao)

                    modelos_para_tentar = [
                        "gemini-3.8-flash",
                        "gemini-3.5-flash-lite",
                        "gemini-2.5-flash"
                    ]
                    response = None
                    ultimo_erro = None
                    for nome_modelo in modelos_para_tentar:
                        for tentativa in range(2):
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
                                time.sleep(3)
                        if response is not None:
                            break
                    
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

    st.subheader("3️⃣ Conferência e Edição das Notas e Fechamentos")
    aba1, aba2, aba3, aba4, aba5 = st.tabs([
        "📘 Ensino Médio (1ª a 3ª)",
        "📗 Fundamental (1ª a 4ª)",
        "📙 Fundamental (5ª a 8ª)",
        "📊 Totais, Dias Letivos e Resultado",
        "🏫 Escolas Anteriores e Obs."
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
        st.info("Os subtotais e totais das disciplinas preenchidas são somados automaticamente. Preencha 'carga_horaria_total' apenas nas séries sem notas detalhadas (ex: 2ª a 4ª série).")
        st.markdown("**Fechamento - Ensino Médio**")
        df_res_em_editado = st.data_editor(pd.DataFrame(dados.get("resumo_em", [])), use_container_width=True)
        st.markdown("**Fechamento - Ensino Fundamental**")
        df_res_ef_editado = st.data_editor(pd.DataFrame(dados.get("resumo_ef", [])), use_container_width=True)

    with aba5:
        st.markdown("**Escolas Anteriores - Ensino Médio**")
        df_est_em_editado = st.data_editor(pd.DataFrame(dados.get("estudos_em", [])), use_container_width=True)
        obs_em_editada = st.text_area("Observações (Ensino Médio)", dados.get("obs_em", ""))
        st.markdown("**Escolas Anteriores - Ensino Fundamental**")
        df_est_ef_editado = st.data_editor(pd.DataFrame(dados.get("estudos_ef", [])), use_container_width=True)
        obs_ef_editada = st.text_area("Observações (Ensino Fundamental)", dados.get("obs_ef", ""))

    st.divider()
    if st.button("📥 Gerar Histórico no Modelo Padrão (.docx)", type="primary"):
        try:
            arquivo_final = preencher_docx(
                aluno, df_em_editado, df_ef14_editado, df_ef58_editado,
                df_est_em_editado, df_est_ef_editado, df_res_em_editado, df_res_ef_editado,
                obs_em_editada, obs_ef_editada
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
