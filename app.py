"""Transcritor de Históricos Escolares — Colégio Tiradentes da PMMG (Lavras/MG).

Fluxo:
1. Upload de fotos/PDF/DOCX do histórico antigo.
2. Extração dos dados via Gemini (JSON estrito).
3. Edição dos dados em tabelas Streamlit.
4. Preenchimento do template `modelo.docx` e download.
"""

from __future__ import annotations

import io
import json
import re
import time
from pathlib import Path
from typing import Any, Iterable, Sequence

import pandas as pd
import streamlit as st
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from google import genai
from google.genai import types

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------
MODELO_PATH = Path("modelo.docx")
MINUTOS_POR_FALTA = 45
MAX_UPLOAD_MB = 20
EXTENSOES_PERMITIDAS = {".pdf", ".docx", ".jpg", ".jpeg", ".png"}
MIME_POR_EXTENSAO = {
    ".pdf": "application/pdf",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".png": "image/png",
}

# Modelos do Gemini em ordem de preferência.
# - gemini-3.5-flash-lite: modelo GA recomendado pelo Google como substituto
#   do 2.5-flash, ideal para extração de JSON.
# - gemini-3.8-flash: modelo GA mais recente da família Flash.
# - gemini-flash-latest: alias que aponta para o Flash mais recente
#   (funciona apenas em v1beta).
MODELOS_GEMINI: tuple[str, ...] = (
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-flash-latest",
)

# A API "v1beta" é a que serve aliases e modelos preview.
# O SDK google-genai 3.x mudou o padrão para "v1", causando 404 em
# modelos que só existem em v1beta.
API_VERSION = "v1beta"

DISCIPLINAS_EM_BNC: tuple[str, ...] = (
    "Língua Portuguesa",
    "Arte",
    "Literatura (ênfase brasileira)",
    "L.E.M. Inglês",
    "História",
    "Geografia",
    "Matemática",
    "Física",
    "Química",
    "Biologia",
    "Biologia e Programas de Saúde",
    "Programas de Saúde",
    "Educação Artística",
    "Ensino Religioso",
    "Educação Física",
)
DISCIPLINAS_EM_DIV: tuple[str, ...] = (
    "L.E.M. Inglês",
    "Literatura",
    "Redação e Expressão",
    "Filosofia",
    "Sociologia",
)
DISCIPLINAS_EF_1_4: tuple[str, ...] = (
    "Português",
    "Matemática",
    "Estudos Sociais",
    "Ciências e PS",
    "Programas de Saúde",
    "Educação Artística",
    "Ensino Religioso",
    "Educação Física",
    "Redação e Expressão",
)
DISCIPLINAS_EF_5_8_BNC: tuple[str, ...] = (
    "Português",
    "Matemática",
    "Geografia",
    "História",
    "Ciências Físicas e Biol",
    "Programas de Saúde",
    "Ciênc. Fís. Biol. e PS",
    "Educação Artística",
    "Ensino Religioso",
    "Educação Física",
)
DISCIPLINAS_EF_5_8_DIV: tuple[str, ...] = (
    "Redação",
    "L.E.M. Inglês",
    "Ed. Soc. e Desenvolv.",
    "Desenho",
)

# ---------------------------------------------------------------------------
# Utilitários de parsing e formatação
# ---------------------------------------------------------------------------


def _limpar_texto(valor: Any) -> str:
    """Normaliza valores vazios/ausentes para string vazia."""
    if valor is None:
        return ""
    texto = str(valor).strip()
    if texto.lower() in {"none", "nan", "-", "--"}:
        return ""
    return texto


def _para_float(texto: str) -> float | None:
    """Converte string numérica (com vírgula ou ponto) para float."""
    try:
        return float(texto.replace(",", "."))
    except (ValueError, AttributeError):
        return None


def _tempo_para_minutos(texto: str) -> int | None:
    """Converte 'HH:MM', 'H:MM' ou 'XhY' para minutos totais."""
    texto = texto.strip().lower()
    if not texto:
        return None

    if ":" in texto:
        partes = texto.split(":", maxsplit=1)
        horas = _para_float(partes[0])
        minutos = _para_float(partes[1])
        if horas is None or minutos is None:
            return None
        return int(round(horas * 60 + minutos))

    match = re.fullmatch(r"(\d+)\s*h\s*(\d+)?", texto)
    if match:
        horas = int(match.group(1))
        minutos = int(match.group(2) or 0)
        return horas * 60 + minutos

    return None


def _converter_carga_para_minutos(texto: str) -> int:
    """Carga horária: se tiver ':'/h, interpreta como tempo; senão, como horas."""
    minutos = _tempo_para_minutos(texto)
    if minutos is not None:
        return minutos

    numero = _para_float(texto)
    if numero is None:
        return 0
    # Carga horária numérica é em horas (ex.: 90 => 90h).
    return int(round(numero * 60))


def _converter_falta_para_minutos(texto: str) -> int:
    """Falta: se já estiver em horas, mantém; senão, 1 falta = 45 min."""
    minutos = _tempo_para_minutos(texto)
    if minutos is not None:
        return minutos

    numero = _para_float(texto)
    if numero is None:
        return 0
    return int(round(numero * MINUTOS_POR_FALTA))


def formatar_carga_horaria(valor: Any) -> str:
    """Formata carga horária como 'HH:MM' (ex.: 90 → '90:00')."""
    texto = _limpar_texto(valor)
    if not texto:
        return "--"
    minutos = _converter_carga_para_minutos(texto)
    horas, mins = divmod(minutos, 60)
    return f"{horas}:{mins:02d}"


def formatar_faltas(valor: Any) -> str:
    """Formata faltas como 'HH:MM' usando 1 falta = 45 minutos.

    Exemplos: 1 → '00:45'; 2 → '01:30'; 4 → '03:00'; 16 → '12:00'.
    Valores já em formato de hora (ex.: '02:15') são preservados.
    """
    texto = _limpar_texto(valor)
    if not texto:
        return "--"
    minutos = _converter_falta_para_minutos(texto)
    horas, mins = divmod(minutos, 60)
    return f"{horas:02d}:{mins:02d}"


def somar_cargas_horarias(valores: Iterable[Any]) -> str:
    """Soma cargas horárias e retorna sempre no formato 'HH:MM'.

    Retorna string vazia quando o total é zero, para que o chamador possa
    preencher com '--' conforme o template.
    """
    total_minutos = 0
    for valor in valores:
        texto = _limpar_texto(valor)
        if not texto:
            continue
        total_minutos += _converter_carga_para_minutos(texto)

    if total_minutos == 0:
        return ""

    horas, minutos = divmod(total_minutos, 60)
    return f"{horas}:{minutos:02d}"


# ---------------------------------------------------------------------------
# Escrita em células do DOCX
# ---------------------------------------------------------------------------


def escrever_celula_compacta(
    cell,
    texto: Any,
    tamanho_fonte: float = 8.5,
    preencher_vazio: bool = False,
) -> None:
    """Escreve texto em uma célula preservando o primeiro run e reduzindo fonte."""
    texto = _limpar_texto(texto)
    if not texto:
        if preencher_vazio:
            texto = "--"
        else:
            return

    # Textos com ':' são mais longos; reduz ligeiramente a fonte.
    fonte_final = tamanho_fonte - 0.5 if len(texto) >= 5 and ":" in texto else tamanho_fonte

    if cell.paragraphs:
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 0.95

        if p.runs:
            p.runs[0].text = texto
            p.runs[0].font.size = Pt(fonte_final)
            for run in p.runs[1:]:
                run.text = ""
        else:
            run = p.add_run(texto)
            run.font.size = Pt(fonte_final)
    else:
        cell.text = texto


def compactar_tabela(tabela, tamanho_fonte: float = 8.0) -> None:
    """Ajusta margens internas e espaçamento da tabela para caber no modelo."""
    tbl_pr = tabela._tbl.tblPr
    tbl_cell_mar = tbl_pr.find(qn("w:tblCellMar"))
    if tbl_cell_mar is not None:
        tbl_pr.remove(tbl_cell_mar)

    tbl_cell_mar = OxmlElement("w:tblCellMar")
    for lado, valor in (("left", "35"), ("right", "35"), ("top", "15"), ("bottom", "15")):
        node = OxmlElement(f"w:{lado}")
        node.set(qn("w:w"), valor)
        node.set(qn("w:type"), "dxa")
        tbl_cell_mar.append(node)
    tbl_pr.append(tbl_cell_mar)

    for row in tabela.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 0.95
                for run in p.runs:
                    run.font.size = Pt(tamanho_fonte)


def ajustar_largura_total(tabela) -> None:
    """Força a tabela a ocupar 100% da largura disponível."""
    tbl_pr = tabela._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is not None:
        tbl_pr.remove(tbl_w)

    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), "5000")
    tbl_w.set(qn("w:type"), "pct")
    tbl_pr.append(tbl_w)


# ---------------------------------------------------------------------------
# Substituição de placeholders preservando runs
# ---------------------------------------------------------------------------


def _substituir_texto_paragrafo(paragrafo, substituicoes: Sequence[tuple[str, str]]) -> None:
    """Substitui placeholders no parágrafo tentando preservar a formatação.

    A substituição é feita run a run. Se o placeholder estiver dividido entre
    runs, cai para `paragraph.text`, o que perde a formatação local — mas evita
    deixar o documento sem substituição.
    """
    for alvo, valor in substituicoes:
        if not valor or alvo not in paragrafo.text:
            continue

        substituido = False
        for run in paragrafo.runs:
            if alvo in run.text:
                run.text = run.text.replace(alvo, str(valor), 1)
                substituido = True
                break

        if not substituido:
            paragrafo.text = paragrafo.text.replace(alvo, str(valor), 1)


# ---------------------------------------------------------------------------
# Preenchimento das tabelas
# ---------------------------------------------------------------------------


def preencher_tabela_notas(
    tabela,
    df: pd.DataFrame,
    series_cols: Sequence[str],
    df_resumo: pd.DataFrame,
    tamanho_fonte: float = 8.5,
    bnc_lista: Sequence[str] | None = None,
    div_lista: Sequence[str] | None = None,
) -> None:
    """Preenche notas, C.H. e faltas de uma tabela de histórico."""
    ajustar_largura_total(tabela)
    compactar_tabela(tabela, tamanho_fonte)

    # Localiza a primeira coluna "Nota" no cabeçalho.
    col_inicio = 2
    for r_idx in range(min(4, len(tabela.rows))):
        for c_idx, cell in enumerate(tabela.rows[r_idx].cells):
            if cell.text.strip().lower() == "nota":
                col_inicio = c_idx
                break
        else:
            continue
        break
    else:
        col_inicio = 2

    # Identifica colunas de faltas verticalmente mescladas.
    colunas_faltas_mescladas: set[int] = set()
    for idx_s in range(len(series_cols)):
        c_falta = col_inicio + idx_s * 3 + 2
        if len(tabela.rows) > 6 and c_falta < len(tabela.rows[4].cells) and c_falta < len(
            tabela.rows[5].cells
        ):
            if tabela.rows[4].cells[c_falta]._tc is tabela.rows[5].cells[c_falta]._tc:
                colunas_faltas_mescladas.add(c_falta)

    # Indexa disciplinas por bloco.
    mapa_bnc: dict[str, pd.Series] = {}
    mapa_div: dict[str, pd.Series] = {}
    for _, row in df.iterrows():
        disciplina = str(row.get("disciplina", "")).strip().lower()
        bloco = str(row.get("bloco", "")).strip().lower()
        if not disciplina:
            continue
        if "div" in bloco:
            mapa_div[disciplina] = row
        else:
            mapa_bnc[disciplina] = row

    bloco_atual = "bnc"
    subtotal_count = 0

    for row in tabela.rows:
        texto_linha = " ".join(c.text.strip() for c in row.cells[:col_inicio]).lower()

        if "parte diversificada" in texto_linha:
            bloco_atual = "div"

        # Nome da disciplina na linha.
        nome_celula = ""
        for idx in range(col_inicio):
            txt = row.cells[idx].text.strip()
            if txt and txt not in {
                "Base Nacional Comum",
                "Parte Diversificada",
                "Componente Curricular",
                "Conteúdos Específicos",
            }:
                nome_celula = txt
                break

        chave = nome_celula.lower()

        # ---- Linhas de subtotal -------------------------------------------------
        if "subtotal em horas" in chave:
            subtotal_count += 1
            for idx_s, serie in enumerate(series_cols):
                c_ch = col_inicio + idx_s * 3 + 1
                if subtotal_count == 1 and bnc_lista:
                    valores = [
                        r.get(f"ch_{serie}", "")
                        for _, r in df.iterrows()
                        if str(r.get("disciplina", "")).strip() in bnc_lista
                        and "div" not in str(r.get("bloco", "")).lower()
                    ]
                    escrever_celula_compacta(
                        row.cells[c_ch],
                        somar_cargas_horarias(valores),
                        tamanho_fonte,
                        preencher_vazio=True,
                    )
                elif subtotal_count == 2 and div_lista:
                    valores = [
                        r.get(f"ch_{serie}", "")
                        for _, r in df.iterrows()
                        if str(r.get("disciplina", "")).strip() in div_lista
                        or "div" in str(r.get("bloco", "")).lower()
                    ]
                    escrever_celula_compacta(
                        row.cells[c_ch],
                        somar_cargas_horarias(valores),
                        tamanho_fonte,
                        preencher_vazio=True,
                    )
            continue

        # ---- Total da carga horária --------------------------------------------
        if "total da carga horária" in chave or "total carga horária" in chave:
            for idx_s, serie in enumerate(series_cols):
                c_nota = col_inicio + idx_s * 3
                valores = [r.get(f"ch_{serie}", "") for _, r in df.iterrows()]
                total_str = somar_cargas_horarias(valores)
                if not total_str and idx_s < len(df_resumo):
                    total_str = formatar_carga_horaria(
                        df_resumo.iloc[idx_s].get("carga_horaria_total", "")
                    )
                escrever_celula_compacta(
                    row.cells[c_nota], total_str, tamanho_fonte, preencher_vazio=True
                )
            continue

        # ---- Dias letivos, mínimo, resultado ------------------------------------
        if "dias letivos" in chave:
            for idx_s in range(min(len(series_cols), len(df_resumo))):
                c_nota = col_inicio + idx_s * 3
                escrever_celula_compacta(
                    row.cells[c_nota],
                    df_resumo.iloc[idx_s].get("dias_letivos", ""),
                    tamanho_fonte,
                    preencher_vazio=True,
                )
            continue

        if "mínimo para promoção" in chave:
            for idx_s in range(min(len(series_cols), len(df_resumo))):
                c_nota = col_inicio + idx_s * 3
                escrever_celula_compacta(
                    row.cells[c_nota],
                    df_resumo.iloc[idx_s].get("minimo_promocao", ""),
                    tamanho_fonte,
                    preencher_vazio=True,
                )
            continue

        if "resultado final" in chave:
            for idx_s in range(min(len(series_cols), len(df_resumo))):
                c_nota = col_inicio + idx_s * 3
                escrever_celula_compacta(
                    row.cells[c_nota],
                    df_resumo.iloc[idx_s].get("resultado_final", ""),
                    tamanho_fonte,
                    preencher_vazio=True,
                )
            continue

        # ---- Cabeçalhos / linhas que não são disciplinas ------------------------
        if (
            not chave
            or chave in {"nota", "c.h.", "faltas", "aproveitamento global"}
            or "histórico escolar" in chave
            or "série" in chave
        ):
            continue

        # Escolhe o mapa de disciplinas conforme o bloco atual.
        mapa_alvo = mapa_div if bloco_atual == "div" else mapa_bnc

        # Se a disciplina está no bloco DIV mas só existe no BNC, usa BNC.
        if chave not in mapa_alvo and bloco_atual == "div" and chave in mapa_bnc and chave != "l.e.m. inglês":
            mapa_alvo = mapa_bnc

        dados_linha = mapa_alvo.get(chave, {})
        col_idx = col_inicio

        for idx_s, serie in enumerate(series_cols):
            for offset, campo in enumerate((f"nota_{serie}", f"ch_{serie}", f"faltas_{serie}")):
                if col_idx >= len(row.cells):
                    break

                # Coluna de faltas mesclada: escreve frequência uma única vez.
                if offset == 2 and col_idx in colunas_faltas_mescladas:
                    if idx_s < len(df_resumo):
                        freq = str(df_resumo.iloc[idx_s].get("frequencia", "")).strip()
                        if freq:
                            escrever_celula_compacta(
                                row.cells[col_idx],
                                f"Frequência: {freq}",
                                tamanho_fonte,
                            )
                else:
                    valor = dados_linha.get(campo, "") if hasattr(dados_linha, "get") else ""

                    # Conversões solicitadas:
                    if offset == 1:      # C.H. individual -> "90:00"
                        valor = formatar_carga_horaria(valor)
                    elif offset == 2:    # Faltas -> "00:45", "01:30", etc.
                        valor = formatar_faltas(valor)

                    escrever_celula_compacta(
                        row.cells[col_idx],
                        valor,
                        tamanho_fonte,
                        preencher_vazio=True,
                    )

                col_idx += 1


def preencher_tabela_estudos(tabela, df_est: pd.DataFrame, tamanho_fonte: float = 8.0) -> None:
    """Preenche a tabela de estabelecimentos anteriores."""
    ajustar_largura_total(tabela)
    compactar_tabela(tabela, tamanho_fonte)

    for i, (_, row) in enumerate(df_est.iterrows()):
        if i + 1 >= len(tabela.rows):
            break
        cells = tabela.rows[i + 1].cells
        escrever_celula_compacta(cells[1], row.get("ano", ""), tamanho_fonte, preencher_vazio=True)
        escrever_celula_compacta(cells[2], row.get("escola", ""), tamanho_fonte, preencher_vazio=True)
        escrever_celula_compacta(
            cells[3], row.get("municipio", ""), tamanho_fonte, preencher_vazio=True
        )
        escrever_celula_compacta(cells[4], row.get("uf", ""), tamanho_fonte, preencher_vazio=True)


# ---------------------------------------------------------------------------
# Geração do DOCX
# ---------------------------------------------------------------------------


def preencher_docx(
    dados_aluno: dict[str, Any],
    df_em: pd.DataFrame,
    df_ef14: pd.DataFrame,
    df_ef58: pd.DataFrame,
    df_est_em: pd.DataFrame,
    df_est_ef: pd.DataFrame,
    df_res_em: pd.DataFrame,
    df_res_ef: pd.DataFrame,
    obs_em: str,
    obs_ef: str,
) -> io.BytesIO:
    """Carrega o template e retorna o DOCX preenchido em memória."""
    if not MODELO_PATH.exists():
        raise FileNotFoundError(f"Arquivo '{MODELO_PATH}' não encontrado.")

    doc = Document(str(MODELO_PATH))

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
            _substituir_texto_paragrafo(p, substituicoes)

        elif p.text.strip().startswith("Observações:"):
            if obs_preenchidas == 0 and obs_em:
                p.text = f"Observações: {obs_em}"
            elif obs_preenchidas == 1 and obs_ef:
                p.text = f"Observações: {obs_ef}"
            obs_preenchidas += 1

    for tabela in doc.tables:
        cabecalho = " ".join(
            c.text.strip() for r in tabela.rows[:3] for c in r.cells
        )

        if "Histórico Escolar – Ensino Médio" in cabecalho or "Componente Curricular" in cabecalho:
            preencher_tabela_notas(
                tabela,
                df_em,
                ("1", "2", "3"),
                df_res_em,
                tamanho_fonte=8.5,
                bnc_lista=DISCIPLINAS_EM_BNC,
                div_lista=DISCIPLINAS_EM_DIV,
            )

        elif "Histórico Escolar – Ensino Fundamental" in cabecalho and "1ª Série" in cabecalho:
            preencher_tabela_notas(
                tabela,
                df_ef14,
                ("1", "2", "3", "4"),
                df_res_ef.iloc[:4],
                tamanho_fonte=7.5,
            )

        elif "Histórico Escolar – Ensino Fundamental" in cabecalho and "5ª Série" in cabecalho:
            preencher_tabela_notas(
                tabela,
                df_ef58,
                ("5", "6", "7", "8"),
                df_res_ef.iloc[4:8],
                tamanho_fonte=7.5,
            )

        elif "Estabelecimento" in cabecalho and len(tabela.rows) <= 5:
            preencher_tabela_estudos(tabela, df_est_em, tamanho_fonte=8.0)

        elif "Estabelecimento" in cabecalho and len(tabela.rows) >= 8:
            preencher_tabela_estudos(tabela, df_est_ef, tamanho_fonte=7.5)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# ---------------------------------------------------------------------------
# Validação de upload
# ---------------------------------------------------------------------------


def validar_arquivo(arquivo) -> str | None:
    """Retorna mensagem de erro ou None se o arquivo for válido."""
    nome = arquivo.name.lower()
    extensao = Path(nome).suffix

    if extensao not in EXTENSOES_PERMITIDAS:
        return f"Extensão não permitida: '{extensao}'."

    if arquivo.size > MAX_UPLOAD_MB * 1024 * 1024:
        return f"Arquivo '{arquivo.name}' excede o limite de {MAX_UPLOAD_MB} MB."

    if arquivo.size == 0:
        return f"Arquivo '{arquivo.name}' está vazio."

    return None


def sanitizar_nome_arquivo(nome: str) -> str:
    """Remove caracteres inseguros do nome do arquivo de saída."""
    nome = re.sub(r"[^\w\s-]", "", nome, flags=re.UNICODE)
    nome = re.sub(r"\s+", "_", nome).strip("_")
    return nome or "Aluno"


# ---------------------------------------------------------------------------
# Prompt e chamada à IA
# ---------------------------------------------------------------------------


def construir_prompt() -> str:
    """Monta o prompt de extração com o schema JSON esperado."""
    lista = lambda itens: json.dumps(list(itens), ensure_ascii=False)  # noqa: E731

    return f"""Você é um especialista em registros escolares de Minas Gerais
(Colégio Tiradentes da PMMG - Lavras/MG). Analise todas as páginas/imagens
enviadas deste histórico escolar e consolide os dados em um único JSON estrito.

REGRAS DE LEITURA:
1. Extraia TODAS as notas, cargas horárias (C.H.) e faltas de cada disciplina
   por série.
2. Separe corretamente o campo "bloco": use "BNC" para Base Nacional Comum e
   "DIV" para Parte Diversificada.
   - No Ensino Médio, a Parte Diversificada inclui: {lista(DISCIPLINAS_EM_DIV)}
     (se Inglês estiver na Parte Diversificada, marque bloco="DIV" e NÃO repita
     em BNC).
   - No Ensino Fundamental (5ª a 8ª), a Parte Diversificada inclui:
     {lista(DISCIPLINAS_EF_5_8_DIV)}.
3. Extraia também, para cada série, os dados de fechamento: dias_letivos
   (ex.: 200, 180), minimo_promocao (ex.: 60, 50), resultado_final
   (ex.: APROVADO), frequencia (ex.: 94,3%) e carga_horaria_total (caso a série
   não tenha notas detalhadas, como 1ª a 4ª série).
4. Padronize os nomes das disciplinas para baterem EXATAMENTE com:
   - EM BNC: {lista(DISCIPLINAS_EM_BNC)}
   - EM DIV: {lista(DISCIPLINAS_EM_DIV)}
   - EF 1-4: {lista(DISCIPLINAS_EF_1_4)}
   - EF 5-8 BNC: {lista(DISCIPLINAS_EF_5_8_BNC)}
   - EF 5-8 DIV: {lista(DISCIPLINAS_EF_5_8_DIV)}

Retorne APENAS um JSON válido com esta estrutura exata:
{{
  "aluno": {{
    "nome": "", "naturalidade": "", "estado_nat": "", "sexo": "",
    "dia_nasc": "", "mes_nasc": "", "ano_nasc": "", "pai": "", "mae": "",
    "rg": "", "orgao_exp": "", "uf_rg": "", "ano_conclusao": ""
  }},
  "ensino_medio": [
    {{"bloco": "BNC", "disciplina": "Língua Portuguesa",
      "nota_1": "", "ch_1": "", "faltas_1": "",
      "nota_2": "", "ch_2": "", "faltas_2": "",
      "nota_3": "", "ch_3": "", "faltas_3": ""}}
  ],
  "fundamental_1_4": [
    {{"bloco": "BNC", "disciplina": "Português",
      "nota_1": "", "ch_1": "", "faltas_1": "",
      "nota_2": "", "ch_2": "", "faltas_2": "",
      "nota_3": "", "ch_3": "", "faltas_3": "",
      "nota_4": "", "ch_4": "", "faltas_4": ""}}
  ],
  "fundamental_5_8": [
    {{"bloco": "BNC", "disciplina": "Português",
      "nota_5": "", "ch_5": "", "faltas_5": "",
      "nota_6": "", "ch_6": "", "faltas_6": "",
      "nota_7": "", "ch_7": "", "faltas_7": "",
      "nota_8": "", "ch_8": "", "faltas_8": ""}}
  ],
  "resumo_em": [
    {{"serie": "1ª", "dias_letivos": "200", "minimo_promocao": "60",
      "resultado_final": "APROVADO", "frequencia": "",
      "carga_horaria_total": ""}},
    {{"serie": "2ª", "dias_letivos": "200", "minimo_promocao": "60",
      "resultado_final": "APROVADO", "frequencia": "",
      "carga_horaria_total": ""}},
    {{"serie": "3ª", "dias_letivos": "200", "minimo_promocao": "60",
      "resultado_final": "APROVADO", "frequencia": "",
      "carga_horaria_total": ""}}
  ],
  "resumo_ef": [
    {{"serie": "1ª", "dias_letivos": "", "minimo_promocao": "",
      "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
    {{"serie": "2ª", "dias_letivos": "", "minimo_promocao": "",
      "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
    {{"serie": "3ª", "dias_letivos": "", "minimo_promocao": "",
      "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
    {{"serie": "4ª", "dias_letivos": "", "minimo_promocao": "",
      "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
    {{"serie": "5ª", "dias_letivos": "", "minimo_promocao": "",
      "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
    {{"serie": "6ª", "dias_letivos": "", "minimo_promocao": "",
      "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
    {{"serie": "7ª", "dias_letivos": "", "minimo_promocao": "",
      "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}},
    {{"serie": "8ª", "dias_letivos": "", "minimo_promocao": "",
      "resultado_final": "", "frequencia": "", "carga_horaria_total": ""}}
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


def chamar_gemini(api_key: str, conteudos: list[Any]) -> dict[str, Any]:
    """Chama o Gemini com retry e retorna o JSON decodificado.

    - Usa a API v1beta (compatível com aliases e modelos GA atuais).
    - Percorre MODELOS_GEMINI em ordem, tentando até 2 vezes cada um.
    - Em caso de falha, registra qual modelo falhou para facilitar o diagnóstico.
    """
    client = genai.Client(
        api_key=api_key,
        http_options={"api_version": API_VERSION},
    )

    erros_por_modelo: list[str] = []

    for modelo in MODELOS_GEMINI:
        for tentativa in range(2):
            try:
                response = client.models.generate_content(
                    model=modelo,
                    contents=conteudos,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        temperature=0.0,
                    ),
                )
                return json.loads(response.text)
            except Exception as erro:  # noqa: BLE001 — retry de API
                erros_por_modelo.append(f"[{modelo} tentativa {tentativa + 1}] {erro}")
                time.sleep(min(2**tentativa, 8))

    resumo = "; ".join(erros_por_modelo)
    raise RuntimeError(
        "Falha ao consultar o Gemini em todos os modelos disponíveis. "
        f"Detalhes: {resumo}"
    )


# ---------------------------------------------------------------------------
# App Streamlit
# ---------------------------------------------------------------------------


def main() -> None:
    st.set_page_config(page_title="Transcritor de Históricos - CTPM", layout="wide")
    st.title("📄 Transcritor Inteligente de Históricos Escolares")
    st.markdown(
        "Faça o upload do histórico antigo (Fotos JPG/PNG frente e verso, PDF ou DOCX), "
        "revise os dados na tela e baixe o modelo oficial preenchido."
    )

    with st.sidebar:
        st.header("🔑 Configuração")
        api_key = st.secrets.get("GEMINI_API_KEY", "")
        if not api_key:
            api_key = st.text_input("Cole sua Chave de API do Gemini:", type="password")
        st.info(
            "Dica: Os subtotais, totais de carga horária e '--' nos campos vazios "
            "são preenchidos automaticamente."
        )

    arquivos = st.file_uploader(
        "1️⃣ Envie o Histórico Escolar (Fotos JPG/PNG frente e verso, PDF ou DOCX)",
        type=["pdf", "docx", "jpg", "jpeg", "png"],
        accept_multiple_files=True,
    )

    if arquivos:
        erros = [msg for arq in arquivos if (msg := validar_arquivo(arq))]
        if erros:
            for msg in erros:
                st.error(f"❌ {msg}")
            return

        if not api_key:
            st.warning(
                "⚠️ Por favor, insira sua Chave de API do Gemini na barra lateral "
                "esquerda para iniciar a leitura."
            )
        elif st.button("🔍 Ler e Extrair Dados do Histórico", type="primary"):
            with st.spinner(
                "A IA está analisando as imagens/documentos e organizando "
                "todas as notas e totais..."
            ):
                try:
                    conteudos: list[Any] = []
                    for arq in arquivos:
                        nome = arq.name.lower()
                        extensao = Path(nome).suffix

                        if extensao == ".pdf":
                            conteudos.append(
                                types.Part.from_bytes(
                                    data=arq.getvalue(),
                                    mime_type="application/pdf",
                                )
                            )
                        elif extensao in {".jpg", ".jpeg", ".png"}:
                            conteudos.append(
                                types.Part.from_bytes(
                                    data=arq.getvalue(),
                                    mime_type=MIME_POR_EXTENSAO[extensao],
                                )
                            )
                        elif extensao == ".docx":
                            doc_in = Document(io.BytesIO(arq.getvalue()))
                            texto_docx = "\n".join(p.text for p in doc_in.paragraphs)
                            for t in doc_in.tables:
                                for r in t.rows:
                                    texto_docx += "\n" + " | ".join(
                                        c.text.strip() for c in r.cells
                                    )
                            conteudos.append(types.Part.from_text(text=texto_docx))

                    conteudos.append(types.Part.from_text(text=construir_prompt()))
                    dados = chamar_gemini(api_key, conteudos)
                    st.session_state["dados_extraidos"] = dados
                    st.success(
                        "✅ Leitura concluída! Confira e edite os campos abaixo "
                        "antes de gerar o arquivo final."
                    )
                except Exception as erro:  # noqa: BLE001 — feedback ao usuário
                    st.error(f"Erro ao processar os arquivos: {erro}")

    if "dados_extraidos" not in st.session_state:
        return

    dados = st.session_state["dados_extraidos"]

    # ------------------------------------------------------------------ Dados pessoais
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
        aluno["ano_conclusao"] = st.text_input(
            "Ano de Conclusão", aluno.get("ano_conclusao", "")
        )

    # ------------------------------------------------------------------ Edição
    st.subheader("3️⃣ Conferência e Edição das Notas e Fechamentos")
    aba1, aba2, aba3, aba4, aba5 = st.tabs(
        [
            "📘 Ensino Médio (1ª a 3ª)",
            "📗 Fundamental (1ª a 4ª)",
            "📙 Fundamental (5ª a 8ª)",
            "📊 Totais, Dias Letivos e Resultado",
            "🏫 Escolas Anteriores e Obs.",
        ]
    )

    with aba1:
        df_em = pd.DataFrame(dados.get("ensino_medio", []))
        df_em_editado = st.data_editor(df_em, num_rows="dynamic", use_container_width=True)

    with aba2:
        df_ef14 = pd.DataFrame(dados.get("fundamental_1_4", []))
        df_ef14_editado = st.data_editor(
            df_ef14, num_rows="dynamic", use_container_width=True
        )

    with aba3:
        df_ef58 = pd.DataFrame(dados.get("fundamental_5_8", []))
        df_ef58_editado = st.data_editor(
            df_ef58, num_rows="dynamic", use_container_width=True
        )

    with aba4:
        st.info(
            "Os subtotais e totais das disciplinas preenchidas são somados "
            "automaticamente. Preencha 'carga_horaria_total' apenas nas séries "
            "sem notas detalhadas (ex.: 2ª a 4ª série)."
        )
        st.markdown("**Fechamento - Ensino Médio**")
        df_res_em_editado = st.data_editor(
            pd.DataFrame(dados.get("resumo_em", [])), use_container_width=True
        )
        st.markdown("**Fechamento - Ensino Fundamental**")
        df_res_ef_editado = st.data_editor(
            pd.DataFrame(dados.get("resumo_ef", [])), use_container_width=True
        )

    with aba5:
        st.markdown("**Escolas Anteriores - Ensino Médio**")
        df_est_em_editado = st.data_editor(
            pd.DataFrame(dados.get("estudos_em", [])), use_container_width=True
        )
        obs_em_editada = st.text_area("Observações (Ensino Médio)", dados.get("obs_em", ""))

        st.markdown("**Escolas Anteriores - Ensino Fundamental**")
        df_est_ef_editado = st.data_editor(
            pd.DataFrame(dados.get("estudos_ef", [])), use_container_width=True
        )
        obs_ef_editada = st.text_area(
            "Observações (Ensino Fundamental)", dados.get("obs_ef", "")
        )

    st.divider()

    if st.button("📄 Gerar Histórico no Modelo Padrão (.docx)", type="primary"):
        try:
            arquivo_final = preencher_docx(
                aluno,
                df_em_editado,
                df_ef14_editado,
                df_ef58_editado,
                df_est_em_editado,
                df_est_ef_editado,
                df_res_em_editado,
                df_res_ef_editado,
                obs_em_editada,
                obs_ef_editada,
            )
            nome_saida = f"Historico_{sanitizar_nome_arquivo(aluno.get('nome', 'Aluno'))}.docx"
            st.download_button(
                label="⬇️ Clique aqui para baixar o arquivo Word pronto",
                data=arquivo_final,
                file_name=nome_saida,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        except FileNotFoundError:
            st.error(
                "❌ Arquivo 'modelo.docx' não encontrado. Certifique-se de que ele "
                "está no mesmo diretório do app."
            )
        except Exception as erro:  # noqa: BLE001 — feedback ao usuário
            st.error(f"Erro ao gerar o documento: {erro}")


if __name__ == "__main__":
    main()
