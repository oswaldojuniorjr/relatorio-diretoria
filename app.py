# Código estruturado em blocos para inclusão de links pdf, links planilhas, sites e power bi.

import matplotlib
matplotlib.use("Agg")  # Garante renderização em servidor sem interface gráfica
import matplotlib.pyplot as plt
import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import pandas as pd
import requests
import pdfplumber
import subprocess
from datetime import datetime
import re
import tempfile
import os
import io
import zipfile  # Permite abrir e extrair arquivos .zip diretamente em memória
import numpy as np  # Auxilia no posicionamento das barras agrupadas no gráfico
import unicodedata  # Normaliza acentos para comparações seguras de texto (ex: NÚCLEO -> NUCLEO)
import gc  # Libera memória RAM explicitamente após processar bases pesadas
import time  # Mede o tempo total de execução com alta precisão


# Desativa magic commands para impedir qualquer exibição acidental de "None" na interface
try:
    st.config.set_option("runner.magicEnabled", False)
except Exception:
    pass

# ==============================================================================
# BLOCO 1: CONFIGURAÇÃO INICIAL E CACHE DO NAVEGADOR
# ==============================================================================
st.set_page_config(page_title="Gerador Modular de Relatórios ANS", layout="centered")

@st.cache_resource
def instalar_navegador():
    """Instala o Chromium apenas uma vez para acelerar execuções futuras."""
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

ANO_ATUAL = datetime.now().year
MESES_LISTA = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
ANOS_LISTA = [str(a) for a in range(2024, ANO_ATUAL+1)]

# ==============================================================================
# BLOCO 2: CATÁLOGO DECLARATIVO DE FONTES E PÁGINAS DO RELATÓRIO
# ==============================================================================
# Cada item desta lista representa uma seção/página no PDF final.
# Tipos suportados:
#   - "powerbi"     : Navega no Power BI, aplica regras de filtros e tira print.
#   - "site_print"  : Abre uma URL comum, fecha avisos e tira print da tela/área.
#   - "pdf_texto"   : Baixa um PDF público, extrai textos filtrados e formata parágrafos.
#   - "tabela_dados": Lê um Excel (.xlsx) ou CSV público, filtra e desenha tabela.

# Painel NIP
URL_PAINEL_NIP = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

# Painel IGR
URL_PAINEL_IGR = "https://app.powerbi.com/view?r=eyJrIjoiYmJjOTgwYjUtYWU2YS00MTgzLWFmYzMtNjA0MTJhNDdjYWEzIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

# Painel TIR
URL_PAINEL_TIR = "https://app.powerbi.com/view?r=eyJrIjoiNTEwMjc4MWItNjVlMi00NmI2LWEzMTUtYWY4Njc3YTRmOTk2IiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

# Painel DIOPE
URL_PAINEL_DIOPE = "https://app.powerbi.com/view?r=eyJrIjoiM2EyNGY3OGItNWZmYy00ZTJkLWI5YjAtMWU3OTFlZWNmNTYxIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

# URL_PDF_1 = "https://www.gov.br/ans/pt-br/acesso-a-informacao/transparencia-e-prestacao-de-contas/prestacao-de-contas/Relatorio_anual_de_gestao__RAG_2025_r07.pdf"

URL_NIP_PDA_2023 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2023.csv"
URL_NIP_PDA_2024 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2024.csv"
URL_NIP_PDA_2025 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2025.csv"
URL_NIP_PDA_2026 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2026.csv"

# PDA - DEMONSTRAÇÕES CONTÁBEIS
URL_CONTABEIS_2025 = "https://dadosabertos.ans.gov.br/FTP/PDA/demonstracoes_contabeis/2025/4T2025.zip"
URL_CONTABEIS_2026 = "https://dadosabertos.ans.gov.br/FTP/PDA/demonstracoes_contabeis/2026/3T2026.zip"

# ARQUIVO LOCAL - CARREGADO NO GITHUB, PASTA DADOS
ARQUIVO_LOCAL_1 = "dados/dados_relatorio_local_csv.zip"




CATALOGO_RELATORIO = [
    # --- ITEM 1: ATIVO E FUNCIONANDO (PAINEL 1 - PÁG. 3) ---
    {
        "id": "p1_pag3",
        "tipo": "powerbi",
        "nome_menu": "Painel 1 - Pág. 3: Demandas NIP - Visão por UF",
        "titulo_pdf": "Demandas NIP - Visao por UF",
        "rotulo_fonte": "Painel NIP - ANS (Visao por UF)",  # Texto curto clicável no rodapé
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_NIP,
            "pagina": 3,
            "modo_rapido": True,
            "regra_operadora": "padrao_busca_texto",
            "regra_periodo": "arvore_ano_mes",
            "params_periodo": {
                "cliques_selecionar_tudo": 2,
                "ano_aberto_padrao": ANO_ATUAL,
                "idx_dropdown_periodo": 2
            },
            "filtros_extras": []
        }
    },

    # --- ITEM 2: ATIVO E FUNCIONANDO (PAINEL 1 - PÁG. 4) ---
    {
        "id": "p1_pag4",
        "tipo": "powerbi",
        "nome_menu": "Painel 1 - Pág. 4: Histórico - Quantitativo de Demandas NIP",
        "titulo_pdf": "Historico - Quantitativo de Demandas NIP",
        "rotulo_fonte": "Painel NIP - ANS (Historico Quantitativo)",  # Texto curto clicável no rodapé
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_NIP,
            "pagina": 4,
            "modo_rapido": True,
            "regra_operadora": "padrao_busca_texto",
            "regra_periodo": "arvore_ano_mes",
            "params_periodo": {
                "cliques_selecionar_tudo": 2,
                "ano_aberto_padrao": 2023,
                "idx_dropdown_periodo": 1
            },
            "filtros_extras": []
        }
    },

    # --- ITEM 3: PAINEL 1 - PÁG. 6 (2 PRINTS: VISÃO GERAL + TABELA TEMA/SUBTEMA) ---
    {
        "id": "p1_pag6",
        "tipo": "powerbi",
        "nome_menu": "Painel 1 - Pág. 6: Visão por Operadora",
        "titulo_pdf": "Visao por Operadora - Demandas x Beneficiarios",
        "rotulo_fonte": "Painel NIP - ANS (Visao por Operadora)",  # Texto curto clicável no rodapé
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_NIP,
            "pagina": 6,
            "modo_rapido": True,
            "regra_operadora": "padrao_busca_texto",
            "regra_periodo": "arvore_ano_mes",
            "params_periodo": {
                "cliques_selecionar_tudo": 1,
                "ano_aberto_padrao": None,
                "idx_dropdown_periodo": 4
            },
            "filtros_extras": [],
            "capturas_extras": [
                {
                    "id_sufixo": "tema_subtema",
                    "titulo_pdf": "Visao por Operadora - Qtd e % de Demandas NIP por Tema e Subtema",
                    "acao": "tabela_tema_subtema_pag6"
                }
            ]
        }
    },

       
 # --- ITEM 4: TABELA 4.15 DO RELATÓRIO ANUAL DE GESTÃO (PDF PÚBLICO) ---
 #   {
 #       "id": "rag_2025_tab_4_15",
 #       "tipo": "pdf_tabela",
 #       "nome_menu": "RAG 2025 (PDF) - Tabela 4.15: Demandas de Reclamação (2019-2025)",
 #       "titulo_pdf": "Demandas de Reclamacao Cadastradas - Setor (2019-2025)",
 #       "rotulo_fonte": "Relatorio Anual de Gestao ANS 2025 (PDF)"
 #       "ativo_por_padrao": False,
 #       "config": {
 #           "url": URL_PDF_1,
 #           "pagina": 125,               # Página do arquivo PDF onde está a Tabela 4.15
 #           "indice_tabela": 0,          # Primeira tabela da página 125
 #           "texto_intro": "Abaixo, temos o total de demandas de reclamação cadastradas."
 #       }
 #   },
    
    # --- ITEM 5: ESTATÍSTICAS DE DEMANDAS NIP (DADOS ABERTOS CSV ANS) ---
    # (Nota: Os links dos CSVs consultados são montados dinamicamente por ano no Motor 6)
    {
        "id": "csv_nip_estatisticas",
        "tipo": "csv_estatisticas_nip",
        "nome_menu": "Dados Abertos ANS (CSV): Estatísticas NIP (Faixa Etária e Sexo)",
        "titulo_pdf": "Estatisticas de Demandas NIP - Perfil dos Beneficiarios",
        "rotulo_fonte": "Dados Abertos ANS - PDA NIP",  # Prefixo usado com cada ano consultado
        "ativo_por_padrao": True,
        "config": {
            "urls_por_ano": {
                "2023": URL_NIP_PDA_2023,
                "2024": URL_NIP_PDA_2024,
                "2025": URL_NIP_PDA_2025,
                "2026": URL_NIP_PDA_2026,
            }
        }
    },

    # --- ITEM 6: PAINEL 3 (IGR) - PÁG. 7 (2 PRINTS: MÉDICO-HOSPITALAR + ODONTOLÓGICO) ---
    {
        "id": "p3_pag7",
        "tipo": "powerbi",
        "nome_menu": "Painel 3 (IGR) - Pág. 7: Visão por Operadora (Médico-Hospitalar e Odontológico)",
        "titulo_pdf": "IGR - Segmento Medico Hospitalar",
        "rotulo_fonte": "Painel IGR - ANS (Visao por Operadora)",  # Texto curto clicável no rodapé
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_IGR,
            "pagina": 7,
            "modo_rapido": True,
            "regra_operadora": "padrao_busca_texto",
            "regra_periodo": "arvore_ano_mes",
            "params_periodo": {
                "cliques_selecionar_tudo": 2,
                "ano_aberto_padrao": None,
                "idx_dropdown_periodo": 2,
                "sempre_marcar_meses": True
            },
            "filtros_extras": [],
            "capturas_extras": [
                {
                    "id_sufixo": "odontologico",
                    "titulo_pdf": "IGR - Segmento Exclusivamente Odontologico",
                    "acao": "selecionar_cobertura_odontologica_igr"
                }
            ]
        }
    },

    # --- ITEM 7: PAINEL 4 (TIR) - PÁG. 7 (VISÃO POR OPERADORA) ---
    {
        "id": "p4_pag7_tir",
        "tipo": "powerbi",
        "nome_menu": "Painel 4 (TIR) - Pág. 7: Visão por Operadora",
        "titulo_pdf": "Taxa de Intermediacao Resolvida (TIR) - Visao por Operadora",
        "rotulo_fonte": "Painel TIR - ANS (Visao por Operadora)",  # Texto curto clicável no rodapé
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_TIR,
            "pagina": 7,
            "modo_rapido": True,
            "regra_operadora": "padrao_busca_texto",
            "regra_periodo": "arvore_ano_mes",
            "params_periodo": {
                "cliques_selecionar_tudo": 2,
                "ano_aberto_padrao": None,
                "idx_dropdown_periodo": 2,
                "sempre_marcar_meses": True
            },
            "filtros_extras": []
        }
    },

     # --- ITEM 8: PAINEL 2 - PÁGINA 23 (INDICADORES DE RESULTADO) ---
    {
        "id": "p2_pag23",
        "tipo": "powerbi",
        "nome_menu": "Painel 2 - Pág. 23: Indicadores de Resultado (Margem de Lucro Líquido)",
        "titulo_pdf": "Indicadores de Resultado - Margem de Lucro Liquido",
        "rotulo_fonte": "Painel DIOPE - ANS (Indicadores de Resultado)",  # Texto curto clicável no rodapé
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_DIOPE,
            "pagina": 23,
            "modo_rapido": True,
            "regra_operadora": "desmarcar_tudo_e_buscar",
            "regra_periodo": None,
            "filtros_extras": []
        }
    },

    # --- ITEM 9: DEMONSTRAÇÕES CONTÁBEIS DIOPS (ARQUIVOS ZIP DADOS ABERTOS ANS) ---
    # (Nota: Os links dos ZIPs consultados são montados dinamicamente por trimestre no Motor 7)
    {
        "id": "diops_contabil_zip",
        "tipo": "zip_contabil_ans",
        "nome_menu": "Dados Abertos ANS (ZIP): Demonstrações Contábeis (4T2025 e 3T2026)",
        "titulo_pdf": "Demonstracoes Contabeis (DIOPS) - Receitas e Despesas",
        "rotulo_fonte": "Dados Abertos ANS - DIOPS",  # Prefixo usado com cada trimestre consultado
        "ativo_por_padrao": True,
        "config": {
            "fontes_zip": [
                {"periodo": "4T2025", "url": URL_CONTABEIS_2025},
                {"periodo": "3T2026", "url": URL_CONTABEIS_2026},
            ],
            "rubricas": [
                {"nome": "Contraprestacao", "contas": ["31", "321"], "eh_base_receita": True},
                {"nome": "Despesa Assistencial", "contas": ["41"], "eh_sinistralidade": True},
                {"nome": "Despesa Administrativa", "contas": ["46"], "eh_desp_admin": True},
                {"nome": "Despesa de Comercializacao", "contas": ["43"]},
                {"nome": "Multas Administrativas", "contas": ["466"], "eh_multas": True, "casas_pct": 2},
                {
                    "nome": "Despesas Judiciais",
                    "rotulo_contas": "411.....7\n+ 4413.9.4",
                    "padroes_regex": [r"^411\d{5}7$", r"^4413\d9\d4$"],
                    "eh_judiciais": True,
                    "casas_pct": 2,
                },
            ]
        }
    },

    # --- ITEM 10: PROCESSOS SANCIONADORES / MULTAS (BASE LOCAL CSV ZIP) ---
    {
        "id": "base_local_multas_zip",
        "tipo": "zip_local_multas",
        "nome_menu": "Base Interna (ZIP): Processos Sancionadores e Multas",
        "titulo_pdf": "Processos Sancionadores e Multas ANS - Historico da Operadora",
        "rotulo_fonte": "Dados Internos",  # Texto fixo exibido no rodapé (sem link externo)
        "ativo_por_padrao": True,
        "config": {
            "caminho_arquivo": ARQUIVO_LOCAL_1,
            "separador": ";",
            "colunas_necessarias": [
                "CD_OPERADORA",
                "NU_DEMANDA",
                "ANO_DEMANDA",
                "ANO_AUTO",
                "DE_TIPO_PENALIDADE",
                "ANO_DEC",
                "VL_MULTA",
            ],
        },
    },
    
    # ==========================================================================
    # MODELOS PRONTOS PARA EXPANSÃO FUTURA (DESCOMENTE E PREENCHA QUANDO QUISER)
    # ==========================================================================

    # --- MODELO A: NOVO PAINEL POWER BI COM FILTRO EXTRA ---
    # {
    #     "id": "p2_pag1",
    #     "tipo": "powerbi",
    #     "nome_menu": "Painel 2 - Pág. 1: Garantia de Atendimento",
    #     "titulo_pdf": "Garantia de Atendimento - Indicadores",
    #     "ativo_por_padrao": False,
    #     "config": {
    #         "url": "https://powerbi.com",
    #         "pagina": 1,
    #         "regra_operadora": "padrao_busca_texto",
    #         "regra_periodo": "arvore_ano_mes", # ou "lista_simples" (criada na Parte 2)
    #         "params_periodo": {
    #             "tem_selecionar_tudo": True,
    #             "ano_aberto_padrao": None,
    #             "idx_dropdown_periodo": 1
    #         },
    #         "filtros_extras": [
    #             {"regra": "dropdown_simples", "titulo_slicer": "Porte", "valor": "Grande"}
    #         ]
    #     }
    # },

    # --- MODELO B: PRINT DE UM SITE EXTERNO (EX: PORTAL ANS) ---
    # {
    #     "id": "site_ans_1",
    #     "tipo": "site_print",
    #     "nome_menu": "Site ANS: Dados Cadastrais Públicos",
    #     "titulo_pdf": "Consulta Cadastral - Portal ANS",
    #     "ativo_por_padrao": False,
    #     "config": {
    #         "url": "https://www.gov.br",
    #         "seletor_recorte": None, # Ex: "div.conteudo-principal" para recortar só uma área
    #         "espera_ms": 3000
    #     }
    # },

    # --- MODELO C: LEITURA E EXTRAÇÃO DE TEXTO DE UM PDF PÚBLICO ---
    # {
    #     "id": "pdf_externo_1",
    #     "tipo": "pdf_texto",
    #     "nome_menu": "PDF Público: Nota Técnica / Boletim",
    #     "titulo_pdf": "Resumo Extraido de Boletim PDF",
    #     "ativo_por_padrao": False,
    #     "config": {
    #         "url": "https://exemplo.com",
    #         "paginas":,           # Páginas do PDF externo a serem lidas (None = todas)
    #         "filtrar_por_registro": True # Se True, extrai apenas parágrafos que citam a operadora
    #     }
    # },

    # --- MODELO D: TABELA DE PLANILHA EXCEL OU CSV PÚBLICO ---
    # {
    #     "id": "excel_externo_1",
    #     "tipo": "tabela_dados",
    #     "nome_menu": "Planilha Pública: Dados Econômico-Financeiros",
    #     "titulo_pdf": "Indicadores Financeiros (Base Publica)",
    #     "ativo_por_padrao": False,
    #     "config": {
    #         "url": "https://exemplo.com", # Aceita .xlsx ou .csv
    #         "aba_excel": 0,                                     # Nome ou índice da aba (se Excel)
    #         "coluna_operadora": "REGISTRO_ANS",                 # Nome da coluna para filtrar operadora
    #         "colunas_exibir": ["COMPETENCIA", "RECEITA", "DESPESA", "RESULTADO"],
    #         "max_linhas": 25
    #     }
    # }
]

# ==============================================================================
# BLOCO 3: INTERFACE DO USUÁRIO (STREAMLIT)
# ==============================================================================
st.title("Gerador Modular de Relatórios ANS")

registro = st.text_input("Registro ANS:", value="326305")
# usar_periodo_padrao = st.checkbox("Manter o período padrão dos painéis (não alterar datas)", value=False)
usar_periodo_padrao = False

col_ini1, col_ini2, col_fim1, col_fim2 = st.columns(4)
with col_ini1:
    mes_ini = st.selectbox("Mês Inicial:", MESES_LISTA, index=0, disabled=usar_periodo_padrao)
with col_ini2:
    ano_ini = st.selectbox("Ano Inicial:", ANOS_LISTA, index=len(ANOS_LISTA)-1, disabled=usar_periodo_padrao)
with col_fim1:
    mes_fim = st.selectbox("Mês Final:", MESES_LISTA, index=10, disabled=usar_periodo_padrao)
with col_fim2:
    ano_fim = st.selectbox("Ano Final:", ANOS_LISTA, index=len(ANOS_LISTA)-1, disabled=usar_periodo_padrao)

st.subheader("Selecione os blocos para compor o PDF:")
itens_selecionados = []
for item in CATALOGO_RELATORIO:
    if st.checkbox(item["nome_menu"], value=item["ativo_por_padrao"], key=item["id"]):
        itens_selecionados.append(item)

def gerar_plano_datas(m_ini, a_ini, m_fim, a_fim):
    """Mapeia cada ano do intervalo selecionado aos seus respectivos meses."""
    idx_ini = MESES_LISTA.index(m_ini) + 1
    idx_fim = MESES_LISTA.index(m_fim) + 1
    y_ini, y_fim = int(a_ini), int(a_fim)

    if (y_ini, idx_ini) > (y_fim, idx_fim):
        y_ini, idx_ini, y_fim, idx_fim = y_fim, idx_fim, y_ini, idx_ini

    plano = {}
    for y in range(y_ini, y_fim + 1):
        m_start = idx_ini if y == y_ini else 1
        m_end = idx_fim if y == y_fim else 12
        plano[str(y)] = [MESES_LISTA[m - 1] for m in range(m_start, m_end + 1)]
    return plano

# ==============================================================================
# BLOCO 4: REGRAS MODULARES DO POWER BI
# ==============================================================================

# ------------------------------------------------------------------------------
# 4.1 REGRAS DE SELEÇÃO DE OPERADORA
# ------------------------------------------------------------------------------

def _operadora_confirmada_no_slicer(slicer_operadora, termo_busca, clicou_na_lista=False):
    """
    Confere se o filtro 'Operadora' saiu de 'Todos' após o clique.
    Se o clique no item filtrado já ocorreu na lista aberta, basta o slicer
    não estar em 'Todos' (evita falsos positivos quando o Power BI abrevia o nome).
    """
    try:
        rest = slicer_operadora.locator("div.slicer-restatement").first
        if not rest.is_visible():
            return clicou_na_lista
        txt = re.sub(r"\s+", " ", rest.inner_text() or "").strip().lower()
        if not txt or txt in ("todos", "all"):
            return False

        # Se acabamos de clicar no item filtrado da lista aberta e o filtro saiu de 'Todos', está confirmado
        if clicou_na_lista:
            return True

        # Checagem pré-clique (para reaproveitar seleção existente no mesmo painel)
        if txt in ("seleções múltiplas", "selecoes multiplas"):
            return False
        termo_limpo = termo_busca.strip().lower()
        termo_dig = re.sub(r"\D", "", termo_limpo).lstrip("0")
        txt_dig = re.sub(r"\D", "", txt).lstrip("0")
        if termo_dig and termo_dig in txt_dig:
            return True
        return termo_limpo in txt
    except Exception:
        return clicou_na_lista

def regra_op_padrao_busca_texto(page, termo_busca, config):
    """
    Abre o slicer 'Operadora', aguarda a caixa de pesquisa e o item filtrado aparecerem
    de verdade no DOM (espera inteligente), clica e confere se o filtro aplicou.
    """
    rapido = config.get("modo_rapido", False)
    titulo_slicer = config.get("titulo_slicer_operadora", "Operadora")
    termo_limpo = termo_busca.strip()

    # Tenta até 2 vezes caso a CPU compartilhada da nuvem engasgue na 1ª tentativa
    for tentativa in range(2):
        slicer_operadora = page.locator("div.slicer-container", has_text=re.compile(titulo_slicer, re.I)).first

        # Garante que o dropdown da operadora esteja visível antes de clicar
        try:
            if slicer_operadora.count() > 0:
                slicer_operadora.wait_for(state="visible", timeout=8000)
                dropdown = slicer_operadora.locator("div.slicer-dropdown-menu").first
            else:
                dropdown = page.locator("div.slicer-dropdown-menu").nth(0)
                dropdown.wait_for(state="visible", timeout=8000)
        except Exception:
            page.wait_for_timeout(1500)
            dropdown = page.locator("div.slicer-dropdown-menu").nth(0)

        # Se já estiver selecionado corretamente de uma etapa anterior no mesmo painel, evita retrabalho
        if slicer_operadora.count() > 0 and _operadora_confirmada_no_slicer(slicer_operadora, termo_limpo):
            return True

        dropdown.click()

        # Espera inteligente: aguarda a caixa de busca ficar visível (sem depender de relógio fixo)
        caixa_busca = page.locator("input.searchInput:visible").first
        try:
            caixa_busca.wait_for(state="visible", timeout=6000)
            caixa_busca.click()
            caixa_busca.fill("")
            caixa_busca.fill(termo_limpo)
        except Exception:
            page.keyboard.type(termo_limpo, delay=30)

        # Espera inteligente: aguarda o item contendo o registro/nome aparecer na lista filtrada
        item_filtrado = page.locator("div.slicerItemContainer:visible", has_text=termo_limpo).first
        clicou_item = False
        try:
            item_filtrado.wait_for(state="visible", timeout=8000)
            page.wait_for_timeout(150)  # Pequena estabilização do DOM antes do clique
            item_filtrado.click()
            clicou_item = True
        except Exception:
            # Fallback controlado: só usa teclado se houver algum item visível diferente de 'Selecionar tudo'
            itens_visiveis = page.locator("div.slicerItemContainer:visible")
            if itens_visiveis.count() > 0:
                primeiro_txt = (itens_visiveis.first.inner_text() or "").strip().lower()
                if "selecionar tudo" not in primeiro_txt and "select all" not in primeiro_txt:
                    itens_visiveis.first.click()
                    clicou_item = True

        page.wait_for_timeout(250 if rapido else 450)

        # Fecha o popup clicando na área neutra superior
        page.mouse.click(680, 25)
        page.wait_for_timeout(600 if rapido else 1000)

        # Conferência pós-clique: confirma se clicou no item e o slicer saiu de 'Todos'
        if clicou_item and (slicer_operadora.count() == 0 or _operadora_confirmada_no_slicer(slicer_operadora, termo_limpo, clicou_na_lista=True)):
            espera_pos_op = 700 if (rapido and config.get("regra_periodo")) else 2200
            page.wait_for_timeout(espera_pos_op)
            return True
 
        # Se falhou na 1ª tentativa, aguarda 1s para o Power BI estabilizar antes da 2ª tentativa
        if tentativa == 0:
            page.wait_for_timeout(1200)

    # Se já estava selecionada antes do loop (retorno antecipado no topo), também retorna True
    return False


def regra_op_desmarcar_tudo_e_buscar(page, termo_busca, config):
    """
    Regra específica do Painel 2 (DIOPE): abre a caixa 'Operadora', aguarda o botão
    'Selecionar tudo' e o campo de pesquisa aparecerem no DOM, filtra a operadora,
    marca o resultado e valida se o texto da caixa mudou de 'Todos'.
    """
    # Se for código numérico com zeros à esquerda (ex: '005711'), converte para '5711'
    termo_painel2 = termo_busca.strip().lstrip("0") if termo_busca.strip().isdigit() else termo_busca.strip()

    for tentativa in range(2):
        # 1. Localiza o título 'Operadora' visível e abre o dropdown logo abaixo dele
        titulo_op = page.get_by_text("Operadora", exact=True).locator("visible=true").first
        try:
            titulo_op.wait_for(state="visible", timeout=8000)
        except Exception:
            page.wait_for_timeout(1500)

        box_titulo = titulo_op.bounding_box() if titulo_op.is_visible() else None
        if box_titulo:
            x_caixa = box_titulo["x"] + (box_titulo["width"] / 2)
            y_caixa = box_titulo["y"] + box_titulo["height"] + 22
            page.mouse.click(x_caixa, y_caixa)
        else:
            # Fallback por coordenada relativa na viewport 1366x768 (3º filtro da barra)
            page.mouse.click(555, 195)

        # 2. Aguarda o texto 'Selecionar tudo' ficar visível e clica para desmarcar tudo
        btn_sel_tudo = page.get_by_text(
            re.compile(r"^\s*(Selecionar tudo|Select all)\s*$", re.I)
        ).locator("visible=true").first
        try:
            btn_sel_tudo.wait_for(state="visible", timeout=6000)
            btn_sel_tudo.click()
            page.wait_for_timeout(800)
        except Exception:
            page.wait_for_timeout(1000)

        # 3. Aguarda o campo de pesquisa visível e preenche o registro/nome da operadora
        campo_pesquisa = page.locator(
            "input[placeholder*='Pesquisar']:visible, input[placeholder*='Search']:visible, input.searchInput:visible"
        ).first
        try:
            campo_pesquisa.wait_for(state="visible", timeout=6000)
            campo_pesquisa.click()
            campo_pesquisa.fill("")
            campo_pesquisa.fill(termo_painel2)
        except Exception:
            page.keyboard.press("Shift+Tab")
            page.keyboard.type(termo_painel2, delay=40)

        # 4. Aguarda a lista filtrar o item desejado antes de marcar
        item_op = page.locator("div.slicerItemContainer:visible", has_text=termo_painel2).first
        clicou_item = False
        try:
            item_op.wait_for(state="visible", timeout=8000)
            page.wait_for_timeout(150)
            item_op.click()
            clicou_item = True
        except Exception:
            # Fallback por teclado caso o visual do DIOPE use listbox customizado
            page.wait_for_timeout(1200)
            page.keyboard.press("ArrowDown")
            page.wait_for_timeout(250)
            page.keyboard.press("Space")

        page.wait_for_timeout(600)

        # 5. Fecha o dropdown clicando na área neutra à esquerda
        page.mouse.click(50, 250)
        page.wait_for_timeout(2500)

        # 6. Conferência pós-clique: aceita se clicou no item filtrado OU se o texto aparece na barra
        confirmado = page.get_by_text(re.compile(re.escape(termo_painel2), re.I)).locator("visible=true").first
        if clicou_item or confirmado.is_visible():
            page.wait_for_timeout(1000)
            return True

        if tentativa == 0:
            page.wait_for_timeout(1200)

    return False


REGRAS_OPERADORA = {
    "padrao_busca_texto": regra_op_padrao_busca_texto,
    "desmarcar_tudo_e_buscar": regra_op_desmarcar_tudo_e_buscar,
}


# ------------------------------------------------------------------------------
# 4.2 UTILITÁRIOS DE ROLAGEM DO DROPDOWN DE PERÍODO
# ------------------------------------------------------------------------------
def obter_geometria_popup(page):
    """Calcula o centro e o limite inferior da janela suspensa aberta."""
    popup = page.locator("div.slicer-dropdown-popup:visible").first
    box = popup.bounding_box() if popup.is_visible() else None
    if box:
        return box["x"] + (box["width"] / 2), box["y"] + (box["height"] / 2), box["y"] + box["height"] - 25
    return 400, 320, 450

def rolar_ate_item(page, regex_texto, lista_x, lista_y, passo_y=50, max_tentativas=45, pegar_ultimo=False):
    """Rola suavemente dentro do popup até o item ficar visível na tela."""
    alvo = page.locator("div.slicerItemContainer:visible", has_text=regex_texto)
    item = alvo.last if pegar_ultimo else alvo.first

    for _ in range(max_tentativas):
        if item.is_visible():
            return item
        page.mouse.move(lista_x, lista_y)
        page.mouse.wheel(0, passo_y)
        page.wait_for_timeout(120)
        item = alvo.last if pegar_ultimo else alvo.first
    return item

# ------------------------------------------------------------------------------
# 4.3 REGRAS DE SELEÇÃO DE PERÍODO E FILTROS EXTRAS
# ------------------------------------------------------------------------------

def regra_periodo_arvore_ano_mes(page, plano_datas, params):
    rapido = params.get("modo_rapido", False)
    qtd_cliques_sel_tudo = params.get("cliques_selecionar_tudo", 2)
    ano_aberto = params.get("ano_aberto_padrao", None)
    idx_fallback = params.get("idx_dropdown_periodo", 1)
    # Quando True (ex: Painel IGR/TIR), expande sempre a setinha do ano e marca os meses um a um
    sempre_marcar_meses = params.get("sempre_marcar_meses", False)

    slicer_periodo = page.locator("div.slicer-container", has_text=re.compile("Período desejado|Período|Competência", re.I)).first
    if slicer_periodo.is_visible():
        dropdown_alvo = slicer_periodo.locator("div.slicer-dropdown-menu").first
    else:
        dropdown_alvo = page.locator("div.slicer-dropdown-menu").nth(idx_fallback)

    dropdown_alvo.click()
    page.wait_for_timeout(600 if rapido else 1000)

    # Executa exatamente a quantidade de cliques configurada (0, 1 ou 2)
    for _ in range(qtd_cliques_sel_tudo):
        sel_tudo = page.locator("div.slicerItemContainer:visible", has_text=re.compile("Selecionar tudo|Select all", re.I)).first
        if sel_tudo.is_visible():
            cb = sel_tudo.locator("div.slicerCheckbox").first
            (cb if cb.is_visible() else sel_tudo).click()
            page.wait_for_timeout(650 if rapido else 1200)

    lista_x, lista_y, limite_inf = obter_geometria_popup(page)

    def centralizar_se_na_borda(item):
        box_it = item.bounding_box()
        if box_it and box_it["y"] > limite_inf:
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 50)
            page.wait_for_timeout(150)

    # Só força rolagem para o topo no modo padrão (no modo rápido o menu já abre no topo)
    if not rapido:
        page.mouse.move(lista_x, lista_y)
        for _ in range(15):
            page.mouse.wheel(0, -300)
        page.wait_for_timeout(250)

    # Recolhe árvore de ano histórico que já vem aberta por padrão (ex: 2023 na Pág. 4)
    if ano_aberto and ano_aberto != ANO_ATUAL:
        item_aberto = rolar_ate_item(page, re.compile(f"^{ano_aberto}$"), lista_x, lista_y, max_tentativas=30)
        if item_aberto.is_visible():
            centralizar_se_na_borda(item_aberto)
            seta_recolher = item_aberto.locator("div.expandCollapse, span.glyphicon-chevron-down, i.glyphicon-chevron-down").first
            if seta_recolher.is_visible():
                seta_recolher.click()
            else:
                box_ab = item_aberto.bounding_box()
                if box_ab:
                    page.mouse.click(box_ab["x"] + 8, box_ab["y"] + box_ab["height"] / 2)
            page.wait_for_timeout(500)
        ano_aberto = None

    # Percorre os anos em ordem cronológica descendo continuamente
    for ano in sorted(plano_datas.keys(), key=int):
        lista_meses = plano_datas[ano]
        este_ano_ja_esta_aberto = (ano_aberto is not None and int(ano) == int(ano_aberto))
        eh_ano_completo = (len(lista_meses) == 12) and (not sempre_marcar_meses)

        item_ano_row = rolar_ate_item(page, re.compile(f"^{ano}$"), lista_x, lista_y, max_tentativas=50)
        if not item_ano_row.is_visible():
            continue

        centralizar_se_na_borda(item_ano_row)

        if eh_ano_completo:
            cb_ano = item_ano_row.locator("div.slicerCheckbox").first
            (cb_ano if cb_ano.is_visible() else item_ano_row).click()
            page.wait_for_timeout(300 if rapido else 400)
            continue

        if not este_ano_ja_esta_aberto:
            seta_expandir = item_ano_row.locator("div.expandCollapse, span.glyphicon-chevron-right, i.glyphicon-chevron-right").first
            if seta_expandir.is_visible():
                seta_expandir.click()
            else:
                box_a = item_ano_row.bounding_box()
                if box_a:
                    page.mouse.click(box_a["x"] + 8, box_a["y"] + box_a["height"] / 2)
            page.wait_for_timeout(450 if rapido else 700)

        for mes in lista_meses:
            item_mes_row = rolar_ate_item(page, re.compile(f"^{mes}$", re.I), lista_x, lista_y, passo_y=45, max_tentativas=30, pegar_ultimo=True)
            if item_mes_row.is_visible():
                centralizar_se_na_borda(item_mes_row)
                cb_mes = item_mes_row.locator("div.slicerCheckbox").first
                (cb_mes if cb_mes.is_visible() else item_mes_row).click()
                page.wait_for_timeout(200 if rapido else 300)

        # No modo rápido, não precisa perder tempo recolhendo a setinha antes de fechar o popup
        if not este_ano_ja_esta_aberto and not rapido:
            item_ano_aberto = rolar_ate_item(page, re.compile(f"^{ano}$"), lista_x, lista_y, passo_y=-80, max_tentativas=10)
            if item_ano_aberto.is_visible():
                seta_recolher = item_ano_aberto.locator("div.expandCollapse, span.glyphicon-chevron-down, i.glyphicon-chevron-down").first
                if seta_recolher.is_visible():
                    seta_recolher.click()
                    page.wait_for_timeout(350)

    page.mouse.click(680, 25)
    page.wait_for_timeout(2200 if rapido else 3000)

def regra_periodo_lista_simples(page, plano_datas, params):
    """Modelo para painéis onde o período é apenas uma lista plana (ex: 2024, 2025)."""
    titulo = params.get("titulo_slicer", "Ano")
    slicer = page.locator("div.slicer-container", has_text=re.compile(titulo, re.I)).first
    if slicer.is_visible():
        slicer.locator("div.slicer-dropdown-menu").first.click()
        page.wait_for_timeout(800)
        for ano in plano_datas.keys():
            item = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
            if item.is_visible():
                item.click()
                page.wait_for_timeout(300)
        page.mouse.click(680, 25)
        page.wait_for_timeout(2000)

REGRAS_PERIODO = {
    "arvore_ano_mes": regra_periodo_arvore_ano_mes,
    "lista_simples": regra_periodo_lista_simples,
}

def regra_filtro_dropdown_simples(page, filtro_cfg):
    """Abre um slicer extra pelo título informado e clica no valor desejado."""
    slicer = page.locator("div.slicer-container", has_text=re.compile(filtro_cfg["titulo_slicer"], re.I)).first
    if slicer.is_visible():
        slicer.locator("div.slicer-dropdown-menu").first.click()
        page.wait_for_timeout(800)
        item = page.locator("div.slicerItemContainer:visible", has_text=re.compile(filtro_cfg["valor"], re.I)).first
        if item.is_visible():
            item.click()
            page.wait_for_timeout(400)
        page.mouse.click(680, 25)
        page.wait_for_timeout(2000)

REGRAS_FILTROS_EXTRAS = {
    "dropdown_simples": regra_filtro_dropdown_simples,
}

# ==============================================================================
# BLOCO 5: MOTORES ESPECIALISTAS DE EXTRAÇÃO
# ==============================================================================

def ir_para_pagina_pbi(page, pagina_atual, pagina_destino, rapido=False):
    """Avança ou retrocede páginas dentro de um painel Power BI."""
    diferenca = pagina_destino - pagina_atual
    if diferenca == 0:
        return

    seletor = (
        "i.glyphicon-chevron-right, button[aria-label*='Next'], button[aria-label*='Próxima']"
        if diferenca > 0
        else "i.glyphicon-chevron-left, button[aria-label*='Previous'], button[aria-label*='Anterior']"
    )

    pausa_clique = 450 if rapido else 1000
    pausa_final = 1000 if rapido else 1500

    for _ in range(abs(diferenca)):
        seta = page.locator(seletor).first
        if seta.is_visible():
            seta.click()
        else:
            page.mouse.click(746 if diferenca > 0 else 620, 748)
        page.wait_for_timeout(pausa_clique)
    page.wait_for_timeout(pausa_final)


# ------------------------------------------------------------------------------
# MOTOR 1: POWER BI
# ------------------------------------------------------------------------------

def capturar_texto_powerbi(page, limite_itens=16):
    """Lê rótulos, aria-labels e valores dos cartões do Power BI sem OCR/API."""
    ruido = {
        "selecionar tudo", "select all", "todos", "all", "pesquisar", "search",
        "limpar seleções", "clear selections", "microsoft power bi",
        "seleções múltiplas", "visualize em tabela",
    }
    try:
        brutos = page.evaluate("""() => {
            const out = [];
            const sels = [
                'div.cardItemContainer',
                'svg.card',
                'visual-modern [aria-label]',
                'div.visualWrapper [aria-label]',
                'text.value',
                'text.label',
                'div.pivotTableCellWrap'
            ];
            for (const s of sels) {
                for (const el of document.querySelectorAll(s)) {
                    const txt = (el.getAttribute('aria-label') || el.innerText || el.textContent || '').trim();
                    if (txt) out.push(txt);
                }
            }
            return out;
        }""")
    except Exception:
        return []

    vistos = set()
    limpos = []
    for txt in brutos:
        t = re.sub(r"\s+", " ", str(txt)).strip()
        if not t or len(t) < 2 or len(t) > 90:
            continue
        chave = t.lower()
        if chave in ruido or chave in vistos:
            continue
        if any(ch.isdigit() for ch in t):
            vistos.add(chave)
            limpos.append(t)
        if len(limpos) >= limite_itens:
            break
    return limpos

def capturar_dados_executivo_powerbi(page, id_bloco):
    """
    Extrai do DOM HTML/SVG do Power BI os dados estruturados para o Relatório Executivo
    (sem OCR, sem bibliotecas extras e sem impactar o PDF completo):
    - nome_operadora: texto selecionado no slicer de Operadora.
    - cartoes: lista ordenada [(valor, rotulo), ...] da esquerda para a direita.
    - top_subtemas: Top 3 subtemas [(nome, qtd, pct), ...] da matriz expandida (Pág. 4).
    """
    try:
        bruto = page.evaluate("""() => {
            // 1. Tenta ler o nome completo da operadora no slicer
            let nomeOp = '';
            for (const sc of document.querySelectorAll('div.slicer-container')) {
                const txt = (sc.innerText || '').trim();
                if (/operadora/i.test(txt)) {
                    const rest = sc.querySelector('div.slicer-restatement');
                    if (rest && rest.innerText) {
                        nomeOp = rest.innerText.trim();
                        break;
                    }
                }
            }

            // 2. Captura todos os cartões visuais ordenados por posição (topo -> esquerda)
            const cartoesBrutos = [];
            const cardEls = document.querySelectorAll('svg.card, div.cardItemContainer, visual-modern[data-visual-type="card"], visual-modern[data-visual-type="multiRowCard"]');
            for (const el of cardEls) {
                const rect = el.getBoundingClientRect();
                if (rect.width <= 0 || rect.height <= 0) continue;

                // Tenta separar pares (valor, rotulo) dentro de multiRowCard ou card simples
                const textos = [];
                for (const node of el.querySelectorAll('text.value, text.label, div.cardTitle, div.caption, tspan, [aria-label]')) {
                    const aria = (node.getAttribute('aria-label') || '').trim();
                    const t = (aria || node.textContent || '').replace(/\\s+/g, ' ').trim();
                    if (t && !textos.includes(t)) textos.push(t);
                }
                const fallback = (el.textContent || '').replace(/\\s+/g, ' ').trim();
                cartoesBrutos.push({
                    x: Math.round(rect.left),
                    y: Math.round(rect.top),
                    textos: textos.length ? textos : (fallback ? [fallback] : [])
                });
            }
            // Ordena por faixa vertical (tolerância de 35px) e depois da esquerda para a direita
            cartoesBrutos.sort((a, b) => (Math.abs(a.y - b.y) > 35 ? a.y - b.y : a.x - b.x));

            // 3. Captura células de tabela/matriz (ex: Tema/Subtema na Pág. 4)
            const linhasTabela = [];
            for (const row of document.querySelectorAll('div[role="row"], div.pivotTableRow')) {
                const cels = Array.from(row.querySelectorAll('[role="gridcell"], [role="rowheader"], div.pivotTableCellWrap'))
                    .map(c => (c.innerText || c.textContent || '').replace(/\\s+/g, ' ').trim())
                    .filter(Boolean);
                if (cels.length >= 2) linhasTabela.push(cels);
            }

            return { nomeOp, cartoesBrutos, linhasTabela };
        }""")
    except Exception:
        return {"nome_operadora": "", "cartoes": [], "top_subtemas": []}

    # --- Pós-processamento limpo em Python ---
    nome_op = re.sub(r"\s+", " ", str(bruto.get("nomeOp", ""))).strip()
    if nome_op.lower() in ("todos", "all", "seleções múltiplas", "selecoes multiplas"):
        nome_op = ""


    # Extrai pares (valor, rotulo) dos cartões capturados, ignorando status ('Ativa', 'Situação da OPS', '-')
    status_ignorar = {
        "ativa", "inativa", "situacao da ops", "situação da ops",
        "situacao da operadora", "situação da operadora", "-", "--"
    }
    cartoes_limpos = []
    vistos_card = set()

    for c in bruto.get("cartoesBrutos", []):
        txts = [re.sub(r"\s+", " ", t).strip() for t in c.get("textos", []) if t.strip()]
        if not txts:
            continue

        # Ignora blocos que contêm apenas status cadastral sem números ('Ativa' / 'Situação da OPS')
        tem_digito_bloco = any(any(ch.isdigit() for ch in t) for t in txts)
        if not tem_digito_bloco and any(t.lower().strip() in status_ignorar for t in txts):
            continue

        for t in txts:
            t_low = t.lower().strip()
            if t in vistos_card or len(t) > 110 or t_low in status_ignorar:
                continue
            vistos_card.add(t)

            # Separa valor principal do rótulo descritivo (ex: "23.373 Qtd Total" -> ("23.373", "Qtd Total"))
            m_val = re.match(r"^([+-]?\d[\d\.,]*%?)\s+(.+)$", t)
            if m_val:
                cartoes_limpos.append((m_val.group(1).strip(), m_val.group(2).strip()))
            elif len(txts) >= 2 and re.match(r"^[+-]?\d[\d\.,]*%?$", txts[0]):
                rot = next((r for r in txts[1:] if not re.match(r"^[+-]?\d[\d\.,]*%?$", r)), "")
                cartoes_limpos.append((txts[0], rot))
            else:
                cartoes_limpos.append((t, ""))
    

    # Extrai os Top 3 subtemas (ignorando grupos principais e linha TOTAL)
    grupos_ignorar = {"cobertura", "contratos e regulamentos", "mensalidades e reajustes", "total", "tema/subtema"}
    top_subtemas = []
    vistos_sub = set()
    for row in bruto.get("linhasTabela", []):
        nome_item = re.sub(r"^[+-]\s*", "", str(row[0])).strip()
        chave_sub = nome_item.lower()
        if not nome_item or chave_sub in grupos_ignorar or chave_sub in vistos_sub:
            continue
        # Procura colunas numéricas (Qtd e %)
        nums = [cel for cel in row[1:] if any(ch.isdigit() for ch in cel)]
        if len(nums) >= 2:
            vistos_sub.add(chave_sub)
            top_subtemas.append((nome_item, nums[0], nums[1]))
        if len(top_subtemas) >= 3:
            break

    return {
        "nome_operadora": nome_op,
        "cartoes": cartoes_limpos,
        "top_subtemas": top_subtemas,
    }

def executar_captura_extra_pbi(page, cap_cfg, item, termo_op, periodo_lido, pasta_temp):
    """Executa interações pós-filtro e tira um print adicional (ex: Modo de Foco ou Cobertura IGR)."""
    acao = cap_cfg.get("acao")
    caminho_extra = os.path.join(pasta_temp, f"{item['id']}_{cap_cfg.get('id_sufixo', 'extra')}.png")

    # ==========================================================================
    # AÇÃO 1: PAINEL 1 (PÁG. 6) - MATRIZ DE TEMA/SUBTEMA EM MODO DE FOCO
    # ==========================================================================
    if acao == "tabela_tema_subtema_pag6":
        slicers = page.locator("div.slicer-container:visible")
        px, py = 1138, 178

        if slicers.count() > 0:
            ultimo_slicer = slicers.nth(slicers.count() - 1)
            box_s = ultimo_slicer.bounding_box()
            if box_s:
                px = box_s["x"] + box_s["width"] + 28
                py = box_s["y"] + (box_s["height"] * 0.62)

        def mudou_para_tabela():
            return page.locator(
                "div.visualContainer:visible",
                has_text=re.compile(r"por tema e subtema", re.I)
            ).first.is_visible()

        page.mouse.move(px, py)
        page.wait_for_timeout(300)
        page.mouse.click(px, py)
        page.wait_for_timeout(2200)

        if not mudou_para_tabela():
            page.keyboard.down("Control")
            page.mouse.click(px, py)
            page.keyboard.up("Control")
            page.wait_for_timeout(2200)

        if not mudou_para_tabela():
            page.evaluate("""([x, y]) => {
                const el = document.elementFromPoint(x, y);
                if (!el) return;
                for (const tipo of ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click']) {
                    el.dispatchEvent(new MouseEvent(tipo, {
                        bubbles: true, cancelable: true, view: window, clientX: x, clientY: y, button: 0
                    }));
                }
            }""", [px, py])
            page.wait_for_timeout(2500)

        # 2. Localiza a matriz "por tema e subtema" e ordena pela coluna "%"
        visual_tabela = page.locator(
            "div.visualContainer:visible",
            has_text=re.compile(r"por tema e subtema", re.I)
        ).first

        if visual_tabela.is_visible():
            cab_pct = visual_tabela.locator(
                "div.pivotTableCellWrap, [role='columnheader']",
                has_text=re.compile(r"^\s*%\s*$")
            ).first
            if cab_pct.is_visible():
                cab_pct.click()
            else:
                box_v = visual_tabela.bounding_box()
                if box_v:
                    page.mouse.click(box_v["x"] + box_v["width"] - 24, box_v["y"] + 46)
            page.wait_for_timeout(2000)

            # 3. Abre o "Modo de foco" da matriz
            box_v = visual_tabela.bounding_box()
            if box_v:
                page.mouse.move(box_v["x"] + box_v["width"] / 2, box_v["y"] + 12)
                page.wait_for_timeout(500)

            btn_foco = page.locator(
                "button[aria-label*='foco' i]:visible, button[title*='foco' i]:visible, [data-testid*='focus-mode']:visible"
            ).first

            if btn_foco.is_visible():
                btn_foco.click()
            elif box_v:
                # Posição exata do ícone "Modo de foco" no canto superior direito do visual
                page.mouse.click(box_v["x"] + box_v["width"] - 36, box_v["y"] + 12)

            page.wait_for_timeout(2500)
            page.mouse.move(10, 10)
            page.wait_for_timeout(300)

            # 4. Recorta SOMENTE o corpo da tabela no Modo de Foco
            tabela_foco = page.locator("div.pivotTableContainer:visible").first
            if tabela_foco.is_visible():
                box_t = tabela_foco.bounding_box()
                if box_t:
                    largura_util = min(box_t["width"], 450)
                    page.screenshot(
                        path=caminho_extra,
                        clip={
                            "x": box_t["x"],
                            "y": box_t["y"],
                            "width": largura_util,
                            "height": box_t["height"]
                        }
                    )
                else:
                    tabela_foco.screenshot(path=caminho_extra)
            else:
                page.screenshot(
                    path=caminho_extra,
                    clip={"x": 45, "y": 158, "width": 440, "height": 545}
                )
        else:
            page.screenshot(path=caminho_extra, full_page=True)

    # ==========================================================================
    # AÇÃO 2: PAINEL 3 IGR (PÁG. 7) - SEGMENTO EXCLUSIVAMENTE ODONTOLÓGICO
    # ==========================================================================
    elif acao == "selecionar_cobertura_odontologica_igr":
        # 1. Localiza o slicer 'Cobertura assistencial' (2º filtro da barra superior) e abre o dropdown
        slicer_cob = page.locator(
            "div.slicer-container",
            has_text=re.compile(r"Cobertura assistencial", re.I)
        ).first

        if slicer_cob.is_visible():
            slicer_cob.locator("div.slicer-dropdown-menu").first.click()
        else:
            # Fallback pelo índice do 2º dropdown visível na página
            page.locator("div.slicer-dropdown-menu").nth(1).click()
        page.wait_for_timeout(1200)

        # 2. Localiza e seleciona a opção 'Exclusivamente odontológica' (seleção única)
        opcao_odonto = page.locator(
            "div.slicerItemContainer:visible",
            has_text=re.compile(r"Exclusivamente odontol", re.I)
        ).first

        if opcao_odonto.is_visible():
            opcao_odonto.click()
        else:
            # Fallback seguro: só clica se o texto estiver realmente visível
            texto_odonto = page.get_by_text(re.compile(r"Exclusivamente odontol", re.I)).locator("visible=true").first
            if texto_odonto.is_visible():
                texto_odonto.click()
        page.wait_for_timeout(800)

        # 3. Fecha o dropdown clicando na barra superior neutra e aguarda os gráficos atualizarem
        page.mouse.click(680, 25)
        page.wait_for_timeout(3000)

        # 4. Salva o segundo print da Página 7 (Segmento Exclusivamente Odontológico)
        page.screenshot(path=caminho_extra, full_page=True)

    # ==========================================================================
    # AÇÃO PADRÃO: PRINT DA TELA INTEIRA
    # ==========================================================================
    else:
        page.screenshot(path=caminho_extra, full_page=True)

    # Monta o par (texto_curto, url) para o rodapé clicável da página
    url_pbi = item.get("config", {}).get("url", "")
    rotulo_pbi = item.get("rotulo_fonte") or cap_cfg.get("titulo_pdf") or "Painel Power BI - ANS"

    id_extra = f"{item['id']}_{cap_cfg.get('id_sufixo', 'extra')}"

    return {
        "id": id_extra,
        "formato": "imagem",
        "titulo": cap_cfg.get("titulo_pdf", item["titulo_pdf"]),
        "subtitulo": f"Operadora: {termo_op} | Periodo: {periodo_lido}",
        "conteudo": caminho_extra,
        "fontes_links": [(rotulo_pbi, url_pbi)] if url_pbi else [],  # Link curto clicável
        "resumo_tela": capturar_texto_powerbi(page) if "capturar_texto_powerbi" in globals() else [],
        "dados_exec": capturar_dados_executivo_powerbi(page, id_extra),  # Dados estruturados p/ Executivo
    }

def executar_motor_powerbi(page, item, termo_op, plano_datas, usar_padrao, pasta_temp, estado_nav):
    """Processa uma página do Power BI usando as regras definidas no catálogo."""
    cfg = item["config"]
    rapido = cfg.get("modo_rapido", False)

    # Só recarrega o navegador se mudou de painel (URL diferente)
    if cfg["url"] != estado_nav["url_atual"]:
        page.goto(cfg["url"], timeout=60000)

        # Espera inteligente: aguarda o primeiro filtro/slicer ou visual do Power BI
        # ficar visível na tela (com teto de 15s) antes de iniciar a navegação/filtros
        try:
            page.locator("div.slicer-dropdown-menu, div.visualContainer").first.wait_for(
                state="visible", timeout=15000
            )
            page.wait_for_timeout(1200 if rapido else 2000)
        except Exception:
            # Fallback seguro caso a CPU da nuvem oscile na carga inicial
            page.wait_for_timeout(4500 if rapido else 6000)

        estado_nav["url_atual"] = cfg["url"]
        estado_nav["pagina_atual"] = 1

    # Navega até a página desejada
    ir_para_pagina_pbi(page, estado_nav["pagina_atual"], cfg["pagina"], rapido=rapido)
    estado_nav["pagina_atual"] = cfg["pagina"]

    # 1. Aplica regra de Operadora e guarda o resultado da validação (True/False)
    fn_op = REGRAS_OPERADORA.get(cfg.get("regra_operadora", "padrao_busca_texto"))
    op_validada = bool(fn_op(page, termo_op, cfg)) if fn_op else True

    # 2. Aplica regra de Período (apenas se a página possuir filtro de período configurado)
    regra_per_nome = cfg.get("regra_periodo")
    if not usar_padrao and regra_per_nome:
        fn_per = REGRAS_PERIODO.get(regra_per_nome)
        if fn_per:
            params_per = dict(cfg.get("params_periodo", {}))
            params_per["modo_rapido"] = rapido
            fn_per(page, plano_datas, params_per)

    # 3. Aplica Filtros Extras (caso existam na configuração da página)
    for filtro_extra in cfg.get("filtros_extras", []):
        fn_extra = REGRAS_FILTROS_EXTRAS.get(filtro_extra.get("regra"))
        if fn_extra:
            fn_extra(page, filtro_extra)

    # 4. Lê o período aplicado na tela (ou define rótulo padrão se a página não tiver filtro de data)
    if regra_per_nome:
        slicer_per = page.locator("div.slicer-container", has_text=re.compile("Período desejado|Período|Competência", re.I)).first
        texto_el = slicer_per.locator("div.slicer-restatement").first
        periodo_lido = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"
        # periodo_lido = texto_el.inner_text().strip() if texto_el.is_visible() else "Padrao do painel"
    else:
        periodo_lido = "Serie Historica"
    
    # 5. Salva o print principal na pasta temporária
    caminho_img = os.path.join(pasta_temp, f"{item['id']}.png")
    page.screenshot(path=caminho_img, full_page=True)

    # Monta o par (texto_curto, url) para o rodapé clicável da página
    url_pbi = cfg.get("url", "")
    rotulo_pbi = item.get("rotulo_fonte") or item.get("titulo_pdf") or "Painel Power BI - ANS"

    resultados = [
        {
            "id": item["id"],
            "formato": "imagem",
            "titulo": item["titulo_pdf"],
            "subtitulo": f"Operadora: {termo_op} | Periodo: {periodo_lido}",
            "conteudo": caminho_img,
            "fontes_links": [(rotulo_pbi, url_pbi)] if url_pbi else [],  # Link curto clicável
            "resumo_tela": capturar_texto_powerbi(page) if "capturar_texto_powerbi" in globals() else [],
            "dados_exec": capturar_dados_executivo_powerbi(page, item["id"]),  # Dados estruturados p/ Executivo
            "operadora_validada": op_validada,  # Selo de confirmação do filtro da operadora
        }
    ]
    
    # 6. Executa capturas adicionais configuradas para esta página (ex: Print 2 da Pág. 6)
    for cap_extra in cfg.get("capturas_extras", []):
        res_extra = executar_captura_extra_pbi(page, cap_extra, item, termo_op, periodo_lido, pasta_temp)
        res_extra["operadora_validada"] = op_validada  # Herda o status de validação da página
        resultados.append(res_extra)

    return resultados

# ------------------------------------------------------------------------------
# MOTOR 2: PRINT DE SITE EXTERNO
# ------------------------------------------------------------------------------
def executar_motor_site(page, item, termo_op, pasta_temp, estado_nav):
    """Abre um site público comum e tira print da tela inteira ou de uma área."""
    cfg = item["config"]
    page.goto(cfg["url"], timeout=60000)
    page.wait_for_timeout(cfg.get("espera_ms", 3000))

    # Reseta o estado do Power BI caso o próximo item do catálogo volte para um painel BI
    estado_nav["url_atual"] = None
    estado_nav["pagina_atual"] = 1

    # Tenta fechar banners comuns de cookies para não sujar o print
    btn_cookie = page.locator("button:has-text('Aceitar'), button:has-text('Concordo'), button:has-text('Accept')").first
    if btn_cookie.is_visible():
        btn_cookie.click()
        page.wait_for_timeout(500)

    caminho_img = os.path.join(pasta_temp, f"{item['id']}.png")
    seletor_recorte = cfg.get("seletor_recorte")

    if seletor_recorte and page.locator(seletor_recorte).first.is_visible():
        page.locator(seletor_recorte).first.screenshot(path=caminho_img)
    else:
        page.screenshot(path=caminho_img, full_page=True)

    url_site = cfg.get("url", "")
    rotulo_site = item.get("rotulo_fonte") or item.get("titulo_pdf") or "Portal Publico ANS"

    return {
        "formato": "imagem",
        "titulo": item["titulo_pdf"],
        "subtitulo": f"Referencia: {termo_op} | Fonte: Site Publico",
        "conteudo": caminho_img,
        "fontes_links": [(rotulo_site, url_site)] if url_site else [],  # Link curto clicável
    }

# ------------------------------------------------------------------------------
# MOTOR 3: LEITURA E EXTRAÇÃO DE TEXTO DE PDF PÚBLICO
# ------------------------------------------------------------------------------
def executar_motor_pdf_texto(item, termo_op):
    """Baixa um PDF público e extrai textos (opcionalmente filtrando pelo registro)."""
    cfg = item["config"]
    resposta = requests.get(cfg["url"], timeout=30)
    resposta.raise_for_status()

    paginas_alvo = cfg.get("paginas") # Ex: [1, 2] ou None para ler todas
    filtrar_reg = cfg.get("filtrar_por_registro", False)
    blocos_texto = []

    with pdfplumber.open(io.BytesIO(resposta.content)) as pdf_ext:
        for idx, pag in enumerate(pdf_ext.pages, start=1):
            if paginas_alvo and idx not in paginas_alvo:
                continue
            texto_pag = pag.extract_text() or ""
            if filtrar_reg:
                # Mantém apenas linhas/parágrafos que citam a operadora
                linhas_filtradas = [ln for ln in texto_pag.split("\n") if termo_op.lower() in ln.lower()]
                if linhas_filtradas:
                    blocos_texto.append(f"[Pag. {idx}] " + "\n".join(linhas_filtradas))
            else:
                blocos_texto.append(f"[Pag. {idx}]\n{texto_pag}")

    texto_final = "\n\n".join(blocos_texto) if blocos_texto else f"Nenhum registro encontrado para '{termo_op}' neste documento."

    url_pdf = cfg.get("url", "")
    rotulo_pdf = item.get("rotulo_fonte") or item.get("titulo_pdf") or "Documento PDF Publico - ANS"

    return {
        "formato": "texto",
        "titulo": item["titulo_pdf"],
        "subtitulo": f"Operadora: {termo_op} | Extraido de Documento PDF Publico",
        "conteudo": texto_final,
        "fontes_links": [(rotulo_pdf, url_pdf)] if url_pdf else [],  # Link curto clicável
    }

# ------------------------------------------------------------------------------
# MOTOR 4: LEITURA E FORMATAÇÃO DE TABELA EXCEL / CSV PÚBLICO
# ------------------------------------------------------------------------------
def executar_motor_tabela_dados(item, termo_op):
    """Lê Excel (.xlsx) ou CSV público, filtra pela operadora e prepara tabela."""
    cfg = item["config"]
    url = cfg["url"]

    # Detecta automaticamente se é CSV ou Excel
    if url.lower().endswith(".csv"):
        df = pd.read_csv(url, sep=None, engine="python")
    else:
        df = pd.read_excel(url, sheet_name=cfg.get("aba_excel", 0))

    # Filtra pela coluna da operadora (se configurada)
    col_op = cfg.get("coluna_operadora")
    if col_op and col_op in df.columns:
        df = df[df[col_op].astype(str).str.contains(termo_op, case=False, na=False)]

    # Seleciona apenas as colunas desejadas e limita o número de linhas
    cols_exibir = cfg.get("colunas_exibir")
    if cols_exibir:
        cols_validas = [c for c in cols_exibir if c in df.columns]
        if cols_validas:
            df = df[cols_validas]

    df = df.head(cfg.get("max_linhas", 25)).fillna("-")

    url_plan = cfg.get("url", "")
    rotulo_plan = item.get("rotulo_fonte") or item.get("titulo_pdf") or "Planilha Dados Abertos - ANS"

    return {
        "formato": "tabela",
        "titulo": item["titulo_pdf"],
        "subtitulo": f"Operadora: {termo_op} | Total de registros exibidos: {len(df)}",
        "conteudo": {
            "colunas": list(df.columns),
            "linhas": df.astype(str).values.tolist()
        },
        "fontes_links": [(rotulo_plan, url_plan)] if url_plan else [],  # Link curto clicável
    }

# ------------------------------------------------------------------------------
# MOTOR 5: LEITURA E FORMATAÇÃO DE TABELA DE PDF PÚBLICO
# ------------------------------------------------------------------------------
def executar_motor_pdf_tabela(item):
    """Baixa um PDF público, extrai a tabela da página indicada e inclui texto introdutório."""
    cfg = item["config"]
    resposta = requests.get(cfg["url"], timeout=45)
    resposta.raise_for_status()

    num_pagina = cfg.get("pagina", 1)
    idx_tab = cfg.get("indice_tabela", 0)
    texto_intro = cfg.get("texto_intro", "")

    colunas = []
    linhas = []

    with pdfplumber.open(io.BytesIO(resposta.content)) as pdf_ext:
        pag = pdf_ext.pages[num_pagina - 1]
        tabelas = pag.extract_tables()

        if tabelas and len(tabelas) > idx_tab:
            tabela_bruta = tabelas[idx_tab]
            # Limpa quebras de linha internas das células extraídas do PDF
            tabela_limpa = [
                [str(cel).replace("\n", " ").strip() if cel is not None else "-" for cel in linha]
                for linha in tabela_bruta
                if any(cel is not None and str(cel).strip() != "" for cel in linha)
            ]
            if len(tabela_limpa) >= 2:
                colunas = tabela_limpa[0]
                linhas = tabela_limpa[1:]

    url_pdf_tab = cfg.get("url", "")
    rotulo_pdf_tab = item.get("rotulo_fonte") or item.get("titulo_pdf") or "Documento PDF Publico - ANS"

    return {
        "formato": "tabela",
        "titulo": item["titulo_pdf"],
        "subtitulo": "Fonte: Relatorio Anual de Gestao ANS 2025 (Tabela 4.15 - Pag. 122)",
        "conteudo": {
            "texto_intro": texto_intro,
            "colunas": colunas,
            "linhas": linhas
        },
        "fontes_links": [(rotulo_pdf_tab, url_pdf_tab)] if url_pdf_tab else [],  # Link curto clicável
    }

# ------------------------------------------------------------------------------
# MOTOR 6: ESTATÍSTICAS DE DEMANDAS NIP (TABELAS COM TOTAL + GRÁFICOS DE BARRAS)
# ------------------------------------------------------------------------------

def classificar_faixa_etaria_pda(idade_val):
    """Classifica a idade nas 7 faixas: 0-17, 18-29, 30-39, 40-49, 50-59, 60-79 e 80+."""
    try:
        if pd.isna(idade_val):
            return "Nao informado"
        idade = int(float(str(idade_val).replace(",", ".").strip()))
        if idade < 0:
            return "Nao informado"
        if idade <= 17:
            return "0-17"
        if idade <= 29:
            return "18-29"
        if idade <= 39:
            return "30-39"
        if idade <= 49:
            return "40-49"
        if idade <= 59:
            return "50-59"
        if idade <= 79:
            return "60-79"
        return "80+"
    except Exception:
        return "Nao informado"

def encontrar_coluna_csv(df, candidatos):
    """Encontra a coluna correspondente no DataFrame ignorando maiúsculas/minúsculas e símbolos."""
    mapa = {re.sub(r"[^a-z0-9]", "", col.lower()): col for col in df.columns}
    for cand in candidatos:
        chave = re.sub(r"[^a-z0-9]", "", cand.lower())
        if chave in mapa:
            return mapa[chave]
    return None

def montar_tabela_e_grafico_pda(serie_categorica, ordem_fixa, titulo_grafico, caminho_png, total_demandas):
    """Gera dicionário de tabela formatada e salva gráfico de barras horizontais no estilo boletim ANS."""
    contagem = serie_categorica.value_counts(dropna=False)

    if ordem_fixa:
        categorias = list(ordem_fixa)
        for cat in contagem.index:
            if cat not in categorias and int(contagem[cat]) > 0:
                categorias.append(cat)
    else:
        categorias = [cat for cat in contagem.index if str(cat) != "Nao informado"]
        if "Nao informado" in contagem.index and int(contagem["Nao informado"]) > 0:
            categorias.append("Nao informado")

    linhas, labels_graf, valores_graf, pcts_graf = [], [], [], []
    lider_nome, lider_pct, maior_qtd = "N/D", 0.0, -1

    for cat in categorias:
        qtd = int(contagem.get(cat, 0))
        if not ordem_fixa and qtd == 0:
            continue
        pct = (qtd / total_demandas * 100.0) if total_demandas > 0 else 0.0
        linhas.append([str(cat), f"{qtd:,}".replace(",", "."), f"{pct:.2f}%".replace(".", ",")])
        labels_graf.append(str(cat))
        valores_graf.append(qtd)
        pcts_graf.append(pct)

        if str(cat) != "Nao informado" and qtd > maior_qtd:
            maior_qtd = qtd
            lider_nome = str(cat)
            lider_pct = pct

    linhas.append(["Total", f"{total_demandas:,}".replace(",", "."), "100,00%"])
    
    if valores_graf and sum(valores_graf) > 0:
        altura_fig = max(2.6, min(4.2, 0.36 * len(labels_graf) + 1.1))
        fig, ax = plt.subplots(figsize=(6.2, altura_fig), dpi=150)
        # Fundo azul gelo suave alinhado ao cabeçalho do painel Power BI
        fig.patch.set_facecolor("#F4F9FB")
        ax.set_facecolor("#F4F9FB")

        y_pos = range(len(labels_graf))
        max_v = max(valores_graf)
        # Destaca a barra líder em Azul Petróleo Escuro (#0F5C75) e as demais em Azul Médio (#3B8BA5)
        cores = ["#0F5C75" if v == max_v else "#3B8BA5" for v in valores_graf]

        barras = ax.barh(y_pos, valores_graf, color=cores, height=0.62, edgecolor="none")
        ax.set_yticks(list(y_pos))
        ax.set_yticklabels(labels_graf, fontsize=8.5, color="#163642", fontweight="bold")
        ax.invert_yaxis()

        ax.set_xlim(0, max_v * 1.32)
        ax.xaxis.set_visible(False)
        for spine in ("top", "right", "bottom"):
            ax.spines[spine].set_visible(False)
        ax.spines["left"].set_color("#B8D4DE")
        ax.spines["left"].set_linewidth(0.9)
        ax.tick_params(axis="y", length=0, pad=6)

        for barra, v, p in zip(barras, valores_graf, pcts_graf):
            v_txt = f"{v:,}".replace(",", ".")
            p_txt = f"{p:.1f}%".replace(".", ",")
            ax.text(
                v + (max_v * 0.02),
                barra.get_y() + barra.get_height() / 2.0,
                f"{v_txt} ({p_txt})",
                va="center",
                ha="left",
                fontsize=8.0,
                color="#0B4356",
                fontweight="bold" if v == max_v else "normal",
            )

        ax.set_title(titulo_grafico, loc="left", fontsize=9.5, fontweight="bold", color="#0F5C75", pad=8)
        plt.tight_layout()
        plt.savefig(caminho_png, dpi=150, facecolor=fig.get_facecolor())
        plt.close(fig)
    
    else:
        caminho_png = None

    return {
        "tabela": {"colunas": ["Categoria", "Qtd", "%"], "linhas": linhas},
        "grafico": caminho_png,
        "lider": f"{lider_nome} ({lider_pct:.1f}%)" if maior_qtd >= 0 else "N/D",
    }

def executar_motor_csv_nip(item, termo_op, plano_datas, usar_padrao, pasta_temp):
    """Processa os Dados Abertos NIP (PDA) por NR_DEMANDA único em 4 dimensões com baixo uso de RAM."""
    cfg = item["config"]
    urls_por_ano = cfg.get("urls_por_ano", {})

    # 1. Define os anos e o intervalo numérico AAAAMM conforme a seleção da interface
    if usar_padrao:
        anos_alvo = sorted(urls_por_ano.keys(), key=lambda x: int(x))[-1:]
        dt_ini_num, dt_fim_num = None, None
        periodo_txt = f"Ano {anos_alvo[0]}" if anos_alvo else "Padrao"
    else:
        mapa_m = {
            "jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
            "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12
        }
        dt_ini_num = int(ano_ini) * 100 + mapa_m.get(mes_ini.lower().strip(), 1)
        dt_fim_num = int(ano_fim) * 100 + mapa_m.get(mes_fim.lower().strip(), 12)
        anos_alvo = [
            ano for ano in sorted(urls_por_ano.keys(), key=lambda x: int(x))
            if int(ano_ini) <= int(ano) <= int(ano_fim)
        ]
        periodo_txt = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"

    termo_digits = re.sub(r"\D", "", termo_op)
    termo_upper = termo_op.strip().upper()
    dfs_filtrados = []

    # 2. Conjunto de colunas necessárias (descarta colunas longas na leitura e reduz ~70% da RAM)
    colunas_candidatas_nip = {
        "REGISTRO_OPERADORA", "CD_OPERADORA", "REG_ANS",
        "NOME_OPERADORA", "RAZAO_SOCIAL", "NO_RAZAO_SOCIAL",
        "NR_DEMANDA", "NUMERO_DEMANDA", "ID_DEMANDA",
        "ANO_REFERENCIA", "ANO",
        "MES_REFERENCIA", "MES",
        "COMPETENCIA", "DT_NOTIFICACAO", "DATA_NOTIFICACAO", "ANO_MES",
        "IDADE_BENEFICIARIO", "IDADE",
        "SEXO_BENEFICIARIO", "SEXO",
        "TIPO_PLANO_CONTRATADO", "CONTRATACAO", "TIPO_CONTRATACAO",
        "CLASSIFICACAO_NIP", "CLASSIFICACAO",
    }
    filtro_colunas_nip = lambda col: re.sub(r"[^A-Z0-9_]", "", col.strip().upper()) in colunas_candidatas_nip

    # 3. Lê cada CSV anual carregando apenas as colunas mapeadas e filtra em memória
    for ano in anos_alvo:
        url_csv = urls_por_ano.get(ano)
        if not url_csv:
            continue

        # Tenta UTF-8 primeiro para preservar acentos nativos (NÚCLEO, EXCEÇÃO, Adesão)
        try:
            df_ano = pd.read_csv(
                url_csv,
                sep=";",
                encoding="utf-8",
                dtype=str,
                usecols=filtro_colunas_nip,
                low_memory=False,
            )
        except Exception:
            try:
                df_ano = pd.read_csv(
                    url_csv,
                    sep=";",
                    encoding="latin-1",
                    dtype=str,
                    usecols=filtro_colunas_nip,
                    low_memory=False,
                )
            except Exception:
                continue

        col_reg = encontrar_coluna_csv(df_ano, ["REGISTRO_OPERADORA", "CD_OPERADORA", "REG_ANS"])
        col_nome = encontrar_coluna_csv(df_ano, ["NOME_OPERADORA", "RAZAO_SOCIAL", "NO_RAZAO_SOCIAL"])
        col_dem = encontrar_coluna_csv(df_ano, ["NR_DEMANDA", "NUMERO_DEMANDA", "ID_DEMANDA"])
        if not col_dem:
            continue

        # Filtra pela operadora (código normalizado sem zeros à esquerda ou razão social)
        mask_op = pd.Series(False, index=df_ano.index)
        if termo_digits and col_reg:
            reg_norm = df_ano[col_reg].fillna("").astype(str).str.replace(r"\D", "", regex=True).str.lstrip("0")
            mask_op = mask_op | (reg_norm == termo_digits.lstrip("0"))
        if col_nome:
            mask_op = mask_op | df_ano[col_nome].fillna("").astype(str).str.upper().str.contains(re.escape(termo_upper), na=False)

        df_sub = df_ano[mask_op].copy()
        if df_sub.empty:
            continue

        # Filtra pelo período AAAAMM usando ANO_REFERENCIA e MES_REFERENCIA
        if dt_ini_num and dt_fim_num:
            col_ano_ref = encontrar_coluna_csv(df_sub, ["ANO_REFERENCIA", "ANO"])
            col_mes_ref = encontrar_coluna_csv(df_sub, ["MES_REFERENCIA", "MES"])
            col_comp = encontrar_coluna_csv(df_sub, ["COMPETENCIA", "DT_NOTIFICACAO", "DATA_NOTIFICACAO", "ANO_MES"])

            if col_ano_ref and col_mes_ref:
                ano_num = pd.to_numeric(
                    df_sub[col_ano_ref].fillna("").astype(str).str.replace(r"\D", "", regex=True),
                    errors="coerce",
                )
                mes_num = pd.to_numeric(
                    df_sub[col_mes_ref].fillna("").astype(str).str.replace(r"\D", "", regex=True),
                    errors="coerce",
                )
                comp_num = (ano_num * 100) + mes_num
                df_sub = df_sub[(comp_num >= dt_ini_num) & (comp_num <= dt_fim_num)]
            elif col_comp:
                comp_digits = df_sub[col_comp].fillna("").astype(str).str.replace(r"\D", "", regex=True).str.slice(0, 6)
                comp_num = pd.to_numeric(comp_digits, errors="coerce")
                df_sub = df_sub[(comp_num >= dt_ini_num) & (comp_num <= dt_fim_num)]

        if not df_sub.empty:
            dfs_filtrados.append(df_sub)

        # Libera o DataFrame bruto do ano antes de carregar o próximo arquivo
        del df_ano, df_sub
        gc.collect()


    # 4. Consolida os anos e remove duplicidades pelo número único da demanda (NR_DEMANDA)
    if dfs_filtrados:
        df_total = pd.concat(dfs_filtrados, ignore_index=True)
        col_dem = encontrar_coluna_csv(df_total, ["NR_DEMANDA", "NUMERO_DEMANDA", "ID_DEMANDA"])
        df_unicos = df_total.drop_duplicates(subset=[col_dem]).copy()
    else:
        df_unicos = pd.DataFrame()

    total_demandas = len(df_unicos)

    # 5. Extrai e limpa as 4 dimensões categóricas
    if total_demandas > 0:
        col_idade = encontrar_coluna_csv(df_unicos, ["IDADE_BENEFICIARIO", "IDADE"])
        col_sexo = encontrar_coluna_csv(df_unicos, ["SEXO_BENEFICIARIO", "SEXO"])
        col_plano = encontrar_coluna_csv(df_unicos, ["TIPO_PLANO_CONTRATADO", "CONTRATACAO", "TIPO_CONTRATACAO"])
        col_classif = encontrar_coluna_csv(df_unicos, ["CLASSIFICACAO_NIP", "CLASSIFICACAO"])

        s_idade = df_unicos[col_idade].apply(classificar_faixa_etaria_pda) if col_idade else pd.Series(["Nao informado"] * total_demandas)
        s_sexo = df_unicos[col_sexo].fillna("Nao informado").astype(str).str.strip().replace({"": "Nao informado", "nan": "Nao informado"}) if col_sexo else pd.Series(["Nao informado"] * total_demandas)
        s_plano = df_unicos[col_plano].fillna("Nao informado").astype(str).str.strip().replace({"": "Nao informado", "nan": "Nao informado"}) if col_plano else pd.Series(["Nao informado"] * total_demandas)
        s_classif = df_unicos[col_classif].fillna("Nao informado").astype(str).str.strip().replace({"": "Nao informado", "nan": "Nao informado"}) if col_classif else pd.Series(["Nao informado"] * total_demandas)
    else:
        s_idade = s_sexo = s_plano = s_classif = pd.Series(dtype=str)

    # Libera os DataFrames consolidados antes de gerar os 4 gráficos matplotlib
    if dfs_filtrados:
        del df_total
    del dfs_filtrados, df_unicos
    gc.collect()
    
    ordem_faixas = ["0-17", "18-29", "30-39", "40-49", "50-59", "60-79", "80+", "Nao informado"]

    res_idade = montar_tabela_e_grafico_pda(s_idade, ordem_faixas, "Distribuicao por Faixa Etaria (NR_DEMANDA)", os.path.join(pasta_temp, f"{item['id']}_idade.png"), total_demandas)
    res_sexo = montar_tabela_e_grafico_pda(s_sexo, None, "Distribuicao por Sexo do Beneficiario (NR_DEMANDA)", os.path.join(pasta_temp, f"{item['id']}_sexo.png"), total_demandas)
    res_plano = montar_tabela_e_grafico_pda(s_plano, None, "Distribuicao por Tipo de Plano Contratado (NR_DEMANDA)", os.path.join(pasta_temp, f"{item['id']}_plano.png"), total_demandas)
    res_classif = montar_tabela_e_grafico_pda(s_classif, None, "Distribuicao por Classificacao NIP (NR_DEMANDA)", os.path.join(pasta_temp, f"{item['id']}_classif.png"), total_demandas)

    # 6. Calcula os percentuais específicos dos cartões (normalizando acentos com unicodedata)
    def calcular_pct_categoria(serie, alvos_sem_acento):
        if total_demandas <= 0 or serie.empty:
            return "0,0%"
        s_norm = (
            serie.astype(str)
            .apply(lambda x: unicodedata.normalize("NFKD", x).encode("ASCII", "ignore").decode("ASCII"))
            .str.upper()
            .str.strip()
        )
        qtd = int(s_norm.isin(alvos_sem_acento).sum())
        pct = (qtd / total_demandas) * 100.0
        return f"{pct:.1f}%".replace(".", ",")

    pct_feminino = calcular_pct_categoria(s_sexo, {"F", "FEMININO"})
    pct_masculino = calcular_pct_categoria(s_sexo, {"M", "MASCULINO"})
    pct_inativa = calcular_pct_categoria(s_classif, {"INATIVA"})
    pct_nucleo = calcular_pct_categoria(s_classif, {"NUCLEO"})

    # Monta a lista de links clicáveis apenas dos CSVs anuais efetivamente consultados
    prefixo_nip = item.get("rotulo_fonte") or "Dados Abertos ANS - PDA NIP"
    fontes_links_nip = [
        (f"{prefixo_nip} ({ano})", urls_por_ano[ano])
        for ano in anos_alvo
        if urls_por_ano.get(ano)
    ]

    return {
        "formato": "estatisticas_nip",
        "titulo": item.get("titulo_pdf", "PDA da NIP - Perfil Demografico, Contratacao e Classificacao"),
        "subtitulo": f"Operadora: {termo_op} | Periodo: {periodo_txt} | Demandas Unicas (NR_DEMANDA): {total_demandas:,}".replace(",", "."),
        "fontes_links": fontes_links_nip,  # Lista dinâmica com os CSVs anuais consultados
        "conteudo": {
            "total_demandas": total_demandas,
            "tabela_idade": res_idade["tabela"], "grafico_idade": res_idade["grafico"], "lider_idade": res_idade["lider"],
            "tabela_sexo": res_sexo["tabela"], "grafico_sexo": res_sexo["grafico"], "lider_sexo": res_sexo["lider"],
            "pct_feminino": pct_feminino,
            "pct_masculino": pct_masculino,
            "tabela_plano": res_plano["tabela"], "grafico_plano": res_plano["grafico"], "lider_plano": res_plano["lider"],
            "tabela_classif": res_classif["tabela"], "grafico_classif": res_classif["grafico"], "lider_classif": res_classif["lider"],
            "pct_inativa": pct_inativa,
            "pct_nucleo": pct_nucleo,
        }
    }

# ------------------------------------------------------------------------------
# MOTOR 7: DEMONSTRAÇÕES CONTÁBEIS DIOPS (ARQUIVOS ZIP DADOS ABERTOS ANS)
# ------------------------------------------------------------------------------

def formatar_moeda_brl(valor):
    """Formata um número float no padrão monetário brasileiro (ex: R$ 1.234.567,89)."""
    sinal = "-" if valor < 0 else ""
    v_abs = abs(valor)
    inteiro, decimal = f"{v_abs:.2f}".split(".")
    inteiro_fmt = f"{int(inteiro):,}".replace(",", ".")
    return f"{sinal}R$ {inteiro_fmt},{decimal}"

def formatar_valor_curto_grafico(valor):
    """Abrevia valores grandes para rótulos limpos no gráfico (Bi, Mi, Mil)."""
    sinal = "-" if valor < 0 else ""
    v = abs(valor)
    if v >= 1_000_000_000:
        return f"{sinal}R$ {v / 1_000_000_000:.2f} Bi".replace(".", ",")
    if v >= 1_000_000:
        return f"{sinal}R$ {v / 1_000_000:.1f} Mi".replace(".", ",")
    if v >= 1_000:
        return f"{sinal}R$ {v / 1_000:.0f} Mil"
    return f"{sinal}R$ {v:.0f}"

def gerar_grafico_comparativo_contabil(nomes_rubricas, vals_p1, vals_p2, label_p1, label_p2, caminho_png):
    """Gera gráfico de barras horizontais agrupadas comparando os dois períodos contábeis."""
    if not nomes_rubricas or (sum(abs(v) for v in vals_p1) == 0 and sum(abs(v) for v in vals_p2) == 0):
        return None

    # Proporção ajustada ao quadro direito do PDF (119 mm x 135 mm) para máxima nitidez
    fig, ax = plt.subplots(figsize=(6.0, 5.2), dpi=150)
    # Fundo Azul Neve (#F4F9FB) alinhado ao padrão visual azul petróleo
    fig.patch.set_facecolor("#F4F9FB")
    ax.set_facecolor("#F4F9FB")

    # Quebra nomes longos em 2 linhas para ganhar espaço horizontal para as barras
    nomes_formatados = [
        n.replace("Despesa de ", "Despesa de\n").replace("Despesa ", "Despesa\n")
        for n in nomes_rubricas
    ]

    y = np.arange(len(nomes_formatados))
    altura_barra = 0.36

    # Barras do 1º período (Azul Petróleo Escuro #0F5C75) e do 2º período (Azul Petróleo Médio #3B8BA5)
    barras_1 = ax.barh(y - altura_barra / 2, vals_p1, height=altura_barra, color="#0F5C75", label=label_p1)
    barras_2 = ax.barh(y + altura_barra / 2, vals_p2, height=altura_barra, color="#3B8BA5", label=label_p2)

    ax.set_yticks(y)
    ax.set_yticklabels(nomes_formatados, fontsize=9.5, fontweight="bold", color="#163642")
    ax.invert_yaxis()  # Mantém a primeira rubrica (Contraprestação) no topo

    todos_vals = [abs(v) for v in (vals_p1 + vals_p2)]
    max_v = max(todos_vals) if todos_vals else 1.0
    min_v = min(vals_p1 + vals_p2) if (vals_p1 + vals_p2) else 0.0

    # Margem horizontal folgada para os valores abreviados na ponta das barras
    lim_esq = min_v * 1.40 if min_v < 0 else 0
    lim_dir = max_v * 1.42 if max_v > 0 else 1.0
    ax.set_xlim(lim_esq, lim_dir)

    ax.xaxis.set_visible(False)
    for spine in ("top", "right", "bottom"):
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color("#B8D4DE")
    ax.spines["left"].set_linewidth(1.0)
    ax.tick_params(axis="y", length=0, pad=6)

    # Valores abreviados em tons de azul escuro na ponta de cada barra
    for barras, cor_txt in [(barras_1, "#0B4356"), (barras_2, "#225B6E")]:
        for barra in barras:
            largura = barra.get_width()
            deslocamento = max_v * 0.025 if largura >= 0 else -(max_v * 0.025)
            alinhamento = "left" if largura >= 0 else "right"
            ax.text(
                largura + deslocamento,
                barra.get_y() + barra.get_height() / 2.0,
                formatar_valor_curto_grafico(largura),
                va="center",
                ha=alinhamento,
                fontsize=8.8,
                fontweight="bold",
                color=cor_txt,
            )

    ax.set_title(
        f"Comparativo Contabil: {label_p1} vs. {label_p2}",
        loc="left",
        fontsize=10.5,
        fontweight="bold",
        color="#0F5C75",
        pad=12,
    )
    ax.legend(loc="lower right", frameon=True, facecolor="#FFFFFF", edgecolor="#B8D4DE", fontsize=9.0)

    plt.tight_layout()
    plt.savefig(caminho_png, dpi=150, facecolor=fig.get_facecolor())
    plt.close(fig)
    return caminho_png

def gerar_grafico_indicadores_setor(nomes_ind, op_p1, set_p1, op_p2, set_p2, label_p1, label_p2, caminho_png):
    """Gera gráfico de barras horizontais agrupadas comparando Operadora vs. Setor nos dois períodos."""
    if not nomes_ind:
        return None

    # Proporção ajustada ao quadro direito da Página 2 (129 mm x 145 mm)
    fig, ax = plt.subplots(figsize=(6.4, 5.4), dpi=150)
    fig.patch.set_facecolor("#F4F9FB")
    ax.set_facecolor("#F4F9FB")

    y = np.arange(len(nomes_ind))
    h = 0.18  # Altura de cada uma das 4 barras por indicador

    # 4 séries: Operadora vs. Setor nos dois períodos (ex: 4T2025 e 3T2026)
    b_op1 = ax.barh(y - 1.5 * h, op_p1, height=h, color="#0F5C75", label=f"Operadora {label_p1}")
    b_st1 = ax.barh(y - 0.5 * h, set_p1, height=h, color="#8FB3C2", label=f"Setor {label_p1}")
    b_op2 = ax.barh(y + 0.5 * h, op_p2, height=h, color="#2B7A94", label=f"Operadora {label_p2}")
    b_st2 = ax.barh(y + 1.5 * h, set_p2, height=h, color="#BDD6E0", label=f"Setor {label_p2}")

    ax.set_yticks(y)
    ax.set_yticklabels(nomes_ind, fontsize=9.0, fontweight="bold", color="#163642")
    ax.invert_yaxis()

    todos_vals = [abs(v) for v in (op_p1 + set_p1 + op_p2 + set_p2)]
    max_v = max(todos_vals) if todos_vals else 1.0
    ax.set_xlim(0, max_v * 1.28)

    ax.xaxis.set_visible(False)
    for spine in ("top", "right", "bottom"):
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color("#B8D4DE")
    ax.spines["left"].set_linewidth(1.0)
    ax.tick_params(axis="y", length=0, pad=6)

    # Rótulos percentuais (2 casas decimais) na ponta de cada barra
    series_cfg = [
        (b_op1, "#0B4356", True),
        (b_st1, "#466370", False),
        (b_op2, "#195366", True),
        (b_st2, "#54707D", False),
    ]
    for barras, cor_txt, negrito in series_cfg:
        for barra in barras:
            largura = barra.get_width()
            casas = 1 if largura >= 10 else 2
            txt_pct = f"{largura:.{casas}f}%".replace(".", ",")
            ax.text(
                largura + (max_v * 0.018),
                barra.get_y() + barra.get_height() / 2.0,
                txt_pct,
                va="center",
                ha="left",
                fontsize=7.6,
                fontweight="bold" if negrito else "normal",
                color=cor_txt,
            )

    # Título em 2 linhas para caber com folga na largura do gráfico
    ax.set_title(
        f"Comparativo de Indicadores (%):\nOperadora vs. Setor ({label_p1} e {label_p2})",
        loc="left",
        fontsize=9.8,
        fontweight="bold",
        color="#0F5C75",
        pad=10,
    )

    # Posiciona a legenda à direita, fora da área do gráfico, para não cobrir nenhuma barra
    ax.legend(
        loc="center left",
        bbox_to_anchor=(1.02, 0.5),
        ncol=1,
        frameon=True,
        facecolor="#FFFFFF",
        edgecolor="#B8D4DE",
        fontsize=8.0,
    )

    # Salva com bbox_inches="tight" para incluir a legenda externa sem cortar as bordas
    plt.savefig(caminho_png, dpi=150, bbox_inches="tight", pad_inches=0.12, facecolor=fig.get_facecolor())
    plt.close(fig)
    return caminho_png

def ler_saldos_zip_contabil(url_zip, termo_digits, rubricas):
    """
    Baixa o .zip em memória, lê APENAS as 3 colunas contábeis necessárias (usecols)
    e libera a RAM imediatamente após calcular os saldos da operadora e do setor.
    """
    resp = requests.get(url_zip, timeout=60)
    resp.raise_for_status()

    somas_operadora = {r["nome"]: 0.0 for r in rubricas}
    somas_setor = {r["nome"]: 0.0 for r in rubricas}
    encontrou_operadora = False

    # Carrega na RAM estritamente as 3 colunas utilizadas no cálculo (reduz ~75% da memória)
    colunas_diops = {"REG_ANS", "REGISTRO_OPERADORA", "CD_OPERADORA", "CD_CONTA_CONTABIL", "CONTA_CONTABIL", "VL_SALDO_FINAL", "SALDO_FINAL"}
    filtro_cols_diops = lambda c: re.sub(r"[^A-Z0-9_]", "", c.strip().upper()) in colunas_diops

    with zipfile.ZipFile(io.BytesIO(resp.content)) as zf:
        arquivos_csv = [nome for nome in zf.namelist() if nome.lower().endswith(".csv")]
        if not arquivos_csv:
            return somas_operadora, somas_setor, False

        # Lê o CSV extraído do arquivo .zip apenas com as colunas essenciais
        with zf.open(arquivos_csv[0]) as f_csv:
            try:
                df = pd.read_csv(f_csv, sep=";", encoding="latin-1", dtype=str, usecols=filtro_cols_diops, low_memory=False)
            except Exception:
                f_csv.seek(0)
                df = pd.read_csv(f_csv, sep=";", encoding="utf-8", dtype=str, usecols=filtro_cols_diops, low_memory=False)

    # Libera o conteúdo bruto compactado da memória imediatamente
    del resp
    gc.collect()

    col_reg = encontrar_coluna_csv(df, ["REG_ANS", "REGISTRO_OPERADORA", "CD_OPERADORA"])
    col_conta = encontrar_coluna_csv(df, ["CD_CONTA_CONTABIL", "CONTA_CONTABIL"])
    col_saldo = encontrar_coluna_csv(df, ["VL_SALDO_FINAL", "SALDO_FINAL"])

    if not (col_reg and col_conta and col_saldo):
        del df
        gc.collect()
        return somas_operadora, somas_setor, False

    # Normaliza o código da conta e o valor numérico em toda a base do trimestre (Setor)
    df["_conta_limpa"] = df[col_conta].fillna("").astype(str).str.replace(r"\D", "", regex=True)
    df["_valor_num"] = (
        df[col_saldo]
        .fillna("0")
        .astype(str)
        .str.strip()
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )
    df["_valor_num"] = pd.to_numeric(df["_valor_num"], errors="coerce").fillna(0.0)

    # Identifica as linhas da operadora desejada (normalizando zeros à esquerda)
    reg_norm = df[col_reg].fillna("").astype(str).str.replace(r"\D", "", regex=True).str.lstrip("0")
    alvo_norm = termo_digits.lstrip("0")
    mask_operadora = (reg_norm == alvo_norm)
    encontrou_operadora = bool(mask_operadora.any())

    # Calcula o somatório de cada rubrica para o Setor inteiro e para a Operadora
    for rub in rubricas:
        contas_alvo = {re.sub(r"\D", "", str(c)) for c in rub.get("contas", [])}
        padroes = rub.get("padroes_regex", [])

        mask_rub = pd.Series(False, index=df.index)
        if contas_alvo:
            mask_rub = mask_rub | df["_conta_limpa"].isin(contas_alvo)
        for padrao in padroes:
            mask_rub = mask_rub | df["_conta_limpa"].str.match(padrao, na=False)

        somas_setor[rub["nome"]] = float(df.loc[mask_rub, "_valor_num"].sum())
        if encontrou_operadora:
            somas_operadora[rub["nome"]] = float(df.loc[mask_rub & mask_operadora, "_valor_num"].sum())

    # Libera o DataFrame do trimestre antes de ler o próximo arquivo
    del df
    gc.collect()

    return somas_operadora, somas_setor, encontrou_operadora

def executar_motor_zip_contabil(item, termo_op, pasta_temp):
    """Processa as fontes .zip contábeis da ANS e monta os dados para 2 páginas (Valores + Indicadores Setor)."""
    cfg = item["config"]
    fontes = cfg.get("fontes_zip", [])
    rubricas = cfg.get("rubricas", [])

    termo_digits = re.sub(r"\D", "", termo_op)
    res_op_periodos = {}
    res_setor_periodos = {}
    labels_periodos = []
    algum_registro = False

    for fonte in fontes:
        p_label = fonte["periodo"]
        labels_periodos.append(p_label)
        somas_op, somas_st, achou = ler_saldos_zip_contabil(fonte["url"], termo_digits, rubricas)
        res_op_periodos[p_label] = somas_op
        res_setor_periodos[p_label] = somas_st
        if achou:
            algum_registro = True

    p1 = labels_periodos[0] if len(labels_periodos) >= 1 else "Periodo 1"
    p2 = labels_periodos[1] if len(labels_periodos) >= 2 else p1

    # Identifica os nomes das rubricas no catálogo
    nome_receita = next((r["nome"] for r in rubricas if r.get("eh_base_receita")), rubricas[0]["nome"])
    nome_assist = next((r["nome"] for r in rubricas if r.get("eh_sinistralidade")), "Despesa Assistencial")
    nome_admin = next((r["nome"] for r in rubricas if r.get("eh_desp_admin")), "Despesa Administrativa")
    nome_comerc = next((r["nome"] for r in rubricas if "Comercializacao" in r["nome"]), "Despesa de Comercializacao")
    nome_multas = next((r["nome"] for r in rubricas if r.get("eh_multas")), "Multas Administrativas")
    nome_jud = next((r["nome"] for r in rubricas if r.get("eh_judiciais")), "Despesas Judiciais")

    # Helper interno para obter saldo de um dicionário de período
    def val(dic, periodo, rub_nome):
        return dic.get(periodo, {}).get(rub_nome, 0.0)

    # Helper para calcular razão percentual numérica e formatada
    def calc_ind(num, den, casas=1):
        if den == 0:
            return 0.0, "N/D"
        pct = (num / den) * 100.0
        return pct, f"{pct:.{casas}f}%".replace(".", ",")

    # --- PÁGINA 1: TABELA DE VALORES EM R$ E GRÁFICO DE RUBRICAS DA OPERADORA ---
    rec_op_p1, rec_op_p2 = val(res_op_periodos, p1, nome_receita), val(res_op_periodos, p2, nome_receita)
    assist_op_p2 = val(res_op_periodos, p2, nome_assist)
    linhas_tabela = []
    nomes_graf, vals_graf_p1, vals_graf_p2 = [], [], []

    for rub in rubricas:
        r_nome = rub["nome"]
        contas_txt = rub.get("rotulo_contas") or " + ".join(str(c) for c in rub.get("contas", []))
        v1 = val(res_op_periodos, p1, r_nome)
        v2 = val(res_op_periodos, p2, r_nome)

        casas = rub.get("casas_pct", 2 if (rub.get("eh_multas") or rub.get("eh_judiciais")) else 1)
        _, pct1_txt = calc_ind(v1, rec_op_p1, casas)
        _, pct2_txt = calc_ind(v2, rec_op_p2, casas)

        linhas_tabela.append([
            r_nome,
            contas_txt,
            formatar_moeda_brl(v1),
            formatar_moeda_brl(v2),
            pct1_txt if rec_op_p1 != 0 else "-",
            pct2_txt if rec_op_p2 != 0 else "-",
        ])

        nomes_graf.append(r_nome)
        vals_graf_p1.append(v1)
        vals_graf_p2.append(v2)

    caminho_graf_valores = os.path.join(pasta_temp, f"{item['id']}_valores.png")
    graf_valores_ok = gerar_grafico_comparativo_contabil(
        nomes_graf, vals_graf_p1, vals_graf_p2, p1, p2, caminho_graf_valores
    ) if algum_registro else None

    # --- PÁGINA 2: 7 INDICADORES CONTÁBEIS (OPERADORA VS. SETOR) ---
    # Numerador do Índice Combinado = Desp. Assistencial (41) + Desp. Comercialização (43) + Desp. Administrativa (46)
    comb_op_p1 = val(res_op_periodos, p1, nome_assist) + val(res_op_periodos, p1, nome_comerc) + val(res_op_periodos, p1, nome_admin)
    comb_st_p1 = val(res_setor_periodos, p1, nome_assist) + val(res_setor_periodos, p1, nome_comerc) + val(res_setor_periodos, p1, nome_admin)
    comb_op_p2 = val(res_op_periodos, p2, nome_assist) + val(res_op_periodos, p2, nome_comerc) + val(res_op_periodos, p2, nome_admin)
    comb_st_p2 = val(res_setor_periodos, p2, nome_assist) + val(res_setor_periodos, p2, nome_comerc) + val(res_setor_periodos, p2, nome_admin)

    # Estrutura: (Nome na Tabela, Nome Curto no Gráfico, Numerador Op P1, Denominador Op P1, Numerador St P1, Denominador St P1,
    #             Numerador Op P2, Denominador Op P2, Numerador St P2, Denominador St P2, Casas Decimais, Exibir no Gráfico)
    definicao_indicadores = [
        ("Sinistralidade (41 / 31+321)", "Sinistralidade",
         val(res_op_periodos, p1, nome_assist), val(res_op_periodos, p1, nome_receita),
         val(res_setor_periodos, p1, nome_assist), val(res_setor_periodos, p1, nome_receita),
         val(res_op_periodos, p2, nome_assist), val(res_op_periodos, p2, nome_receita),
         val(res_setor_periodos, p2, nome_assist), val(res_setor_periodos, p2, nome_receita), 1, False),

        ("Desp. Administrativa / Contraprestacao", "Desp. Adm. / Rec.",
         val(res_op_periodos, p1, nome_admin), val(res_op_periodos, p1, nome_receita),
         val(res_setor_periodos, p1, nome_admin), val(res_setor_periodos, p1, nome_receita),
         val(res_op_periodos, p2, nome_admin), val(res_op_periodos, p2, nome_receita),
         val(res_setor_periodos, p2, nome_admin), val(res_setor_periodos, p2, nome_receita), 1, False),

        ("Desp. Comercializacao / Contraprestacao", "Desp. Comerc. / Rec.",
         val(res_op_periodos, p1, nome_comerc), val(res_op_periodos, p1, nome_receita),
         val(res_setor_periodos, p1, nome_comerc), val(res_setor_periodos, p1, nome_receita),
         val(res_op_periodos, p2, nome_comerc), val(res_op_periodos, p2, nome_receita),
         val(res_setor_periodos, p2, nome_comerc), val(res_setor_periodos, p2, nome_receita), 1, False),

        ("Indice Combinado (41+43+46 / 31+321)", "Indice Combinado",
         comb_op_p1, val(res_op_periodos, p1, nome_receita),
         comb_st_p1, val(res_setor_periodos, p1, nome_receita),
         comb_op_p2, val(res_op_periodos, p2, nome_receita),
         comb_st_p2, val(res_setor_periodos, p2, nome_receita), 1, False),

        ("Multas / Contraprestacao (466 / 31+321)", "Multas / Rec.",
         val(res_op_periodos, p1, nome_multas), val(res_op_periodos, p1, nome_receita),
         val(res_setor_periodos, p1, nome_multas), val(res_setor_periodos, p1, nome_receita),
         val(res_op_periodos, p2, nome_multas), val(res_op_periodos, p2, nome_receita),
         val(res_setor_periodos, p2, nome_multas), val(res_setor_periodos, p2, nome_receita), 2, True),

        ("Multas / Desp. Administrativa (466 / 46)", "Multas / Desp. Adm.",
         val(res_op_periodos, p1, nome_multas), val(res_op_periodos, p1, nome_admin),
         val(res_setor_periodos, p1, nome_multas), val(res_setor_periodos, p1, nome_admin),
         val(res_op_periodos, p2, nome_multas), val(res_op_periodos, p2, nome_admin),
         val(res_setor_periodos, p2, nome_multas), val(res_setor_periodos, p2, nome_admin), 2, True),

        ("Desp. Judiciais / Desp. Assistencial", "Judiciais / Assist.",
         val(res_op_periodos, p1, nome_jud), val(res_op_periodos, p1, nome_assist),
         val(res_setor_periodos, p1, nome_jud), val(res_setor_periodos, p1, nome_assist),
         val(res_op_periodos, p2, nome_jud), val(res_op_periodos, p2, nome_assist),
         val(res_setor_periodos, p2, nome_jud), val(res_setor_periodos, p2, nome_assist), 2, True),
    ]

    linhas_indicadores = []
    nomes_ind_graf = []
    serie_op_p1, serie_st_p1, serie_op_p2, serie_st_p2 = [], [], [], []

    for (nome_tab, nome_curto_graf, n_op1, d_op1, n_st1, d_st1,
         n_op2, d_op2, n_st2, d_st2, casas, no_grafico) in definicao_indicadores:

        v_op1, t_op1 = calc_ind(n_op1, d_op1, casas)
        v_st1, t_st1 = calc_ind(n_st1, d_st1, casas)
        v_op2, t_op2 = calc_ind(n_op2, d_op2, casas)
        v_st2, t_st2 = calc_ind(n_st2, d_st2, casas)

        linhas_indicadores.append([nome_tab, t_op1, t_st1, t_op2, t_st2])

        # Adiciona ao gráfico apenas os 3 últimos indicadores marcados com True
        if no_grafico:
            nomes_ind_graf.append(nome_curto_graf)
            serie_op_p1.append(v_op1)
            serie_st_p1.append(v_st1)
            serie_op_p2.append(v_op2)
            serie_st_p2.append(v_st2)

    caminho_graf_ind = os.path.join(pasta_temp, f"{item['id']}_indicadores_setor.png")
    graf_ind_ok = gerar_grafico_indicadores_setor(
        nomes_ind_graf, serie_op_p1, serie_st_p1, serie_op_p2, serie_st_p2, p1, p2, caminho_graf_ind
    ) if algum_registro else None

    # Valores formatados dos indicadores de p2 (último período) para os KPIs e Resumo Executivo
    sinist_op_p2_txt = linhas_indicadores[0][3]
    comb_op_p2_txt = linhas_indicadores[3][3]
    multas_adm_op_p2_txt = linhas_indicadores[5][3]
    multas_adm_st_p2_txt = linhas_indicadores[5][4]
    jud_assist_op_p2_txt = linhas_indicadores[6][3]
    jud_assist_st_p2_txt = linhas_indicadores[6][4]

    # Monta a lista de links clicáveis de todos os arquivos .zip DIOPS consultados
    prefixo_diops = item.get("rotulo_fonte") or "Dados Abertos ANS - DIOPS"
    fontes_links_diops = [
        (f"{prefixo_diops} ({fonte['periodo']})", fonte["url"])
        for fonte in fontes
        if fonte.get("url")
    ]
    
    return {
        "id": item["id"],
        "formato": "contabil_diops",
        "titulo": item.get("titulo_pdf", "Demonstracoes Contabeis (DIOPS) - Receitas e Despesas"),
        "subtitulo": f"Operadora (REG_ANS): {termo_op} | Fontes: Dados Abertos ANS ({p1} e {p2})",
        "fontes_links": fontes_links_diops,  # Lista dinâmica com os ZIPs trimestrais consultados
        "conteudo": {
            "tem_dados": algum_registro,
            "periodo_1": p1,
            "periodo_2": p2,
            # 4 Cartões da Página 1 (todos do último período p2)
            "kpis": [
                (f"CONTRAPRESTACAO ({p2})", formatar_moeda_brl(rec_op_p2) if algum_registro else "N/D"),
                (f"DESPESA ASSISTENCIAL ({p2})", formatar_moeda_brl(assist_op_p2) if algum_registro else "N/D"),
                (f"SINISTRALIDADE ({p2})", sinist_op_p2_txt),
                (f"INDICE COMBINADO ({p2})", comb_op_p2_txt),
            ],
            # 4 Cartões da Página 2 (Multas/Desp. Adm. e Desp. Judiciais/Assist. — Operadora vs. Setor em p2)
            "kpis_pagina_2": [
                (f"MULTAS / DESP. ADM. OP. ({p2})", multas_adm_op_p2_txt),
                (f"MULTAS / DESP. ADM. SETOR ({p2})", multas_adm_st_p2_txt),
                (f"DESP. JUDICIAIS / ASSIST. OP. ({p2})", jud_assist_op_p2_txt),
                (f"DESP. JUDICIAIS / ASSIST. SETOR ({p2})", jud_assist_st_p2_txt),
            ],
            # Dados da Página 1 (Valores em R$)
            "colunas": ["Rubrica Contabil", "Conta(s)", f"{p1} (R$)", f"{p2} (R$)", f"% Rec. {p1}", f"% Rec. {p2}"],
            "linhas": linhas_tabela,
            "grafico": graf_valores_ok,
            # Dados da Página 2 (7 Indicadores: Operadora vs. Setor)
            "colunas_indicadores": ["Indicador Contabil", f"Op. {p1}", f"Setor {p1}", f"Op. {p2}", f"Setor {p2}"],
            "linhas_indicadores": linhas_indicadores,
            "grafico_indicadores": graf_ind_ok,
            "resumo_executivo": (
                f"Contraprestacao ({p2}): {formatar_moeda_brl(rec_op_p2)} | Desp. Assistencial: {formatar_moeda_brl(assist_op_p2)}. "
                f"Sinistralidade: {sinist_op_p2_txt} | Indice Combinado: {comb_op_p2_txt}. "
                f"Multas/Desp. Adm.: {multas_adm_op_p2_txt} vs Setor {multas_adm_st_p2_txt} ({p2}). "
                f"Desp. Judiciais/Assist.: {jud_assist_op_p2_txt} vs Setor {jud_assist_st_p2_txt} ({p2})."
                if algum_registro
                else f"Nenhum lancamento contabil encontrado no DIOPS ({p1}/{p2}) para o REG_ANS {termo_op}."
            ),
        },
    }

# ------------------------------------------------------------------------------
# MOTOR 8: PROCESSOS SANCIONADORES E MULTAS (BASE LOCAL CSV ZIPADA)
# ------------------------------------------------------------------------------

def _normalizar_ano_sanc(val):
    """Extrai o ano com 4 dígitos (AAAA) ou retorna 'S/ Inf.' se vazio."""
    s = re.sub(r"\D", "", str(val or "").strip())
    return s[:4] if len(s) >= 4 else "S/ Inf."

def _montar_matriz_unica_sanc(df, col_linha, col_coluna, col_dem, rotulo_canto):
    """
    Cria matriz cruzada com contagem ÚNICA de NU_DEMANDA (nunique),
    ordenando colunas cronologicamente e incluindo totais por linha e coluna.
    """
    if df.empty:
        return {"colunas": [rotulo_canto, "Total"], "linhas": []}

    # Tabela dinâmica contando demandas únicas (nunique) por célula
    piv = pd.pivot_table(
        df,
        values=col_dem,
        index=col_linha,
        columns=col_coluna,
        aggfunc="nunique",
        fill_value=0,
    )

    # Ordena colunas numericamente (ex: 2019, 2020...) deixando 'S/ Inf.' por último
    cols_ord = sorted(
        piv.columns.tolist(),
        key=lambda x: (1, str(x)) if not str(x).isdigit() else (0, int(x)),
    )
    piv = piv[cols_ord]

    # Se o índice for ano (ex: ANO_DEMANDA), ordena cronologicamente; senão, ordena pelo maior total
    if all(str(idx).isdigit() or idx == "S/ Inf." for idx in piv.index):
        idx_ord = sorted(
            piv.index.tolist(),
            key=lambda x: (1, str(x)) if not str(x).isdigit() else (0, int(x)),
        )
        piv = piv.loc[idx_ord]
    else:
        totais_linha_temp = df.groupby(col_linha)[col_dem].nunique()
        idx_ord = totais_linha_temp.sort_values(ascending=False).index.tolist()
        piv = piv.loc[idx_ord]

    # Totais reais únicos por linha, por coluna e geral (evita dupla contagem se uma demanda aparecer em 2 anos)
    tot_linha = df.groupby(col_linha)[col_dem].nunique().to_dict()
    tot_coluna = df.groupby(col_coluna)[col_dem].nunique().to_dict()
    tot_geral = int(df[col_dem].nunique())

    colunas_out = [rotulo_canto] + [str(c) for c in cols_ord] + ["Total"]
    linhas_out = []

    for idx_val in piv.index:
        linha = [str(idx_val)]
        for c in cols_ord:
            qtd = int(piv.loc[idx_val, c])
            linha.append(f"{qtd:,}".replace(",", "."))
        qtd_l = int(tot_linha.get(idx_val, 0))
        linha.append(f"{qtd_l:,}".replace(",", "."))
        linhas_out.append(linha)

    # Linha final consolidada de Totais
    linha_total = ["Total"]
    for c in cols_ord:
        qtd_c = int(tot_coluna.get(c, 0))
        linha_total.append(f"{qtd_c:,}".replace(",", "."))
    linha_total.append(f"{tot_geral:,}".replace(",", "."))
    linhas_out.append(linha_total)

    return {"colunas": colunas_out, "linhas": linhas_out}


def _gerar_graficos_multas_sanc(anos_dec, qtds_pecuniaria, vals_multa_mi, caminho_linha_png, caminho_barras_png):
    """Gera os 2 gráficos da Página 2 em DPI 150: Linha (Qtd Pecuniária) e Barras Verticais (R$ Milhões)."""
    graf_linha_ok = None
    graf_barras_ok = None

    if not anos_dec:
        return None, None

    x = np.arange(len(anos_dec))

    # --- GRÁFICO 1: LINHA - EVOLUÇÃO DA QUANTIDADE DE MULTAS PECUNIÁRIAS ---
    if sum(qtds_pecuniaria) > 0:
        fig, ax = plt.subplots(figsize=(6.2, 3.6), dpi=150)
        fig.patch.set_facecolor("#F4F9FB")
        ax.set_facecolor("#F4F9FB")

        ax.plot(x, qtds_pecuniaria, color="#0F5C75", marker="o", linewidth=2.4, markersize=6.5)
        ax.fill_between(x, qtds_pecuniaria, color="#3B8BA5", alpha=0.14)

        max_q = max(qtds_pecuniaria)
        ax.set_ylim(0, max_q * 1.28 if max_q > 0 else 1)
        ax.set_xticks(x)
        ax.set_xticklabels(anos_dec, fontsize=8.5, fontweight="bold", color="#163642")
        ax.yaxis.set_visible(False)

        for spine in ("top", "right", "left"):
            ax.spines[spine].set_visible(False)
        ax.spines["bottom"].set_color("#B8D4DE")
        ax.tick_params(axis="x", length=0, pad=6)

        for xi, yi in zip(x, qtds_pecuniaria):
            ax.text(
                xi,
                yi + (max_q * 0.04),
                f"{yi:,}".replace(",", "."),
                ha="center",
                va="bottom",
                fontsize=8.2,
                fontweight="bold",
                color="#0B4356",
            )

        ax.set_title(
            "Evolucao de Multas Pecuniarias (Qtd. Unica por Ano Decisao)",
            loc="left",
            fontsize=9.5,
            fontweight="bold",
            color="#0F5C75",
            pad=10,
        )
        plt.tight_layout()
        plt.savefig(caminho_linha_png, dpi=150, facecolor=fig.get_facecolor())
        plt.close(fig)
        graf_linha_ok = caminho_linha_png

    # --- GRÁFICO 2: BARRAS VERTICAIS - TOTAL DE MULTAS (R$ MILHÕES) ---
    if sum(vals_multa_mi) > 0:
        fig, ax = plt.subplots(figsize=(6.2, 3.6), dpi=150)
        fig.patch.set_facecolor("#F4F9FB")
        ax.set_facecolor("#F4F9FB")

        max_v = max(vals_multa_mi)
        cores = ["#0F5C75" if v == max_v else "#3B8BA5" for v in vals_multa_mi]
        barras = ax.bar(x, vals_multa_mi, color=cores, width=0.52)

        ax.set_ylim(0, max_v * 1.28 if max_v > 0 else 1)
        ax.set_xticks(x)
        ax.set_xticklabels(anos_dec, fontsize=8.5, fontweight="bold", color="#163642")
        ax.yaxis.set_visible(False)

        for spine in ("top", "right", "left"):
            ax.spines[spine].set_visible(False)
        ax.spines["bottom"].set_color("#B8D4DE")
        ax.tick_params(axis="x", length=0, pad=6)

        for barra, v in zip(barras, vals_multa_mi):
            txt_v = f"R$ {v:.2f} Mi".replace(".", ",")
            ax.text(
                barra.get_x() + barra.get_width() / 2.0,
                v + (max_v * 0.03),
                txt_v,
                ha="center",
                va="bottom",
                fontsize=7.8,
                fontweight="bold" if v == max_v else "normal",
                color="#0B4356",
            )

        ax.set_title(
            "Total de Multas Aplicadas (R$ Milhoes por Ano Decisao)",
            loc="left",
            fontsize=9.5,
            fontweight="bold",
            color="#0F5C75",
            pad=10,
        )
        plt.tight_layout()
        plt.savefig(caminho_barras_png, dpi=150, facecolor=fig.get_facecolor())
        plt.close(fig)
        graf_barras_ok = caminho_barras_png

    return graf_linha_ok, graf_barras_ok

def executar_motor_zip_local_multas(item, termo_op, pasta_temp):
    """
    Lê o CSV separado por vírgula dentro de dados/dados_relatorio_local_csv.zip,
    carrega apenas as 7 colunas necessárias (usecols), filtra pela operadora e
    consolida matrizes únicas (NU_DEMANDA), tabela de multas e gráficos em 2 páginas.
    """
    cfg = item["config"]
    caminho_rel = cfg.get("caminho_arquivo", "dados/dados_relatorio_local_csv.zip")
    base_dir = os.path.dirname(os.path.abspath(__file__))
    caminho_abs = os.path.join(base_dir, caminho_rel)
    sep_csv = cfg.get("separador", ",")
    rotulo_interno = item.get("rotulo_fonte") or "Dados Internos"  # Texto do rodapé interno


    if not os.path.exists(caminho_abs):
        return {
            "id": item["id"],
            "formato": "boletim_multas_local",
            "titulo": item["titulo_pdf"],
            "subtitulo": f"Operadora: {termo_op} | Arquivo nao encontrado: {caminho_rel}",
            "fontes_links": [(rotulo_interno, "")],  # Rodapé textual sem link externo
            "conteudo": {"tem_dados": False, "mensagem": f"Arquivo '{caminho_rel}' nao localizado no repositorio."},
        }

    # Conjunto com os nomes exatos das 7 colunas necessárias (descarta as demais na leitura)
    cols_alvo = {c.strip().upper() for c in cfg.get("colunas_necessarias", [
        "CD_OPERADORA", "NU_DEMANDA", "ANO_DEMANDA", "ANO_AUTO",
        "DE_TIPO_PENALIDADE", "ANO_DEC", "VL_MULTA"
    ])}
    filtro_cols = lambda c: re.sub(r"[^A-Z0-9_]", "", c.strip().upper()) in cols_alvo

    with zipfile.ZipFile(caminho_abs, "r") as zf:
        arquivos_csv = [nome for nome in zf.namelist() if nome.lower().endswith(".csv")]
        if not arquivos_csv:
            return {
                "id": item["id"],
                "formato": "boletim_multas_local",
                "titulo": item["titulo_pdf"],
                "subtitulo": f"Operadora: {termo_op} | ZIP sem arquivo CSV",
                "fontes_links": [(rotulo_interno, "")],  # Rodapé textual sem link externo
                "conteudo": {"tem_dados": False, "mensagem": "Nenhum arquivo .csv encontrado dentro do .zip."},
            }

        # Detecta automaticamente se o CSV usa ';' ou ',' lendo apenas a primeira linha
        with zf.open(arquivos_csv[0]) as f_head:
            primeira_linha = f_head.readline().decode("utf-8", errors="ignore")
        sep_detectado = ";" if primeira_linha.count(";") > primeira_linha.count(",") else sep_csv

        # Tenta UTF-8 primeiro e latin-1 como fallback, sempre aplicando usecols
        with zf.open(arquivos_csv[0]) as f_csv:
            try:
                df = pd.read_csv(f_csv, sep=sep_detectado, encoding="utf-8", dtype=str, usecols=filtro_cols, low_memory=False)
            except Exception:
                f_csv.seek(0)
                df = pd.read_csv(f_csv, sep=sep_detectado, encoding="latin-1", dtype=str, usecols=filtro_cols, low_memory=False)

    # Padroniza nomes das colunas para maiúsculas sem espaços
    df.columns = [re.sub(r"[^A-Z0-9_]", "", c.strip().upper()) for c in df.columns]

    # Filtra estritamente pela operadora selecionada (normalizando zeros à esquerda)
    termo_digits = re.sub(r"\D", "", termo_op)
    if "CD_OPERADORA" in df.columns and termo_digits:
        reg_norm = df["CD_OPERADORA"].fillna("").astype(str).str.replace(r"\D", "", regex=True).str.lstrip("0")
        df_op = df[reg_norm == termo_digits.lstrip("0")].copy()
    else:
        df_op = pd.DataFrame()

    # Libera imediatamente a base completa do setor da memória RAM
    del df
    gc.collect()

    if df_op.empty:
        return {
            "id": item["id"],
            "formato": "boletim_multas_local",
            "titulo": item["titulo_pdf"],
            "subtitulo": f"Operadora: {termo_op} | Fonte: {caminho_rel}",
            "fontes_links": [(rotulo_interno, "")],  # Rodapé textual sem link externo
            "conteudo": {
                "tem_dados": False,
                "mensagem": f"Nenhum registro encontrado para a operadora {termo_op} na base local.",
            },
        }

    # Normaliza campos de agrupamento e valor numérico da multa
    df_op["_DEM"] = df_op["NU_DEMANDA"].fillna("").astype(str).str.strip()
    df_op = df_op[df_op["_DEM"] != ""].copy()

    df_op["_ANO_DEM"] = df_op["ANO_DEMANDA"].apply(_normalizar_ano_sanc)
    df_op["_ANO_AUTO"] = df_op["ANO_AUTO"].apply(_normalizar_ano_sanc)
    df_op["_ANO_DEC"] = df_op["ANO_DEC"].apply(_normalizar_ano_sanc)
    df_op["_PENALIDADE"] = (
        df_op["DE_TIPO_PENALIDADE"]
        .fillna("Nao informado")
        .astype(str)
        .str.strip()
        .replace({"": "Nao informado", "nan": "Nao informado"})
    )

    # Converte VL_MULTA para float (suporta formato americano '1234.56' e brasileiro '1.234,56')
    s_multa = df_op["VL_MULTA"].fillna("0").astype(str).str.strip()
    num_multa = pd.to_numeric(s_multa, errors="coerce")
    mask_na = num_multa.isna()
    if mask_na.any():
        num_multa.loc[mask_na] = pd.to_numeric(
            s_multa.loc[mask_na].str.replace(".", "", regex=False).str.replace(",", ".", regex=False),
            errors="coerce",
        )
    df_op["_VL_MULTA"] = num_multa.fillna(0.0)

    # --- INFORMAÇÃO 1: MATRIZ ANO_DEMANDA (LINHAS) x ANO_AUTO (COLUNAS) ---
    matriz_1 = _montar_matriz_unica_sanc(df_op, "_ANO_DEM", "_ANO_AUTO", "_DEM", "Ano Demanda \\ Auto")

    # --- INFORMAÇÃO 2: MATRIZ DE_TIPO_PENALIDADE (LINHAS) x ANO_DEC (COLUNAS) ---
    matriz_2 = _montar_matriz_unica_sanc(df_op, "_PENALIDADE", "_ANO_DEC", "_DEM", "Tipo de Penalidade")

    # --- INFORMAÇÃO 3: TABELA TOTAL DE MULTAS (VL_MULTA) POR ANO_DEC (APENAS ANOS NUMÉRICOS) ---
    pen_norm = df_op["_PENALIDADE"].apply(
        lambda x: unicodedata.normalize("NFKD", x).encode("ASCII", "ignore").decode("ASCII").upper().strip()
    )
    mask_pecuniaria = pen_norm == "MULTA PECUNIARIA"

    soma_multa_ano = df_op.groupby("_ANO_DEC")["_VL_MULTA"].sum()
    qtd_pec_por_ano = df_op[mask_pecuniaria].groupby("_ANO_DEC")["_DEM"].nunique()

    # Mantém exclusivamente os anos numéricos (remove 'S/ Inf.') ordenados cronologicamente
    anos_dec_num = sorted([a for a in soma_multa_ano.index.tolist() if str(a).isdigit()], key=int)

    # Monta o texto dinâmico do intervalo de anos da Tabela 2 para o título das páginas
    if len(anos_dec_num) >= 2:
        periodo_decisao_txt = f"Ano de Decisao: {anos_dec_num[0]} a {anos_dec_num[-1]}"
    elif len(anos_dec_num) == 1:
        periodo_decisao_txt = f"Ano de Decisao: {anos_dec_num[0]}"
    else:
        periodo_decisao_txt = "Serie Historica"
   
    linhas_tab_multas = []
    total_multas_anos = 0.0
    total_pec_anos = 0

    for ano_d in anos_dec_num:
        v_ano = float(soma_multa_ano.get(ano_d, 0.0))
        q_pec_ano = int(qtd_pec_por_ano.get(ano_d, 0))
        total_multas_anos += v_ano
        total_pec_anos += q_pec_ano
        linhas_tab_multas.append([
            str(ano_d),
            f"{q_pec_ano:,}".replace(",", "."),
            formatar_moeda_brl(v_ano),
        ])

    # Linha final consolidada somando apenas os anos listados
    linhas_tab_multas.append([
        "Total",
        f"{total_pec_anos:,}".replace(",", "."),
        formatar_moeda_brl(total_multas_anos),
    ])
    tabela_3 = {"colunas": ["Ano Decisao", "Multa Pecuniaria", "Total Multas (R$)"], "linhas": linhas_tab_multas}

    # --- INFORMAÇÃO 4: SÉRIES DOS 2 GRÁFICOS POR ANO DE DECISÃO ---
    total_demandas_unicas = int(df_op["_DEM"].nunique())
    total_pecuniarias = int(df_op.loc[mask_pecuniaria, "_DEM"].nunique())
    pct_pecuniaria = (total_pecuniarias / total_demandas_unicas * 100.0) if total_demandas_unicas > 0 else 0.0

    qtds_graf_pec = [int(qtd_pec_por_ano.get(a, 0)) for a in anos_dec_num]
    vals_graf_mi = [float(soma_multa_ano.get(a, 0.0)) / 1_000_000.0 for a in anos_dec_num]

    # Libera o DataFrame filtrado da operadora antes de renderizar os gráficos
    del df_op, pen_norm
    gc.collect()

    caminho_graf_linha = os.path.join(pasta_temp, f"{item['id']}_linha_pecuniaria.png")
    caminho_graf_barras = os.path.join(pasta_temp, f"{item['id']}_barras_multas.png")
    graf_linha_ok, graf_barras_ok = _gerar_graficos_multas_sanc(
        anos_dec_num, qtds_graf_pec, vals_graf_mi, caminho_graf_linha, caminho_graf_barras
    )

    return {
        "id": item["id"],
        "formato": "boletim_multas_local",
        "titulo": item.get("titulo_pdf", "Processos Sancionadores e Multas ANS"),
        "subtitulo": f"Operadora: {termo_op} | Fonte: Base Interna ANS | Total de Processos: {total_demandas_unicas:,}".replace(",", "."),
        "fontes_links": [(rotulo_interno, "")],  # Rodapé textual sem link externo
        "conteudo": {
            "tem_dados": True,
            "periodo_decisao": periodo_decisao_txt,
            "kpis": [
                ("TOTAL DE PROCESSOS", f"{total_demandas_unicas:,}".replace(",", ".")),
                ("MULTAS PECUNIARIAS (QTD)", f"{total_pecuniarias:,}".replace(",", ".")),
                ("% MULTAS PECUNIARIAS", f"{pct_pecuniaria:.1f}%".replace(".", ",")),
                ("VALOR TOTAL DE MULTAS", formatar_moeda_brl(total_multas_anos)),
            ],
            "matriz_1": matriz_1,
            "matriz_2": matriz_2,
            "tabela_3": tabela_3,
            "grafico_linha": graf_linha_ok,
            "grafico_barras": graf_barras_ok,
            "resumo_executivo": (
                f"Base Interna: {total_demandas_unicas:,} processos unicos, sendo {total_pecuniarias:,} "
                f"Multas Pecuniarias ({pct_pecuniaria:.1f}%). Total de multas aplicadas: {formatar_moeda_brl(total_multas_anos)}."
            ).replace(",", "."),
        },
    }

# ==============================================================================
# BLOCO 6: RENDERIZADOR UNIVERSAL DE PDF (IMAGENS, TEXTOS, TABELAS E BOLETINS)
# ==============================================================================

def limpar_texto_pdf(texto):
    """Converte caracteres para latin-1 evitando falhas de codificação na fonte Arial do FPDF."""
    return str(texto).encode("latin-1", "ignore").decode("latin-1")

def desenhar_cabecalho_pagina(pdf, titulo, subtitulo):
    """Desenha o cabeçalho padrão no topo de cada nova página A4 Paisagem."""
    pdf.add_page()
    pdf.set_font("Arial", "B", 11)
    pdf.set_text_color(20, 40, 80)
    pdf.cell(0, 6, limpar_texto_pdf(titulo), ln=True)

    pdf.set_font("Arial", "", 9)
    pdf.set_text_color(90, 90, 90)
    pdf.cell(0, 5, limpar_texto_pdf(subtitulo), ln=True)

    pdf.set_draw_color(200, 200, 200)
    pdf.line(10, 22, 287, 22)
    pdf.ln(3)
    pdf.set_text_color(0, 0, 0)

def desenhar_rodape_fontes(pdf, fontes_links):
    """
    Desenha no rodapé da página A4 Paisagem (y = 200.5 mm) os textos curtos das fontes:
    - Se houver URL: desenha link clicável sublinhado em Azul Petróleo.
    - Se a URL estiver vazia (ex: 'Dados Internos'): desenha apenas o texto limpo, sem link.
    Desativa temporariamente o auto_page_break para evitar criação de página em branco.
    """
    # Mantém qualquer item que tenha um rótulo preenchido (com ou sem URL)
    itens_validos = [
        (limpar_texto_pdf(rotulo).strip(), str(url or "").strip())
        for rotulo, url in (fontes_links or [])
        if str(rotulo or "").strip()
    ]
    if not itens_validos:
        return

    # Salva o estado atual da quebra automática de página (no Bloco 7 é True com margem 15 mm)
    auto_break_anterior = getattr(pdf, "auto_page_break", True)
    margem_b_anterior = getattr(pdf, "b_margin", 15.0)

    try:
        # Desliga a quebra automática antes de escrever em y = 200.5 mm (A4 Paisagem = 210 mm)
        pdf.set_auto_page_break(auto=False)

        # Linha divisória discreta acima do rodapé
        pdf.set_draw_color(205, 222, 228)
        pdf.line(10, 199.0, 287, 199.0)

        # Rótulo inicial ('Fonte:' no singular ou 'Fontes:' quando houver múltiplos itens)
        pdf.set_xy(10, 200.5)
        pdf.set_font("Arial", "B", 7.2)
        pdf.set_text_color(75, 92, 100)
        prefixo = "Fontes: " if len(itens_validos) > 1 else "Fonte: "
        w_pref = pdf.get_string_width(prefixo) + 0.5
        pdf.cell(w_pref, 4.2, prefixo, border=0, align="L")

        # Desenha cada fonte lado a lado separada por ' | '
        for idx, (texto_fonte, url_destino) in enumerate(itens_validos):
            if idx > 0:
                pdf.set_font("Arial", "", 7.2)
                pdf.set_text_color(120, 135, 142)
                sep = "  |  "
                pdf.cell(pdf.get_string_width(sep), 4.2, sep, border=0, align="L")

            # Verifica o espaço horizontal restante até a margem direita (287 mm)
            espaco_restante = 287.0 - pdf.get_x()
            if espaco_restante < 18:
                break

            tem_link = bool(url_destino)
            if tem_link:
                # Estilo link clicável: sublinhado em Azul Petróleo (#0F5C75)
                pdf.set_font("Arial", "U", 7.2)
                pdf.set_text_color(15, 92, 117)
            else:
                # Estilo texto simples para base interna: regular em cinza ardósia, sem link
                pdf.set_font("Arial", "", 7.2)
                pdf.set_text_color(75, 92, 100)

            # Ajusta o texto caso ultrapasse o limite direito da página
            txt_exibir = texto_fonte
            while len(txt_exibir) > 6 and pdf.get_string_width(txt_exibir) > espaco_restante:
                txt_exibir = txt_exibir[:-4] + "..."

            w_item = min(pdf.get_string_width(txt_exibir) + 0.5, espaco_restante)
            if tem_link:
                pdf.cell(w_item, 4.2, txt_exibir, border=0, align="L", link=url_destino)
            else:
                pdf.cell(w_item, 4.2, txt_exibir, border=0, align="L")

        # Restaura cor e fonte padrão
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Arial", "", 9)
    finally:
        # Restaura exatamente a configuração anterior de quebra de página do FPDF
        pdf.set_auto_page_break(auto=auto_break_anterior, margin=margem_b_anterior)

def desenhar_cabecalho_boletim_ans(pdf, titulo, subtitulo, pagina_tag):
    """Cabeçalho institucional azul petróleo no padrão do painel ANS."""
    pdf.add_page()
    pdf.set_fill_color(15, 92, 117)  # Azul Petróleo Escuro (#0F5C75)
    pdf.rect(10, 8, 277, 15, "F")

    pdf.set_xy(14, 10)
    pdf.set_font("Arial", "B", 11.5)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(225, 6, limpar_texto_pdf(titulo))

    pdf.set_font("Arial", "B", 8.5)
    pdf.set_text_color(212, 232, 239)  # Azul Claro Destaque
    pdf.cell(44, 6, limpar_texto_pdf(pagina_tag), align="R", ln=True)

    pdf.set_xy(14, 16.5)
    pdf.set_font("Arial", "", 8.2)
    pdf.set_text_color(230, 242, 246)
    pdf.cell(269, 5, limpar_texto_pdf(subtitulo), ln=True)


def desenhar_kpi_strip_ans(pdf, y_top, kpis):
    """Desenha faixa horizontal com 4 cartões de indicadores em tons de azul institucional."""
    largura, gap, x_cur = 67.0, 3.0, 10.0
    for rotulo, valor in kpis:
        pdf.set_fill_color(235, 244, 247)   # Fundo Azul Gelo Suave
        pdf.set_draw_color(184, 212, 222)   # Borda Azul Acinzentado
        pdf.rect(x_cur, y_top, largura, 14, "DF")

        pdf.set_fill_color(15, 92, 117)     # Filete superior Azul Petróleo
        pdf.rect(x_cur, y_top, largura, 1.4, "F")

        pdf.set_xy(x_cur + 1.5, y_top + 2.2)
        pdf.set_font("Arial", "B", 6.8)
        pdf.set_text_color(35, 82, 98)      # Rótulo Azul Ardósia
        pdf.cell(largura - 3, 3.8, limpar_texto_pdf(rotulo), align="C")

        val_limpo = limpar_texto_pdf(valor)[:36]
        tam_fonte = 7.6 if len(val_limpo) > 24 else 9.0
        pdf.set_xy(x_cur + 1.5, y_top + 6.8)
        pdf.set_font("Arial", "B", tam_fonte)
        pdf.set_text_color(15, 92, 117)     # Valor em Azul Petróleo Escuro
        pdf.cell(largura - 3, 5.2, val_limpo, align="C")

        x_cur += largura + gap


def desenhar_par_tabela_grafico_ans(pdf, y_inicio, altura_bloco, titulo_sec, tabela_dict, caminho_grafico):
    """Desenha um bloco horizontal: Tabela zebrada azul à esquerda e Gráfico à direita."""
    pdf.set_fill_color(235, 244, 247)   # Faixa Azul Gelo Suave
    pdf.rect(10, y_inicio, 277, 6.2, "F")
    pdf.set_fill_color(15, 92, 117)     # Filete lateral Azul Petróleo
    pdf.rect(10, y_inicio, 2.0, 6.2, "F")

    pdf.set_xy(14, y_inicio + 0.6)
    pdf.set_font("Arial", "B", 9.0)
    pdf.set_text_color(15, 92, 117)
    pdf.cell(270, 5, limpar_texto_pdf(titulo_sec))

    y_conteudo = y_inicio + 7.8
    altura_util = altura_bloco - 8.5

    colunas = tabela_dict.get("colunas", ["Categoria", "Qtd", "%"])
    linhas = tabela_dict.get("linhas", [])
    larguras_col = [76.0, 24.0, 22.0]
    n_rows = max(len(linhas) + 1, 2)
    h_row = min(6.2, max(4.4, altura_util / n_rows))

    # Cabeçalho da tabela em Azul Petróleo
    pdf.set_fill_color(15, 92, 117)
    pdf.set_draw_color(184, 212, 222)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Arial", "B", 7.6)
    x_t = 10.0
    for idx_c, (c_nome, w_c) in enumerate(zip(colunas, larguras_col)):
        pdf.set_xy(x_t, y_conteudo)
        pdf.cell(w_c, h_row, limpar_texto_pdf(c_nome), border=1, align="L" if idx_c == 0 else "R", fill=True)
        x_t += w_c

    y_r = y_conteudo + h_row
    for r_idx, row in enumerate(linhas):
        eh_total = (r_idx == len(linhas) - 1)
        if eh_total:
            pdf.set_fill_color(212, 232, 239)  # Linha Total em Azul Claro Destaque
            pdf.set_font("Arial", "B", 7.6)
            pdf.set_text_color(11, 67, 86)
        else:
            if r_idx % 2 == 1:
                pdf.set_fill_color(244, 249, 251)  # Zebra Azul Neve
            else:
                pdf.set_fill_color(255, 255, 255)
            pdf.set_font("Arial", "", 7.4)
            pdf.set_text_color(28, 46, 54)

        x_t = 10.0
        for idx_c, (val_c, w_c) in enumerate(zip(row, larguras_col)):
            pdf.set_xy(x_t, y_r)
            txt_c = limpar_texto_pdf(str(val_c))
            if idx_c == 0 and len(txt_c) > 40:
                txt_c = txt_c[:38] + "..."
            pdf.cell(w_c, h_row, txt_c, border=1, align="L" if idx_c == 0 else "R", fill=True)
            x_t += w_c
        y_r += h_row

    if caminho_grafico and os.path.exists(caminho_grafico):
        from PIL import Image
        with Image.open(caminho_grafico) as im:
            w_px, h_px = im.size
        escala = min(151.0 / w_px, altura_util / h_px)
        w_mm = w_px * escala
        x_g = 136.0 + (151.0 - w_mm) / 2.0
        _ = pdf.image(caminho_grafico, x=x_g, y=y_conteudo, w=w_mm)

def desenhar_tabela_matriz_ans(pdf, x_ini, y_ini, largura_total, altura_max, titulo_sec, tabela_dict, largura_primeira_col):
    """Desenha faixa de título azul petróleo e tabela/matriz ajustando automaticamente a largura dos anos."""
    pdf.set_fill_color(235, 244, 247)
    pdf.rect(x_ini, y_ini, largura_total, 6.2, "F")
    pdf.set_fill_color(15, 92, 117)
    pdf.rect(x_ini, y_ini, 2.0, 6.2, "F")

    pdf.set_xy(x_ini + 4, y_ini + 0.6)
    pdf.set_font("Arial", "B", 8.8)
    pdf.set_text_color(15, 92, 117)
    pdf.cell(largura_total - 5, 5, limpar_texto_pdf(titulo_sec))

    colunas = tabela_dict.get("colunas", [])
    linhas = tabela_dict.get("linhas", [])
    y_tab = y_ini + 7.8

    if not colunas or not linhas:
        pdf.set_xy(x_ini, y_tab)
        pdf.set_font("Arial", "I", 8.5)
        pdf.set_text_color(80, 95, 102)
        pdf.cell(largura_total, 7, "Sem registros para exibir nesta matriz.")
        return

    n_cols = len(colunas)
    w_first = min(largura_primeira_col, largura_total * 0.45)
    w_rest = (largura_total - w_first) / max(n_cols - 1, 1)
    larguras = [w_first] + [w_rest] * (n_cols - 1)

    n_rows = len(linhas) + 1
    h_row = min(6.6, max(4.2, (altura_max - 8.5) / max(n_rows, 2)))
    tam_fonte = 6.6 if n_cols > 9 else 7.3

    # Cabeçalho da matriz
    pdf.set_fill_color(15, 92, 117)
    pdf.set_draw_color(184, 212, 222)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Arial", "B", tam_fonte)

    x_cur = x_ini
    for idx_c, (c_nome, w_c) in enumerate(zip(colunas, larguras)):
        pdf.set_xy(x_cur, y_tab)
        txt_c = limpar_texto_pdf(str(c_nome))
        if idx_c == 0:
            txt_c = f" {txt_c}"
        pdf.cell(w_c, h_row, txt_c, border=1, align="L" if idx_c == 0 else "C", fill=True)
        x_cur += w_c

    # Linhas de dados + linha final de Total
    y_r = y_tab + h_row
    for r_idx, row in enumerate(linhas):
        eh_total = (r_idx == len(linhas) - 1) and (str(row[0]).strip().lower() == "total")
        if eh_total:
            pdf.set_fill_color(212, 232, 239)
            pdf.set_font("Arial", "B", tam_fonte)
            pdf.set_text_color(11, 67, 86)
        else:
            pdf.set_fill_color(244, 249, 251) if r_idx % 2 == 1 else pdf.set_fill_color(255, 255, 255)
            pdf.set_font("Arial", "B" if r_idx == len(linhas) - 1 else "", tam_fonte)
            pdf.set_text_color(28, 46, 54)

        x_cur = x_ini
        for idx_c, (val_c, w_c) in enumerate(zip(row, larguras)):
            pdf.set_xy(x_cur, y_r)
            txt_v = limpar_texto_pdf(str(val_c))
            if idx_c == 0:
                max_chars = max(14, int(w_c * 0.52))
                if len(txt_v) > max_chars:
                    txt_v = txt_v[: max_chars - 2] + ".."
                txt_v = f" {txt_v}"
            pdf.cell(w_c, h_row, txt_v, border=1, align="L" if idx_c == 0 else "C", fill=True)
            x_cur += w_c
        y_r += h_row

def renderizar_bloco_no_pdf(pdf, resultado_bloco):
    """
    Recebe o dicionário padronizado de qualquer motor e desenha no PDF
    conforme o formato: 'imagem', 'texto', 'tabela', 'estatisticas_nip' ou 'contabil_diops'.
    """
    # Proteção contra blocos vazios/None
    if not isinstance(resultado_bloco, dict):
        return

    formato = resultado_bloco["formato"]
    titulo = resultado_bloco["titulo"]
    subtitulo = resultado_bloco["subtitulo"]
    conteudo = resultado_bloco["conteudo"]

    fontes_links = resultado_bloco.get("fontes_links", [])  # Lista de pares (texto_curto, url)
    
    # --- 1. RENDERIZAÇÃO DE IMAGEM (POWER BI OU PRINT DE SITE) ---
    if formato == "imagem":
        desenhar_cabecalho_pagina(pdf, titulo, subtitulo)
        from PIL import Image
        with Image.open(conteudo) as im:
            w_px, h_px = im.size
        escala = min(277.0 / w_px, 172.0 / h_px)
        w_mm = w_px * escala
        x_centralizado = 10.0 + (277.0 - w_mm) / 2.0
        _ = pdf.image(conteudo, x=x_centralizado, y=24, w=w_mm)
        desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável no rodapé

    # --- 2. RENDERIZAÇÃO DE TEXTO EXTRAÍDO DE PDF PÚBLICO ---
    elif formato == "texto":
        desenhar_cabecalho_pagina(pdf, titulo, subtitulo)
        pdf.set_xy(10, 25)
        pdf.set_font("Arial", "", 10)
        texto_limpo = limpar_texto_pdf(conteudo)
        pdf.multi_cell(w=277, h=5.5, txt=texto_limpo)
        desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável no rodapé

    # --- 3. RENDERIZAÇÃO DE TABELA (EXCEL, CSV OU TABELA DE PDF) ---
    elif formato == "tabela":
        desenhar_cabecalho_pagina(pdf, titulo, subtitulo)
        colunas = conteudo["colunas"]
        linhas = conteudo["linhas"]
        texto_intro = conteudo.get("texto_intro", "")

        y_atual = 25
        if texto_intro:
            pdf.set_xy(10, y_atual)
            pdf.set_font("Arial", "", 10.5)
            pdf.multi_cell(w=277, h=6, txt=limpar_texto_pdf(texto_intro))
            y_atual = pdf.get_y() + 3

        if not colunas or not linhas:
            pdf.set_xy(10, y_atual)
            pdf.set_font("Arial", "I", 10)
            pdf.cell(0, 8, "Nenhum dado encontrado para os filtros informados.", ln=True)
            desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável no rodapé
            return

        largura_total = 277.0
        largura_col = largura_total / len(colunas)
        altura_linha = 7.0

        def desenhar_cabecalho_tabela():
            pdf.set_fill_color(30, 70, 130)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font("Arial", "B", 9)
            for col in colunas:
                txt_col = limpar_texto_pdf(col)[:30]
                pdf.cell(largura_col, altura_linha + 1, txt_col, border=1, align="C", fill=True)
            pdf.ln()
            pdf.set_text_color(0, 0, 0)
            pdf.set_font("Arial", "", 9)

        pdf.set_xy(10, y_atual)
        desenhar_cabecalho_tabela()

        for idx_linha, linha in enumerate(linhas):
            if pdf.get_y() > 186:
                desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável na página atual
                desenhar_cabecalho_pagina(pdf, f"{titulo} (Continuacao)", subtitulo)
                pdf.set_xy(10, 25)
                desenhar_cabecalho_tabela()

            preencher = (idx_linha % 2 == 1)
            if preencher:
                pdf.set_fill_color(242, 245, 250)

            for valor in linha:
                txt_val = limpar_texto_pdf(valor)[:35]
                pdf.cell(largura_col, altura_linha, txt_val, border=1, align="C", fill=preencher)
            pdf.ln()

        desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável na última página da tabela

    # --- 4. RENDERIZAÇÃO DE ESTATÍSTICAS NIP (2 PÁGINAS BOLETIM VERDE ANS) ---
    elif formato == "estatisticas_nip":
        total_dem = conteudo.get("total_demandas", 0)
        total_fmt = f"{total_dem:,}".replace(",", ".")

        # PÁGINA 1: PERFIL DEMOGRÁFICO (FAIXA ETÁRIA + SEXO)
        desenhar_cabecalho_boletim_ans(pdf, titulo, subtitulo, "PDA NIP | Pagina 1 de 2 (Perfil Demografico)")
        desenhar_kpi_strip_ans(
            pdf,
            y_top=25.5,
            kpis=[
                ("DEMANDAS NIP (NR_DEMANDA)", total_fmt),
                ("FAIXA ETARIA PREDOMINANTE", conteudo.get("lider_idade", "N/D")),
                ("SEXO FEMININO", conteudo.get("pct_feminino", "0,0%")),
                ("SEXO MASCULINO", conteudo.get("pct_masculino", "0,0%")),
            ],
        )

        if total_dem == 0:
            pdf.set_xy(10, 48)
            pdf.set_font("Arial", "I", 10)
            pdf.set_text_color(80, 90, 85)
            pdf.cell(277, 10, "Nenhuma demanda NIP encontrada na base de Dados Abertos para o filtro selecionado.")
            desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável no rodapé
            return

        desenhar_par_tabela_grafico_ans(
            pdf, y_inicio=42.5, altura_bloco=75.0,
            titulo_sec="1. Distribuicao por Faixa Etaria (0-17 a 80+)",
            tabela_dict=conteudo.get("tabela_idade", {}),
            caminho_grafico=conteudo.get("grafico_idade"),
        )
        desenhar_par_tabela_grafico_ans(
            pdf, y_inicio=122.0, altura_bloco=75.0,
            titulo_sec="2. Distribuicao por Sexo do Beneficiario",
            tabela_dict=conteudo.get("tabela_sexo", {}),
            caminho_grafico=conteudo.get("grafico_sexo"),
        )
        desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável na Página 1 PDA NIP

        # PÁGINA 2: CONTRATAÇÃO E CLASSIFICAÇÃO REGULATÓRIA
        desenhar_cabecalho_boletim_ans(pdf, titulo, subtitulo, "PDA NIP | Pagina 2 de 2 (Contratação e Classificação)")
        desenhar_kpi_strip_ans(
            pdf,
            y_top=25.5,
            kpis=[
                ("DEMANDAS NIP (NR_DEMANDA)", total_fmt),
                ("TIPO DE PLANO LIDER", conteudo.get("lider_plano", "N/D")),
                ("INATIVA (%)", conteudo.get("pct_inativa", "0,0%")),
                ("NUCLEO (%)", conteudo.get("pct_nucleo", "0,0%")),
            ],
        )

        desenhar_par_tabela_grafico_ans(
            pdf, y_inicio=42.5, altura_bloco=75.0,
            titulo_sec="3. Distribuicao por Tipo de Plano Contratado",
            tabela_dict=conteudo.get("tabela_plano", {}),
            caminho_grafico=conteudo.get("grafico_plano"),
        )
        desenhar_par_tabela_grafico_ans(
            pdf, y_inicio=122.0, altura_bloco=75.0,
            titulo_sec="4. Distribuicao por Classificacao NIP",
            tabela_dict=conteudo.get("tabela_classif", {}),
            caminho_grafico=conteudo.get("grafico_classif"),
        )
        desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável na Página 2 PDA NIP

    # --- 5. RENDERIZAÇÃO DE DEMONSTRAÇÕES CONTÁBEIS DIOPS (2 PÁGINAS BOLETIM AZUL PETRÓLEO) ---
    elif formato == "contabil_diops":
        p1_lbl = conteudo.get("periodo_1", "4T2025")
        p2_lbl = conteudo.get("periodo_2", "3T2026")

        # ======================================================================
        # PÁGINA 1 DE 2: COMPOSIÇÃO CONTÁBIL EM R$ E GRÁFICO DE VALORES
        # ======================================================================
        desenhar_cabecalho_boletim_ans(
            pdf,
            titulo,
            subtitulo,
            "DIOPS | Pagina 1 de 2 (Valores em R$)",
        )
        desenhar_kpi_strip_ans(pdf, y_top=25.5, kpis=conteudo.get("kpis", []))

        if not conteudo.get("tem_dados"):
            pdf.set_xy(10, 48)
            pdf.set_font("Arial", "I", 10)
            pdf.set_text_color(75, 92, 100)
            pdf.cell(277, 10, "Nenhum registro contabil encontrado para o REG_ANS informado nos arquivos DIOPS.")
            desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável no rodapé
            return

        # Faixa de título da seção principal (Página 1)
        y_sec = 43.5
        pdf.set_fill_color(235, 244, 247)
        pdf.rect(10, y_sec, 277, 6.5, "F")
        pdf.set_fill_color(15, 92, 117)
        pdf.rect(10, y_sec, 2.0, 6.5, "F")

        pdf.set_xy(14, y_sec + 0.7)
        pdf.set_font("Arial", "B", 9.2)
        pdf.set_text_color(15, 92, 117)
        pdf.cell(270, 5, "1. Composicao Contabil por Rubrica (VL_SALDO_FINAL) e Participacao sobre Contraprestacao")

        # Tabela de valores em R$ à esquerda (largura total = 155 mm -> 38 + 22 + 30 + 30 + 17.5 + 17.5)
        y_tab = y_sec + 9.0
        colunas = conteudo.get("colunas", [])
        linhas = conteudo.get("linhas", [])
        larguras_col = [37.0, 21.0, 29.0, 29.0, 19.5, 19.5]
        h_row = 9.0

        pdf.set_fill_color(15, 92, 117)
        pdf.set_draw_color(184, 212, 222)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Arial", "B", 7.2)

        x_t = 10.0
        for idx_c, (c_nome, w_c) in enumerate(zip(colunas, larguras_col)):
            pdf.set_xy(x_t, y_tab)
            alinhamento = "L" if idx_c == 0 else "C"
            txt_cab = f" {limpar_texto_pdf(c_nome)}" if idx_c == 0 else limpar_texto_pdf(c_nome)
            pdf.cell(w_c, h_row, txt_cab, border=1, align=alinhamento, fill=True)
            x_t += w_c

        y_r = y_tab + h_row
        for r_idx, row in enumerate(linhas):
            if r_idx == 0:
                pdf.set_fill_color(212, 232, 239)
                pdf.set_font("Arial", "B", 7.8)
                pdf.set_text_color(11, 67, 86)
            else:
                pdf.set_fill_color(244, 249, 251) if r_idx % 2 == 1 else pdf.set_fill_color(255, 255, 255)
                pdf.set_font("Arial", "", 7.6)
                pdf.set_text_color(28, 46, 54)

            x_t = 10.0
            for idx_c, (val_c, w_c) in enumerate(zip(row, larguras_col)):
                pdf.set_xy(x_t, y_r)
                alinhamento = "L" if idx_c == 0 else ("C" if idx_c == 1 else "R")
                txt_val = limpar_texto_pdf(val_c)

                # Se a célula possuir quebra de linha (\n), desenha a borda e renderiza as linhas centralizadas
                if "\n" in txt_val:
                    pdf.rect(x_t, y_r, w_c, h_row, "DF")
                    partes = txt_val.split("\n")
                    h_sub = (h_row - 1.2) / len(partes)
                    for p_idx, parte in enumerate(partes):
                        pdf.set_xy(x_t, y_r + 0.6 + (p_idx * h_sub))
                        pdf.cell(w_c, h_sub, parte.strip(), border=0, align=alinhamento, fill=False)
                else:
                    if idx_c == 0:
                        txt_val = f" {txt_val}"
                    elif alinhamento == "R":
                        txt_val = f"{txt_val} "
                    pdf.cell(w_c, h_row, txt_val, border=1, align=alinhamento, fill=True)
                x_t += w_c
            y_r += h_row

        # Nota metodológica da Página 1
        pdf.set_xy(10, y_r + 5.0)
        pdf.set_font("Arial", "I", 7.4)
        pdf.set_text_color(75, 92, 100)
        pdf.multi_cell(
            155,
            4.2,
            "Nota: Valores acumulados extraidos da variavel VL_SALDO_FINAL (DIOPS/ANS). "
            "Multas Adm. (466) integram o grupo 46. Desp. Judiciais somam contas de 9 digitos "
            "(411...7) e 8 digitos (4413_9_4).",
        )

        # Gráfico de valores absolutos à direita (x = 168 mm até 287 mm -> 119 mm)
        caminho_graf = conteudo.get("grafico")
        desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável na Página 1 DIOPS
        if caminho_graf and os.path.exists(caminho_graf):
            from PIL import Image
            with Image.open(caminho_graf) as im:
                w_px, h_px = im.size
            escala = min(119.0 / w_px, 145.0 / h_px)
            w_mm = w_px * escala
            x_g = 168.0 + (119.0 - w_mm) / 2.0
            _ = pdf.image(caminho_graf, x=x_g, y=y_tab, w=w_mm)

        # ======================================================================
        # PÁGINA 2 DE 2: INDICADORES CONTÁBEIS (OPERADORA VS. SETOR) + GRÁFICO
        # ======================================================================
        desenhar_cabecalho_boletim_ans(
            pdf,
            f"{titulo} - Comparativo Setorial",
            subtitulo,
            "DIOPS | Pagina 2 de 2 (Indicadores vs. Setor)",
        )
        desenhar_kpi_strip_ans(pdf, y_top=25.5, kpis=conteudo.get("kpis_pagina_2", conteudo.get("kpis", [])))

        # Faixa de título da seção (Página 2)
        y_sec2 = 43.5
        pdf.set_fill_color(235, 244, 247)
        pdf.rect(10, y_sec2, 277, 6.5, "F")
        pdf.set_fill_color(15, 92, 117)
        pdf.rect(10, y_sec2, 2.0, 6.5, "F")

        pdf.set_xy(14, y_sec2 + 0.7)
        pdf.set_font("Arial", "B", 9.2)
        pdf.set_text_color(15, 92, 117)
        pdf.cell(270, 5, f"2. Indicadores Contabeis: Operadora Selecionada vs. Media Ponderada do Setor ({p1_lbl} e {p2_lbl})")

        # Tabela comparativa ampla à esquerda (largura total = 144 mm -> 64 + 20 + 20 + 20 + 20)
        y_tab2 = y_sec2 + 9.0
        cols_ind = conteudo.get("colunas_indicadores", [])
        linhas_ind = conteudo.get("linhas_indicadores", [])
        larguras_ind = [64.0, 20.0, 20.0, 20.0, 20.0]
        h_row_ind = 8.8

        pdf.set_fill_color(15, 92, 117)
        pdf.set_draw_color(184, 212, 222)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Arial", "B", 7.4)

        x_t = 10.0
        for idx_c, (c_nome, w_c) in enumerate(zip(cols_ind, larguras_ind)):
            pdf.set_xy(x_t, y_tab2)
            txt_cab = f" {limpar_texto_pdf(c_nome)}" if idx_c == 0 else limpar_texto_pdf(c_nome)
            pdf.cell(w_c, h_row_ind, txt_cab, border=1, align="L" if idx_c == 0 else "C", fill=True)
            x_t += w_c

        y_r2 = y_tab2 + h_row_ind
        for r_idx, row in enumerate(linhas_ind):
            pdf.set_fill_color(244, 249, 251) if r_idx % 2 == 1 else pdf.set_fill_color(255, 255, 255)
            pdf.set_text_color(28, 46, 54)

            x_t = 10.0
            for idx_c, (val_c, w_c) in enumerate(zip(row, larguras_ind)):
                pdf.set_xy(x_t, y_r2)
                # Destaca as colunas da Operadora em negrito azul e as do Setor em fonte regular
                eh_col_op = idx_c in (0, 1, 3)
                pdf.set_font("Arial", "B" if eh_col_op else "", 7.5)
                if idx_c in (1, 3):
                    pdf.set_text_color(15, 92, 117)
                else:
                    pdf.set_text_color(28, 46, 54)

                txt_val = f" {limpar_texto_pdf(val_c)}" if idx_c == 0 else limpar_texto_pdf(val_c)
                pdf.cell(w_c, h_row_ind, txt_val, border=1, align="L" if idx_c == 0 else "C", fill=True)
                x_t += w_c
            y_r2 += h_row_ind

        # Nota metodológica da Página 2
        pdf.set_xy(10, y_r2 + 5.0)
        pdf.set_font("Arial", "I", 7.4)
        pdf.set_text_color(75, 92, 100)
        pdf.multi_cell(
            144,
            4.2,
            "Nota Metodologica: A media do setor representa o indicador agregado (media ponderada) "
            "calculado sobre a soma total das contas de todas as operadoras presentes na base DIOPS "
            "de cada trimestre.",
        )

        # Gráfico comparativo de indicadores à direita (x = 158 mm até 287 mm -> 129 mm)
        caminho_graf_ind = conteudo.get("grafico_indicadores")
        desenhar_rodape_fontes(pdf, fontes_links)  # Link clicável na Página 2 DIOPS
        
        if caminho_graf_ind and os.path.exists(caminho_graf_ind):
            from PIL import Image
            with Image.open(caminho_graf_ind) as im:
                w_px, h_px = im.size
            escala = min(129.0 / w_px, 145.0 / h_px)
            w_mm = w_px * escala
            x_g2 = 158.0 + (129.0 - w_mm) / 2.0
            _ = pdf.image(caminho_graf_ind, x=x_g2, y=y_tab2, w=w_mm)


    # --- 6. RENDERIZAÇÃO DE PROCESSOS SANCIONADORES / MULTAS (2 PÁGINAS AZUL PETRÓLEO) ---
    elif formato == "boletim_multas_local":
        periodo_dec_lbl = conteudo.get("periodo_decisao", "Serie Historica")
        titulo_pag1 = f"Processos Sancionadores e Multas ANS - {periodo_dec_lbl}"
        titulo_pag2 = f"Processos Sancionadores e Multas ANS - {periodo_dec_lbl} (Multas e Evolucao)"

        # ======================================================================
        # PÁGINA 1 DE 2: KPIs + MATRIZ 1 (ANO DEMANDA x AUTO) + MATRIZ 2 (PENALIDADES)
        # ======================================================================
        desenhar_cabecalho_boletim_ans(
            pdf,
            titulo_pag1,
            subtitulo,
            "Sancionador | Pagina 1 de 2 (Processos e Multas)",
        )
        desenhar_kpi_strip_ans(pdf, y_top=25.5, kpis=conteudo.get("kpis", []))

        if not conteudo.get("tem_dados"):
            pdf.set_xy(10, 48)
            pdf.set_font("Arial", "I", 10)
            pdf.set_text_color(75, 92, 100)
            pdf.cell(277, 10, limpar_texto_pdf(conteudo.get("mensagem", "Sem dados na base local.")))
            desenhar_rodape_fontes(pdf, fontes_links)  # Rodapé 'Fonte: Dados Internos' (sem link)
            return

        # Esquerda (x=10, w=146): Informação 1 - Matriz ANO_DEMANDA x ANO_AUTO
        desenhar_tabela_matriz_ans(
            pdf,
            x_ini=10.0,
            y_ini=43.0,
            largura_total=146.0,
            altura_max=152.0,
            titulo_sec="1. Total de Processos: Ano da Demanda x Ano do Auto",
            tabela_dict=conteudo.get("matriz_1", {}),
            largura_primeira_col=28.0,
        )

        # Direita (x=160, w=127): Informação 2 - Matriz DE_TIPO_PENALIDADE x ANO_DEC
        desenhar_tabela_matriz_ans(
            pdf,
            x_ini=160.0,
            y_ini=43.0,
            largura_total=127.0,
            altura_max=152.0,
            titulo_sec="2. Total de Processos por Tipo de Penalidade e Ano Decisao",
            tabela_dict=conteudo.get("matriz_2", {}),
            largura_primeira_col=48.0,
        )

        desenhar_rodape_fontes(pdf, fontes_links)  # Rodapé 'Fonte: Dados Internos' na Página 1
        
        # ======================================================================
        # PÁGINA 2 DE 2: TABELA 3 (TOTAL DE MULTAS) + 2 GRÁFICOS EVOLUTIVOS
        # ======================================================================
        desenhar_cabecalho_boletim_ans(
            pdf,
            titulo_pag2,
            subtitulo,
            "Sancionador | Pagina 2 de 2 (Processos e Multas)",
        )

        # Esquerda (x=10, w=94): Informação 3 - Total de Multas (VL_MULTA) por ANO_DEC
        desenhar_tabela_matriz_ans(
            pdf,
            x_ini=10.0,
            y_ini=27.0,
            largura_total=94.0,
            altura_max=165.0,
            titulo_sec="3. Total de Multas (R$) por Ano Decisao",
            tabela_dict=conteudo.get("tabela_3", {}),
            largura_primeira_col=24.0,
        )

        # Direita (x=108 até 287 -> w=179): Informação 4 - 2 Gráficos empilhados ou lado a lado
        from PIL import Image
        graf_linha = conteudo.get("grafico_linha")
        graf_barras = conteudo.get("grafico_barras")

        if graf_linha and os.path.exists(graf_linha):
            with Image.open(graf_linha) as im:
                w_px, h_px = im.size
            esc = min(175.0 / w_px, 80.0 / h_px)
            w_mm = w_px * esc
            _ = pdf.image(graf_linha, x=110.0 + (175.0 - w_mm) / 2.0, y=27.0, w=w_mm)

        if graf_barras and os.path.exists(graf_barras):
            with Image.open(graf_barras) as im:
                w_px, h_px = im.size
            esc = min(175.0 / w_px, 80.0 / h_px)
            w_mm = w_px * esc
            _ = pdf.image(graf_barras, x=110.0 + (175.0 - w_mm) / 2.0, y=113.0, w=w_mm)

        desenhar_rodape_fontes(pdf, fontes_links)  # Rodapé 'Fonte: Dados Internos' na Página 1

# ==============================================================================
# BLOCO 8: RELATÓRIO EXECUTIVO PADRONIZADO PARA DIRETORIA (A4 RETRATO)
# ==============================================================================
# Paleta de cores isolada no topo para facilitar trocas futuras de identidade visual
COR_EXEC_PRIMARIA = (15, 92, 117)      # Azul Petróleo Escuro (#0F5C75)
COR_EXEC_SECUNDARIA = (59, 139, 165)   # Azul Petróleo Médio (#3B8BA5)
COR_EXEC_SUAVE = (235, 244, 247)       # Azul Gelo Suave (#EBF4F7)
COR_EXEC_FUNDO_CARD = (244, 249, 251)  # Azul Neve (#F4F9FB)
COR_EXEC_BORDA = (184, 212, 222)       # Borda Azul Acinzentado (#B8D4DE)
COR_EXEC_TEXTO_ESC = (22, 54, 66)      # Texto Principal Escuro (#163642)
COR_EXEC_TEXTO_SUAVE = (75, 92, 100)   # Texto Secundário / Rodapé

# ------------------------------------------------------------------------------
# MAPA DECLARATIVO DO RELATÓRIO EXECUTIVO (EXTENSÍVEL)
# ------------------------------------------------------------------------------
# Cada chave corresponde a uma página real do Relatório Completo:
# - "incluir": True/False -> liga ou desliga a página no Executivo sem mexer no Completo.
# - "titulo_exec": título exibido no cabeçalho do cartão (25% da altura útil da folha).
# - "campos": lista de tuplas (Rótulo no PDF, chave_no_dicionario_extraido).
#   Para acrescentar novas informações no futuro, basta adicionar outra tupla nesta lista.
MAPA_EXECUTIVO = {
    # Página 1: Painel 1 - Pág. 3 (Visão por UF)
    "p1_pag3": {
        "incluir": True,
        "titulo_exec": "Demandas NIP - Visao por UF",
        "campos": [
            ("Total Demandas NIP (Medico-Hospitalar)", "demandas_med"),
            ("Media Beneficiarios (Medico-Hospitalar)", "benef_med"),
            ("Total Demandas NIP (Exclusiv. Odontologico)", "demandas_odo"),
            ("Media Beneficiarios (Exclusiv. Odontologico)", "benef_odo"),
        ],
    },
    # Página 2: Painel 1 - Pág. 4 (Histórico Quantitativo)
    "p1_pag4": {
        "incluir": True,
        "titulo_exec": "Historico - Quantitativo de Demandas NIP",
        "campos": [
            ("Quantidade Total (Operadora)", "qtd_total_op"),
            ("Media Mensal (Operadora)", "media_mensal_op"),
        ],
    },
    # Página 3: Painel 1 - Pág. 6 (Visão por Operadora - Geral)
    "p1_pag6": {
        "incluir": True,
        "titulo_exec": "Visao por Operadora - Perfil Geral",
        "campos": [
            ("Media de Beneficiarios", "media_benef_op"),
            ("Porte da Operadora", "porte_op"),
        ],
    },
    # Página 4: Painel 1 - Pág. 6 (Matriz Tema/Subtema)
    "p1_pag6_tema_subtema": {
        "incluir": True,
        "titulo_exec": "Demandas NIP - Top 3 Subtemas",
        "campos": [
            ("1o Subtema", "top_sub_1"),
            ("2o Subtema", "top_sub_2"),
            ("3o Subtema", "top_sub_3"),
        ],
    },
    # Página 5: Painel 2 - Pág. 23 (Margem de Lucro Líquido - Oculto conforme curadoria)
    "p2_pag23": {
        "incluir": False,
        "titulo_exec": "Indicadores de Resultado - Margem de Lucro Liquido",
        "campos": [],
    },
    # Página 6: PDA NIP - Página 1 (Perfil Demográfico)
    "csv_nip_estatisticas_p1": {
        "incluir": True,
        "titulo_exec": "Estatisticas PDA NIP - Perfil Demografico",
        "campos": [
            ("Faixa Etaria Predominante", "faixa_etaria_lider"),
            ("Sexo Feminino (%)", "sexo_feminino_pct"),
            ("Sexo Masculino (%)", "sexo_masculino_pct"),
        ],
    },
    # Página 7: PDA NIP - Página 2 (Contratação e Classificação)
    "csv_nip_estatisticas_p2": {
        "incluir": True,
        "titulo_exec": "Estatisticas PDA NIP - Contratacao e Classificacao",
        "campos": [
            ("Tipo de Plano Lider", "plano_lider"),
            ("Classificacao Inativa (%)", "inativa_pct"),
            ("Classificacao Nucleo (%)", "nucleo_pct"),
        ],
    },
    # Página 8: Painel 3 (IGR) - Médico-Hospitalar
    "p3_pag7": {
        "incluir": True,
        "titulo_exec": "IGR - Segmento Medico-Hospitalar",
        "campos": [
            ("IGR Medico-Hospitalar", "igr_valor"),
        ],
    },
    # Página 9: Painel 3 (IGR) - Exclusivamente Odontológico
    "p3_pag7_odontologico": {
        "incluir": True,
        "titulo_exec": "IGR - Segmento Exclusivamente Odontologico",
        "campos": [
            ("IGR Exclusivamente Odontologico", "igr_valor"),
        ],
    },
    # Página 10: Painel 4 (TIR) - Visão por Operadora
    "p4_pag7_tir": {
        "incluir": True,
        "titulo_exec": "TIR - Taxa de Intermediacao Resolvida",
        "campos": [
            ("TIR (Taxa de Intermediacao Resolvida)", "tir_valor"),
        ],
    },
    # Página 11: DIOPS Contábil - Página 1 (Valores em R$ do último período)
    "diops_contabil_zip_p1": {
        "incluir": True,
        "titulo_exec": "Demonstracoes Contabeis (DIOPS) - Valores em R$",
        "campos": [
            ("Contraprestacao (Ultimo Periodo)", "contraprestacao_p2"),
            ("Despesa Assistencial (Ultimo Periodo)", "desp_assistencial_p2"),
            ("Multas Administrativas (Ultimo Periodo)", "multas_adm_p2"),
            ("Despesas Judiciais (Ultimo Periodo)", "desp_judiciais_p2"),
        ],
    },
    # Página 12: DIOPS Contábil - Página 2 (Indicadores do último período)
    "diops_contabil_zip_p2": {
        "incluir": True,
        "titulo_exec": "Demonstracoes Contabeis (DIOPS) - Indicadores (%)",
        "campos": [
            ("Sinistralidade (Ultimo Periodo)", "sinistralidade_p2"),
            ("Indice Combinado (Ultimo Periodo)", "indice_combinado_p2"),
            ("Multas / Desp. Administrativa", "multas_sobre_adm_p2"),
            ("Desp. Judiciais / Desp. Assistencial", "judiciais_sobre_assist_p2"),
        ],
    },
    # Página 13: Processos Sancionadores - Página 1 (Visão Geral e Multas)
    "base_local_multas_zip_p1": {
        "incluir": True,
        "titulo_exec": "Processos Sancionadores e Multas ANS",
        "campos": [
            ("Periodo de Decisao", "periodo_decisao"),
            ("Total de Processos", "total_processos"),
            ("Total de Multas Pecuniarias", "total_pecuniarias"),
            ("Valor Total de Multas (R$)", "valor_total_multas"),
        ],
    },
    # Página 14: Processos Sancionadores - Página 2 (Oculto conforme curadoria)
    "base_local_multas_zip_p2": {
        "incluir": False,
        "titulo_exec": "Processos Sancionadores - Evolucao Anual",
        "campos": [],
    },
}

class PDFExecutivoDiretoria(FPDF):
    """PDF executivo A4 Retrato em Azul Petróleo com 5 cartões de síntese por página."""
    def __init__(self, operadora_txt, periodo_txt):
        super().__init__(orientation="P", unit="mm", format="A4")
        self.operadora_txt = limpar_texto_pdf(operadora_txt)
        self.periodo_txt = limpar_texto_pdf(periodo_txt)
        self.data_emissao = datetime.now().strftime("%d/%m/%Y")
        self.alias_nb_pages()

    def header(self):
        # Barra institucional superior em Azul Petróleo (#0F5C75)
        self.set_fill_color(*COR_EXEC_PRIMARIA)
        self.rect(12, 10, 186, 23, style="F", round_corners=True, corner_radius=2.5)

        self.set_xy(17, 13.5)
        self.set_font("Arial", "B", 13.0)
        self.set_text_color(255, 255, 255)
        self.cell(176, 6.5, "Relatorio Executivo - Sintese de Indicadores ANS", ln=True)

        # Linha 1 de metadados: Operadora Selecionada (código + razão social quando capturada)
        self.set_xy(17, 20.5)
        self.set_font("Arial", "B", 8.0)
        self.set_text_color(230, 242, 246)
        self.cell(176, 4.5, limpar_texto_pdf(f"Operadora: {self.operadora_txt[:82]}"), ln=True)

        # Linha 2 de metadados: Período Selecionado e Data de Emissão
        self.set_xy(17, 25.5)
        self.set_font("Arial", "", 8.0)
        self.set_text_color(212, 232, 239)
        self.cell(
            176,
            4.5,
            limpar_texto_pdf(f"Periodo Selecionado: {self.periodo_txt}   |   Data de Emissao: {self.data_emissao}"),
            ln=True,
        )
        self.set_y(38)

    def footer(self):
        # Rodapé institucional limpo (sem links externos e sem alertas operacionais)
        self.set_y(-13)
        self.set_draw_color(*COR_EXEC_BORDA)
        self.line(12, self.get_y(), 198, self.get_y())
        self.set_font("Arial", "", 7.5)
        self.set_text_color(*COR_EXEC_TEXTO_SUAVE)
        self.cell(145, 7, f"Relatorio Executivo ANS | Emitido em {self.data_emissao}")
        self.cell(41, 7, f"Pagina {self.page_no()} de {{nb}}", align="R")

def _normalizar_chave_exec(texto):
    """Remove acentos e padroniza texto em minúsculas para matching seguro de rótulos."""
    s = unicodedata.normalize("NFKD", str(texto or "")).encode("ASCII", "ignore").decode("ASCII")
    return re.sub(r"\s+", " ", s).lower().strip()

def _buscar_cartao_por_rotulo(cartoes, palavras_chave, indice_fallback=None, excluir=None, apenas_numerico=True):
    """
    Procura o valor de um cartão pelo rótulo capturado no DOM do Power BI.
    Quando apenas_numerico=True, ignora textos sem dígitos (ex: 'Ativa') e usa
    o índice posicional entre os cartões numéricos como fallback seguro.
    """
    excluir = excluir or []
    candidatos = [
        (str(val).strip(), str(rot).strip())
        for val, rot in cartoes
        if not apenas_numerico or any(ch.isdigit() for ch in str(val))
    ]

    for val, rot in candidatos:
        rot_norm = _normalizar_chave_exec(rot)
        val_norm = _normalizar_chave_exec(val)
        if any(ex in rot_norm or ex in val_norm for ex in excluir):
            continue
        if all(pk in rot_norm for pk in palavras_chave):
            return val

    if indice_fallback is not None and 0 <= indice_fallback < len(candidatos):
        return candidatos[indice_fallback][0]
    return "N/D"


def _extrair_dicionario_pagina(id_pagina, bloco):
    """
    Constrói o dicionário {chave: valor} específico de cada página do relatório
    a partir dos dados capturados no DOM (Power BI) ou nos motores estruturados.
    """
    conteudo = bloco.get("conteudo", {}) if isinstance(bloco.get("conteudo"), dict) else {}
    dados_pbi = bloco.get("dados_exec", {}) if isinstance(bloco.get("dados_exec"), dict) else {}
    cartoes = dados_pbi.get("cartoes", [])
    top_subs = dados_pbi.get("top_subtemas", [])

    # --- PÁGINA 1: PAINEL 1 - PÁG. 3 (VISÃO POR UF) ---
    if id_pagina == "p1_pag3":
        # Ordem visual na tela: [0..2] Médico-Hospitalar | [3..5] Exclusivamente Odontológico
        return {
            "demandas_med": cartoes[0][0] if len(cartoes) > 0 else "N/D",
            "benef_med": cartoes[2][0] if len(cartoes) > 2 else "N/D",
            "demandas_odo": cartoes[3][0] if len(cartoes) > 3 else "N/D",
            "benef_odo": cartoes[5][0] if len(cartoes) > 5 else "N/D",
        }

    # --- PÁGINA 2: PAINEL 1 - PÁG. 4 (HISTÓRICO QUANTITATIVO) ---
    if id_pagina == "p1_pag4":
        # Filtra apenas cartões numéricos para ignorar 'Ativa' / 'Situação da OPS'
        nums_p4 = [val for val, _ in cartoes if any(ch.isdigit() for ch in str(val))]
        return {
            "qtd_total_op": nums_p4[0] if len(nums_p4) > 0 else "N/D",
            "media_mensal_op": nums_p4[1] if len(nums_p4) > 1 else "N/D",
        }

    # --- PÁGINA 3: PAINEL 1 - PÁG. 6 (VISÃO POR OPERADORA - GERAL) ---
    if id_pagina == "p1_pag6":
        med_benef = _buscar_cartao_por_rotulo(cartoes, ["beneficiario"], indice_fallback=2, apenas_numerico=True)
        porte = _buscar_cartao_por_rotulo(cartoes, ["porte"], indice_fallback=None, apenas_numerico=False)
        if porte == "N/D":
            for val, _ in cartoes:
                if _normalizar_chave_exec(val) in ("grande", "medio", "pequeno"):
                    porte = val
                    break
        return {
            "media_benef_op": med_benef,
            "porte_op": porte,
        }

    # --- PÁGINA 4: PAINEL 1 - PÁG. 6 (TOP 3 SUBTEMAS) ---
    if id_pagina == "p1_pag6_tema_subtema":
        saida_subs = {"top_sub_1": "N/D", "top_sub_2": "N/D", "top_sub_3": "N/D"}
        for idx_s, (nome_s, qtd_s, pct_s) in enumerate(top_subs[:3], start=1):
            saida_subs[f"top_sub_{idx_s}"] = f"{nome_s}: {qtd_s} ({pct_s})"
        return saida_subs

    # --- PÁGINA 6: PDA NIP - PÁGINA 1 (PERFIL DEMOGRÁFICO) ---
    if id_pagina == "csv_nip_estatisticas_p1":
        return {
            "faixa_etaria_lider": conteudo.get("lider_idade", "N/D"),
            "sexo_feminino_pct": conteudo.get("pct_feminino", "0,0%"),
            "sexo_masculino_pct": conteudo.get("pct_masculino", "0,0%"),
        }

    # --- PÁGINA 7: PDA NIP - PÁGINA 2 (CONTRATAÇÃO E CLASSIFICAÇÃO) ---
    if id_pagina == "csv_nip_estatisticas_p2":
        return {
            "plano_lider": conteudo.get("lider_plano", "N/D"),
            "inativa_pct": conteudo.get("pct_inativa", "0,0%"),
            "nucleo_pct": conteudo.get("pct_nucleo", "0,0%"),
        }

    # --- PÁGINAS 8 E 9: PAINEL 3 (IGR MÉDICO-HOSPITALAR E ODONTOLÓGICO) ---
    if id_pagina in ("p3_pag7", "p3_pag7_odontologico"):
        return {"igr_valor": _buscar_cartao_por_rotulo(cartoes, ["igr"], indice_fallback=2)}

    # --- PÁGINA 10: PAINEL 4 (TIR) ---
    if id_pagina == "p4_pag7_tir":
        tir_val = _buscar_cartao_por_rotulo(
            cartoes, ["tir"], indice_fallback=0, excluir=["numerador", "denominador"], apenas_numerico=True
        )
        return {"tir_valor": tir_val}

    # --- PÁGINA 11: DIOPS CONTÁBIL - PÁGINA 1 (VALORES EM R$ DO ÚLTIMO PERÍODO) ---
    if id_pagina == "diops_contabil_zip_p1":
        p2_lbl = conteudo.get("periodo_2", "")
        linhas = conteudo.get("linhas", [])
        mapa_rub = {str(r[0]).strip(): (r[3] if len(r) > 3 else "N/D") for r in linhas}
        suf = f" ({p2_lbl})" if p2_lbl else ""
        return {
            "contraprestacao_p2": f"{mapa_rub.get('Contraprestacao', 'N/D')}{suf}",
            "desp_assistencial_p2": f"{mapa_rub.get('Despesa Assistencial', 'N/D')}{suf}",
            "multas_adm_p2": f"{mapa_rub.get('Multas Administrativas', 'N/D')}{suf}",
            "desp_judiciais_p2": f"{mapa_rub.get('Despesas Judiciais', 'N/D')}{suf}",
        }

    # --- PÁGINA 12: DIOPS CONTÁBIL - PÁGINA 2 (INDICADORES DO ÚLTIMO PERÍODO) ---
    if id_pagina == "diops_contabil_zip_p2":
        p2_lbl = conteudo.get("periodo_2", "")
        linhas_ind = conteudo.get("linhas_indicadores", [])

        def _pegar_ind(prefixo):
            for r in linhas_ind:
                if str(r[0]).startswith(prefixo) and len(r) > 3:
                    return str(r[3])
            return "N/D"

        suf = f" ({p2_lbl})" if p2_lbl else ""
        return {
            "sinistralidade_p2": f"{_pegar_ind('Sinistralidade')}{suf}",
            "indice_combinado_p2": f"{_pegar_ind('Indice Combinado')}{suf}",
            "multas_sobre_adm_p2": f"{_pegar_ind('Multas / Desp. Administrativa')}{suf}",
            "judiciais_sobre_assist_p2": f"{_pegar_ind('Desp. Judiciais / Desp. Assistencial')}{suf}",
        }

    # --- PÁGINA 13: PROCESSOS SANCIONADORES E MULTAS - PÁGINA 1 ---
    if id_pagina == "base_local_multas_zip_p1":
        kpis_dict = {str(k): str(v) for k, v in conteudo.get("kpis", [])}
        per_dec = str(conteudo.get("periodo_decisao", "Serie Historica")).replace("Ano de Decisao:", "").strip()
        return {
            "periodo_decisao": per_dec,
            "total_processos": kpis_dict.get("TOTAL DE PROCESSOS", "N/D"),
            "total_pecuniarias": kpis_dict.get("MULTAS PECUNIARIAS (QTD)", "N/D"),
            "valor_total_multas": kpis_dict.get("VALOR TOTAL DE MULTAS", "N/D"),
        }

    return {}

def extrair_itens_executivo(resultados_finais, termo_op):
    """
    Desdobra os blocos nas páginas reais do Relatório Completo, consulta o MAPA_EXECUTIVO
    e devolve (operadora_completa, lista_cartoes_executivos).
    """
    operadora_completa = termo_op
    itens_exec = []
    num_pagina_completo = 0

    for bloco in resultados_finais:
        if not isinstance(bloco, dict):
            continue

        formato = bloco.get("formato")
        id_bloco = bloco.get("id") or formato

        # Tenta enriquecer o cabeçalho com o nome completo da operadora lido do Power BI
        if operadora_completa == termo_op and isinstance(bloco.get("dados_exec"), dict):
            nome_lido = bloco["dados_exec"].get("nome_operadora", "").strip()
            if nome_lido:
                operadora_completa = nome_lido

        # Boletins de 2 páginas geram 2 entradas reais (p1 e p2) para manter 1:1 com o Completo
        if formato == "estatisticas_nip":
            sub_paginas = [
                ("csv_nip_estatisticas_p1", bloco.get("titulo", "Estatisticas PDA NIP")),
                ("csv_nip_estatisticas_p2", bloco.get("titulo", "Estatisticas PDA NIP")),
            ]
        elif formato == "contabil_diops":
            sub_paginas = [
                ("diops_contabil_zip_p1", bloco.get("titulo", "Demonstracoes Contabeis (DIOPS)")),
                ("diops_contabil_zip_p2", bloco.get("titulo", "Demonstracoes Contabeis (DIOPS)")),
            ]
        elif formato == "boletim_multas_local":
            sub_paginas = [
                ("base_local_multas_zip_p1", bloco.get("titulo", "Processos Sancionadores e Multas")),
                ("base_local_multas_zip_p2", bloco.get("titulo", "Processos Sancionadores e Multas")),
            ]
        else:
            sub_paginas = [(id_bloco, bloco.get("titulo", f"Bloco {id_bloco}"))]

        for id_pag, titulo_padrao in sub_paginas:
            num_pagina_completo += 1
            cfg_exec = MAPA_EXECUTIVO.get(id_pag)

            # Se estiver explicitamente oculto no MAPA_EXECUTIVO (ex: Pág. 5 e Pág. 14), pula
            if cfg_exec is not None and not cfg_exec.get("incluir", True):
                continue

            dados_extraidos = _extrair_dicionario_pagina(id_pag, bloco)
            campos_cfg = cfg_exec.get("campos", []) if cfg_exec else []
            pares_exibir = [
                (rotulo, dados_extraidos.get(chave, "N/D"))
                for rotulo, chave in campos_cfg
            ]

            # Fallback automático caso um novo bloco seja adicionado no futuro sem entrada no MAPA_EXECUTIVO
            if not pares_exibir:
                trechos = bloco.get("resumo_tela") or []
                resumo_fb = " | ".join(trechos[:3]) if trechos else "Bloco incluido no Relatorio Completo."
                pares_exibir = [("Sintese", resumo_fb[:140])]

            itens_exec.append({
                "pagina_ref": f"Pag. {num_pagina_completo:02d}",
                "titulo": (cfg_exec.get("titulo_exec") if cfg_exec else titulo_padrao),
                "pares": pares_exibir,
            })

    return operadora_completa, itens_exec

def desenhar_cartao_executivo(pdf, item_exec, y_top, altura_card):
    """
    Desenha um cartão horizontal compacto (~20% da área útil da folha, 5 por página),
    com cabeçalho Azul Gelo, filete Azul Petróleo à esquerda e grade adaptativa
    (1 coluna larga quando os valores são longos como nos Subtemas, ou 2 colunas).
    """
    x_ini = 12.0
    largura = 186.0

    # Fundo suave e borda externa do cartão
    pdf.set_fill_color(*COR_EXEC_FUNDO_CARD)
    pdf.set_draw_color(*COR_EXEC_BORDA)
    pdf.rect(x_ini, y_top, largura, altura_card, "DF")

    # Faixa superior do título do cartão
    h_faixa = 6.4
    pdf.set_fill_color(*COR_EXEC_SUAVE)
    pdf.rect(x_ini, y_top, largura, h_faixa, "F")

    # Filete vertical Azul Petróleo à esquerda
    pdf.set_fill_color(*COR_EXEC_PRIMARIA)
    pdf.rect(x_ini, y_top, 2.2, altura_card, "F")

    # Título do bloco à esquerda e referência da página do Relatório Completo à direita
    pdf.set_xy(x_ini + 4.5, y_top + 1.0)
    pdf.set_font("Arial", "B", 8.6)
    pdf.set_text_color(*COR_EXEC_PRIMARIA)
    pdf.cell(145, 4.4, limpar_texto_pdf(item_exec["titulo"]))

    pdf.set_xy(x_ini + 150, y_top + 1.0)
    pdf.set_font("Arial", "B", 7.4)
    pdf.set_text_color(*COR_EXEC_SECUNDARIA)
    pdf.cell(33, 4.4, limpar_texto_pdf(f"Ref.: {item_exec['pagina_ref']}"), align="R")

    pares = item_exec.get("pares", [])
    n_pares = len(pares)

    # Se houver textos longos (ex: Top 3 Subtemas) ou <= 2 itens, usa 1 coluna larga (178 mm)
    tem_texto_longo = any(len(str(v)) > 34 for _, v in pares)
    cols = 1 if (n_pares <= 2 or tem_texto_longo) else 2
    linhas_grid = max(1, (n_pares + cols - 1) // cols)

    y_corpo = y_top + h_faixa + 1.8
    altura_disponivel = altura_card - h_faixa - 2.6
    h_slot = altura_disponivel / linhas_grid
    w_col = (largura - 8.0) / cols

    for idx_p, (rotulo, valor) in enumerate(pares):
        r_idx = idx_p // cols
        c_idx = idx_p % cols
        x_cel = x_ini + 4.5 + (c_idx * w_col)
        y_cel = y_corpo + (r_idx * h_slot)

        # Quando está em 1 coluna com 3 itens (Subtemas), exibe 'Rótulo: Valor' na mesma linha para caber inteiro
        if cols == 1 and linhas_grid >= 3:
            pdf.set_xy(x_cel, y_cel + 1.2)
            pdf.set_font("Arial", "B", 8.0)
            pdf.set_text_color(*COR_EXEC_TEXTO_SUAVE)
            prefixo = f"{limpar_texto_pdf(rotulo)}: "
            w_pref = pdf.get_string_width(prefixo) + 0.5
            pdf.cell(w_pref, 4.5, prefixo)

            pdf.set_font("Arial", "B", 8.2)
            pdf.set_text_color(*COR_EXEC_TEXTO_ESC)
            pdf.cell(w_col - w_pref - 2.0, 4.5, limpar_texto_pdf(str(valor))[:95])
        else:
            # Layout padrão em 2 linhas dentro da célula (Rótulo acima, Valor abaixo)
            pdf.set_xy(x_cel, y_cel)
            pdf.set_font("Arial", "", 7.3)
            pdf.set_text_color(*COR_EXEC_TEXTO_SUAVE)
            pdf.cell(w_col - 2.0, 3.6, limpar_texto_pdf(rotulo))

            val_txt = limpar_texto_pdf(str(valor))
            tam_v = 8.2 if len(val_txt) > 36 else 9.2
            pdf.set_xy(x_cel, y_cel + 3.7)
            pdf.set_font("Arial", "B", tam_v)
            pdf.set_text_color(*COR_EXEC_TEXTO_ESC)
            pdf.cell(w_col - 2.0, 4.6, val_txt[:85])

def gerar_pdf_executivo_diretoria(resultados_finais, termo_op, periodo_str):
    """
    Gera o Relatório Executivo A4 Retrato em Azul Petróleo com 5 cartões por página
    (20% da altura útil cada), sem caixa de escopo final.
    """
    operadora_completa, itens_exec = extrair_itens_executivo(resultados_finais, termo_op)
    pdf_exec = PDFExecutivoDiretoria(operadora_txt=operadora_completa, periodo_txt=periodo_str)
    pdf_exec.set_auto_page_break(auto=False)
    pdf_exec.add_page()

    # Área útil vertical da página A4 Retrato: de y = 38 mm até y = 278 mm (240 mm)
    # 5 cartões de 44 mm + espaçamento de 3.2 mm = 232.8 mm (20% por cartão, exatamente 5 por folha)
    cartoes_por_pagina = 5
    altura_card = 44.0
    gap_card = 3.2

    for idx, item_exec in enumerate(itens_exec):
        pos_na_pagina = idx % cartoes_por_pagina
        if idx > 0 and pos_na_pagina == 0:
            pdf_exec.add_page()

        y_atual = 38.0 + pos_na_pagina * (altura_card + gap_card)
        desenhar_cartao_executivo(pdf_exec, item_exec, y_atual, altura_card)

    saida_exec = pdf_exec.output()
    return bytes(saida_exec) if isinstance(saida_exec, (bytes, bytearray)) else saida_exec.encode("latin-1")

# ==============================================================================
# BLOCO 7: ORQUESTRADOR PRINCIPAL E GERAÇÃO DO PDF FINAL
# ==============================================================================

modo_saida = st.radio(
    "O que deseja gerar?",
    ["Gerar os dois", "Só Relatório Completo", "Só Relatório Executivo"],
    horizontal=True,
)


class BarraProgressoLimpa:
    """
    Barra de progresso visual verde ANS renderizada em um único st.empty().
    Evita subcontainers nativos que exibem 'None' residual ao finalizar.
    """
    def __init__(self):
        self._box = st.empty()

    def progress(self, valor, text=""):
        pct = max(0, min(100, int(round(float(valor) * 100))))
        self._box.markdown(
            f"""
            <div style="margin: 10px 0 14px 0;">
                <div style="font-size: 0.88rem; color: #1f3328; margin-bottom: 5px; font-weight: 500;">
                    {text} <strong>({pct}%)</strong>
                </div>
                <div style="width: 100%; background-color: #e6efe9; border-radius: 6px; height: 10px; overflow: hidden;">
                    <div style="width: {pct}%; background-color: #006B38; height: 100%; transition: width 0.25s ease;"></div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    def limpar(self):
        self._box.markdown("")


def _executar_orquestracao_bloco7(
    termo,
    itens_selecionados,
    plano_datas,
    usar_periodo_padrao,
    modo_saida,
    mes_ini,
    ano_ini,
    mes_fim,
    ano_fim,
    barra_progresso,
):
    """
    Executa a coleta dos motores e a montagem dos PDFs em uma função isolada,
    preservando a ordem original do catálogo na saída final.
    """
    with tempfile.TemporaryDirectory() as pasta_temp:
        total_etapas = len(itens_selecionados)
        precisa_navegador = any(
            it["tipo"] in ("powerbi", "site_print") for it in itens_selecionados
        )

        # Agrupa itens do mesmo painel Power BI por URL durante a captura (evita recarregar),
        # preservando a ordem original do catálogo na montagem do PDF final
        ordem_execucao = sorted(
            enumerate(itens_selecionados),
            key=lambda par: (
                0 if par[1]["tipo"] == "powerbi" else 1,
                par[1].get("config", {}).get("url", "") if par[1]["tipo"] == "powerbi" else "",
                par[0],
            ),
        )
        resultados_por_indice = {}

        playwright_ctx = sync_playwright().start() if precisa_navegador else None
        browser = None
        page = None

        try:
            if precisa_navegador:
                barra_progresso.progress(0.02, text="Abrindo navegador headless para painéis...")
                browser = playwright_ctx.chromium.launch(headless=True)
                context = browser.new_context(viewport={"width": 1366, "height": 768}, locale="pt-BR")
                page = context.new_page()

            estado_nav = {"url_atual": None, "pagina_atual": 1}

            for passo, (idx_original, item) in enumerate(ordem_execucao):
                # Reserva até 85% da barra para o processamento de todos os motores
                pct_inicio = max(0.02, round((passo / total_etapas) * 0.85, 2))
                barra_progresso.progress(
                    pct_inicio,
                    text=f"Processando ({passo + 1}/{total_etapas}): {item['nome_menu']}...",
                )
                tipo = item["tipo"]

                if tipo == "powerbi":
                    res = executar_motor_powerbi(
                        page, item, termo, plano_datas, usar_periodo_padrao, pasta_temp, estado_nav
                    )
                elif tipo == "site_print":
                    res = executar_motor_site(page, item, termo, pasta_temp, estado_nav)
                elif tipo == "pdf_texto":
                    res = executar_motor_pdf_texto(item, termo)
                elif tipo == "tabela_dados":
                    res = executar_motor_tabela_dados(item, termo)
                elif tipo == "pdf_tabela":
                    res = executar_motor_pdf_tabela(item)
                elif tipo == "csv_estatisticas_nip":
                    res = executar_motor_csv_nip(item, termo, plano_datas, usar_periodo_padrao, pasta_temp)
                elif tipo == "zip_contabil_ans":
                    res = executar_motor_zip_contabil(item, termo, pasta_temp)
                elif tipo == "zip_local_multas":
                    res = executar_motor_zip_local_multas(item, termo, pasta_temp)
                else:
                    raise ValueError(f"Tipo de bloco desconhecido no catálogo: {tipo}")

                # Normaliza o retorno do motor em lista de dicionários válidos
                if isinstance(res, list):
                    resultados_por_indice[idx_original] = [r for r in res if isinstance(r, dict)]
                elif isinstance(res, dict):
                    resultados_por_indice[idx_original] = [res]
                else:
                    resultados_por_indice[idx_original] = []

                # Se não houver mais nenhum bloco visual (powerbi/site_print) na fila,
                # fecha o navegador imediatamente para devolver ~400 MB de RAM aos motores de dados
                if browser is not None:
                    restantes = ordem_execucao[passo + 1:]
                    ainda_usa_navegador = any(
                        it_rest["tipo"] in ("powerbi", "site_print") for _, it_rest in restantes
                    )
                    if not ainda_usa_navegador:
                        browser.close()
                        browser = None
                        if playwright_ctx:
                            playwright_ctx.stop()
                            playwright_ctx = None
                        gc.collect()
                
                pct_fim = round(((passo + 1) / total_etapas) * 0.85, 2)
                barra_progresso.progress(
                    pct_fim,
                    text=f"Concluído ({passo + 1}/{total_etapas}): {item['nome_menu']}",
                )
        finally:
            if browser:
                browser.close()
            if playwright_ctx:
                playwright_ctx.stop()

        # Reconstrói a lista na ordem exata selecionada pelo usuário
        resultados_finais = []
        for idx_original in range(total_etapas):
            resultados_finais.extend(resultados_por_indice.get(idx_original, []))

        # Etapa 2 (85% -> 95%): Montagem do Relatório Consolidado Completo
        pdf_bytes = None
        if modo_saida in ("Gerar os dois", "Só Relatório Completo"):
            barra_progresso.progress(0.88, text="Montando o Relatório Consolidado PDF...")
            pdf = FPDF(orientation="L", unit="mm", format="A4")
            pdf.set_auto_page_break(auto=True, margin=15)
            for bloco_res in resultados_finais:
                renderizar_bloco_no_pdf(pdf, bloco_res)
            saida_pdf = pdf.output()
            pdf_bytes = (
                bytes(saida_pdf)
                if isinstance(saida_pdf, (bytes, bytearray))
                else saida_pdf.encode("latin-1")
            )

        # Etapa 3 (95% -> 100%): Montagem do Relatório Executivo para Diretoria
        pdf_exec_bytes = None
        if modo_saida in ("Gerar os dois", "Só Relatório Executivo"):
            barra_progresso.progress(0.95, text="Gerando Relatório Executivo para Diretoria...")
            periodo_exec = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"
            pdf_exec_bytes = gerar_pdf_executivo_diretoria(resultados_finais, termo, periodo_exec)

        # Verifica se algum painel Power BI falhou na confirmação automática da operadora
        paineis_com_alerta = list(dict.fromkeys(
            b.get("titulo", "Painel Power BI")
            for b in resultados_finais
            if isinstance(b, dict) and not b.get("operadora_validada", True)
        ))

        return pdf_bytes, pdf_exec_bytes, paineis_com_alerta


def _formatar_tempo_execucao(segundos_totais):
    """Formata a duração em texto amigável (ex: '4 minutos e 12 segundos' ou '48 segundos')."""
    total_seg = max(1, int(round(segundos_totais)))
    mins, segs = divmod(total_seg, 60)

    partes = []
    if mins > 0:
        partes.append(f"{mins} {'minuto' if mins == 1 else 'minutos'}")
    if segs > 0 or not partes:
        partes.append(f"{segs} {'segundo' if segs == 1 else 'segundos'}")
    return " e ".join(partes)


if st.button("Gerar Relatório", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ANS ou nome da operadora.")
    elif not itens_selecionados:
        st.warning("Selecione pelo menos um bloco para compor o relatório.")
    else:
        inicio_execucao = time.perf_counter()  # Marca o início exato da geração
        termo = registro.strip()
        plano_datas = gerar_plano_datas(mes_ini, ano_ini, mes_fim, ano_fim)

        # Instancia a barra de progresso limpa em verde ANS já iniciando em 1%
        barra_progresso = BarraProgressoLimpa()
        barra_progresso.progress(0.01, text="Iniciando geração do relatório...")

        try:
            pdf_bytes, pdf_exec_bytes, paineis_com_alerta = _executar_orquestracao_bloco7(
                termo=termo,
                itens_selecionados=itens_selecionados,
                plano_datas=plano_datas,
                usar_periodo_padrao=usar_periodo_padrao,
                modo_saida=modo_saida,
                mes_ini=mes_ini,
                ano_ini=ano_ini,
                mes_fim=mes_fim,
                ano_fim=ano_fim,
                barra_progresso=barra_progresso,
            )

            duracao_txt = _formatar_tempo_execucao(time.perf_counter() - inicio_execucao)

            st.session_state["relatorios_prontos"] = {
                "termo": termo.replace(" ", "_"),
                "pdf_completo": pdf_bytes,
                "pdf_executivo": pdf_exec_bytes,
                "tempo_execucao": duracao_txt,
                "paineis_com_alerta": paineis_com_alerta,
            }

            barra_progresso.limpar()
            if not paineis_com_alerta:
                st.success(f"Relatório(s) pronto(s) para download! | DADOS VALIDADOS | Tempo de execução: {duracao_txt}")
            else:
                lista_str = "; ".join(paineis_com_alerta)
                st.success(f"Relatório(s) gerado(s)! | Tempo de execução: {duracao_txt}")
                st.warning(
                    f"Atenção: Filtro não confirmado em: {lista_str}. Favor RODAR NOVAMENTE."
                )

        except Exception as e:
            import traceback
            barra_progresso.limpar()
            st.error(f"Erro durante a geração do relatório: {e}")
            st.code(traceback.format_exc())

# ==============================================================================
# BOTÕES DE DOWNLOAD PERSISTENTES (SESSION STATE)
# ==============================================================================
prontos = st.session_state.get("relatorios_prontos")
if prontos:
    col_btn1, col_btn2 = st.columns(2)
    if prontos["pdf_completo"]:
        with col_btn1:
            st.download_button(
                label="Baixar Relatório PDF",
                data=prontos["pdf_completo"],
                file_name=f"Relatorio_Consolidado_ANS_{prontos['termo']}.pdf",
                mime="application/pdf",
                use_container_width=True,
                key="dl_pdf_completo",
            )
    if prontos["pdf_executivo"]:
        with col_btn2:
            st.download_button(
                label="Baixar Relatório Executivo",
                data=prontos["pdf_executivo"],
                file_name=f"Relatorio_Executivo_ANS_{prontos['termo']}.pdf",
                mime="application/pdf",
                use_container_width=True,
                key="dl_pdf_executivo",
            )
