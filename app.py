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
ANOS_LISTA = [str(a) for a in range(2023, ANO_ATUAL+1)]

# ==============================================================================
# BLOCO 2: CATÁLOGO DECLARATIVO DE FONTES E PÁGINAS DO RELATÓRIO
# ==============================================================================
# Cada item desta lista representa uma seção/página no PDF final.
# Tipos suportados:
#   - "powerbi"     : Navega no Power BI, aplica regras de filtros e tira print.
#   - "site_print"  : Abre uma URL comum, fecha avisos e tira print da tela/área.
#   - "pdf_texto"   : Baixa um PDF público, extrai textos filtrados e formata parágrafos.
#   - "tabela_dados": Lê um Excel (.xlsx) ou CSV público, filtra e desenha tabela.

URL_PAINEL_1 = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"
URL_PAINEL_2 = "https://app.powerbi.com/view?r=eyJrIjoiM2EyNGY3OGItNWZmYy00ZTJkLWI5YjAtMWU3OTFlZWNmNTYxIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

URL_PDF_1 = "https://www.gov.br/ans/pt-br/acesso-a-informacao/transparencia-e-prestacao-de-contas/prestacao-de-contas/Relatorio_anual_de_gestao__RAG_2025_r07.pdf"
URL_NIP_PDA_2023 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2023.csv"
URL_NIP_PDA_2024 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2024.csv"
URL_NIP_PDA_2025 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2025.csv"
URL_NIP_PDA_2026 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2026.csv"


CATALOGO_RELATORIO = [
    # --- ITEM 1: ATIVO E FUNCIONANDO (PAINEL 1 - PÁG. 3) ---
    {
        "id": "p1_pag3",
        "tipo": "powerbi",
        "nome_menu": "Painel 1 - Pág. 3: Demandas NIP - Visão por UF",
        "titulo_pdf": "Demandas NIP - Visao por UF",
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_1,
            "pagina": 3,
            "regra_operadora": "padrao_busca_texto",
            "regra_periodo": "arvore_ano_mes",
            "params_periodo": {
                "cliques_selecionar_tudo": 2,    # 2 cliques na Pág. 3
                "ano_aberto_padrao": ANO_ATUAL,
                "idx_dropdown_periodo": 2
            },
            # Lista opcional de filtros extras da página (ex: UF, Porte, etc.)
            "filtros_extras": []
        }
    },

    # --- ITEM 2: ATIVO E FUNCIONANDO (PAINEL 1 - PÁG. 4) ---
    {
        "id": "p1_pag4",
        "tipo": "powerbi",
        "nome_menu": "Painel 1 - Pág. 4: Histórico - Quantitativo de Demandas NIP",
        "titulo_pdf": "Historico - Quantitativo de Demandas NIP",
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_1,
            "pagina": 4,
            "regra_operadora": "padrao_busca_texto",
            "regra_periodo": "arvore_ano_mes",
            "params_periodo": {
                "cliques_selecionar_tudo": 2,    # 2 cliques na Pág. 4
                "ano_aberto_padrao": 2023,
                "idx_dropdown_periodo": 1
            },
            "filtros_extras": []
        }
    },

 # --- ITEM 3: NOVO! PAINEL 1 - PÁG. 6 ---
    {
        "id": "p1_pag6",
        "tipo": "powerbi",
        "nome_menu": "Painel 1 - Pág. 6: Visão por Operadora",
        "titulo_pdf": "Visao por Operadora - Demandas x Beneficiarios",
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_1,
            "pagina": 6,
            "regra_operadora": "padrao_busca_texto",
            "regra_periodo": "arvore_ano_mes",
            "params_periodo": {
                "cliques_selecionar_tudo": 1,    # Apenas 1 clique na Pág. 6!
                "ano_aberto_padrao": None,       # Todos os anos vêm recolhidos
                "idx_dropdown_periodo": 4        # É o 5º dropdown da esquerda para a direita (índice 4)
            },
            "filtros_extras": []
        }
    },

    # --- ITEM 4: PAINEL 2 - PÁGINA 23 (INDICADORES DE RESULTADO) ---
    {
        "id": "p2_pag23",
        "tipo": "powerbi",
        "nome_menu": "Painel 2 - Pág. 23: Indicadores de Resultado (Margem de Lucro Líquido)",
        "titulo_pdf": "Indicadores de Resultado - Margem de Lucro Liquido",
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PAINEL_2,
            "pagina": 23,
            "regra_operadora": "desmarcar_tudo_e_buscar",  
            "regra_periodo": None,                   # Esta página não possui filtro de período
            "filtros_extras": []
        }
    },

    
 # --- ITEM 5: TABELA 4.15 DO RELATÓRIO ANUAL DE GESTÃO (PDF PÚBLICO) ---
    {
        "id": "rag_2025_tab_4_15",
        "tipo": "pdf_tabela",
        "nome_menu": "RAG 2025 (PDF) - Tabela 4.15: Demandas de Reclamação (2019-2025)",
        "titulo_pdf": "Demandas de Reclamacao Cadastradas - Setor (2019-2025)",
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PDF_1,
            "pagina": 125,               # Página do arquivo PDF onde está a Tabela 4.15
            "indice_tabela": 0,          # Primeira tabela da página 125
            "texto_intro": "Abaixo, temos o total de demandas de reclamação cadastradas."
        }
    },

 # --- ITEM 6: ESTATÍSTICAS DE DEMANDAS NIP (DADOS ABERTOS CSV ANS) ---
    {
        "id": "csv_nip_estatisticas",
        "tipo": "csv_estatisticas_nip",
        "nome_menu": "Dados Abertos ANS (CSV): Estatísticas NIP (Faixa Etária e Sexo)",
        "titulo_pdf": "Estatisticas de Demandas NIP - Perfil dos Beneficiarios",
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
    mes_fim = st.selectbox("Mês Final:", MESES_LISTA, index=4, disabled=usar_periodo_padrao)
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
def regra_op_padrao_busca_texto(page, termo_busca, config):
    """Abre o slicer 'Operadora', digita o registro/nome e seleciona o resultado."""
    titulo_slicer = config.get("titulo_slicer_operadora", "Operadora")
    slicer_operadora = page.locator("div.slicer-container", has_text=re.compile(titulo_slicer, re.I)).first
    if slicer_operadora.is_visible():
        slicer_operadora.locator("div.slicer-dropdown-menu").first.click()
    else:
        page.locator("div.slicer-dropdown-menu").nth(0).click()
    page.wait_for_timeout(1000)

    caixa_busca = page.locator("input.searchInput:visible").first
    if caixa_busca.is_visible():
        caixa_busca.click()
        page.wait_for_timeout(200)
        caixa_busca.fill("")
        caixa_busca.type(termo_busca, delay=40)
    else:
        page.keyboard.type(termo_busca, delay=40)

    page.wait_for_timeout(1500)

    item_filtrado = page.locator("div.slicerItemContainer:visible", has_text=termo_busca).first
    if item_filtrado.is_visible():
        item_filtrado.click()
    else:
        page.keyboard.press("ArrowDown")
        page.keyboard.press("Enter")
    page.wait_for_timeout(500)

    page.mouse.click(680, 25)
    page.wait_for_timeout(2500)

def regra_op_desmarcar_tudo_e_buscar(page, termo_busca, config):

    # Se for código numérico com zeros à esquerda (ex: '005711'), converte para '5711'
    termo_painel2 = termo_busca.strip().lstrip("0") if termo_busca.strip().isdigit() else termo_busca.strip()
    
    # 1. Localiza o título 'Operadora' e clica 32px abaixo dele (dentro da caixa 'Todos')
    titulo_op = page.get_by_text("Operadora", exact=True).locator("visible=true").first
    box_titulo = titulo_op.bounding_box() if titulo_op.is_visible() else None

    if box_titulo:
        x_caixa = box_titulo["x"] + (box_titulo["width"] / 2)
        y_caixa = box_titulo["y"] + box_titulo["height"] + 22
        page.mouse.click(x_caixa, y_caixa)
    else:
        # Fallback por coordenada relativa na viewport 1366x768 (3º filtro da barra)
        page.mouse.click(555, 195)

    page.wait_for_timeout(1500)

    # 2. Clica no texto 'Selecionar tudo' visível para desmarcar todas as operadoras
    btn_sel_tudo = page.get_by_text(re.compile(r"^\s*(Selecionar tudo|Select all)\s*$", re.I)).locator("visible=true").first
    if btn_sel_tudo.is_visible():
        btn_sel_tudo.click()
        page.wait_for_timeout(1500)

    # 3. Clica no campo de pesquisa visível e digita o registro/nome da operadora
    campo_pesquisa = page.locator("input[placeholder*='Pesquisar']:visible, input[placeholder*='Search']:visible, input.searchInput:visible").first
    if campo_pesquisa.is_visible():
        campo_pesquisa.click()
        page.wait_for_timeout(200)
        campo_pesquisa.fill("")
        campo_pesquisa.press_sequentially(termo_painel2, delay=60)
    else:
        page.keyboard.press("Shift+Tab")
        page.keyboard.type(termo_painel2, delay=60)

    page.wait_for_timeout(1800)

    # 4. Usa o teclado (Seta para Baixo + Espaço) para marcar a operadora filtrada
    page.keyboard.press("ArrowDown")
    page.wait_for_timeout(300)
    page.keyboard.press("Space")
    page.wait_for_timeout(800)

    # 5. Fecha o dropdown clicando na área neutra à esquerda e aguarda o gráfico atualizar
    page.mouse.click(50, 250)
    page.wait_for_timeout(3500)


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

    qtd_cliques_sel_tudo = params.get("cliques_selecionar_tudo", 2)
    ano_aberto = params.get("ano_aberto_padrao", None)
    idx_fallback = params.get("idx_dropdown_periodo", 1)

    slicer_periodo = page.locator("div.slicer-container", has_text=re.compile("Período desejado|Período|Competência", re.I)).first
    if slicer_periodo.is_visible():
        dropdown_alvo = slicer_periodo.locator("div.slicer-dropdown-menu").first
    else:
        dropdown_alvo = page.locator("div.slicer-dropdown-menu").nth(idx_fallback)

    dropdown_alvo.click()
    page.wait_for_timeout(1000)

    # Executa exatamente a quantidade de cliques configurada (0, 1 ou 2)
    for _ in range(qtd_cliques_sel_tudo):
        sel_tudo = page.locator("div.slicerItemContainer:visible", has_text=re.compile("Selecionar tudo|Select all", re.I)).first
        if sel_tudo.is_visible():
            cb = sel_tudo.locator("div.slicerCheckbox").first
            (cb if cb.is_visible() else sel_tudo).click()
            page.wait_for_timeout(1200)

    lista_x, lista_y, limite_inf = obter_geometria_popup(page)

    def centralizar_se_na_borda(item):
        box_it = item.bounding_box()
        if box_it and box_it["y"] > limite_inf:
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 50)
            page.wait_for_timeout(150)

    # Garante rolagem no topo absoluto uma única vez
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
        eh_ano_completo = (len(lista_meses) == 12)

        item_ano_row = rolar_ate_item(page, re.compile(f"^{ano}$"), lista_x, lista_y, max_tentativas=50)
        if not item_ano_row.is_visible():
            continue

        centralizar_se_na_borda(item_ano_row)

        if eh_ano_completo:
            cb_ano = item_ano_row.locator("div.slicerCheckbox").first
            (cb_ano if cb_ano.is_visible() else item_ano_row).click()
            page.wait_for_timeout(400)
            continue

        if not este_ano_ja_esta_aberto:
            seta_expandir = item_ano_row.locator("div.expandCollapse, span.glyphicon-chevron-right, i.glyphicon-chevron-right").first
            if seta_expandir.is_visible():
                seta_expandir.click()
            else:
                box_a = item_ano_row.bounding_box()
                if box_a:
                    page.mouse.click(box_a["x"] + 8, box_a["y"] + box_a["height"] / 2)
            page.wait_for_timeout(700)

        for mes in lista_meses:
            item_mes_row = rolar_ate_item(page, re.compile(f"^{mes}$", re.I), lista_x, lista_y, passo_y=45, max_tentativas=30, pegar_ultimo=True)
            if item_mes_row.is_visible():
                centralizar_se_na_borda(item_mes_row)
                cb_mes = item_mes_row.locator("div.slicerCheckbox").first
                (cb_mes if cb_mes.is_visible() else item_mes_row).click()
                page.wait_for_timeout(300)

        if not este_ano_ja_esta_aberto:
            item_ano_aberto = rolar_ate_item(page, re.compile(f"^{ano}$"), lista_x, lista_y, passo_y=-80, max_tentativas=10)
            if item_ano_aberto.is_visible():
                seta_recolher = item_ano_aberto.locator("div.expandCollapse, span.glyphicon-chevron-down, i.glyphicon-chevron-down").first
                if seta_recolher.is_visible():
                    seta_recolher.click()
                    page.wait_for_timeout(350)

    page.mouse.click(680, 25)
    page.wait_for_timeout(3000)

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

def ir_para_pagina_pbi(page, pagina_atual, pagina_destino):
    """Avança ou retrocede páginas dentro de um painel Power BI."""
    diferenca = pagina_destino - pagina_atual
    if diferenca == 0:
        return

    seletor = (
        "i.glyphicon-chevron-right, button[aria-label*='Next'], button[aria-label*='Próxima']"
        if diferenca > 0
        else "i.glyphicon-chevron-left, button[aria-label*='Previous'], button[aria-label*='Anterior']"
    )

    for _ in range(abs(diferenca)):
        seta = page.locator(seletor).first
        if seta.is_visible():
            seta.click()
        else:
            page.mouse.click(746 if diferenca > 0 else 620, 748)
        page.wait_for_timeout(1000)
    page.wait_for_timeout(1500)

# ------------------------------------------------------------------------------
# MOTOR 1: POWER BI
# ------------------------------------------------------------------------------
def executar_motor_powerbi(page, item, termo_op, plano_datas, usar_padrao, pasta_temp, estado_nav):
    """Processa uma página do Power BI usando as regras definidas no catálogo."""
    cfg = item["config"]

    # Só recarrega o navegador se mudou de painel (URL diferente)
    if cfg["url"] != estado_nav["url_atual"]:
        page.goto(cfg["url"], timeout=60000)
        page.wait_for_timeout(6000)
        estado_nav["url_atual"] = cfg["url"]
        estado_nav["pagina_atual"] = 1

    # Navega até a página desejada
    ir_para_pagina_pbi(page, estado_nav["pagina_atual"], cfg["pagina"])
    estado_nav["pagina_atual"] = cfg["pagina"]

    # 1. Aplica regra de Operadora
    fn_op = REGRAS_OPERADORA.get(cfg.get("regra_operadora", "padrao_busca_texto"))
    if fn_op:
        fn_op(page, termo_op, cfg)

    # 2. Aplica regra de Período (apenas se a página possuir filtro de período configurado)
    regra_per_nome = cfg.get("regra_periodo")
    if not usar_padrao and regra_per_nome:
        fn_per = REGRAS_PERIODO.get(regra_per_nome)
        if fn_per:
            fn_per(page, plano_datas, cfg.get("params_periodo", {}))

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
    
    # 5. Salva o print na pasta temporária
    caminho_img = os.path.join(pasta_temp, f"{item['id']}.png")
    page.screenshot(path=caminho_img, full_page=True)

    return {
        "formato": "imagem",
        "titulo": item["titulo_pdf"],
        "subtitulo": f"Operadora: {termo_op} | Periodo: {periodo_lido}",
        "conteudo": caminho_img
    }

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

    return {
        "formato": "imagem",
        "titulo": item["titulo_pdf"],
        "subtitulo": f"Referencia: {termo_op} | Fonte: Site Publico",
        "conteudo": caminho_img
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

    return {
        "formato": "texto",
        "titulo": item["titulo_pdf"],
        "subtitulo": f"Operadora: {termo_op} | Extraido de Documento PDF Publico",
        "conteudo": texto_final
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

    return {
        "formato": "tabela",
        "titulo": item["titulo_pdf"],
        "subtitulo": f"Operadora: {termo_op} | Total de registros exibidos: {len(df)}",
        "conteudo": {
            "colunas": list(df.columns),
            "linhas": df.astype(str).values.tolist()
        }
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

    return {
        "formato": "tabela",
        "titulo": item["titulo_pdf"],
        "subtitulo": "Fonte: Relatorio Anual de Gestao ANS 2025 (Tabela 4.15 - Pag. 122)",
        "conteudo": {
            "texto_intro": texto_intro,
            "colunas": colunas,
            "linhas": linhas
        }
    }

# ------------------------------------------------------------------------------
# MOTOR 6: ESTATÍSTICAS DE DEMANDAS NIP (TABELAS COM TOTAL + GRÁFICOS DE BARRAS)
# ------------------------------------------------------------------------------
def executar_motor_csv_nip(item, termo_op, plano_datas, usar_padrao, pasta_temp):
    """
    Lê os CSVs da ANS, filtra por operadora e período, calcula as tabelas de
    Faixa Etária e Sexo (com linha de Total no rodapé) e gera os gráficos de barras.
    """
    cfg = item["config"]
    urls_por_ano = cfg.get("urls_por_ano", {})
    anos_alvo = sorted(urls_por_ano.keys()) if usar_padrao else [a for a in plano_datas.keys() if a in urls_por_ano]

    colunas_necessarias = [
        "NR_DEMANDA", "ANO_REFERENCIA", "MES_REFERENCIA",
        "REGISTRO_OPERADORA", "IDADE_BENEFICIARIO", "SEXO_BENEFICIARIO"
    ]
    dfs = []

    for ano in anos_alvo:
        url = urls_por_ano[ano]
        df_ano = pd.read_csv(
            url, sep=";", dtype=str,
            usecols=lambda c: c.strip() in colunas_necessarias,
            encoding="utf-8", on_bad_lines="skip"
        )
        df_ano.columns = [c.strip() for c in df_ano.columns]

        reg_limpo = termo_op.strip().zfill(6) if termo_op.strip().isdigit() else termo_op.strip()
        df_ano["REGISTRO_OPERADORA"] = df_ano["REGISTRO_OPERADORA"].str.strip().str.zfill(6)
        df_ano = df_ano[df_ano["REGISTRO_OPERADORA"] == reg_limpo]

        if not usar_padrao and ano in plano_datas:
            meses_num = [f"{MESES_LISTA.index(m) + 1:02d}" for m in plano_datas[ano]]
            df_ano["MES_REFERENCIA"] = df_ano["MES_REFERENCIA"].str.strip().str.zfill(2)
            df_ano = df_ano[df_ano["MES_REFERENCIA"].isin(meses_num)]

        if not df_ano.empty:
            dfs.append(df_ano)

    if not dfs:
        return {
            "formato": "estatisticas_nip",
            "titulo": item["titulo_pdf"],
            "subtitulo": f"Operadora: {termo_op} | Fonte: Dados Abertos ANS (CSV)",
            "conteudo": {"total_demandas": 0}
        }

    df_total = pd.concat(dfs, ignore_index=True).drop_duplicates(subset=["NR_DEMANDA"])
    total_demandas = len(df_total)
    total_fmt = f"{total_demandas:,}".replace(",", ".")

    # --- 1. CÁLCULO FAIXA ETÁRIA (10 EM 10 ANOS) ---
    idades = pd.to_numeric(df_total["IDADE_BENEFICIARIO"], errors="coerce")
    bins = [-1, 9, 19, 29, 39, 49, 59, 69, 79, 200]
    labels = ["0-9", "10-19", "20-29", "30-39", "40-49", "50-59", "60-69", "70-79", "80+"]
    faixas = pd.cut(idades, bins=bins, labels=labels)
    contagem_idade = faixas.value_counts().reindex(labels, fill_value=0)

    linhas_idade = []
    eixo_x_idade, eixo_y_idade = [], []
    for faixa_nome, qtd in contagem_idade.items():
        pct = (qtd / total_demandas * 100) if total_demandas > 0 else 0
        linhas_idade.append([f"{faixa_nome} anos", f"{qtd:,}".replace(",", "."), f"{pct:.1f}%"])
        eixo_x_idade.append(faixa_nome)
        eixo_y_idade.append(int(qtd))

    qtd_nulos_idade = int(idades.isna().sum())
    if qtd_nulos_idade > 0:
        pct_nulo = (qtd_nulos_idade / total_demandas * 100)
        linhas_idade.append(["Nao informado", f"{qtd_nulos_idade:,}".replace(",", "."), f"{pct_nulo:.1f}%"])
        eixo_x_idade.append("N/I")
        eixo_y_idade.append(qtd_nulos_idade)

    # Adiciona linha de Total no rodapé da tabela de idade
    linhas_idade.append(["Total", total_fmt, "100.0%"])

    # --- 2. CÁLCULO SEXO ---
    mapa_sexo = {"F": "Feminino", "M": "Masculino"}
    sexos = df_total["SEXO_BENEFICIARIO"].fillna("").str.strip().str.upper().map(mapa_sexo).fillna("Nao informado")
    contagem_sexo = sexos.value_counts()

    linhas_sexo = []
    eixo_x_sexo, eixo_y_sexo = [], []
    for sexo_nome, qtd in contagem_sexo.items():
        pct = (qtd / total_demandas * 100) if total_demandas > 0 else 0
        linhas_sexo.append([sexo_nome, f"{qtd:,}".replace(",", "."), f"{pct:.1f}%"])
        eixo_x_sexo.append(sexo_nome)
        eixo_y_sexo.append(int(qtd))

    # Adiciona linha de Total no rodapé da tabela de sexo
    linhas_sexo.append(["Total", total_fmt, "100.0%"])

    # --- 3. GERAÇÃO DOS GRÁFICOS DE BARRAS ---
    def salvar_grafico_barras(categorias, valores, titulo_graf, caminho_saida, cor="#1E4682"):
        fig, ax = plt.subplots(figsize=(6.2, 2.7), dpi=180)
        barras = ax.bar(categorias, valores, color=cor, width=0.55)
        ax.set_title(titulo_graf, fontsize=10, fontweight="bold", color="#142850", pad=10)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_visible(False)
        ax.yaxis.set_visible(False)
        ax.tick_params(axis="x", labelsize=8)

        # Rótulos de valor em cima de cada barra
        max_val = max(valores) if valores else 1
        ax.set_ylim(0, max_val * 1.22)
        for barra in barras:
            altura = barra.get_height()
            ax.text(
                barra.get_x() + barra.get_width() / 2, altura + (max_val * 0.03),
                f"{int(altura):,}".replace(",", "."),
                ha="center", va="bottom", fontsize=7.5, fontweight="bold", color="#222222"
            )
        plt.tight_layout()
        plt.savefig(caminho_saida)
        plt.close(fig)

    img_graf_idade = os.path.join(pasta_temp, f"{item['id']}_graf_idade.png")
    img_graf_sexo = os.path.join(pasta_temp, f"{item['id']}_graf_sexo.png")

    salvar_grafico_barras(eixo_x_idade, eixo_y_idade, "Demandas NIP por Faixa Etaria", img_graf_idade, cor="#1E4682")
    salvar_grafico_barras(eixo_x_sexo, eixo_y_sexo, "Demandas NIP por Sexo", img_graf_sexo, cor="#2E75B6")

    # periodo_desc = "Todos os anos (2023-2026)" if usar_padrao else ", ".join(f"{a}: {'/'.join(plano_datas[a])}" for a in anos_alvo)
    periodo_lido = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"
    
    return {
        "formato": "estatisticas_nip",
        "titulo": item["titulo_pdf"],
        "subtitulo": f"Operadora: {termo_op} | Periodo: {periodo_lido}",
        "conteudo": {
            "total_demandas": total_demandas,
            "tabela_idade": {"colunas": ["Faixa Etaria", "Qtd. Demandas", "%"], "linhas": linhas_idade},
            "tabela_sexo": {"colunas": ["Sexo", "Qtd. Demandas", "%"], "linhas": linhas_sexo},
            "graf_idade": img_graf_idade,
            "graf_sexo": img_graf_sexo
        }
    }


# ==============================================================================
# BLOCO 6: RENDERIZADOR UNIVERSAL DE PDF (IMAGENS, TEXTOS E TABELAS)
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

    # Linha divisória discreta abaixo do cabeçalho
    pdf.set_draw_color(200, 200, 200)
    pdf.line(10, 22, 287, 22)
    pdf.ln(3)
    pdf.set_text_color(0, 0, 0)

def renderizar_bloco_no_pdf(pdf, resultado_bloco):
    """
    Recebe o dicionário padronizado de qualquer motor e desenha no PDF
    conforme o formato: 'imagem', 'texto' ou 'tabela'.
    """
    formato = resultado_bloco["formato"]
    titulo = resultado_bloco["titulo"]
    subtitulo = resultado_bloco["subtitulo"]
    conteudo = resultado_bloco["conteudo"]

    desenhar_cabecalho_pagina(pdf, titulo, subtitulo)

    # --- 1. RENDERIZAÇÃO DE IMAGEM (POWER BI OU PRINT DE SITE) ---
    if formato == "imagem":
        pdf.image(conteudo, x=10, y=24, w=277)

    # --- 2. RENDERIZAÇÃO DE TEXTO EXTRAÍDO DE PDF PÚBLICO ---
    elif formato == "texto":
        pdf.set_xy(10, 25)
        pdf.set_font("Arial", "", 10)
        texto_limpo = limpar_texto_pdf(conteudo)
        # multi_cell quebra linhas e cria novas páginas automaticamente se o texto for longo
        pdf.multi_cell(w=277, h=5.5, txt=texto_limpo)

    # --- 3. RENDERIZAÇÃO DE TABELA (EXCEL, CSV OU TABELA DE PDF) ---
    elif formato == "tabela":
        colunas = conteudo["colunas"]
        linhas = conteudo["linhas"]
        texto_intro = conteudo.get("texto_intro", "")

        y_atual = 25
        # Se houver texto introdutório configurado, escreve antes da tabela
        if texto_intro:
            pdf.set_xy(10, y_atual)
            pdf.set_font("Arial", "", 10.5)
            pdf.multi_cell(w=277, h=6, txt=limpar_texto_pdf(texto_intro))
            y_atual = pdf.get_y() + 3

        if not colunas or not linhas:
            pdf.set_xy(10, y_atual)
            pdf.set_font("Arial", "I", 10)
            pdf.cell(0, 8, "Nenhum dado encontrado para os filtros informados.", ln=True)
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
            # Se chegar perto da borda inferior (190 mm), quebra página e repete cabeçalho
            if pdf.get_y() > 190:
                desenhar_cabecalho_pagina(pdf, f"{titulo} (Continuacao)", subtitulo)
                pdf.set_xy(10, 25)
                desenhar_cabecalho_tabela()

            # Efeito zebrado suave nas linhas pares
            preencher = (idx_linha % 2 == 1)
            if preencher:
                pdf.set_fill_color(242, 245, 250)

            for valor in linha:
                txt_val = limpar_texto_pdf(valor)[:35]
                pdf.cell(largura_col, altura_linha, txt_val, border=1, align="C", fill=preencher)
            pdf.ln()

     # --- 4. RENDERIZAÇÃO OPÇÃO A: 2 TABELAS À ESQUERDA + 2 GRÁFICOS À DIREITA ---
    elif formato == "estatisticas_nip":
        if conteudo.get("total_demandas", 0) == 0:
            pdf.set_xy(10, 26)
            pdf.set_font("Arial", "I", 10)
            pdf.cell(0, 8, "Nenhuma demanda NIP encontrada no CSV para a operadora e periodo selecionados.", ln=True)
            return

        def desenhar_mini_tabela_com_total(x_ini, y_ini, largura_tab, titulo_sec, dados_tab):
            cols = dados_tab["colunas"]
            lins = dados_tab["linhas"]
            # Proporção das colunas: 46% categoria, 32% quantidade, 22% percentual
            larguras_cols = [largura_tab * 0.46, largura_tab * 0.32, largura_tab * 0.22]
            h_row = 5.8

            pdf.set_xy(x_ini, y_ini)
            pdf.set_font("Arial", "B", 9.5)
            pdf.set_text_color(20, 40, 80)
            pdf.cell(largura_tab, 5.5, limpar_texto_pdf(titulo_sec), ln=True)

            # Cabeçalho
            pdf.set_x(x_ini)
            pdf.set_fill_color(30, 70, 130)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font("Arial", "B", 8)
            for c, w_c in zip(cols, larguras_cols):
                pdf.cell(w_c, h_row + 0.8, limpar_texto_pdf(c), border=1, align="C", fill=True)
            pdf.ln()

            # Linhas (a última linha é o 'Total' e recebe destaque em negrito e fundo azul claro)
            for idx_r, row in enumerate(lins):
                eh_linha_total = (idx_r == len(lins) - 1)
                pdf.set_x(x_ini)

                if eh_linha_total:
                    pdf.set_fill_color(220, 230, 245)
                    pdf.set_font("Arial", "B", 8.5)
                    pdf.set_text_color(15, 35, 70)
                    fill_row = True
                else:
                    fill_row = (idx_r % 2 == 1)
                    if fill_row:
                        pdf.set_fill_color(245, 247, 252)
                    pdf.set_font("Arial", "", 8)
                    pdf.set_text_color(0, 0, 0)

                for val, w_c in zip(row, larguras_cols):
                    pdf.cell(w_c, h_row, limpar_texto_pdf(val), border=1, align="C", fill=fill_row)
                pdf.ln()

        # METADE ESQUERDA (x=10, largura=122mm): Tabela Faixa Etária em cima + Tabela Sexo embaixo
        desenhar_mini_tabela_com_total(10, 25, 122, "1. Distribuicao por Faixa Etaria (10 em 10 anos)", conteudo["tabela_idade"])
        y_apos_idade = pdf.get_y() + 6
        desenhar_mini_tabela_com_total(10, y_apos_idade, 122, "2. Distribuicao por Sexo do Beneficiario", conteudo["tabela_sexo"])

        # METADE DIREITA (x=138, largura=149mm): Gráfico Faixa Etária em cima + Gráfico Sexo embaixo
        pdf.image(conteudo["graf_idade"], x=138, y=25, w=149)
        pdf.image(conteudo["graf_sexo"], x=138, y=113, w=149)

# ==============================================================================
# BLOCO 8: GERADOR DE RELATÓRIO EXECUTIVO PADRONIZADO (100% PYTHON / SEM API)
# ==============================================================================

class PDFExecutivoDiretoria(FPDF):
    """Classe FPDF customizada com cabeçalho e rodapé institucionais fixos (A4 Retrato)."""
    def __init__(self, operadora_txt, periodo_txt):
        super().__init__(orientation="P", unit="mm", format="A4")
        self.operadora_txt = limpar_texto_pdf(operadora_txt)
        self.periodo_txt = limpar_texto_pdf(periodo_txt)
        self.data_emissao = datetime.now().strftime("%d/%m/%Y")
        self.alias_nb_pages()

    def header(self):
        # Faixa superior azul-marinho
        self.set_fill_color(20, 40, 80)
        self.rect(0, 0, 210, 18, "F")
        self.set_xy(12, 5)
        self.set_font("Arial", "B", 12)
        self.set_text_color(255, 255, 255)
        self.cell(0, 8, "RELATORIO EXECUTIVO DE MONITORAMENTO - ANS", ln=True)

        # Subfaixa cinza com metadados fixos
        self.set_fill_color(240, 243, 248)
        self.rect(0, 18, 210, 9, "F")
        self.set_xy(12, 19.5)
        self.set_font("Arial", "B", 8)
        self.set_text_color(40, 50, 70)
        self.cell(92, 6, f"Operadora / Registro: {self.operadora_txt[:40]}")
        self.cell(62, 6, f"Periodo: {self.periodo_txt}")
        self.cell(32, 6, f"Emissao: {self.data_emissao}", align="R")
        self.set_y(32)

    def footer(self):
        self.set_y(-13)
        self.set_draw_color(200, 205, 215)
        self.line(12, self.get_y(), 198, self.get_y())
        self.set_font("Arial", "", 7.5)
        self.set_text_color(110, 110, 110)
        self.cell(145, 7, "Fonte: Dados Publicos ANS (Dados Abertos NIP, RAG 2025 e Paineis Oficiais)")
        self.cell(41, 7, f"Pagina {self.page_no()} de {{nb}}", align="R")

def extrair_metricas_executivo(resultados_finais):
    """Extrai de forma determinística os números das tabelas já calculadas pelos motores."""
    metricas = {
        "tem_nip": False,
        "total_nip": 0,
        "total_nip_fmt": "N/D",
        "faixa_top": "N/D",
        "faixa_top_pct": 0.0,
        "pct_idosos_60_mais": 0.0,
        "sexo_top": "N/D",
        "sexo_top_pct": 0.0,
        "tem_rag": False,
        "rag_resumo_linha": "",
        "paineis_anexos": []
    }

    for bloco in resultados_finais:
        formato = bloco.get("formato")
        titulo = bloco.get("titulo", "")
        conteudo = bloco.get("conteudo", {})

        if formato == "imagem":
            metricas["paineis_anexos"].append(titulo)

        elif formato == "estatisticas_nip" and isinstance(conteudo, dict):
            total = conteudo.get("total_demandas", 0)
            metricas["tem_nip"] = True
            metricas["total_nip"] = total
            metricas["total_nip_fmt"] = f"{total:,}".replace(",", ".") if total > 0 else "0"

            if total > 0:
                # Analisa tabela de faixa etária (ignorando a última linha 'Total')
                linhas_id = conteudo.get("tabela_idade", {}).get("linhas", [])[:-1]
                melhor_faixa, maior_qtd, pct_melhor = "N/D", -1, 0.0
                soma_60_mais = 0

                for row in linhas_id:
                    nome_f = row[0]
                    qtd_f = int(str(row[1]).replace(".", ""))
                    pct_f = float(str(row[2]).replace("%", "").replace(",", "."))
                    if qtd_f > maior_qtd and "Nao informado" not in nome_f:
                        maior_qtd = qtd_f
                        melhor_faixa = nome_f
                        pct_melhor = pct_f
                    if any(prefixo in nome_f for prefixo in ("60-69", "70-79", "80+")):
                        soma_60_mais += qtd_f

                metricas["faixa_top"] = f"{melhor_faixa} ({pct_melhor:.1f}%)"
                metricas["faixa_top_pct"] = pct_melhor
                metricas["pct_idosos_60_mais"] = (soma_60_mais / total) * 100

                # Analisa tabela de sexo (ignorando a última linha 'Total')
                linhas_sx = conteudo.get("tabela_sexo", {}).get("linhas", [])[:-1]
                melhor_sx, maior_qtd_sx, pct_sx = "N/D", -1, 0.0
                for row in linhas_sx:
                    nome_s = row[0]
                    qtd_s = int(str(row[1]).replace(".", ""))
                    pct_s = float(str(row[2]).replace("%", "").replace(",", "."))
                    if qtd_s > maior_qtd_sx and "Nao informado" not in nome_s:
                        maior_qtd_sx = qtd_s
                        melhor_sx = nome_s
                        pct_sx = pct_s
                metricas["sexo_top"] = f"{melhor_sx} ({pct_sx:.1f}%)"
                metricas["sexo_top_pct"] = pct_sx

        elif formato == "tabela" and "4.15" in bloco.get("subtitulo", ""):
            linhas_rag = conteudo.get("linhas", [])
            if linhas_rag:
                metricas["tem_rag"] = True
                ultima = linhas_rag[-1]
                metricas["rag_resumo_linha"] = " | ".join(str(c) for c in ultima if str(c).strip() != "-")

    return metricas

def gerar_pdf_executivo_diretoria(resultados_finais, termo_op, periodo_str):
    """Monta o Relatório Executivo padronizado em A4 Retrato sem depender de API externa."""
    m = extrair_metricas_executivo(resultados_finais)

    pdf_exec = PDFExecutivoDiretoria(operadora_txt=termo_op, periodo_txt=periodo_str)
    pdf_exec.set_auto_page_break(auto=True, margin=18)
    pdf_exec.add_page()

    # 1. DESENHO DOS 4 KPI CARDS NO TOPO
    cards = [
        ("TOTAL DEMANDAS NIP", m["total_nip_fmt"]),
        ("FAIXA ETARIA TOP", m["faixa_top"]),
        ("PERFIL POR SEXO", m["sexo_top"]),
        ("PUBLICO 60+ ANOS", f"{m['pct_idosos_60_mais']:.1f}%" if m["tem_nip"] else "N/D"),
    ]
    largura_card = 44.5
    espaco_card = 2.0
    x_card = 12.0
    y_card = pdf_exec.get_y()

    for rotulo, valor in cards:
        pdf_exec.set_fill_color(246, 248, 252)
        pdf_exec.set_draw_color(190, 205, 228)
        pdf_exec.rect(x_card, y_card, largura_card, 17, "DF")

        pdf_exec.set_fill_color(30, 70, 130)
        pdf_exec.rect(x_card, y_card, largura_card, 1.5, "F")

        pdf_exec.set_xy(x_card + 1.5, y_card + 3)
        pdf_exec.set_font("Arial", "B", 6.5)
        pdf_exec.set_text_color(90, 105, 130)
        pdf_exec.cell(largura_card - 3, 4, limpar_texto_pdf(rotulo), align="C")

        pdf_exec.set_xy(x_card + 1.5, y_card + 8)
        pdf_exec.set_font("Arial", "B", 9)
        pdf_exec.set_text_color(20, 40, 80)
        pdf_exec.cell(largura_card - 3, 6, limpar_texto_pdf(valor)[:24], align="C")

        x_card += largura_card + espaco_card

    pdf_exec.set_y(y_card + 22)

    def escrever_secao_executiva(titulo_secao, texto_corpo):
        if pdf_exec.get_y() > 255:
            pdf_exec.add_page()

        y_sec = pdf_exec.get_y()
        pdf_exec.set_fill_color(30, 70, 130)
        pdf_exec.rect(12, y_sec, 1.8, 5.5, "F")

        pdf_exec.set_xy(15.5, y_sec)
        pdf_exec.set_font("Arial", "B", 9.5)
        pdf_exec.set_text_color(20, 40, 80)
        pdf_exec.cell(0, 5.5, limpar_texto_pdf(titulo_secao), ln=True)

        pdf_exec.set_x(12)
        pdf_exec.set_font("Arial", "", 9)
        pdf_exec.set_text_color(35, 35, 35)
        pdf_exec.multi_cell(186, 4.8, limpar_texto_pdf(texto_corpo))
        pdf_exec.ln(3)

    # Redação determinística das seções baseada nos dados reais extraídos
    txt_sec1 = (
        f"Este relatorio apresenta a sintese gerencial dos indicadores regulatorios e assistenciais "
        f"da operadora '{termo_op}' referentes ao periodo de {periodo_str}. "
        f"No intervalo analisado, foram consolidadas {len(resultados_finais)} fontes oficiais da ANS, "
        f"registrando-se um total de {m['total_nip_fmt']} demandas NIP na base de Dados Abertos."
    )

    if m["tem_nip"] and m["total_nip"] > 0:
        txt_sec2 = (
            f"O volume consolidado de Notificacoes de Intermediacao Preliminar (NIP) atingiu {m['total_nip_fmt']} "
            f"registros unicos no periodo selecionado. A analise demografica evidencia predominancia do publico "
            f"do sexo {m['sexo_top']} e maior concentracao de reclamacoes na faixa etaria de {m['faixa_top']}. "
            f"Os beneficiarios com 60 anos ou mais representam {m['pct_idosos_60_mais']:.1f}% do total de demandas."
        )
    else:
        txt_sec2 = (
            "Nao foram identificadas demandas NIP registradas na base de Dados Abertos da ANS para o "
            "codigo de operadora e intervalo de competencias selecionados nesta consulta."
        )

    if m["tem_rag"]:
        txt_sec3 = (
            f"De acordo com a Tabela 4.15 do Relatorio Anual de Gestao (RAG 2025) da ANS, o panorama "
            f"consolidado do setor de saude suplementar apresenta o seguinte fechamento de referencia: "
            f"{m['rag_resumo_linha']}. Esse parametro serve como linha de base para avaliar a proporcionalidade "
            f"das demandas da operadora frente ao comportamento nacional."
        )
    else:
        txt_sec3 = "O bloco referente ao Relatorio Anual de Gestao (RAG 2025) nao foi selecionado nesta emissao."

    if m["paineis_anexos"]:
        lista_paineis = "; ".join(m["paineis_anexos"])
        txt_sec4 = (
            f"Para analise visual detalhada por Unidade Federativa, evolucao mensal e indicadores "
            f"economico-financeiros (Margem de Lucro Liquido), foram gerados os seguintes paineis oficiais "
            f"no Relatorio PDF Completo: {lista_paineis}."
        )
    else:
        txt_sec4 = "Nenhum painel visual do Power BI foi selecionado nesta emissao."

    escrever_secao_executiva("1. SINTESE EXECUTIVA (VISAO GERAL)", txt_sec1)
    escrever_secao_executiva("2. DEMANDAS NIP E PERFIL DOS BENEFICIARIOS", txt_sec2)
    escrever_secao_executiva("3. CONTEXTO SETORIAL (BENCHMARK RAG ANS 2025)", txt_sec3)
    escrever_secao_executiva("4. EVIDENCIAS VISUAIS E INDICADORES DE PAINEL", txt_sec4)

    # Seção 5: Pontos de Atenção Automáticos
    pontos = []
    if m["tem_nip"] and m["total_nip"] > 0:
        pontos.append(
            f"Concentracao etaria: A faixa de {m['faixa_top']} lidera o volume de acionamentos na ANS, "
            f"demandando acompanhamento das causas assistenciais mais recorrentes nesse perfil."
        )
        if m["pct_idosos_60_mais"] >= 25.0:
            pontos.append(
                f"Atencao ao publico senior: Beneficiarios com 60+ anos somam {m['pct_idosos_60_mais']:.1f}% "
                f"das demandas NIP (patamar elevado que exige monitoramento preventivo de rede e autorizacoes)."
            )
        else:
            pontos.append(
                f"Publico senior (60+ anos): Representa {m['pct_idosos_60_mais']:.1f}% das demandas no periodo, "
                f"mantendo-se dentro de faixa moderada de participacao."
            )
    else:
        pontos.append("Volume NIP zerado ou nao selecionado: Verificar se o filtro de registro/periodo corresponde a base ativa.")

    pontos.append(
        "Conferencia financeira e geografica: Recomenda-se validar a Margem de Lucro Liquido (Painel 2 - Pag. 23) "
        "e a distribuicao por UF (Painel 1 - Pag. 3) diretamente nos anexos do Relatorio PDF Completo."
    )

    if pdf_exec.get_y() > 235:
        pdf_exec.add_page()

    y_sec5 = pdf_exec.get_y()
    pdf_exec.set_fill_color(30, 70, 130)
    pdf_exec.rect(12, y_sec5, 1.8, 5.5, "F")
    pdf_exec.set_xy(15.5, y_sec5)
    pdf_exec.set_font("Arial", "B", 9.5)
    pdf_exec.set_text_color(20, 40, 80)
    pdf_exec.cell(0, 5.5, "5. PONTOS DE ATENCAO E RECOMENDACOES A DIRETORIA", ln=True)
    pdf_exec.ln(1)

    for ponto in pontos:
        pdf_exec.set_x(14)
        pdf_exec.set_font("Arial", "B", 9)
        pdf_exec.set_text_color(30, 70, 130)
        pdf_exec.cell(4, 4.8, "-")
        pdf_exec.set_font("Arial", "", 9)
        pdf_exec.set_text_color(35, 35, 35)
        pdf_exec.multi_cell(180, 4.8, limpar_texto_pdf(ponto))
        pdf_exec.ln(1)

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

if st.button("Gerar Relatório", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ANS ou nome da operadora.")
    elif not itens_selecionados:
        st.warning("Selecione pelo menos um bloco para compor o relatório.")
    else:
        termo = registro.strip()
        plano_datas = gerar_plano_datas(mes_ini, ano_ini, mes_fim, ano_fim)
        status_text = st.empty()
        barra_progresso = st.progress(0)

        try:
            with tempfile.TemporaryDirectory() as pasta_temp:
                resultados_finais = []
                total_etapas = len(itens_selecionados)
                precisa_navegador = (
                    modo_saida != "Só Relatório Executivo"
                    and any(it["tipo"] in ("powerbi", "site_print") for it in itens_selecionados)
                )

                playwright_ctx = sync_playwright().start() if precisa_navegador else None
                browser = None
                page = None

                try:
                    if precisa_navegador:
                        browser = playwright_ctx.chromium.launch(headless=True)
                        context = browser.new_context(viewport={"width": 1366, "height": 768}, locale="pt-BR")
                        page = context.new_page()

                    estado_nav = {"url_atual": None, "pagina_atual": 1}

                    for idx, item in enumerate(itens_selecionados):
                        status_text.info(f"Processando ({idx + 1}/{total_etapas}): {item['nome_menu']}...")
                        tipo = item["tipo"]

                        if tipo == "powerbi":
                            if modo_saida == "Só Relatório Executivo":
                                barra_progresso.progress((idx + 1) / total_etapas)
                                continue
                            res = executar_motor_powerbi(
                                page, item, termo, plano_datas, usar_periodo_padrao, pasta_temp, estado_nav
                            )
                        elif tipo == "site_print":
                            if modo_saida == "Só Relatório Executivo":
                                barra_progresso.progress((idx + 1) / total_etapas)
                                continue
                            res = executar_motor_site(page, item, termo, pasta_temp, estado_nav)
                        elif tipo == "pdf_texto":
                            res = executar_motor_pdf_texto(item, termo)
                        elif tipo == "tabela_dados":
                            res = executar_motor_tabela_dados(item, termo)
                        elif tipo == "pdf_tabela":
                            res = executar_motor_pdf_tabela(item)
                        elif tipo == "csv_estatisticas_nip":
                            res = executar_motor_csv_nip(item, termo, plano_datas, usar_periodo_padrao, pasta_temp)
                        else:
                            raise ValueError(f"Tipo de bloco desconhecido no catálogo: {tipo}")

                        resultados_finais.append(res)
                        barra_progresso.progress((idx + 1) / total_etapas)
                finally:
                    if browser:
                        browser.close()
                    if playwright_ctx:
                        playwright_ctx.stop()

                pdf_bytes = None
                if modo_saida in ("Gerar os dois", "Só Relatório Completo"):
                    status_text.info("Montando o documento PDF final...")
                    pdf = FPDF(orientation="L", unit="mm", format="A4")
                    pdf.set_auto_page_break(auto=True, margin=15)
                    for bloco_res in resultados_finais:
                        renderizar_bloco_no_pdf(pdf, bloco_res)
                    saida_pdf = pdf.output()
                    pdf_bytes = bytes(saida_pdf) if isinstance(saida_pdf, (bytes, bytearray)) else saida_pdf.encode("latin-1")

                pdf_exec_bytes = None
                if modo_saida in ("Gerar os dois", "Só Relatório Executivo"):
                    periodo_exec = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"
                    pdf_exec_bytes = gerar_pdf_executivo_diretoria(resultados_finais, termo, periodo_exec)

                st.session_state["relatorios_prontos"] = {
                    "termo": termo.replace(" ", "_"),
                    "pdf_completo": pdf_bytes,
                    "pdf_executivo": pdf_exec_bytes,
                }

            barra_progresso.empty()
            status_text.empty()
            st.success("Relatório(s) pronto(s) para download!")

        except Exception as e:
            barra_progresso.empty()
            status_text.empty()
            st.error(f"Erro durante a geração do relatório: {e}")

# Fica FORA do `if st.button(...)`: por isso os botões não somem ao clicar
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

        try:
            # Cria diretório temporário que apaga todos os prints automaticamente ao finalizar
            with tempfile.TemporaryDirectory() as pasta_temp:
                resultados_finais = []
                total_etapas = len(itens_selecionados)

                # Verifica se algum item selecionado precisa de navegador (Power BI ou Site)
                precisa_navegador = any(it["tipo"] in ("powerbi", "site_print") for it in itens_selecionados)

                playwright_ctx = sync_playwright().start() if precisa_navegador else None
                browser = None
                page = None

                try:
                    if precisa_navegador:
                        browser = playwright_ctx.chromium.launch(headless=True)
                        context = browser.new_context(viewport={"width": 1366, "height": 768}, locale="pt-BR")
                        page = context.new_page()

                    # Controla a URL e página atual para evitar recarregar o mesmo painel à toa
                    estado_nav = {"url_atual": None, "pagina_atual": 1}

                    for idx, item in enumerate(itens_selecionados):
                        status_text.info(f"Processando ({idx + 1}/{total_etapas}): {item['nome_menu']}...")
                        tipo = item["tipo"]

                        # Roteia para o motor especialista correspondente
                        if tipo == "powerbi":
                            res = executar_motor_powerbi(
                                page, item, termo, plano_datas, usar_periodo_padrao, pasta_temp, estado_nav
                            )
                        elif tipo == "site_print":
                            res = executar_motor_site(
                                page, item, termo, pasta_temp, estado_nav
                            )
                        elif tipo == "pdf_texto":
                            res = executar_motor_pdf_texto(item, termo)
                        elif tipo == "tabela_dados":
                            res = executar_motor_tabela_dados(item, termo)
                        elif tipo == "pdf_tabela":
                            res = executar_motor_pdf_tabela(item)
                        elif tipo == "csv_estatisticas_nip":
                            res = executar_motor_csv_nip(item, termo, plano_datas, usar_periodo_padrao, pasta_temp)
                        else:
                            raise ValueError(f"Tipo de bloco desconhecido no catálogo: {tipo}")

                        resultados_finais.append(res)
                        barra_progresso.progress((idx + 1) / total_etapas)

                finally:
                    # Garante que o navegador seja fechado mesmo se ocorrer algum erro no meio
                    if browser:
                        browser.close()
                    if playwright_ctx:
                        playwright_ctx.stop()

                # --- MONTAGEM DO PDF FINAL USANDO O RENDERIZADOR UNIVERSAL ---
                status_text.info("Montando o documento PDF final...")
                pdf = FPDF(orientation="L", unit="mm", format="A4")
                pdf.set_auto_page_break(auto=True, margin=15)

                for bloco_res in resultados_finais:
                    renderizar_bloco_no_pdf(pdf, bloco_res)

                # Exporta o PDF original em memória
                saida_pdf = pdf.output()
                pdf_bytes = bytes(saida_pdf) if isinstance(saida_pdf, (bytes, bytearray)) else saida_pdf.encode("latin-1")

                # Gera o Relatório Executivo (Bloco 8) em memória
                periodo_exec = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"
                pdf_exec_bytes = gerar_pdf_executivo_diretoria(resultados_finais, termo, periodo_exec)

            barra_progresso.empty()
            status_text.empty()
            st.success(f"Relatórios gerados com sucesso ({len(resultados_finais)} bloco(s))!")

            col_btn1, col_btn2 = st.columns(2)
            with col_btn1:
                nome_arquivo = f"Relatorio_Consolidado_ANS_{termo.replace(' ', '_')}.pdf"
                st.download_button(
                    label="Baixar Relatório PDF",
                    data=pdf_bytes,
                    file_name=nome_arquivo,
                    mime="application/pdf",
                    use_container_width=True
                )

            with col_btn2:
                nome_exec = f"Relatorio_Executivo_ANS_{termo.replace(' ', '_')}.pdf"
                st.download_button(
                    label="Baixar Relatório Executivo",
                    data=pdf_exec_bytes,
                    file_name=nome_exec,
                    mime="application/pdf",
                    use_container_width=True
                )

        except Exception as e:
            barra_progresso.empty()
            status_text.empty()
            st.error(f"Erro durante a geração do relatório: {e}")
