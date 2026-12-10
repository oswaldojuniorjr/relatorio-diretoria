# Código estruturado em blocos para inclusão de links pdf, links planilhas, sites e power bi.

# teste pdf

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
URL_PDF_1 = "https://www.gov.br/ans/pt-br/acesso-a-informacao/transparencia-e-prestacao-de-contas/prestacao-de-contas/Relatorio_anual_de_gestao__RAG_2025_r07.pdf"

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

 # --- ITEM FINAL: TABELA 4.15 DO RELATÓRIO ANUAL DE GESTÃO (PDF PÚBLICO) ---
    {
        "id": "rag_2025_tab_4_15",
        "tipo": "pdf_tabela",
        "nome_menu": "RAG 2025 (PDF) - Tabela 4.15: Demandas de Reclamação (2019-2025)",
        "titulo_pdf": "Demandas de Reclamacao Cadastradas - Setor (2019-2025)",
        "ativo_por_padrao": True,
        "config": {
            "url": URL_PDF_1,
            "pagina": 126,               # Página do arquivo PDF onde está a Tabela 4.15
            "indice_tabela": 0,          # Primeira tabela da página 126
            "texto_intro": "Abaixo, temos o total de demandas de reclamacao cadastradas."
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

registro = st.text_input("Registro ANS ou Nome da Operadora:", value="343889")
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

REGRAS_OPERADORA = {
    "padrao_busca_texto": regra_op_padrao_busca_texto,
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

    # 2. Aplica regra de Período (se não estiver usando o padrão do painel)
    if not usar_padrao:
        fn_per = REGRAS_PERIODO.get(cfg.get("regra_periodo", "arvore_ano_mes"))
        if fn_per:
            fn_per(page, plano_datas, cfg.get("params_periodo", {}))

    # 3. Aplica Filtros Extras (caso existam na configuração da página)
    for filtro_extra in cfg.get("filtros_extras", []):
        fn_extra = REGRAS_FILTROS_EXTRAS.get(filtro_extra.get("regra"))
        if fn_extra:
            fn_extra(page, filtro_extra)

    # 4. Lê o período aplicado na tela para compor o cabeçalho do PDF
    slicer_per = page.locator("div.slicer-container", has_text=re.compile("Período desejado|Período|Competência", re.I)).first
    texto_el = slicer_per.locator("div.slicer-restatement").first
    periodo_lido = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"          
                  # periodo_lido = texto_el.inner_text().strip()  if texto_el.is_visible()  else "Padrao do painel"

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

# ==============================================================================
# BLOCO 7: ORQUESTRADOR PRINCIPAL E GERAÇÃO DO PDF FINAL
# ==============================================================================

if st.button("Gerar Relatório Consolidado (PDF)", type="primary"):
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

                # Exporta o PDF em memória para o botão de download
                saida_pdf = pdf.output()
                pdf_bytes = bytes(saida_pdf) if isinstance(saida_pdf, (bytes, bytearray)) else saida_pdf.encode("latin-1")

            barra_progresso.empty()
            status_text.empty()
            st.success(f"Relatório consolidado gerado com sucesso ({len(resultados_finais)} bloco(s))!")

            nome_arquivo = f"Relatorio_Consolidado_ANS_{termo.replace(' ', '_')}.pdf"
            st.download_button(
                label="Baixar Relatório PDF Completo",
                data=pdf_bytes,
                file_name=nome_arquivo,
                mime="application/pdf"
            )

        except Exception as e:
            barra_progresso.empty()
            status_text.empty()
            st.error(f"Erro durante a geração do relatório: {e}")
