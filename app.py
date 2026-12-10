 # Código estruturado para incluir paineis e páginas no pdf



import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import subprocess
from datetime import datetime
import re
import tempfile
import os

# ==============================================================================
# 1. CONFIGURAÇÃO INICIAL E CACHE DO NAVEGADOR
# ==============================================================================
st.set_page_config(page_title="Gerador de Relatórios ANS", layout="centered")

@st.cache_resource
def instalar_navegador():
    """Instala o Chromium apenas uma vez para acelerar execuções futuras."""
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

# ==============================================================================
# 2. CATÁLOGO DE PAINÉIS E PÁGINAS (ADICIONE NOVOS PAINÉIS/PÁGINAS AQUI)
# ==============================================================================

URL_PAINEL_1 = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

ANO_ATUAL = datetime.now().year

# Cada dicionário abaixo representa uma página no relatório PDF final.
# Para expandir no futuro, basta duplicar um bloco e ajustar os parâmetros.
CATALOGO_PAGINAS = [
    {
        "id": "p1_pag3",
        "nome_menu": "Painel 1 - Pág. 3: Demandas NIP - Visão por UF",
        "titulo_pdf": "Demandas NIP - Visao por UF",
        "url": URL_PAINEL_1,
        "pagina": 3,
        "tem_selecionar_tudo": True,     # Se o filtro possui opção 'Selecionar tudo'
        "ano_aberto_padrao": ANO_ATUAL,  # Qual ano já vem expandido ao abrir o filtro (ou None)
        "idx_dropdown_periodo": 2,       # Posição fallback do dropdown de período (0-indexed)
        "ativo_por_padrao": True
    },
    {
        "id": "p1_pag4",
        "nome_menu": "Painel 1 - Pág. 4: Histórico - Quantitativo de Demandas NIP",
        "titulo_pdf": "Historico - Quantitativo de Demandas NIP",
        "url": URL_PAINEL_1,
        "pagina": 4,
        "tem_selecionar_tudo": True,
        "ano_aberto_padrao": 2023,       # Na Pág. 4, o ano de 2023 vem aberto por padrão
        "idx_dropdown_periodo": 1,
        "ativo_por_padrao": True
    }
    # EXEMPLO PARA ADICIONAR UM NOVO PAINEL NO FUTURO:
    # {
    #     "id": "p2_pag1",
    #     "nome_menu": "Painel 2 - Pág. 1: Novo Indicador ANS",
    #     "titulo_pdf": "Novo Indicador ANS",
    #     "url": "https://powerbi.com",
    #     "pagina": 1,
    #     "tem_selecionar_tudo": True,
    #     "ano_aberto_padrao": None,
    #     "idx_dropdown_periodo": 1,
    #     "ativo_por_padrao": False
    # }
]

# ==============================================================================
# 3. INTERFACE DO USUÁRIO (STREAMLIT)
# ==============================================================================
st.title("Gerador Modular de Relatórios ANS")

registro = st.text_input("Registro ANS ou Nome da Operadora:", value="343889")
usar_periodo_padrao = st.checkbox("Manter o período padrão de cada painel (não alterar datas)", value=False)

MESES_LISTA = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
ANOS_LISTA = [str(a) for a in range(2023, ANO_ATUAL + 1)]

col_ini1, col_ini2, col_fim1, col_fim2 = st.columns(4)
with col_ini1:
    mes_ini = st.selectbox("Mês Inicial:", MESES_LISTA, index=0, disabled=usar_periodo_padrao)
with col_ini2:
    ano_ini = st.selectbox("Ano Inicial:", ANOS_LISTA, index=len(ANOS_LISTA)-1, disabled=usar_periodo_padrao)
with col_fim1:
    mes_fim = st.selectbox("Mês Final:", MESES_LISTA, index=4, disabled=usar_periodo_padrao)
with col_fim2:
    ano_fim = st.selectbox("Ano Final:", ANOS_LISTA, index=len(ANOS_LISTA)-1, disabled=usar_periodo_padrao)

# Seleção dinâmica das páginas que irão compor o PDF final
st.subheader("Páginas para incluir no PDF:")
paginas_selecionadas = []
for item in CATALOGO_PAGINAS:
    if st.checkbox(item["nome_menu"], value=item["ativo_por_padrao"], key=item["id"]):
        paginas_selecionadas.append(item)

# ==============================================================================
# 4. FUNÇÕES AUXILIARES DE DATAS E LEITURA DE TELA
# ==============================================================================
def gerar_plano_datas(m_ini, a_ini, m_fim, a_fim):
    """Mapeia cada ano do intervalo escolhido aos seus respectivos meses."""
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

def ler_periodo_selecionado(page):
    """Captura o texto exibido no filtro 'Período desejado' para o cabeçalho do PDF."""
    slicer_periodo = page.locator("div.slicer-container", has_text=re.compile("Período desejado|Período|Competência", re.I)).first
    texto_el = slicer_periodo.locator("div.slicer-restatement").first
    return texto_el.inner_text().strip() if texto_el.is_visible() else "Nao identificado"


# ==============================================================================
# 5. MOTOR DE AUTOMAÇÃO PLAYWRIGHT (NAVEGAÇÃO E FILTROS ADAPTÁVEIS)
# ==============================================================================
def ir_para_pagina(page, pagina_atual, pagina_destino):
    """
    Navega até a página desejada dentro do painel atual.
    Suporta tanto avançar quanto retroceder caso a ordem do catálogo varie.
    """
    diferenca = pagina_destino - pagina_atual
    if diferenca == 0:
        return

    seletor_seta = (
        "i.glyphicon-chevron-right, button[aria-label*='Next'], button[aria-label*='Próxima']"
        if diferenca > 0
        else "i.glyphicon-chevron-left, button[aria-label*='Previous'], button[aria-label*='Anterior']"
    )

    for _ in range(abs(diferenca)):
        seta = page.locator(seletor_seta).first
        if seta.is_visible():
            seta.click()
        else:
            # Coordenada fallback da seta de avanço no rodapé do Power BI
            page.mouse.click(746 if diferenca > 0 else 620, 748)
        page.wait_for_timeout(1000)

    page.wait_for_timeout(1500)

def filtrar_operadora(page, termo_busca):
    """Localiza o filtro de Operadora (ou Operadora/Administradora) e seleciona o termo."""
    slicer_operadora = page.locator("div.slicer-container", has_text=re.compile("Operadora", re.I)).first
    if slicer_operadora.is_visible():
        slicer_operadora.locator("div.slicer-dropdown-menu").first.click()
    else:
        page.locator("div.slicer-dropdown-menu").nth(0).click()
    page.wait_for_timeout(1000)

    # Digita o código ANS ou nome da operadora na caixa de pesquisa
    caixa_busca = page.locator("input.searchInput:visible").first
    if caixa_busca.is_visible():
        caixa_busca.click()
        page.wait_for_timeout(200)
        caixa_busca.fill("")
        caixa_busca.type(termo_busca, delay=40)
    else:
        page.keyboard.type(termo_busca, delay=40)

    page.wait_for_timeout(1500)

    # Seleciona o resultado filtrado
    item_filtrado = page.locator("div.slicerItemContainer:visible", has_text=termo_busca).first
    if item_filtrado.is_visible():
        item_filtrado.click()
    else:
        page.keyboard.press("ArrowDown")
        page.keyboard.press("Enter")
    page.wait_for_timeout(500)

    # Fecha o dropdown clicando fora e aguarda os dados carregarem
    page.mouse.click(680, 25)
    page.wait_for_timeout(2500)

def filtrar_periodo_adaptavel(page, plano_datas, config_pagina):
    """
    Aplica o filtro de período com rolagem contínua e centralizada dentro
    da janela do dropdown, garantindo a localização de anos como 2024 em
    qualquer página do painel.
    """
    tem_sel_tudo = config_pagina.get("tem_selecionar_tudo", True)
    ano_aberto = config_pagina.get("ano_aberto_padrao", None)
    idx_fallback = config_pagina.get("idx_dropdown_periodo", 1)

    # 1. Abre o dropdown de período
    slicer_periodo = page.locator("div.slicer-container", has_text=re.compile("Período desejado|Período|Competência", re.I)).first
    if slicer_periodo.is_visible():
        dropdown_alvo = slicer_periodo.locator("div.slicer-dropdown-menu").first
    else:
        dropdown_alvo = page.locator("div.slicer-dropdown-menu").nth(idx_fallback)

    dropdown_alvo.click()
    page.wait_for_timeout(1000)

    # 2. Dá 2 cliques em 'Selecionar tudo' para zerar a seleção (quando aplicável)
    if tem_sel_tudo:
        for _ in range(2):
            sel_tudo = page.locator("div.slicerItemContainer:visible", has_text=re.compile("Selecionar tudo|Select all", re.I)).first
            if sel_tudo.is_visible():
                cb = sel_tudo.locator("div.slicerCheckbox").first
                (cb if cb.is_visible() else sel_tudo).click()
                page.wait_for_timeout(1200)

    # 3. Calcula o centro exato da janela suspensa aberta (funciona em qualquer posição da tela)
    popup = page.locator("div.slicer-dropdown-popup:visible").first
    box_popup = popup.bounding_box() if popup.is_visible() else None
    if box_popup:
        lista_x = box_popup["x"] + (box_popup["width"] / 2)
        lista_y = box_popup["y"] + (box_popup["height"] / 2)
        limite_inferior_popup = box_popup["y"] + box_popup["height"] - 25
    else:
        lista_x, lista_y, limite_inferior_popup = 400, 320, 450

    # Função auxiliar interna para garantir que a linha encontrada não esteja cortada na borda inferior
    def centralizar_se_na_borda(locator_item):
        box_it = locator_item.bounding_box()
        if box_it and box_it["y"] > limite_inferior_popup:
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 50)
            page.wait_for_timeout(150)

    # 4. Garante que a rolagem comece no topo absoluto uma única vez
    page.mouse.move(lista_x, lista_y)
    for _ in range(15):
        page.mouse.wheel(0, -300)
    page.wait_for_timeout(250)

    # 5. Se existe um ano histórico aberto por padrão (ex: 2023 na Pág. 4), recolhe a árvore dele
    if ano_aberto and ano_aberto != ANO_ATUAL:
        item_aberto = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano_aberto}$")).first
        for _ in range(30):
            if item_aberto.is_visible():
                break
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 50)
            page.wait_for_timeout(100)
            item_aberto = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano_aberto}$")).first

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

    # 6. Percorre os anos em ordem cronológica descendo continuamente (sem voltar ao topo)
    for ano in sorted(plano_datas.keys(), key=int):
        lista_meses = plano_datas[ano]
        este_ano_ja_esta_aberto = (ano_aberto is not None and int(ano) == int(ano_aberto))
        eh_ano_completo = (len(lista_meses) == 12)

        # Rola em passos curtos (50px) até encontrar a linha do ano
        item_ano_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
        for _ in range(50):
            if item_ano_row.is_visible():
                break
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 50)
            page.wait_for_timeout(120)
            item_ano_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first

        if not item_ano_row.is_visible():
            continue

        centralizar_se_na_borda(item_ano_row)

        # Se todos os 12 meses forem necessários, marca o checkbox direto no ano
        if eh_ano_completo:
            cb_ano = item_ano_row.locator("div.slicerCheckbox").first
            (cb_ano if cb_ano.is_visible() else item_ano_row).click()
            page.wait_for_timeout(400)
            continue

        # Expande a árvore do ano se for parcial e ainda estiver fechada
        if not este_ano_ja_esta_aberto:
            seta_expandir = item_ano_row.locator("div.expandCollapse, span.glyphicon-chevron-right, i.glyphicon-chevron-right").first
            if seta_expandir.is_visible():
                seta_expandir.click()
            else:
                box_a = item_ano_row.bounding_box()
                if box_a:
                    page.mouse.click(box_a["x"] + 8, box_a["y"] + box_a["height"] / 2)
            page.wait_for_timeout(700)

        # Marca mês a mês descendo suavemente
        for mes in lista_meses:
            item_mes_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{mes}$", re.I)).last
            for _ in range(30):
                if item_mes_row.is_visible():
                    break
                page.mouse.move(lista_x, lista_y)
                page.mouse.wheel(0, 45)
                page.wait_for_timeout(120)
                item_mes_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{mes}$", re.I)).last

            if item_mes_row.is_visible():
                centralizar_se_na_borda(item_mes_row)
                cb_mes = item_mes_row.locator("div.slicerCheckbox").first
                (cb_mes if cb_mes.is_visible() else item_mes_row).click()
                page.wait_for_timeout(300)

        # Recolhe o ano parcial após selecionar os meses para não poluir a lista para o próximo ano
        if not este_ano_ja_esta_aberto:
            page.mouse.move(lista_x, lista_y)
            for _ in range(10):
                page.mouse.wheel(0, -80)
                page.wait_for_timeout(80)
                item_ano_aberto = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
                if item_ano_aberto.is_visible():
                    break

            item_ano_aberto = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
            if item_ano_aberto.is_visible():
                seta_recolher = item_ano_aberto.locator("div.expandCollapse, span.glyphicon-chevron-down, i.glyphicon-chevron-down").first
                if seta_recolher.is_visible():
                    seta_recolher.click()
                    page.wait_for_timeout(350)

    # 7. Fecha o dropdown clicando fora e aguarda o painel atualizar
    page.mouse.click(680, 25)
    page.wait_for_timeout(3000)

# ==============================================================================
# 6. ORQUESTRADOR PRINCIPAL E GERAÇÃO DO PDF CONSOLIDADO
# ==============================================================================
if st.button("Gerar Relatório PDF", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ou nome da operadora.")
    elif not paginas_selecionadas:
        st.warning("Selecione pelo menos uma página para incluir no relatório.")
    else:
        termo = registro.strip()
        plano_datas = gerar_plano_datas(mes_ini, ano_ini, mes_fim, ano_fim)
        status_text = st.empty()
        barra_progresso = st.progress(0)

        try:
            # Cria um diretório temporário que limpa todos os prints ao sair do bloco 'with'
            with tempfile.TemporaryDirectory() as pasta_temp:
                capturas_realizadas = []

                with sync_playwright() as p:
                    browser = p.chromium.launch(headless=True)
                    context = browser.new_context(viewport={"width": 1366, "height": 768}, locale="pt-BR")
                    page = context.new_page()

                    url_atual = None
                    pagina_atual = 1
                    total_etapas = len(paginas_selecionadas)

                    # Percorre dinamicamente todas as páginas marcadas pelo usuário no menu
                    for idx, config in enumerate(paginas_selecionadas):
                        status_text.info(f"Processando ({idx + 1}/{total_etapas}): {config['nome_menu']}...")

                        # Só recarrega o navegador se a página pertencer a um painel (URL) diferente
                        if config["url"] != url_atual:
                            page.goto(config["url"], timeout=60000)
                            page.wait_for_timeout(6000)
                            url_atual = config["url"]
                            pagina_atual = 1

                        # Navega até a página alvo dentro do painel atual
                        ir_para_pagina(page, pagina_atual, config["pagina"])
                        pagina_atual = config["pagina"]

                        # Aplica o filtro da operadora
                        filtrar_operadora(page, termo)

                        # Aplica o filtro de período caso o usuário não tenha marcado 'manter padrão'
                        if not usar_periodo_padrao:
                            filtrar_periodo_adaptavel(page, plano_datas, config)

                        # Lê o período exibido na tela e salva o print na pasta temporária
                        periodo_lido = ler_periodo_selecionado(page)
                        caminho_img = os.path.join(pasta_temp, f"{config['id']}.png")
                        page.screenshot(path=caminho_img, full_page=True)

                        capturas_realizadas.append({
                            "titulo": config["titulo_pdf"],
                            "periodo": periodo_lido,
                            "imagem": caminho_img
                        })

                        barra_progresso.progress((idx + 1) / total_etapas)

                    browser.close()

                # --- MONTAGEM DO PDF FINAL ---
                status_text.info("Montando o arquivo PDF final...")
                pdf = FPDF(orientation="L", unit="mm", format="A4")

                for cap in capturas_realizadas:
                    pdf.add_page()
                    pdf.set_font("Arial", "B", 11)
                    # Converte caracteres para latin-1 evitando falhas de codificação no FPDF
                    titulo_pdf = cap["titulo"].encode("latin-1", "ignore").decode("latin-1")
                    periodo_texto = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"

                    pdf.cell(
                        0, 7,
                        f"Relatorio ANS - Operadora: {termo} | Periodo: {periodo_texto} | {titulo_pdf}",
                        ln=True
                    )
                    pdf.image(cap["imagem"], x=10, y=18, w=277)

                # Salva o PDF em bytes na memória para o botão de download do Streamlit
                pdf_bytes = bytes(pdf.output())

            barra_progresso.empty()
            status_text.empty()
            st.success(f"Relatório gerado com sucesso ({len(capturas_realizadas)} página(s))!")

            nome_arquivo = f"Relatorio_ANS_{termo.replace(' ', '_')}.pdf"
            st.download_button(
                label="Baixar Relatório PDF Completo",
                data=pdf_bytes,
                file_name=nome_arquivo,
                mime="application/pdf"
            )

        except Exception as e:
            barra_progresso.empty()
            status_text.empty()
            st.error(f"Erro durante a execução: {e}")

