import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import subprocess
from datetime import datetime
import re

# Configuração inicial da página no Streamlit
st.set_page_config(page_title="Relatório ANS - Págs. 3 e 4", layout="centered")

# Instala o navegador Chromium apenas uma vez e mantém em cache
@st.cache_resource
def instalar_navegador():
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

st.title("Relatório ANS - Painel 1 (Páginas 3 e 4)")

# Entradas do usuário
registro = st.text_input("Registro ANS ou Nome da Operadora:", value="343889")
usar_periodo_padrao = st.checkbox("Manter o período padrão do painel (não alterar datas)", value=False)

# Referências de meses e anos
MESES_LISTA = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
ANO_ATUAL = datetime.now().year
ANOS_LISTA = [str(a) for a in range(2015, ANO_ATUAL + 1)]

col_ini1, col_ini2, col_fim1, col_fim2 = st.columns(4)
with col_ini1:
    mes_ini = st.selectbox("Mês Inicial:", MESES_LISTA, index=0, disabled=usar_periodo_padrao)
with col_ini2:
    ano_ini = st.selectbox("Ano Inicial:", ANOS_LISTA, index=len(ANOS_LISTA)-1, disabled=usar_periodo_padrao)
with col_fim1:
    mes_fim = st.selectbox("Mês Final:", MESES_LISTA, index=4, disabled=usar_periodo_padrao)
with col_fim2:
    ano_fim = st.selectbox("Ano Final:", ANOS_LISTA, index=len(ANOS_LISTA)-1, disabled=usar_periodo_padrao)

URL_PAINEL_1 = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

def gerar_plano_datas(m_ini, a_ini, m_fim, a_fim):
    """Mapeia cada ano do intervalo selecionado aos seus respectivos meses."""
    idx_ini = MESES_LISTA.index(m_ini) + 1
    idx_fim = MESES_LISTA.index(m_fim) + 1
    y_ini, y_fim = int(a_ini), int(a_fim)

    if (y_ini, idx_ini) > (y_fim, idx_fim):
        y_ini, idx_ini, y_fim, idx_fim = y_fim, idx_fim, y_ini, idx_ini

    plano_p1 = {}
    for y in range(y_ini, y_fim + 1):
        m_start = idx_ini if y == y_ini else 1
        m_end = idx_fim if y == y_fim else 12
        plano_p1[str(y)] = [MESES_LISTA[m - 1] for m in range(m_start, m_end + 1)]
    return plano_p1

def ir_para_pagina(page, pagina_atual, pagina_destino):
    """Avança páginas no Power BI clicando na seta de próxima página."""
    for _ in range(pagina_destino - pagina_atual):
        seta = page.locator("i.glyphicon-chevron-right, button[aria-label*='Next'], button[aria-label*='Próxima']").first
        if seta.is_visible():
            seta.click()
        else:
            page.mouse.click(746, 748)
        page.wait_for_timeout(1000)
    page.wait_for_timeout(1500)

def filtrar_operadora(page, termo_busca):
    """
    Abre o filtro de Operadora (funciona tanto para 'Operadora' na Pág. 3
    quanto para 'Operadora/Administradora' na Pág. 4) e seleciona o termo.
    """
    slicer_operadora = page.locator("div.slicer-container", has_text=re.compile("Operadora", re.I)).first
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

    # Fecha o dropdown clicando fora e aguarda atualizar
    page.mouse.click(680, 25)
    page.wait_for_timeout(2500)

def ler_periodo_selecionado(page):
    """Lê o texto exibido no filtro 'Período desejado' para colocar no cabeçalho do PDF."""
    slicer_periodo = page.locator("div.slicer-container", has_text=re.compile("Período desejado", re.I)).first
    texto_el = slicer_periodo.locator("div.slicer-restatement").first
    return texto_el.inner_text().strip() if texto_el.is_visible() else "Nao identificado"

def filtrar_periodo(page, plano_p1, eh_pagina_4=False):
    """
    Aplica o filtro 'Período desejado' em ambas as páginas:
    1. Abre o dropdown de período.
    2. Dá 2 cliques em 'Selecionar tudo' (marca tudo e desmarca tudo) nas duas páginas.
    3. Se for Página 4, recolhe a árvore do ano de 2023 que vem aberta por padrão.
    4. Percorre o plano de datas marcando anos inteiros ou meses específicos.
    """
    # Localiza o container pelo título 'Período desejado'
    slicer_periodo = page.locator("div.slicer-container", has_text=re.compile("Período desejado", re.I)).first
    if slicer_periodo.is_visible():
        dropdown_alvo = slicer_periodo.locator("div.slicer-dropdown-menu").first
    else:
        # Fallback por índice caso o texto não seja encontrado
        dropdown_alvo = page.locator("div.slicer-dropdown-menu").nth(1 if eh_pagina_4 else 2)

    dropdown_alvo.click()
    page.wait_for_timeout(1000)

    # Dá 2 cliques em 'Selecionar tudo' (marca tudo -> desmarca tudo) em ambas as páginas
    for _ in range(2):
        sel_tudo = page.locator("div.slicerItemContainer:visible", has_text=re.compile("Selecionar tudo|Select all", re.I)).first
        if sel_tudo.is_visible():
            cb = sel_tudo.locator("div.slicerCheckbox").first
            (cb if cb.is_visible() else sel_tudo).click()
            page.wait_for_timeout(1200)

    # Obtém coordenadas seguras dentro da lista suspensa para realizar a rolagem
    box_sel = page.locator("div.slicerItemContainer:visible").first.bounding_box()
    lista_x = (box_sel["x"] + 50) if box_sel else 400
    lista_y = (box_sel["y"] + 80) if box_sel else 320

    # Na Página 4, fecha a árvore de 2023 logo após zerar o 'Selecionar tudo'
    if eh_pagina_4:
        item_2023 = page.locator("div.slicerItemContainer:visible", has_text=re.compile("^2023$")).first
        if item_2023.is_visible():
            seta_2023 = item_2023.locator("div.expandCollapse, span.glyphicon-chevron-down, i.glyphicon-chevron-down").first
            if seta_2023.is_visible():
                seta_2023.click()
            else:
                box_23 = item_2023.bounding_box()
                if box_23:
                    page.mouse.click(box_23["x"] + 8, box_23["y"] + box_23["height"] / 2)
            page.wait_for_timeout(500)

    # Percorre cada ano e seus respectivos meses definidos no plano de datas
    for ano, lista_meses in plano_p1.items():
        # Na Pág. 3 o ano atual já vem aberto; na Pág. 4 nenhum ano fica aberto após recolher 2023
        ano_ja_aberto = (int(ano) == ANO_ATUAL) and (not eh_pagina_4)
        eh_ano_completo = (len(lista_meses) == 12)

        # Volta a rolagem para o topo da lista antes de buscar o ano
        page.mouse.move(lista_x, lista_y)
        for _ in range(15):
            page.mouse.wheel(0, -300)
        page.wait_for_timeout(200)

        # Rola gradualmente para baixo até encontrar a linha do ano desejado
        item_ano_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
        for _ in range(40):
            if item_ano_row.is_visible():
                break
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 80)
            page.wait_for_timeout(120)
            item_ano_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first

        if not item_ano_row.is_visible():
            continue

        # Se todos os 12 meses forem necessários, marca o checkbox direto no ano
        if eh_ano_completo:
            cb_ano = item_ano_row.locator("div.slicerCheckbox").first
            (cb_ano if cb_ano.is_visible() else item_ano_row).click()
            page.wait_for_timeout(400)
            continue

        # Se for um ano parcial e estiver recolhido, clica na seta para expandir os meses
        if not ano_ja_aberto:
            seta_expandir = item_ano_row.locator("div.expandCollapse, span.glyphicon-chevron-right, i.glyphicon-chevron-right").first
            if seta_expandir.is_visible():
                seta_expandir.click()
            else:
                box_a = item_ano_row.bounding_box()
                if box_a:
                    page.mouse.click(box_a["x"] + 8, box_a["y"] + box_a["height"] / 2)
            page.wait_for_timeout(700)

        # Marca mês a mês dentro do ano expandido
        for mes in lista_meses:
            item_mes_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{mes}$", re.I)).last
            for _ in range(25):
                if item_mes_row.is_visible():
                    break
                page.mouse.move(lista_x, lista_y)
                page.mouse.wheel(0, 70)
                page.wait_for_timeout(120)
                item_mes_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{mes}$", re.I)).last

            if item_mes_row.is_visible():
                cb_mes = item_mes_row.locator("div.slicerCheckbox").first
                (cb_mes if cb_mes.is_visible() else item_mes_row).click()
                page.wait_for_timeout(300)

        # Recolhe o ano parcial após selecionar seus meses para manter a lista organizada
        if not ano_ja_aberto:
            page.mouse.move(lista_x, lista_y)
            for _ in range(10):
                page.mouse.wheel(0, -150)
            page.wait_for_timeout(200)

            item_ano_aberto = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
            if item_ano_aberto.is_visible():
                seta_recolher = item_ano_aberto.locator("div.expandCollapse, span.glyphicon-chevron-down, i.glyphicon-chevron-down").first
                if seta_recolher.is_visible():
                    seta_recolher.click()
                    page.wait_for_timeout(350)

    # Fecha o dropdown clicando fora e aguarda os gráficos atualizarem
    page.mouse.click(680, 25)
    page.wait_for_timeout(3000)

# --- BLOCO PRINCIPAL DE EXECUÇÃO ---
if st.button("Gerar Relatório PDF (Págs. 3 e 4)", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ou nome da operadora.")
    else:
        termo = registro.strip()
        plano_p1 = gerar_plano_datas(mes_ini, ano_ini, mes_fim, ano_fim)
        status_text = st.empty()

        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                context = browser.new_context(viewport={"width": 1366, "height": 768}, locale="pt-BR")
                page = context.new_page()

                # 1. Carrega o painel inicial
                status_text.info("Carregando painel ANS...")
                page.goto(URL_PAINEL_1, timeout=60000)
                page.wait_for_timeout(6000)

                # --- PROCESSAMENTO DA PÁGINA 3 ---
                status_text.info("Processando Página 3 (Visão por UF)...")
                ir_para_pagina(page, 1, 3)
                filtrar_operadora(page, termo)

                if not usar_periodo_padrao:
                    filtrar_periodo(page, plano_p1, eh_pagina_4=False)

                periodo_pag3 = ler_periodo_selecionado(page)
                img_pag3 = "relatorio_pag3_temp.png"
                page.screenshot(path=img_pag3, full_page=True)

                # --- PROCESSAMENTO DA PÁGINA 4 ---
                status_text.info("Processando Página 4 (Histórico - Quantitativo de Demandas NIP)...")
                ir_para_pagina(page, 3, 4)
                filtrar_operadora(page, termo)

                if not usar_periodo_padrao:
                    filtrar_periodo(page, plano_p1, eh_pagina_4=True)

                periodo_pag4 = ler_periodo_selecionado(page)
                img_pag4 = "relatorio_pag4_temp.png"
                page.screenshot(path=img_pag4, full_page=True)

                browser.close()

            # --- MONTAGEM DO PDF FINAL (2 PÁGINAS EM PAISAGEM) ---
            pdf = FPDF(orientation="L", unit="mm", format="A4")

            # Página 1 do PDF -> Página 3 do BI
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            
            periodo_texto = f"{mes_ini}/{ano_ini} a {mes_fim}/{ano_fim}"
            
            pdf.cell(0, 7, f"Relatorio ANS - Operadora: {termo} | Período: {periodo_texto} | Demandas NIP - Visao por UF", ln=True)
            pdf.image(img_pag3, x=10, y=18, w=277)

            # Página 2 do PDF -> Página 4 do BI
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            p4_txt = periodo_pag4.encode("latin-1", "ignore").decode("latin-1")
            pdf.cell(0, 7, f"Relatorio ANS - Operadora: {termo} | Período: {periodo_texto} | Demandas NIP - Visao por UF", ln=True)
            pdf.image(img_pag4, x=10, y=18, w=277)

            caminho_pdf = f"Relatorio_ANS_{termo.replace(' ', '_')}.pdf"
            pdf.output(caminho_pdf)

            status_text.empty()
            st.success("Relatório PDF (2 páginas) gerado com sucesso!")

            with open(caminho_pdf, "rb") as f:
                st.download_button(
                    label="Baixar Relatório PDF Completo",
                    data=f,
                    file_name=caminho_pdf,
                    mime="application/pdf"
                )
        except Exception as e:
            status_text.empty()
            st.error(f"Erro durante a execução: {e}")
