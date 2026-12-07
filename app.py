import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import subprocess
from datetime import datetime
import re

st.set_page_config(page_title="Teste Filtro Período - Pág. 3 ANS", layout="centered")

@st.cache_resource
def instalar_navegador():
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

st.title("Teste Isolado - Página 3 do Painel 1 (ANS)")
st.write("Gera PDF apenas da Página 3 usando a regra de ano corrente já aberto.")

registro = st.text_input("Registro ANS ou Nome da Operadora:", value="343889")
usar_periodo_padrao = st.checkbox("Manter o período padrão do painel (não alterar datas)", value=False)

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
    cliques = pagina_destino - pagina_atual
    for _ in range(cliques):
        seta = page.locator("i.glyphicon-chevron-right, button[aria-label*='Next'], button[aria-label*='Próxima']").first
        if seta.is_visible():
            seta.click()
        else:
            page.mouse.click(746, 748)
        page.wait_for_timeout(1800)
    page.wait_for_timeout(3000)

def filtrar_operadora(page, termo_busca):
    slicer_operadora = page.locator("div.slicer-container", has_text="Operadora").first
    if slicer_operadora.is_visible():
        slicer_operadora.locator("div.slicer-dropdown-menu").first.click()
    else:
        page.locator("div.slicer-dropdown-menu").nth(0).click()
    page.wait_for_timeout(2000)

    caixa_busca = page.locator("input.searchInput:visible").first
    if caixa_busca.is_visible():
        caixa_busca.click()
        page.wait_for_timeout(500)
        caixa_busca.fill("")
        caixa_busca.type(termo_busca, delay=100)
    else:
        page.keyboard.type(termo_busca, delay=100)

    page.wait_for_timeout(2500)

    item_filtrado = page.locator("div.slicerItemContainer:visible", has_text=termo_busca).first
    if item_filtrado.is_visible():
        item_filtrado.click()
    else:
        page.keyboard.press("ArrowDown")
        page.keyboard.press("Enter")
    page.wait_for_timeout(1000)

    page.mouse.click(680, 25)
    page.wait_for_timeout(4000)

def filtrar_periodo_painel1_regra_nova(page, plano_p1):
    # Abre o dropdown "Período desejado:"
    slicer_periodo = page.locator("div.slicer-container", has_text="Período desejado").first
    if slicer_periodo.is_visible():
        dropdown_alvo = slicer_periodo.locator("div.slicer-dropdown-menu").first
    else:
        dropdown_alvo = page.locator("div.slicer-dropdown-menu").nth(2)

    dropdown_alvo.click()
    page.wait_for_timeout(2000)
    page.screenshot(path="debug_1_abriu.png")

    # Passo 1 e 2: 2 cliques no 'Selecionar Tudo' (marca tudo -> desmarca tudo)
    for _ in range(2):
        sel_tudo = page.locator("div.slicerItemContainer:visible", has_text=re.compile("Selecionar tudo|Select all", re.I)).first
        if sel_tudo.is_visible():
            cb = sel_tudo.locator("div.slicerCheckbox").first
            (cb if cb.is_visible() else sel_tudo).click()
            page.wait_for_timeout(2500)

    page.screenshot(path="debug_2_zerado.png")

    # Coordenada central garantida dentro da lista suspensa aberta
    box_sel = page.locator("div.slicerItemContainer:visible").first.bounding_box()
    lista_x = (box_sel["x"] + 50) if box_sel else 900
    lista_y = (box_sel["y"] + 80) if box_sel else 320

    for ano, lista_meses in plano_p1.items():
        eh_ano_corrente = (int(ano) == ANO_ATUAL)
        eh_ano_completo = (len(lista_meses) == 12)

        # Rola de volta ao topo da lista antes de procurar cada ano
        page.mouse.move(lista_x, lista_y)
        for _ in range(15):
            page.mouse.wheel(0, -300)
        page.wait_for_timeout(400)

        # Procura a linha do ano descendo devagar (80px por vez para não pular)
        item_ano_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
        for _ in range(40):
            if item_ano_row.is_visible():
                break
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 80)
            page.wait_for_timeout(250)
            item_ano_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first

        if not item_ano_row.is_visible():
            continue

        # Se for ano inteiro (jan a dez), marca direto o checkbox do ano!
        if eh_ano_completo:
            cb_ano = item_ano_row.locator("div.slicerCheckbox").first
            (cb_ano if cb_ano.is_visible() else item_ano_row).click()
            page.wait_for_timeout(800)
            continue

        # Se for ano parcial anterior ao corrente (< 2026), clica na setinha para abrir
        if not eh_ano_corrente:
            seta_expandir = item_ano_row.locator("div.expandCollapse, span.glyphicon-chevron-right, i.glyphicon-chevron-right").first
            if seta_expandir.is_visible():
                seta_expandir.click()
            else:
                box_a = item_ano_row.bounding_box()
                if box_a:
                    page.mouse.click(box_a["x"] + 8, box_a["y"] + box_a["height"] / 2)
            page.wait_for_timeout(1500)

        # Marca mês a mês do ano parcial rolando em passos curtos (70px)
        for mes in lista_meses:
            item_mes_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{mes}$", re.I)).last
            for _ in range(25):
                if item_mes_row.is_visible():
                    break
                page.mouse.move(lista_x, lista_y)
                page.mouse.wheel(0, 70)
                page.wait_for_timeout(250)
                item_mes_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{mes}$", re.I)).last

            if item_mes_row.is_visible():
                cb_mes = item_mes_row.locator("div.slicerCheckbox").first
                (cb_mes if cb_mes.is_visible() else item_mes_row).click()
                page.wait_for_timeout(600)

        # Recolhe o ano parcial anterior após marcar seus meses
        if not eh_ano_corrente:
            page.mouse.move(lista_x, lista_y)
            for _ in range(10):
                page.mouse.wheel(0, -150)
            page.wait_for_timeout(300)

            item_ano_aberto = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
            if item_ano_aberto.is_visible():
                seta_recolher = item_ano_aberto.locator("div.expandCollapse, span.glyphicon-chevron-down, i.glyphicon-chevron-down").first
                if seta_recolher.is_visible():
                    seta_recolher.click()
                    page.wait_for_timeout(800)

    page.screenshot(path="debug_3_marcado.png")

    # Fecha o dropdown e aguarda o painel atualizar
    page.mouse.click(680, 25)
    page.wait_for_timeout(5000)

if st.button("Gerar Teste PDF (Apenas Pág. 3)", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ou nome da operadora.")
    else:
        termo = registro.strip()
        plano_p1 = gerar_plano_datas(mes_ini, ano_ini, mes_fim, ano_fim)
        st.write("**Plano de datas gerado:**", plano_p1)
        status_text = st.empty()

        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                context = browser.new_context(viewport={"width": 1366, "height": 768}, locale="pt-BR")
                page = context.new_page()

                status_text.info("Abrindo Painel 1 e navegando até a Página 3...")
                page.goto(URL_PAINEL_1, timeout=60000)
                page.wait_for_timeout(9000)

                ir_para_pagina(page, 1, 3)
                filtrar_operadora(page, termo)

                if not usar_periodo_padrao:
                    status_text.info("Aplicando filtro de período...")
                    filtrar_periodo_painel1_regra_nova(page, plano_p1)

                img_p1_pag3 = "p1_pag3.png"
                page.screenshot(path=img_p1_pag3, full_page=True)
                browser.close()

            pdf = FPDF(orientation="L", unit="mm", format="A4")
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Teste ANS - Operadora: {termo} | Demandas NIP - Visao por UF", ln=True)
            pdf.image(img_p1_pag3, x=10, y=18, w=277)

            caminho_pdf = f"Teste_Pag3_ANS_{termo.replace(' ', '_')}.pdf"
            pdf.output(caminho_pdf)

            status_text.empty()
            st.success("Teste concluído! Veja o passo a passo abaixo:")

            if not usar_periodo_padrao:
                st.subheader("Diagnóstico do Filtro de Período")
                c1, c2, c3 = st.columns(3)
                with c1:
                    st.image("debug_1_abriu.png", caption="1. Dropdown aberto")
                with c2:
                    st.image("debug_2_zerado.png", caption="2. Após 2 cliques no Selecionar Tudo")
                with c3:
                    st.image("debug_3_marcado.png", caption="3. Após marcar os meses")

            st.subheader("Resultado Final (Página 3)")
            st.image(img_p1_pag3, caption="Painel 1 - Pág. 3 (Visão por UF)")

            with open(caminho_pdf, "rb") as f:
                st.download_button(
                    label="Baixar PDF de Teste (1 Página)",
                    data=f,
                    file_name=caminho_pdf,
                    mime="application/pdf"
                )
        except Exception as e:
            status_text.empty()
            st.error(f"Erro durante a execução: {e}")
