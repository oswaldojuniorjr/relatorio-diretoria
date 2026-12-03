import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import subprocess

st.set_page_config(page_title="Gerador de Relatório - ANS", layout="centered")

@st.cache_resource
def instalar_navegador():
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

st.title("Gerador de Relatório Padronizado - ANS")
st.write("Digite o Registro ANS ou Nome da Operadora para gerar o relatório das páginas 3 e 4.")

registro = st.text_input("Registro ANS ou Nome da Operadora:", placeholder="Ex: 326305")

URL_PAINEL = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

def avancar_pagina(page):
    # Clica na seta ">" de próxima página na barra inferior do Power BI
    seta = page.locator("i.glyphicon-chevron-right, button[aria-label*='Next'], button[aria-label*='Próxima']").first
    if seta.is_visible():
        seta.click()
    else:
        # Fallback por coordenada exata da seta ">" na barra inferior (1366x768)
        page.mouse.click(746, 748)
    page.wait_for_timeout(4000)

def filtrar_operadora(page, termo_busca):
    # 1. Clica no filtro "Operadora/Administradora" (canto superior esquerdo)
    dropdown = page.locator("div.slicer-dropdown-menu").first
    if dropdown.is_visible():
        dropdown.click()
    else:
        # Fallback na coordenada exata da caixa "0 - Todas"
        page.mouse.click(260, 175)
    page.wait_for_timeout(1500)
    
    # 2. Digita o termo na caixa de pesquisa
    caixa_busca = page.locator("input.searchInput").first
    if caixa_busca.is_visible():
        caixa_busca.fill(termo_busca)
    else:
        page.keyboard.type(termo_busca)
    page.wait_for_timeout(2000)
        
    # 3. Clica no primeiro resultado da lista
    primeiro_item = page.locator("div.slicerItemContainer").first
    if primeiro_item.is_visible():
        primeiro_item.click()
    else:
        # Fallback clicando na primeira linha abaixo da caixa de busca
        page.mouse.click(260, 245)
    page.wait_for_timeout(1000)
    
    # 4. Fecha o dropdown clicando fora e aguarda os gráficos atualizarem
    page.mouse.click(680, 50)
    page.wait_for_timeout(6000)

if st.button("Gerar Relatório PDF", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ou nome da operadora.")
    else:
        with st.spinner("Navegando nas páginas 3 e 4 e filtrando a operadora (aguarde ~40s)..."):
            try:
                with sync_playwright() as p:
                    browser = p.chromium.launch(headless=True)
                    page = browser.new_page(viewport={"width": 1366, "height": 768})
                    
                    # Abre o painel
                    page.goto(URL_PAINEL, timeout=60000)
                    page.wait_for_timeout(10000)
                    
                    # --- VAI DA PÁGINA 1 PARA A PÁGINA 3 (2 cliques na seta >) ---
                    avancar_pagina(page) # Vai para pág 2
                    avancar_pagina(page) # Vai para pág 3
                    
                    # Filtra a operadora na Página 3
                    filtrar_operadora(page, registro.strip())
                    
                    # Captura a Página 3
                    img_pag3 = "pagina3_uf.png"
                    page.screenshot(
                        path=img_pag3,
                        clip={"x": 115, "y": 210, "width": 1135, "height": 505}
                    )
                    
                    # --- VAI DA PÁGINA 3 PARA A PÁGINA 4 (1 clique na seta >) ---
                    avancar_pagina(page)
                    
                    # Filtra a operadora na Página 4
                    filtrar_operadora(page, registro.strip())
                    
                    # Captura a Página 4
                    img_pag4 = "pagina4_historico.png"
                    page.screenshot(
                        path=img_pag4,
                        clip={"x": 115, "y": 210, "width": 1135, "height": 505}
                    )
                    
                    browser.close()

                # --- MONTA O PDF ---
                pdf = FPDF(orientation="L", unit="mm", format="A4")
                
                pdf.add_page()
                pdf.set_font("Arial", "B", 13)
                pdf.cell(0, 8, f"Relatorio Consolidado ANS - Operadora: {registro}", ln=True)
                pdf.set_font("Arial", "", 10)
                pdf.cell(0, 6, "1. Visao por UF (Planos Medico-Hospitalares e Odontologicos)", ln=True)
                pdf.image(img_pag3, x=10, y=26, w=277)
                
                pdf.add_page()
                pdf.set_font("Arial", "B", 13)
                pdf.cell(0, 8, f"Relatorio Consolidado ANS - Operadora: {registro}", ln=True)
                pdf.set_font("Arial", "", 10)
                pdf.cell(0, 6, "2. Historico - Quantitativo de Demandas NIP", ln=True)
                pdf.image(img_pag4, x=10, y=26, w=277)
                
                caminho_pdf = f"Relatorio_ANS_{registro.replace(' ', '_')}.pdf"
                pdf.output(caminho_pdf)

                st.success("Relatório gerado com sucesso!")
                
                col1, col2 = st.columns(2)
                with col1:
                    st.image(img_pag3, caption="Página 3: Visão por UF")
                with col2:
                    st.image(img_pag4, caption="Página 4: Histórico NIP")

                with open(caminho_pdf, "rb") as f:
                    st.download_button(
                        label="Baixar Relatório Completo (PDF)",
                        data=f,
                        file_name=caminho_pdf,
                        mime="application/pdf"
                    )
            except Exception as e:
                st.error(f"Erro durante a execução: {e}")
