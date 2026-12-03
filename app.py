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
st.write("Digite o Registro ANS")

registro = st.text_input("Registro ANS ou Nome da Operadora:", placeholder="Ex: 326305")

URL_PAINEL = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

def avancar_pagina(page):
    seta = page.locator("i.glyphicon-chevron-right, button[aria-label*='Next'], button[aria-label*='Próxima']").first
    if seta.is_visible():
        seta.click()
    else:
        page.mouse.click(746, 748)
    page.wait_for_timeout(4000)

def filtrar_operadora(page, termo_busca):
    # 1. Clica no filtro "Operadora/Administradora"
    dropdown = page.locator("div.slicer-dropdown-menu").first
    if dropdown.is_visible():
        dropdown.click()
    else:
        page.mouse.click(260, 175)
    page.wait_for_timeout(2000)
    
    # 2. Localiza a caixa de pesquisa (lupa) dentro do dropdown aberto e clica nela
    caixa_busca = page.locator("input.searchInput").first
    if caixa_busca.is_visible():
        caixa_busca.click()
        page.wait_for_timeout(500)
        caixa_busca.fill("") # Limpa qualquer texto anterior
        caixa_busca.type(termo_busca, delay=100) # Digita como humano para ativar o filtro
    else:
        # Fallback: clica direto na posição da caixa de busca que abre logo abaixo do dropdown
        page.mouse.click(230, 215)
        page.wait_for_timeout(500)
        page.keyboard.type(termo_busca, delay=100)
        
    # Aguarda a lista filtrar o termo digitado
    page.wait_for_timeout(2500)
        
    # 3. Clica no item filtrado (usando o próprio texto buscado para garantir que não clique em "0 - Todas")
    item_filtrado = page.locator("div.slicerItemContainer", has_text=termo_busca).first
    if item_filtrado.is_visible():
        item_filtrado.click()
    else:
        # Fallback na primeira linha de resultado abaixo da busca
        page.mouse.click(230, 250)
    page.wait_for_timeout(1000)
    
    # 4. Fecha o dropdown clicando no topo da página e aguarda os gráficos atualizarem
    page.mouse.click(680, 35)
    page.wait_for_timeout(6000)

if st.button("Gerar Relatório PDF", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ou nome da operadora.")
    else:
        with st.spinner("Navegando nas páginas 3 e 4 e filtrando a operadora (aguarde ~45s)..."):
            try:
                with sync_playwright() as p:
                    browser = p.chromium.launch(headless=True)
                    page = browser.new_page(viewport={"width": 1366, "height": 768})
                    
                    # Abre o painel
                    page.goto(URL_PAINEL, timeout=60000)
                    page.wait_for_timeout(10000)
                    
                    # --- VAI DA PÁGINA 1 PARA A PÁGINA 3 ---
                    avancar_pagina(page) # Pág 2
                    avancar_pagina(page) # Pág 3
                    
                    # Filtra a operadora na Página 3
                    filtrar_operadora(page, registro.strip())
                    
                    # Captura a tela inteira (sem cortes!)
                    img_pag3 = "pagina3_uf.png"
                    page.screenshot(path=img_pag3, full_page=True)
                    
                    # --- VAI DA PÁGINA 3 PARA A PÁGINA 4 ---
                    avancar_pagina(page)
                    
                    # Filtra a operadora na Página 4
                    filtrar_operadora(page, registro.strip())
                    
                    # Captura a tela inteira (sem cortes!)
                    img_pag4 = "pagina4_historico.png"
                    page.screenshot(path=img_pag4, full_page=True)
                    
                    browser.close()

                # --- MONTA O PDF COM TELA INTEIRA ---
                pdf = FPDF(orientation="L", unit="mm", format="A4")
                
                # Página 1 do PDF
                pdf.add_page()
                pdf.set_font("Arial", "B", 12)
                pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {registro} | 1. Visao por UF", ln=True)
                pdf.image(img_pag3, x=10, y=18, w=277)
                
                # Página 2 do PDF
                pdf.add_page()
                pdf.set_font("Arial", "B", 12)
                pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {registro} | 2. Historico NIP", ln=True)
                pdf.image(img_pag4, x=10, y=18, w=277)
                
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
