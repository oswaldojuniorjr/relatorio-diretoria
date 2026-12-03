import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import subprocess
import os

st.set_page_config(page_title="Gerador de Relatório - ANS", layout="centered")

@st.cache_resource
def instalar_navegador():
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

st.title("Gerador de Relatório Padronizado - ANS")
st.write("Digite o Registro ANS")

registro = st.text_input("Registro ANS", placeholder="Ex: 326305")

URL_PAINEL = "https://powerbi.com"

def filtrar_operadora(page, termo_busca):
    # 1. Clica no filtro "Operadora/Administradora" (que inicia como "0 - Todas")
    dropdown = page.locator("div.slicer-dropdown-menu").first
    dropdown.click()
    page.wait_for_timeout(1500)
    
    # 2. Localiza a caixa de pesquisa que abre dentro do dropdown do Power BI
    caixa_busca = page.locator("input.searchInput").first
    if caixa_busca.is_visible():
        caixa_busca.fill(termo_busca)
        page.wait_for_timeout(2000)
    else:
        # Fallback caso o foco já esteja no campo de digitação
        page.keyboard.type(termo_busca)
        page.wait_for_timeout(2000)
        
    # 3. Clica no primeiro item encontrado na lista suspensa
    primeiro_item = page.locator("div.slicerItemContainer").first
    primeiro_item.click()
    page.wait_for_timeout(1000)
    
    # 4. Fecha o dropdown clicando fora (no título da página) e aguarda atualizar os gráficos
    page.mouse.click(680, 50)
    page.wait_for_timeout(6000)

if st.button("Gerar Relatório PDF", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ou nome da operadora.")
    else:
        with st.spinner("Navegando nas páginas 3 e 4 e filtrando a operadora (aguarde ~35s)..."):
            try:
                with sync_playwright() as p:
                    browser = p.chromium.launch(headless=True)
                    # Resolução fixa 1366x768 para garantir recorte exato
                    page = browser.new_page(viewport={"width": 1366, "height": 768})
                    
                    # Abre o painel
                    page.goto(URL_PAINEL, timeout=60000)
                    page.wait_for_timeout(8000)
                    
                    # --- NAVEGAR PARA A PÁGINA 3 ---
                    # Clica no botão "Visualização em Mapas" na capa (que leva à pág 3)
                    page.get_by_text("Visualização em Mapas").click()
                    page.wait_for_timeout(5000)
                    
                    # Aplica o filtro da operadora na Página 3
                    filtrar_operadora(page, registro.strip())
                    
                    # Recorta apenas a área dos cartões e mapas (sem filtros superiores e sem rodapé)
                    img_pag3 = "pagina3_uf.png"
                    page.screenshot(
                        path=img_pag3,
                        clip={"x": 115, "y": 210, "width": 1135, "height": 505}
                    )
                    
                    # --- NAVEGAR PARA A PÁGINA 4 ---
                    # Clica na seta ">" de próxima página na barra inferior
                    page.locator("button[aria-label='Next Page'], button[aria-label='Próxima Página']").click()
                    page.wait_for_timeout(5000)
                    
                    # Aplica o filtro da operadora na Página 4
                    filtrar_operadora(page, registro.strip())
                    
                    # Recorta os cartões e o gráfico de histórico
                    img_pag4 = "pagina4_historico.png"
                    page.screenshot(
                        path=img_pag4,
                        clip={"x": 115, "y": 210, "width": 1135, "height": 505}
                    )
                    
                    browser.close()

                # --- MONTA O PDF COM AS DUAS PÁGINAS ---
                pdf = FPDF(orientation="L", unit="mm", format="A4")
                
                # Página 1 do PDF: Visão por UF
                pdf.add_page()
                pdf.set_font("Arial", "B", 13)
                pdf.cell(0, 8, f"Relatorio Consolidado ANS - Operadora: {registro}", ln=True)
                pdf.set_font("Arial", "", 10)
                pdf.cell(0, 6, "1. Visao por UF (Planos Medico-Hospitalares e Odontologicos)", ln=True)
                pdf.image(img_pag3, x=10, y=26, w=277)
                
                # Página 2 do PDF: Histórico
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
