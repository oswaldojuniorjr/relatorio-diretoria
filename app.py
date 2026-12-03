import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import subprocess
import os

st.set_page_config(page_title="Gerador de Relatório - ANS", layout="centered")

# Garante que o navegador do Playwright esteja instalado no servidor
@st.cache_resource
def instalar_navegador():
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

st.title("Gerador de Relatório Padronizado")
st.write("Digite o registro ou nome da operadora abaixo para capturar os painéis e gerar o PDF.")

registro = st.text_input("Registro ANS ou Nome da Operadora:", placeholder="Ex: 123456")

URL_PAINEL = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

if st.button("Gerar Relatório PDF", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite um registro antes de continuar.")
    else:
        with st.spinner("Acessando o painel público e capturando imagens (aguarde ~15s)..."):
            try:
                with sync_playwright() as p:
                    browser = p.chromium.launch(headless=True)
                    page = browser.new_page(viewport={"width": 1366, "height": 768})
                    
                    # Abre o link público do Power BI
                    page.goto(URL_PAINEL, timeout=60000)
                    
                    # Aguarda 10 segundos para os gráficos do Power BI renderizarem
                    page.wait_for_timeout(10000)
                    
                    # --- AQUI ENTRARÃO OS CLIQUES DE NAVEGAÇÃO E FILTRO ---
                    
                    # Tira o print da tela
                    caminho_img = "captura_painel1.png"
                    page.screenshot(path=caminho_img)
                    browser.close()

                # Monta o arquivo PDF com a imagem capturada
                pdf = FPDF(orientation="L", unit="mm", format="A4")
                pdf.add_page()
                pdf.set_font("Arial", "B", 14)
                pdf.cell(0, 10, f"Relatorio Consolidado - Registro: {registro}", ln=True)
                pdf.image(caminho_img, x=10, y=25, w=277)
                
                caminho_pdf = f"Relatorio_{registro}.pdf"
                pdf.output(caminho_pdf)

                st.success("Relatório gerado com sucesso!")
                
                # Mostra uma prévia da imagem na tela
                st.image(caminho_img, caption="Prévia da captura realizada")

                # Botão para baixar o PDF
                with open(caminho_pdf, "rb") as f:
                    st.download_button(
                        label="Baixar Relatório em PDF",
                        data=f,
                        file_name=caminho_pdf,
                        mime="application/pdf"
                    )
            except Exception as e:
                st.error(f"Ocorreu um erro ao capturar o painel: {e}")
