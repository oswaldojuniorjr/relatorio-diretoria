import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import subprocess
from datetime import datetime
import re

st.set_page_config(page_title="Gerador de Relatório - ANS", layout="centered")

@st.cache_resource
def instalar_navegador():
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

st.title("Gerador de Relatório Consolidado - ANS")
st.write("Digite o Registro ANS ou Nome da Operadora para gerar o relatório completo (4 páginas de 2 painéis).")

registro = st.text_input("Registro ANS ou Nome da Operadora:", placeholder="Ex: 326305")

URL_PAINEL_1 = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"
URL_PAINEL_2 = "https://app.powerbi.com/view?r=eyJrIjoiM2EyNGY3OGItNWZmYy00ZTJkLWI5YjAtMWU3OTFlZWNmNTYxIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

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

def filtrar_operadora(page, termo_busca, indice_dropdown=0, fallback_x=260, fallback_y=175, multiselect_painel2=False):
    slicer_operadora = page.locator("div.slicer-container", has_text="Operadora").first
    if slicer_operadora.is_visible():
        dropdown = slicer_operadora.locator("div.slicer-dropdown-menu").first
        dropdown.click()
    else:
        dropdowns = page.locator("div.slicer-dropdown-menu")
        if dropdowns.count() > indice_dropdown:
            dropdowns.nth(indice_dropdown).click()
        else:
            page.mouse.click(fallback_x, fallback_y)
    page.wait_for_timeout(2000)

    if multiselect_painel2:
        sel_tudo = page.locator("div.slicerItemContainer:visible", has_text="Select all").first
        if not sel_tudo.is_visible():
            sel_tudo = page.locator("div.slicerItemContainer:visible", has_text="Selecionar tudo").first
        if not sel_tudo.is_visible():
            sel_tudo = page.locator("span.slicerText:visible").first
            
        if sel_tudo.is_visible():
            sel_tudo.click()
            page.wait_for_timeout(1500)
    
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
    page.wait_for_timeout(6000)

def formatar_br(numero_int):
    return f"{numero_int:,}".replace(",", ".")

def extrair_dados_pag4_painel1(page, registro_fallback):
    ano_corrente = str(datetime.now().year)
    
    # 1. Nome da Operadora selecionada
    nome_op = registro_fallback
    try:
        texto_filtro = page.locator("div.slicer-restatement").first.inner_text().strip()
        if texto_filtro and texto_filtro.lower() not in ["todas", "all", "0 - todas"]:
            nome_op = texto_filtro
    except Exception:
        pass

    # 2. Extrai o Total do Período, Eixo X do Gráfico e Pontos da Linha Azul via DOM
    dados_grafico = {"total_periodo": "N/D", "meses_eixo": [], "anos_eixo": [], "pontos_azul": []}
    
    for frame in page.frames:
        try:
            res = frame.evaluate("""() => {
                // a) Total do Período (Cartão azul: primeiro número inteiro > 2035 ou < 2000)
                let totalPeriodo = "N/D";
                const textosCartao = Array.from(document.querySelectorAll('div.caption, div.cardItemContainer, text, tspan'))
                    .map(el => (el.textContent || '').trim())
                    .filter(t => /^[\\d\\.]+$/.test(t) && !t.includes(','));
                
                for (const t of textosCartao) {
                    const num = parseInt(t.replace(/\\./g, ''), 10);
                    if (num < 2000 || num > 2035) {
                        totalPeriodo = t;
                        break;
                    }
                }

                // b) Eixo X do gráfico (lê os rótulos de meses e anos diretamente do eixo horizontal)
                const mesesValidos = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"];
                const textosEixoX = Array.from(document.querySelectorAll('svg g.x.axis text, svg g.axis.x text, svg g.tick text'))
                    .map(el => (el.textContent || '').trim());
                
                const mesesEixo = textosEixoX.filter(t => mesesValidos.includes(t.toLowerCase()));
                const anosEixo = textosEixoX.filter(t => /^20\\d{2}$/.test(t));

                // c) Pontos numéricos da linha azul (primeira série de rótulos do gráfico)
                const rotulos = Array.from(document.querySelectorAll('svg text.label, svg g.labelGraphicsContext text'))
                    .map(el => (el.textContent || '').trim())
                    .filter(t => /^[\\d\\.]+$/.test(t) && !t.includes(','))
                    .map(t => parseInt(t.replace(/\\./g, ''), 10));

                return {
                    total_periodo: totalPeriodo,
                    meses_eixo: mesesEixo,
                    anos_eixo: anosEixo,
                    pontos_azul: rotulos
                };
            }""")
            if res["meses_eixo"] or res["total_periodo"] != "N/D":
                dados_grafico = res
                break
        except Exception:
            pass

    total_periodo_str = dados_grafico["total_periodo"]
    meses = dados_grafico["meses_eixo"]
    anos = dados_grafico["anos_eixo"]
    pontos = dados_grafico["pontos_azul"]

    # 3. Primeiro período e último período do eixo X
    periodo_ini, periodo_fim = "N/D", "N/D"
    if meses and anos:
        periodo_ini = f"{meses[0].lower()}/{anos[0]}"
        periodo_fim = f"{meses[-1].lower()}/{anos[-1]}"

    # 4. Somatório dos valores mensais do ano corrente
    total_ano_str = "N/D"
    if meses and anos and anos[-1] == ano_corrente:
        # Conta quantos meses pertencem ao último ano (ano corrente) no eixo X
        qtd_meses_ano_corrente = 0
        for m in reversed(meses):
            qtd_meses_ano_corrente += 1
            if m.lower() == "jan":
                break
        
        qtd_total_meses = len(meses)
        if len(pontos) >= qtd_total_meses and qtd_meses_ano_corrente > 0:
            serie_mensal = pontos[:qtd_total_meses]
            valores_ano_corrente = serie_mensal[-qtd_meses_ano_corrente:]
            total_ano_str = formatar_br(sum(valores_ano_corrente))

    sintese = (
        f"Síntese do período: A {nome_op} registrou {total_periodo_str} demandas NIP "
        f"no período entre {periodo_ini} e {periodo_fim}. "
        f"No ano de {ano_corrente} foram registradas {total_ano_str} demandas NIP."
    )
    return sintese
if st.button("Gerar Relatório PDF Completo", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ou nome da operadora.")
    else:
        termo = registro.strip()
        status_text = st.empty()
        
        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                context = browser.new_context(viewport={"width": 1366, "height": 768}, locale="pt-BR")
                page = context.new_page()
                
                status_text.info("1/4 - Abrindo Painel 1 (Demandas NIP) e indo para a Página 3...")
                page.goto(URL_PAINEL_1, timeout=60000)
                page.wait_for_timeout(9000)
                
                ir_para_pagina(page, 1, 3)
                filtrar_operadora(page, termo, indice_dropdown=0, fallback_x=260, fallback_y=175, multiselect_painel2=False)
                img_p1_pag3 = "p1_pag3.png"
                page.screenshot(path=img_p1_pag3, full_page=True)
                
                status_text.info("2/4 - Capturando Página 4 e somando os indicadores para a síntese...")
                ir_para_pagina(page, 3, 4)
                filtrar_operadora(page, termo, indice_dropdown=0, fallback_x=260, fallback_y=175, multiselect_painel2=False)
                
                texto_sintese_pag4 = extrair_dados_pag4_painel1(page, termo)
                
                img_p1_pag4 = "p1_pag4.png"
                page.screenshot(path=img_p1_pag4, full_page=True)
                
                status_text.info("3/4 - Abrindo Painel 2 e navegando até a Página 9 (aguarde)...")
                page.goto(URL_PAINEL_2, timeout=60000)
                page.wait_for_timeout(9000)
                
                ir_para_pagina(page, 2, 9)
                filtrar_operadora(page, termo, indice_dropdown=1, fallback_x=435, fallback_y=175, multiselect_painel2=True)
                img_p2_pag9 = "p2_pag9.png"
                page.screenshot(path=img_p2_pag9, full_page=True)
                
                status_text.info("4/4 - Navegando até a Página 23 do Painel 2 (aguarde)...")
                ir_para_pagina(page, 9, 23)
                filtrar_operadora(page, termo, indice_dropdown=2, fallback_x=545, fallback_y=175, multiselect_painel2=True)
                img_p2_pag23 = "p2_pag23.png"
                page.screenshot(path=img_p2_pag23, full_page=True)
                
                browser.close()

            status_text.info("Montando o arquivo PDF consolidado...")
            
            pdf = FPDF(orientation="L", unit="mm", format="A4")
            
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {termo} | 1. Demandas NIP - Visao por UF", ln=True)
            pdf.image(img_p1_pag3, x=10, y=18, w=277)
            
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {termo} | 2. Demandas NIP - Historico", ln=True)
            pdf.image(img_p1_pag4, x=15, y=17, w=255)
            
            pdf.set_y(166)
            pdf.set_font("Arial", "", 10)
            sintese_latin1 = texto_sintese_pag4.encode("latin-1", "replace").decode("latin-1")
            pdf.multi_cell(0, 6, sintese_latin1)
            
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {termo} | 3. Resultado, Patrimonio e ROE", ln=True)
            pdf.image(img_p2_pag9, x=10, y=18, w=277)
            
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {termo} | 4. Indicadores de Resultado (Sinistralidade)", ln=True)
            pdf.image(img_p2_pag23, x=10, y=18, w=277)
            
            caminho_pdf = f"Relatorio_Completo_ANS_{termo.replace(' ', '_')}.pdf"
            pdf.output(caminho_pdf)

            status_text.empty()
            st.success("Relatório completo (4 páginas) gerado com sucesso!")
            st.info(texto_sintese_pag4)
            
            col1, col2 = st.columns(2)
            with col1:
                st.image(img_p1_pag3, caption="Painel 1 - Pág. 3 (Visão por UF)")
                st.image(img_p2_pag9, caption="Painel 2 - Pág. 9 (Resultado e ROE)")
            with col2:
                st.image(img_p1_pag4, caption="Painel 1 - Pág. 4 (Histórico NIP)")
                st.image(img_p2_pag23, caption="Painel 2 - Pág. 23 (Sinistralidade)")

            with open(caminho_pdf, "rb") as f:
                st.download_button(
                    label="Baixar Relatório Completo (4 Páginas em PDF)",
                    data=f,
                    file_name=caminho_pdf,
                    mime="application/pdf"
                )
        except Exception as e:
            status_text.empty()
            st.error(f"Erro durante a execução: {e}")
