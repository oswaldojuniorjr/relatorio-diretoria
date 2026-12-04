import streamlit as st
from playwright.sync_api import sync_playwright
from fpdf import FPDF
import pandas as pd
import subprocess
from datetime import datetime
import re

st.set_page_config(page_title="Gerador de Relatório - ANS", layout="centered")

@st.cache_resource
def instalar_navegador():
    subprocess.run(["playwright", "install", "chromium"], check=True)

instalar_navegador()

URL_CSV_NIP_2026 = "https://dadosabertos.ans.gov.br/FTP/PDA/demandas_dos_consumidores_nip/pda-013-demandas_dos_consumidores_nip-2026.csv"
URL_PAINEL_1 = "https://app.powerbi.com/view?r=eyJrIjoiNTdmZTY1OWEtYmY5ZC00M2NjLTkyN2YtOTQ4NjA5NTZlMTZkIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"
URL_PAINEL_2 = "https://app.powerbi.com/view?r=eyJrIjoiM2EyNGY3OGItNWZmYy00ZTJkLWI5YjAtMWU3OTFlZWNmNTYxIiwidCI6IjlkYmE0ODBjLTRmYTctNDJmNC1iYmEzLTBmYjEzNzVmYmU1ZiJ9"

@st.cache_data(ttl=3600)
def carregar_base_nip_2026():
    try:
        df = pd.read_csv(
            URL_CSV_NIP_2026,
            sep=";",
            encoding="utf-8",
            usecols=["NR_DEMANDA", "REGISTRO_OPERADORA", "RAZÃO_SOCIAL_OPERADORA"],
            dtype={"REGISTRO_OPERADORA": str, "RAZÃO_SOCIAL_OPERADORA": str}
        )
    except UnicodeDecodeError:
        df = pd.read_csv(
            URL_CSV_NIP_2026,
            sep=";",
            encoding="latin-1",
            usecols=["NR_DEMANDA", "REGISTRO_OPERADORA", "RAZÃO_SOCIAL_OPERADORA"],
            dtype={"REGISTRO_OPERADORA": str, "RAZÃO_SOCIAL_OPERADORA": str}
        )
    df["REGISTRO_OPERADORA"] = df["REGISTRO_OPERADORA"].str.strip().str.zfill(6)
    df["RAZÃO_SOCIAL_OPERADORA"] = df["RAZÃO_SOCIAL_OPERADORA"].fillna("").str.strip()
    return df

def contar_nips_2026(termo_busca):
    df = carregar_base_nip_2026()
    termo_limpo = termo_busca.strip()
    if termo_limpo.isdigit():
        df_filtrado = df[df["REGISTRO_OPERADORA"] == termo_limpo.zfill(6)]
    else:
        df_filtrado = df[df["RAZÃO_SOCIAL_OPERADORA"].str.contains(termo_limpo, case=False, na=False)]
    return int(df_filtrado["NR_DEMANDA"].nunique())

st.title("Gerador de Relatório Consolidado - ANS")
st.write("Informe a operadora e o período desejado para gerar o relatório completo (4 páginas de 2 painéis).")

registro = st.text_input("Registro ANS ou Nome da Operadora:", placeholder="Ex: 343889")
usar_periodo_padrao = st.checkbox("Manter o período padrão dos painéis (não alterar datas)", value=False)

MESES_LISTA = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
ANO_ATUAL = datetime.now().year
ANOS_LISTA = [str(a) for a in range(2015, ANO_ATUAL + 1)]

col_ini1, col_ini2, col_fim1, col_fim2 = st.columns(4)
with col_ini1:
    mes_ini = st.selectbox("Mês Inicial:", MESES_LISTA, index=0, disabled=usar_periodo_padrao)
with col_ini2:
    ano_ini = st.selectbox("Ano Inicial:", ANOS_LISTA, index=len(ANOS_LISTA)-1, disabled=usar_periodo_padrao)
with col_fim1:
    mes_fim = st.selectbox("Mês Final:", MESES_LISTA, index=9, disabled=usar_periodo_padrao)
with col_fim2:
    ano_fim = st.selectbox("Ano Final:", ANOS_LISTA, index=len(ANOS_LISTA)-1, disabled=usar_periodo_padrao)

def formatar_br(numero_int):
    return f"{numero_int:,}".replace(",", ".")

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
        if m_start == 1 and m_end == 12:
            plano_p1[str(y)] = "ANO_INTEIRO"
        else:
            plano_p1[str(y)] = [MESES_LISTA[m - 1] for m in range(m_start, m_end + 1)]

    trimestres_p2 = []
    q_ini = (idx_ini - 1) // 3 + 1
    q_fim = (idx_fim - 1) // 3 + 1

    for y in range(y_ini, y_fim + 1):
        q_start = q_ini if y == y_ini else 1
        q_end = q_fim if y == y_fim else 4
        for q in range(q_start, q_end + 1):
            trimestres_p2.append(f"{q}º trimestre de {y}")

    return plano_p1, trimestres_p2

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
    page.wait_for_timeout(5000)

def clicar_duas_vezes_select_all(page):
    for _ in range(2):
        sel_tudo = page.locator("div.slicerItemContainer:visible", has_text="Select all").first
        if not sel_tudo.is_visible():
            sel_tudo = page.locator("div.slicerItemContainer:visible", has_text="Selecionar tudo").first
        if not sel_tudo.is_visible():
            sel_tudo = page.locator("span.slicerText:visible").first
            
        if sel_tudo.is_visible():
            cb = sel_tudo.locator("div.slicerCheckbox, span.glyphicon").first
            if cb.is_visible():
                cb.click()
            else:
                sel_tudo.click()
            page.wait_for_timeout(2500)

def zerar_selecao_slicer(page, dropdown_alvo):
    # 1º clique: marca "Selecionar tudo"
    sel_tudo = page.locator("div.slicerItemContainer:visible", has_text=re.compile("Selecionar tudo|Select all", re.I)).first
    if sel_tudo.is_visible():
        cb = sel_tudo.locator("div.slicerCheckbox").first
        (cb if cb.is_visible() else sel_tudo).click()
        page.wait_for_timeout(2000)

    # Verifica se o dropdown ficou em "Todos"/"All" e força o 2º clique até desmarcar tudo
    for _ in range(3):
        texto_dropdown = dropdown_alvo.inner_text().strip().lower()
        # Se não estiver em "todos"/"all", significa que já limpou (ou ainda precisa do 2º clique se acabou de marcar tudo)
        sel_tudo = page.locator("div.slicerItemContainer:visible", has_text=re.compile("Selecionar tudo|Select all", re.I)).first
        cb = sel_tudo.locator("div.slicerCheckbox").first
        esta_marcado = "selected" in (cb.get_attribute("class") or "") or "todos" in texto_dropdown or "all" in texto_dropdown

        if esta_marcado and sel_tudo.is_visible():
            (cb if cb.is_visible() else sel_tudo).click()
            page.wait_for_timeout(2000)
        else:
            break

def filtrar_periodo_painel1(page, plano_p1):
    # 1. Localiza diretamente pelo título "Período desejado:"
    slicer_periodo = page.locator("div.slicer-container", has_text="Período desejado").first
    if slicer_periodo.is_visible():
        dropdown_alvo = slicer_periodo.locator("div.slicer-dropdown-menu").first
    else:
        dropdown_alvo = page.locator("div.slicer-dropdown-menu").nth(2)

    dropdown_alvo.click()
    page.wait_for_timeout(2000)

    # 2. Zera a seleção atual (remove o "2026 (Ano) + out" que vem padrão)
    zerar_selecao_slicer(page, dropdown_alvo)

    box_d = dropdown_alvo.bounding_box()
    lista_x = (box_d["x"] + 60) if box_d else 900
    lista_y = (box_d["y"] + 90) if box_d else 290

    # 3. Rola a lista e marca os anos/meses escolhidos
    for ano, meses_ou_flag in plano_p1.items():
        item_ano_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first
        for _ in range(25):
            if item_ano_row.is_visible():
                break
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 150)
            page.wait_for_timeout(300)
            item_ano_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{ano}$")).first

        if not item_ano_row.is_visible():
            continue

        if meses_ou_flag == "ANO_INTEIRO":
            cb_ano = item_ano_row.locator("div.slicerCheckbox").first
            if cb_ano.is_visible():
                cb_ano.click()
            else:
                item_ano_row.click()
            page.wait_for_timeout(800)
        else:
            # Clica diretamente na setinha ">" de expandir o ano
            seta_expandir = item_ano_row.locator("div.expandCollapse, span.glyphicon-chevron-right, i.glyphicon-chevron-right").first
            if seta_expandir.is_visible():
                seta_expandir.click()
            else:
                box_a = item_ano_row.bounding_box()
                if box_a:
                    page.mouse.click(box_a["x"] + 8, box_a["y"] + box_a["height"] / 2)
            page.wait_for_timeout(1500)

            # Rola um pouco para exibir os meses abertos abaixo do ano
            page.mouse.move(lista_x, lista_y)
            page.mouse.wheel(0, 180)
            page.wait_for_timeout(500)

            for mes in meses_ou_flag:
                item_mes_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{mes}$", re.I)).last
                for _ in range(15):
                    if item_mes_row.is_visible():
                        break
                    page.mouse.move(lista_x, lista_y)
                    page.mouse.wheel(0, 120)
                    page.wait_for_timeout(300)
                    item_mes_row = page.locator("div.slicerItemContainer:visible", has_text=re.compile(f"^{mes}$", re.I)).last

                if item_mes_row.is_visible():
                    cb_mes = item_mes_row.locator("div.slicerCheckbox").first
                    if cb_mes.is_visible():
                        cb_mes.click()
                    else:
                        item_mes_row.click()
                    page.wait_for_timeout(600)

    # 4. Fecha o dropdown clicando fora e aguarda os mapas/cartões atualizarem
    page.mouse.click(680, 25)
    page.wait_for_timeout(5000)

def filtrar_trimestre_painel2(page, trimestres_p2):
    slicer_trim = page.locator("div.slicer-container", has_text="Trimestre").first
    if slicer_trim.is_visible():
        slicer_trim.locator("div.slicer-dropdown-menu").first.click()
    else:
        dropdowns = page.locator("div.slicer-dropdown-menu")
        if dropdowns.count() > 0:
            dropdowns.nth(0).click()
    page.wait_for_timeout(2000)

    sel_tudo = page.locator("div.slicerItemContainer:visible", has_text="Select all").first
    if not sel_tudo.is_visible():
        sel_tudo = page.locator("div.slicerItemContainer:visible", has_text="Selecionar tudo").first
    if not sel_tudo.is_visible():
        sel_tudo = page.locator("span.slicerText:visible").first

    if sel_tudo.is_visible():
        sel_tudo.click()
        page.wait_for_timeout(1200)
        sel_tudo.click()
        page.wait_for_timeout(1500)

    for trim in trimestres_p2:
        item_trim = page.locator("div.slicerItemContainer:visible", has_text=trim).first
        for _ in range(25):
            if item_trim.is_visible():
                break
            page.mouse.move(210, 320)
            page.mouse.wheel(0, 220)
            page.wait_for_timeout(350)
            item_trim = page.locator("div.slicerItemContainer:visible", has_text=trim).first

        if item_trim.is_visible():
            item_trim.click()
            page.wait_for_timeout(800)

    page.mouse.click(680, 25)
    page.wait_for_timeout(5000)

def extrair_dados_pag4_painel1(page, registro_fallback):
    nome_op = registro_fallback
    try:
        texto_filtro = page.locator("div.slicer-restatement").first.inner_text().strip()
        if texto_filtro and texto_filtro.lower() not in ["todas", "all", "0 - todas"]:
            nome_op = texto_filtro
    except Exception:
        pass

    todos_textos_pagina = []
    for frame in page.frames:
        try:
            textos = frame.evaluate(r"""() => {
                const lista = [];
                const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null, false);
                let node;
                while ((node = walker.nextNode())) {
                    const t = (node.nodeValue || '').trim();
                    if (t) lista.push(t);
                }
                return lista;
            }""")
            todos_textos_pagina.extend(textos)
        except Exception:
            pass

    meses_validos = {"jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"}
    meses_eixo = []
    anos_eixo = []

    for t in todos_textos_pagina:
        t_low = t.lower()
        if t_low in meses_validos:
            meses_eixo.append(t_low)
        elif re.match(r'^20\d{2}$', t):
            if not anos_eixo or anos_eixo[-1] != t:
                anos_eixo.append(t)

    periodo_ini = f"{meses_eixo[0]}/{anos_eixo[0]}" if (meses_eixo and anos_eixo) else "0"
    periodo_fim = f"{meses_eixo[-1]}/{anos_eixo[-1]}" if (meses_eixo and anos_eixo) else "0"

    anos_set = set(anos_eixo)
    total_periodo_str = "0"
    media_mensal_str = "0,0"

    for t in todos_textos_pagina:
        if total_periodo_str == "0" and re.match(r'^[\d\.]+$', t) and "," not in t and t not in anos_set:
            total_periodo_str = t
        elif media_mensal_str == "0,0" and re.match(r'^[\d\.]+,\d+$', t):
            media_mensal_str = t
        
        if total_periodo_str != "0" and media_mensal_str != "0,0":
            break

    sintese = (
        f"Síntese do período: A {nome_op} registrou {total_periodo_str} demandas NIP "
        f"no período entre {periodo_ini} e {periodo_fim}, com uma média mensal de {media_mensal_str} demandas."
    )
    return sintese

if st.button("Gerar Relatório PDF Completo", type="primary"):
    if not registro.strip():
        st.warning("Por favor, digite o registro ou nome da operadora.")
    else:
        termo = registro.strip()
        plano_p1, trimestres_p2 = gerar_plano_datas(mes_ini, ano_ini, mes_fim, ano_fim)
        status_text = st.empty()
        
        try:
            status_text.info("Lendo base de Dados Abertos NIP 2026 da ANS...")
            total_nips_2026 = contar_nips_2026(termo)
            texto_nips_2026 = f"O total de NIPs no ano de 2026 foi de {formatar_br(total_nips_2026)}"

            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                context = browser.new_context(viewport={"width": 1366, "height": 768}, locale="pt-BR")
                page = context.new_page()
                
                # PAINEL 1
                status_text.info("1/4 - Abrindo Painel 1 (Demandas NIP) e indo para a Página 3...")
                page.goto(URL_PAINEL_1, timeout=60000)
                page.wait_for_timeout(9000)
                
                ir_para_pagina(page, 1, 3)
                filtrar_operadora(page, termo, indice_dropdown=0, fallback_x=260, fallback_y=175, multiselect_painel2=False)
                if not usar_periodo_padrao:
                    filtrar_periodo_painel1(page, plano_p1)
                img_p1_pag3 = "p1_pag3.png"
                page.screenshot(path=img_p1_pag3, full_page=True)
                
                status_text.info("2/4 - Capturando Página 4 e gerando síntese...")
                ir_para_pagina(page, 3, 4)
                filtrar_operadora(page, termo, indice_dropdown=0, fallback_x=260, fallback_y=175, multiselect_painel2=False)
                if not usar_periodo_padrao:
                    filtrar_periodo_painel1(page, plano_p1)
                
                texto_sintese_pag4 = extrair_dados_pag4_painel1(page, termo)
                img_p1_pag4 = "p1_pag4.png"
                page.screenshot(path=img_p1_pag4, full_page=True)
                
                # PAINEL 2
                status_text.info("3/4 - Abrindo Painel 2 e navegando até a Página 9 (aguarde)...")
                page.goto(URL_PAINEL_2, timeout=60000)
                page.wait_for_timeout(9000)
                
                ir_para_pagina(page, 2, 9)
                filtrar_operadora(page, termo, indice_dropdown=1, fallback_x=435, fallback_y=175, multiselect_painel2=True)
                if not usar_periodo_padrao:
                    filtrar_trimestre_painel2(page, trimestres_p2)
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
            
            # Página 1
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {termo} | 1. Demandas NIP - Visao por UF", ln=True)
            pdf.image(img_p1_pag3, x=10, y=18, w=277)
            
            # Página 2 (segunda imagem: Página 4 do Painel 1)
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {termo} | 2. Demandas NIP - Historico", ln=True)
            pdf.image(img_p1_pag4, x=15, y=17, w=255)
            
            pdf.set_y(164)
            pdf.set_font("Arial", "", 10)
            sintese_latin1 = texto_sintese_pag4.encode("latin-1", "replace").decode("latin-1")
            pdf.multi_cell(0, 6, sintese_latin1)
            
            pdf.ln(1)
            pdf.set_font("Arial", "B", 10)
            nips_2026_latin1 = texto_nips_2026.encode("latin-1", "replace").decode("latin-1")
            pdf.multi_cell(0, 6, nips_2026_latin1)
            
            # Página 3
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {termo} | 3. Resultado, Patrimonio e ROE", ln=True)
            pdf.image(img_p2_pag9, x=10, y=18, w=277)
            
            # Página 4
            pdf.add_page()
            pdf.set_font("Arial", "B", 11)
            pdf.cell(0, 7, f"Relatorio Consolidado ANS - Operadora: {termo} | 4. Indicadores de Resultado (Sinistralidade)", ln=True)
            pdf.image(img_p2_pag23, x=10, y=18, w=277)
            
            caminho_pdf = f"Relatorio_Completo_ANS_{termo.replace(' ', '_')}.pdf"
            pdf.output(caminho_pdf)

            status_text.empty()
            st.success("Relatório completo (4 páginas) gerado com sucesso!")
            st.info(f"{texto_sintese_pag4}\n\n**{texto_nips_2026}**")
            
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
