from robocorp import browser
from robocorp.tasks import task
from RPA.Excel.Files import Files
from RPA.HTTP import HTTP
from RPA.PDF import PDF


@task
def robot_spare_bin_python():
    """
    Insere os dados de vendas da semana e exporta-os em PDF.
    """
    browser.configure(
        slowmo=2000
    )
    abrir_site_intranet()
    log_in()
    baixar_arquivo_excel()
    preencher_formulario_com_dados_excel()
    capturar_resultados()
    exportar_como_pdf()
    log_out()


def abrir_site_intranet():
    """
    Navega até a URL fornecida.
    """
    browser.goto("https://robotsparebinindustries.com/")


def log_in():
    """
    Preenche o formulário de login e clica no botão 'Log in'.
    """
    pagina = browser.page()
    pagina.fill("#username", "maria")
    pagina.fill("#password", "thoushallnotpass")
    # pagina.click("button:text('Log in')")
    pagina.click("text=Log in")


def baixar_arquivo_excel():
    """
    Baixa o arquivo Excel da URL fornecida.
    """
    http = HTTP()
    http.download(
        url="https://robotsparebinindustries.com/SalesData.xlsx", overwrite=True)
    # overwrite: Sobrescreve o arquivo, caso já exista


def preencher_e_enviar_formulario_vendas(rep_vendas):
    """
    Preenche os dados de vendas e clica no botão 'Enviar'.
    """
    pagina = browser.page()
    pagina.fill("#firstname", rep_vendas["First Name"])
    pagina.fill("#lastname", rep_vendas["Last Name"])
    pagina.select_option("#salestarget", str(rep_vendas["Sales Target"]))
    pagina.fill("#salesresult", str(rep_vendas["Sales"]))
    pagina.click("text=Submit")


def preencher_formulario_com_dados_excel():
    """
    Lê os dados do arquivo Excel e preenche o formulário de vendas.
    """
    excel = Files()
    excel.open_workbook("SalesData.xlsx")
    worksheet = excel.read_worksheet_as_table("data", header=True)
    excel.close_workbook()

    for linha in worksheet:
        preencher_e_enviar_formulario_vendas(linha)


def capturar_resultados():
    """
    Tira uma captura de tela da página.
    """
    page = browser.page()
    page.screenshot(path="output/sales_summary.png")


def exportar_como_pdf():
    """
    Exporta os dados como um arquivo PDF.
    """
    pagina = browser.page()
    resultados_vendas_html = pagina.locator("#sales-results").inner_html()

    pdf = PDF()
    pdf.html_to_pdf(resultados_vendas_html, "output/sales_results.pdf")


def log_out():
    """
    Clica no botão de 'Log out'.
    """
    pagina = browser.page()
    pagina.click("text=Log out")
