import subprocess
import os
import time
import asyncio
from playwright.async_api import async_playwright, TimeoutError
from utils.leitor_excel import ler_dados_da_planilha
from dateutil.parser import parse
from datetime import datetime


# --- CONFIGURAÇÃO ---
CHROME_EXECUTABLE_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
REMOTE_DEBUGGING_PORT = "9222"
USER_DATA_DIR = r"C:\ChromeDebugProfile"
LOGIN_URL = "https://cav.receita.fazenda.gov.br/"
NOME_ARQUIVO_EXCEL = "relatorio_consolidado_nf.xlsx"


def agrupar_dados_por_cnpj(lista_de_cadastros: list) -> dict:
    """
    Transforma uma lista de notas fiscais em um dicionário agrupado por CNPJ.
    """
    dados_agrupados = {}
    for cadastro in lista_de_cadastros:
        cnpj = cadastro.get("CNPJ FORNECEDOR")
        if not cnpj:
            continue  # Ignora linhas sem CNPJ

        if cnpj not in dados_agrupados:
            dados_agrupados[cnpj] = []  # Cria uma nova lista para este CNPJ

        dados_agrupados[cnpj].append(cadastro)  # Adiciona a nota à lista do seu CNPJ

    print(f"Dados agrupados com sucesso para {len(dados_agrupados)} CNPJs únicos.")
    return dados_agrupados


def start_chrome_with_debugging():
    """
    Verifica e inicia uma nova instância do Chrome com a porta de depuração remota.
    """
    if not os.path.exists(CHROME_EXECUTABLE_PATH):
        print(
            f"ERRO: O executável do Chrome não foi encontrado em '{CHROME_EXECUTABLE_PATH}'"
        )
        raise FileNotFoundError(
            "Verifique o caminho na variável CHROME_EXECUTABLE_PATH."
        )

    command = [
        CHROME_EXECUTABLE_PATH,
        f"--remote-debugging-port={REMOTE_DEBUGGING_PORT}",
        f"--user-data-dir={USER_DATA_DIR}",
    ]

    print(f"Iniciando o Chrome na porta de depuração {REMOTE_DEBUGGING_PORT}...")
    subprocess.Popen(command)
    time.sleep(2)  # Pequena pausa para garantir que o navegador inicie completamente


async def main():
    # ==============================================================================
    # --- FASE 1: LEITURA DO ARQUIVO EXCEL ---
    # ==============================================================================
    print("--- INICIANDO FASE 1: Lendo dados do arquivo Excel ---")

    lista_completa_cadastros = ler_dados_da_planilha(NOME_ARQUIVO_EXCEL)

    # Verifica se o arquivo Excel foi lido com sucesso antes de continuar
    if not lista_completa_cadastros:
        print(
            f"ERRO CRÍTICO: Não foi possível ler os dados do arquivo '{NOME_ARQUIVO_EXCEL}'."
        )
        print(
            "Verifique se o arquivo existe e se o script 'extrator_pdf.py' foi executado com sucesso."
        )
        return  # Encerra a execução se não houver dados

    print("--- FASE 1 CONCLUÍDA: Dados carregados com sucesso! ---\n")

    # ==============================================================================
    # --- FASE 2: EXECUÇÃO DA AUTOMAÇÃO WEB ---
    # ==============================================================================
    print("--- INICIANDO FASE 2: Lendo Excel e automatizando o navegador ---")
    start_chrome_with_debugging()

    browser = None  # Inicializa a variável do browser
    try:
        async with async_playwright() as p:
            # 2. Conecta o Playwright ao Chrome já aberto via Chrome DevTools Protocol (CDP)
            print("Conectando o Playwright ao Chrome...")
            endpoint_url = f"http://127.0.0.1:{REMOTE_DEBUGGING_PORT}"
            browser = await p.chromium.connect_over_cdp(endpoint_url)

            # Obtém o contexto padrão do navegador (a janela que foi aberta)
            context = browser.contexts[0]
            page = context.pages[0]  # Pega a primeira aba/página
            print("Conectado com sucesso!")

            print(f"Abrindo a página: {LOGIN_URL}")
            await page.goto(LOGIN_URL)
            botao_sair_locator = page.locator("#sairSeguranca")
            await botao_sair_locator.wait_for(state="visible", timeout=600000)

            print("\nLogin detectado com sucesso!")
            print(f"URL atual: {page.url}")

            # -----------------------------------------------------
            print("\nIniciando a execução da sua macro...")
            # -----------------------------------------------------
            # ABERTURA DA JANELA DE PREENCHIMENTO DO PERFIL
            botao_perfil = page.locator("#btnPerfil")
            await botao_perfil.click()
            print("Botão clicado. A janela de perfil deve estar aberta.")
            cnpj_a_preencher = "00394494013700"
            await page.locator("#txtNIPapel2").fill(cnpj_a_preencher)
            print(f"Campo de CNPJ preenchido com o valor: {cnpj_a_preencher}")
            form_locator = page.locator("#formPJ")
            await form_locator.get_by_role("button", name="Alterar").click()
            print(
                "Botão 'Alterar' dentro do formulário 'formPJ' foi clicado com sucesso."
            )
            # # -----------------------------------------------------
            # # ABERTURA DA JANELA DE PREENCHIMENTO DO PERFIL
            # dialogo_perfil = page.locator("#perfilAcesso")
            # await dialogo_perfil.wait_for(state="visible")
            # print("Janela de perfil detectada.")
            # await dialogo_perfil.wait_for(state="hidden", timeout=0)
            # print("\n--- Janela de perfil fechada pelo usuário! ---")
            # print("Continuando a execução do script...")
            # -----------------------------------------------------
            # CLICANDO NO BOTÃO "DECLARAÇÕES E DEMONSTRATIVOS"
            botao_declaracoes = page.locator("#btn214")
            await botao_declaracoes.click()
            print("Botão 'Declarações e Demonstrativos' clicado com sucesso!")
            # -----------------------------------------------------
            # CLICANDO NO LINK "ACESSAR EFD-REINF"
            link_reinf = page.get_by_role("link", name="Acessar EFD-Reinf")
            await link_reinf.click()
            print("Link 'Acessar EFD-Reinf' clicado com sucesso!")
            # -----------------------------------------------------
            # INICIANDO O LOOPING PELOS DADOS DO EXCEL
            dados_agrupados = agrupar_dados_por_cnpj(lista_completa_cadastros)

            for cnpj_fornecedor_nf, lista_de_notas in dados_agrupados.items():
                print(f"\n======================================================")
                print(
                    f"PROCESSANDO CNPJ: {cnpj_fornecedor_nf} - {len(lista_de_notas)} nota(s)"
                )
                print(f"======================================================")
                # -----------------------------------------------------
                # ABRINDO O MENU PARA ACESSAR "RETENÇÃO DE CONTRIBUIÇÃO PREVIDENCIÁRIA TOMADORES DE SERVIÇOS (R2010)"
                print("Localizando o iframe com id='frmApp'...")
                frame_locator = page.frame_locator("#frmApp")
                print("Iframe localizado com sucesso!")
                testid_menu_principal = (
                    "menu_retencoes_previdenciarias_series_r2000_e_r3000"
                )
                menu_principal_locator = frame_locator.locator(
                    f'[data-testid="{testid_menu_principal}"]'
                )
                await menu_principal_locator.hover(timeout=2000)
                print("Menu aberto com sucesso!")
                testid_item_submenu = "menu_retencao_contribuicao_previdenciaria_tomadores_de_servicos_r2010"
                item_submenu_locator = frame_locator.locator(
                    f'[data-testid="{testid_item_submenu}"]'
                )
                await item_submenu_locator.click()
                print(
                    "Opção 'Retenção Contribuição Previdenciária...' clicada com sucesso!"
                )
                # -----------------------------------------------------
                # ACESSANDO AO BOTÃO DE INCLUIR NOVO EVENTO
                testid_do_botao = "botao_evento_incluir_novo"
                botao_incluir = frame_locator.locator(
                    f'[data-testid="{testid_do_botao}"]'
                )
                await botao_incluir.click()
                print("Botão '+ Incluir novo evento' clicado com sucesso!")
                # -----------------------------------------------------
                # PREENCHIMENTO DO FORMULÁRIO
                # CAMPO "PERÍODO DE APURAÇÃO"
                valor_a_preencher = "09/2025"  # alterar depois para o usuario inserir ou pegar do mes atual
                # data_atual = datetime.date.today()
                # valor_a_preencher_dinamico = data_atual.strftime("%m/%Y") # Ex: "09/2025"
                # await campo_periodo.fill(valor_a_preencher_dinamico)
                testid_do_campo = "periodo_apuracao"
                campo_periodo = frame_locator.locator(
                    f'[data-testid="{testid_do_campo}"]'
                )
                await campo_periodo.fill(valor_a_preencher)
                print("Campo 'Período de Apuração' preenchido com sucesso!")
                # -----------------------------------------------------
                # CAMPO CNPJ PRF
                testid_do_select = "tipo_inscricao_estabelecimento"
                select_locator = frame_locator.locator(
                    f'[data-testid="{testid_do_select}"]'
                )
                valor_da_opcao = "1"
                await select_locator.select_option(value=valor_da_opcao)
                print("Opção selecionada com sucesso!")

                cnpj_a_preencher = "00394494013700"
                testid_do_campo = "numero_inscricao_cnpj"
                campo_cnpj = frame_locator.locator(f'[data-testid="{testid_do_campo}"]')
                await campo_cnpj.fill(cnpj_a_preencher)
                print("Campo 'CNPJ' preenchido com sucesso!")
                # -----------------------------------------------------
                # CAMPO CNPJ FORNECEDOR
                cnpj_prestador_a_preencher = cnpj_fornecedor_nf
                testid_do_campo = "cnpj_prestador"
                campo_cnpj_prestador = frame_locator.locator(
                    f'[data-testid="{testid_do_campo}"]'
                )
                await campo_cnpj_prestador.fill(cnpj_prestador_a_preencher)
                print("Campo 'CNPJ do Prestador' preenchido com sucesso!")
                # -----------------------------------------------------
                # CONFIRMAÇÃO BOTÃO "CONTINUAR"
                testid_do_botao = "botao_continuar"
                botao_continuar = frame_locator.locator(
                    f'[data-testid="{testid_do_botao}"]'
                )
                await botao_continuar.click()
                print("Botão 'Continuar' clicado com sucesso!")
                # -----------------------------------------------------
                # SELECIONANDO O CAMPO "INDICATIVO DE PRESTAÇÃO DE SERVIÇOS"
                testid_do_select = "indicativo_obra"
                select_locator = frame_locator.locator(
                    f'[data-testid="{testid_do_select}"]'
                )
                valor_da_opcao = "0"
                await select_locator.select_option(value=valor_da_opcao)
                print("Opção selecionada com sucesso!")
                # -----------------------------------------------------
                # SELECIONANDO O CAMPO "PRESTADOR É CONTRIBUINTE"
                testid_do_select_cprb = "indicativo_cprb"
                select_cprb_locator = frame_locator.locator(
                    f'[data-testid="{testid_do_select_cprb}"]'
                )
                valor_da_opcao = "0"
                await select_cprb_locator.select_option(value=valor_da_opcao)
                print("Opção do campo 'Indicativo CPRB' selecionada com sucesso!")
                for nota_fiscal_atual in lista_de_notas:
                    i = 0
                    # -----------------------------------------------------
                    # CLICANDO EM INCLUIR NOTAS FISCAIS
                    testid_do_link_correto = "botao_inclusao_nfs"
                    link_incluir_nova_nf = frame_locator.get_by_test_id(
                        testid_do_link_correto
                    )
                    await link_incluir_nova_nf.click()
                    print(
                        "Link '[Incluir Nova]' da seção 'Notas fiscais' clicado com sucesso!"
                    )
                    # -----------------------------------------------------
                    # INCLUINDO DADOS DA NOTA FISCAL
                    valor_serie = "1"
                    numero_nf = nota_fiscal_atual.get("NUMERO DA NF")
                    valor_data_emissao = nota_fiscal_atual.get("DATA DE EMISSAO NF")
                    data_objeto = parse(str(valor_data_emissao))
                    data_formatada = data_objeto.strftime("%d/%m/%Y")
                    valor_bruto = nota_fiscal_atual.get("VALOR BRUTO")
                    valor_numerico_bruto = float(str(valor_bruto).replace(",", "."))
                    valor_bruto_formatado = f"{valor_numerico_bruto:.2f}"
                    valor_retido = nota_fiscal_atual.get("VALOR DA RETENÇÃO")
                    valor_numerico_retido = float(str(valor_retido).replace(",", "."))
                    valor_retido_formatado = f"{valor_numerico_retido:.2f}"
                    tipo_de_serviço = nota_fiscal_atual.get("TIPO DE SERVIÇO")
                    await frame_locator.locator('[data-testid="serie"]').fill(
                        str(valor_serie)
                    )
                    print("serie inserido")
                    await frame_locator.locator(
                        '[data-testid="numero_documento"]'
                    ).fill(str(numero_nf))
                    print("numero documento")
                    await frame_locator.locator('[data-testid="data_emissao_nf"]').fill(
                        data_formatada
                    )
                    print("data emissao")
                    await frame_locator.locator('[data-testid="valor_bruto"]').fill(
                        valor_bruto_formatado
                    )
                    print("valor bruto")
                    print(
                        "\nTodos os campos da nota fiscal foram preenchidos com sucesso!"
                    )
                    testid_do_botao_salvar = "botao_salvar_nfs"
                    botao_salvar = frame_locator.locator(
                        f'[data-testid="{testid_do_botao_salvar}"]'
                    )
                    await botao_salvar.click()
                    # await page.wait_for_load_state("networkidle")
                    print("Dados salvos com sucesso e a página foi atualizada!")
                    # -----------------------------------------------------
                    # CLICANDO EM INCLUIR NOVO TIPO DE SERVIÇO
                    # time.sleep(3)
                    testid_do_link_tipo_servico = "botao_inclusao_info_tp_serv_0"
                    link_incluir_novo_tipo_servico = frame_locator.get_by_test_id(
                        testid_do_link_tipo_servico
                    )
                    await link_incluir_novo_tipo_servico.click()
                    print(
                        "Link '[Incluir Novo]' da seção 'Serviços tomados' clicado com sucesso!"
                    )
                    # await page.wait_for_load_state("networkidle")
                    # -----------------------------------------------------
                    # PREENCHENDO DADOS DO TIPO DE SERVIÇO
                    # await select_cprb_locator.select_option(value=valor_padrao_servico)
                    # print("campo tipo de serviço incluido")
                    # #valor_padrao_servico = "100000002"

                    testid_do_select = "tipo_servico"
                    select_locator = frame_locator.locator(
                        f'[data-testid="{testid_do_select}"]'
                    )
                    await select_locator.select_option(value=str(tipo_de_serviço))
                    print("Campo 'Tipo de Serviço' selecionado com sucesso!")
                    print(
                        "\nProcesso de automação finalizado. A janela do navegador permanecerá aberta."
                    )
                    # valor_base = str(nota_fiscal_atual.get("VALOR BRUTO"))
                    testid_base = "valor_base_ret"
                    campo_base_ret = frame_locator.locator(
                        f'[data-testid="{testid_base}"]'
                    )
                    await campo_base_ret.fill(valor_bruto_formatado)
                    testid_retencao = "valor_retencao"
                    campo_retencao = frame_locator.locator(
                        f'[data-testid="{testid_retencao}"]'
                    )
                    await campo_retencao.fill(valor_retido_formatado)
                    print("\nCampos de valores preenchidos com sucesso!")
                    # -----------------------------------------------------
                    # SALVANDO O FORMULÁRIO DO TIPO DE SERVIÇO
                    testid_botao = "botao_salvar_info_tpserv"
                    botao_salvar_servico = frame_locator.locator(
                        f'[data-testid="{testid_botao}"]'
                    )
                    await botao_salvar_servico.click()
                    print("Botão 'Salvar' do serviço foi clicado.")
                    testid_da_nota = f"collapse_label_nfs_{i}"
                    print(f"A clicar na nota com testid: {testid_da_nota}")
                    try:
                        await frame_locator.get_by_test_id(testid_da_nota).click(
                            timeout=5000
                        )
                    except TimeoutError:
                        print(
                            f"  - Aviso: Elemento '{testid_da_nota}' não encontrado. Continuando..."
                        )
                    i += 1
                # -----------------------------------------------------
                # SALVANDO COMO RASCUNHO
                testid_salvar_rascunho = "botao_salvar_rascunho"
                botao_salvar_rascunho = frame_locator.locator(
                    f'[data-testid="{testid_salvar_rascunho}"]'
                )
                await botao_salvar_rascunho.click()
                print("Botão 'Salvar rascunho' apareceu e foi clicado com sucesso!")
                # -----------------------------------------------------

    except Exception as e:
        print(f"Ocorreu um erro: {e}")
    finally:
        # Importante: 'browser.close()' ao conectar via CDP apenas desconecta o script.
        # A janela do navegador que abrimos NÃO será fechada.
        if browser:
            await browser.close()
            print("Conexão do Playwright desconectada.")


# --- Ponto de entrada do script ---
if __name__ == "__main__":
    # Executa a função principal assíncrona
    asyncio.run(main())
