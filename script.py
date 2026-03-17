try:    
    from selenium import webdriver
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.chrome.service import Service
    from webdriver_manager.chrome import ChromeDriverManager
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    import time
    from datetime import datetime, timedelta
    import os
    import pandas as pd


    # -------------------------------------------------------------------------------------------------------------------------------------------
    # Data
    data_inicio = input('Insira a data de início (dd/mm/aaaa): ')
    data_final = input('Insira a data final (dd/mm/aaaa): ')

    # Config data 
    data_inicio_obj = datetime.strptime(data_inicio, "%d/%m/%Y")
    data_final_obj = datetime.strptime(data_final, "%d/%m/%Y")

    data_relatorio_ini_str = data_inicio_obj.strftime("%d/%m/%Y")
    data_relatorio_fim_str = data_final_obj.strftime("%d/%m/%Y")

    # -------------------------------------------------------------------------------------------------------------------------------------------
    # Acessa Web service
    service = Service(ChromeDriverManager().install())
    options = webdriver.ChromeOptions()
    options = webdriver.ChromeOptions()
    options.add_experimental_option('excludeSwitches', ['enable-logging'])
    options.add_argument("--log-level=3")

    driver = webdriver.Chrome(service=service, options=options)
    wait = WebDriverWait(driver, timeout=60) 
    driver.maximize_window()
    url_login = 'https://minha-url'
    driver.get(url_login)
    usuario = 'user'
    senha = 'senha'

    driver.find_element(By.NAME, "j_username").clear()
    driver.find_element(By.NAME, "j_username").send_keys(usuario) 

    driver.find_element(By.NAME, "j_password").clear()
    driver.find_element(By.NAME, "j_password").send_keys(senha)

    driver.find_element(By.NAME, "btnAcessar").click()

    # Caminhos foram alterados para preservar a segurança do sistema...
    BotaoRelat = wait.until(EC.presence_of_element_located((By.XPATH, '/html/body/div/td[9]')))
    BotaoRelat.click()

    time.sleep(1)

    element = driver.find_element(By.PARTIAL_LINK_TEXT, 'Relatórios')
    element.click()

    time.sleep(1)

    actions = ActionChains(driver)

    element = driver.find_element(By.PARTIAL_LINK_TEXT, 'Relatórios ')
    actions.move_to_element(element).perform()

    time.sleep(2)


    # Acessa botão BPe
    element = driver.find_element(By.XPATH, '/html/body/div[4]')
    element.click()

    # Config BPe
    DataIni = wait.until(EC.presence_of_element_located((By.XPATH, '/html/body/div[2]/input')))
    DataIni.click()
    DataIni.send_keys(data_relatorio_ini_str) 

    DataFim = driver.find_element(By.XPATH, '/html/body/div[2]/div[3]/input')
    DataFim.click()
    DataFim.send_keys(data_relatorio_fim_str) 

    Empresa = driver.find_element(By.XPATH, '/html/body/div[2]/input')
    Empresa.click()
    time.sleep(1)
    Empresa = driver.find_element(By.XPATH, '/html/body/div[3]/input')
    Empresa.click()

    Botao = driver.find_element(By.XPATH, '/html/body/div[2]/span[10]/input')
    Botao.click()

    listbox = driver.find_element(By.CSS_SELECTOR, "div.z-listbox-body")
    driver.execute_script("arguments[0].scrollTop += 200;", listbox)  # rola 200px pra baixo

    Botao = driver.find_element(By.XPATH, '/html/body//td/div')
    Botao.click()


    BotaoRel = driver.find_element(By.XPATH, '/html/body/div[1]/button')
    BotaoRel.click()

    time.sleep(30)
    # Precisa de otimização...
    #input("Aperte enter quando as informações aparecerem na tela...")

    BotaoExcel = wait.until(EC.presence_of_element_located((By.XPATH, '/html/body/div[2]')))
    BotaoExcel.click()

    # Busca arquivo -----------------------------------------------------------------------------------------------
    path_download = os.path.join(os.path.expanduser("~"), "Downloads")
    while True:
        encontrado = False
        for file_name in os.listdir(path_download):
            if "RelatorioBPe" in file_name and file_name.endswith(".xls"):
                encontrado = True
                file_path = os.path.join(path_download, file_name)
                print(file_path)
                break
        if encontrado == True:
            break
        time.sleep(2)

    # muda nome e diretório
    cwd = os.getcwd()
    caminho_BPe_Rj = os.path.join(os.getcwd(), "RelatorioBPe.xls")

    print(cwd)
    print(caminho_BPe_Rj)
    print(file_path)

    # Manda o RelatorioBPe.xls pra pasta do script
    os.rename(file_path, caminho_BPe_Rj)

except Exception as e:
    input(f"\n❌ Ocorreu um erro no download do arquivo:\n{e}")

driver.quit()

# trata dados ------------------------------------------------------------------------------------------

try:

    print("tratando dados...")
    arquivo_Bpe_Rj = caminho_BPe_Rj
    arquivo_Speed = 'SpedFiscal.txt'
    Cod_Localidades = 'Localidades REGISTRO.xlsx'
    cwd = os.getcwd()

    print("Script sendo executado, aguarde!")

    # Lê o arquivo linha a linha
    Path1 = os.path.join(cwd, rf"{arquivo_Speed}")
    with open(Path1, encoding='utf-8') as f:
        linhas = [linha.strip() for linha in f if linha.strip()]

    # Junta D100 com D190
    registros = []
    for i in range(len(linhas) - 1):
        if linhas[i].startswith("|D100|") and linhas[i+1].startswith("|D190|"):
            d100 = linhas[i].strip('|').split('|')
            d190 = linhas[i+1].strip('|').split('|')
            registros.append(d100 + d190)

    # Cria DataFrame
    df = pd.DataFrame(registros)

    # Renomeia automaticamente
    df.columns = [f'col_{i+1}' for i in range(df.shape[1])]

    # Renomeia as colunas
    df.rename(columns={"col_10": "chave BPE"}, inplace=True)
    df.rename(columns={"col_11": "Data da Venda"}, inplace=True)
    df.rename(columns={"col_24": "Origem"}, inplace=True)
    df.rename(columns={"col_25": "Destino"}, inplace=True)

    df_resumo = df[["chave BPE", "Data da Venda", "Origem", "Destino"]].copy()

    # Função para formatar datas com 7 ou 8 dígitos
    def formatar_data(data):
        data = str(data).zfill(8)  # Garante 8 dígitos com zero à esquerda
        if len(data) == 8 and data.isdigit():
            return f"{data[:2]}/{data[2:4]}/{data[4:]}"
        return data  # Se for inválido, retorna como está

    df_resumo["Data da Venda"] = df_resumo["Data da Venda"].apply(formatar_data)

    # ------------------------------------------------------------------------------------------------------------------------
    # relatorio > relatorio > Bpe 

    Path2 = os.path.join(cwd, fr"{arquivo_Bpe_Rj}")
    df_xml_bpe = pd.read_excel(Path2, header=0)

    df_filtrado = df_xml_bpe[["Origem", "Destino", "Chave Acesso"]].copy()

    df_filtrado.rename(columns={
        "Origem": "nome origem",
        "Destino": "nome destino"
    }, inplace=True)

    df_filtrado.rename(columns={"Chave Acesso": "chave BPE"}, inplace=True)

    # --------------------------------------------------------------------------------------
    df_merged = pd.merge(
        df_resumo,
        df_filtrado,
        on="chave BPE",
        how="left"
    )

    # localidades
    Path3 = os.path.join(cwd, fr"{Cod_Localidades}")
    df_cod_loc = pd.read_excel(Path3, header=0)

    # Salvando Códigos -----------------------------------------------------------------------
    # Merge pela origem
    df_merge_origem = pd.merge(
        df_merged,
        df_cod_loc[['nome origem', 'codigo origem']],
        on='nome origem',
        how='left'
    )

    # Merge pelo destino
    df_final = pd.merge(
        df_merge_origem,
        df_cod_loc[['nome destino', 'codigo destino']],
        on='nome destino',
        how='left'
    )

    Path4 = os.path.join(cwd, "Nome_BPE FINAL.xlsx")
    df_final.to_excel(Path4, index=False)
    input("Arquivo salvo com sucesso!")


except Exception as e:
    input(f"\n❌ Ocorreu um erro no processamento de dados:\n{e}")





