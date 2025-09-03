# app.py

import requests
import time
import pandas as pd
import io
import sys
from datetime import datetime
from flask import Flask, render_template, request, jsonify, send_from_directory
import os
from dotenv import load_dotenv

# Carrega as variáveis do arquivo .env para o ambiente
load_dotenv()

# Novas importações da sua automação
from bs4 import BeautifulSoup
from databricks import sql


app = Flask(__name__)

# --- CONFIGURAÇÕES E CONSTANTES ---
URL_PLANS = "https://portal-assefaz-a7d7f2eebudqhyfx.eastus2-01.azurewebsites.net/api/rede-credenciada/plans"
URL_STATES = "https://portal-assefaz-a7d7f2eebudqhyfx.eastus2-01.azurewebsites.net/api/rede-credenciada/address/states"
URL_CITIES = "https://portal-assefaz-a7d7f2eebudqhyfx.eastus2-01.azurewebsites.net/api/rede-credenciada/address/cities"
URL_PROVIDERS = "https://portal-assefaz-a7d7f2eebudqhyfx.eastus2-01.azurewebsites.net/api/rede-credenciada/prestadores"
OUTPUT_DIR = 'output'

# Dicionário de páginas por UF da automação de CEP
PAGINAS_POR_UF = {
    "AC": 330, "AL": 930, "AM": 1474, "AP": 230, "BA": 4510, "CE": 2458, "DF": 3309,
    "ES": 3364, "GO": 4724, "MA": 1361, "MG": 7866, "MS": 1302, "MT": 1559, "PA": 2229,
    "PB": 1263, "PE": 4405, "PI": 892, "PR": 5066, "RJ": 9068, "RN": 1202, "RO": 867,
    "RR": 235, "RS": 4023, "SC": 3607, "SE": 460, "SP": 24325, "TO": 703
}


# --- FUNÇÕES DA AUTOMAÇÃO DE CEP (INTEGRADAS AQUI) ---

def scrape_ceps(uf, pages):
    print(f"Iniciando scraping de CEPs para {uf} em {pages} página(s)...")
    base_url = f"https://www.geradorcep.com.br/{uf.lower()}/"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
    }
    dados_totais = pd.DataFrame()

    for pagina_atual in range(1, pages + 1):
        url = f"{base_url}{pagina_atual}/"
        try:
            response = requests.get(url, headers=headers)
            response.raise_for_status()
        except requests.exceptions.RequestException as e:
            print(f"Erro ao acessar {url}: {e}")
            break

        soup = BeautifulSoup(response.text, 'html.parser')
        table = soup.find("table", {'class': 'tabelaCeps'})
        if not table:
            print(f"Nenhuma tabela encontrada na página {pagina_atual}.")
            continue

        nome_colunas_header = table.find('thead')
        if not nome_colunas_header:
            print(f"Cabeçalho da tabela não encontrado na página {pagina_atual}.")
            continue
            
        nome_colunas = nome_colunas_header.find('tr')
        lista_colunas = [col.text.strip() for col in nome_colunas.find_all('th')]
        tbody = table.find('tbody') or table
        linhas = tbody.find_all('tr')
        dados_pagina = [
            [cell.text.strip() for cell in linha.find_all('td')]
            for linha in linhas if linha.find_all('td')
        ]
        
        if dados_pagina:
            df_pagina = pd.DataFrame(dados_pagina, columns=lista_colunas)
            dados_totais = pd.concat([dados_totais, df_pagina], ignore_index=True)

    if dados_totais.empty:
        print(f"Nenhum dado de CEP foi encontrado para a UF '{uf.upper()}'.")
        return None

    print("Scraping de CEPs finalizado com sucesso.")
    return dados_totais


def consultar_beneficiarios_por_uf(uf):
    print(f"Consultando beneficiários para a UF: {uf}...")
    try:
        connection = sql.connect(
            server_hostname="adb-2196922770640441.1.azuredatabricks.net",
            http_path="/sql/1.0/warehouses/7f2b0e440e18ea49",
            access_token= os.getenv("DATABRICKS_TOKEN") # CUIDADO: O ideal é não deixar tokens no código.
        )
        cursor = connection.cursor()
        query = f"""
            SELECT NroCep AS CEP, UFResidencia, Bairro
            FROM geap_prod.`003_gld_cadastro_cliente`.vw_beneficiario
            WHERE UFResidencia = '{uf}' AND Situacao = "Ativo"
        """
        cursor.execute(query)
        df = pd.DataFrame(cursor.fetchall(), columns=[desc[0] for desc in cursor.description])
        print(f"{len(df)} beneficiários encontrados.")
        return df
    except Exception as e:
        print(f"Erro ao consultar beneficiários: {str(e)}")
        return None
    finally:
        try:
            cursor.close()
            connection.close()
        except:
            pass


def merge_automatico_por_uf(uf, paginas):
    old_stdout = sys.stdout
    sys.stdout = captured_output = io.StringIO()
    output_filename = None

    try:
        print("--- INICIANDO AUTOMAÇÃO DE CEPs ---")
        
        # 1. Consulta beneficiários
        beneficiarios_df = consultar_beneficiarios_por_uf(uf)
        if beneficiarios_df is None:
            print("Processo interrompido por falha na consulta de beneficiários.")
            return captured_output.getvalue(), None

        # 2. Scraping de CEPs
        ceps_df = scrape_ceps(uf, paginas)
        if ceps_df is None:
            print("Processo interrompido por falha no scraping de CEPs.")
            return captured_output.getvalue(), None

        # 3. Merge
        print("Realizando o merge dos dados...")
        beneficiarios_df['CEP'] = beneficiarios_df['CEP'].astype(str).str.zfill(8)
        ceps_df['CEP'] = ceps_df['CEP'].astype(str).str.zfill(8)
        merged_df = pd.merge(beneficiarios_df, ceps_df, on='CEP', how='left')
        
        # 4. Salvar arquivo
        output_filename = f"beneficiarios_com_bairros_{uf.lower()}_{int(time.time())}.xlsx"
        if not os.path.exists(OUTPUT_DIR):
            os.makedirs(OUTPUT_DIR)
        filepath = os.path.join(OUTPUT_DIR, output_filename)
        merged_df.to_excel(filepath, index=False)
        
        print(f"\nProcesso finalizado com sucesso! Arquivo '{output_filename}' gerado.")

    except Exception as e:
        print(f"\nOcorreu um erro inesperado na automação de CEP: {e}")
    finally:
        log_messages = captured_output.getvalue()
        sys.stdout = old_stdout

    return log_messages, output_filename


# --- FUNÇÕES DA AUTOMAÇÃO ASSEFAZ (JÁ EXISTENTES) ---
# ... (mantenha todas as suas funções get_plan_choices, get_data, etc. aqui)
def get_plan_choices():
    """Fetches the list of available plans from the API."""
    print("Buscando lista de planos disponíveis...")
    try:
        session = requests.Session()
        session.headers.update({
            "Accept": "application/json, text/plain, */*",
            "Origin": "https://www.assefaz.org.br",
            "Referer": "https://www.assefaz.org.br/",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/108.0.0.0 Safari/537.36"
        })
        plans_data = get_data(session, URL_PLANS, payload={"data": {}})

        if not plans_data or 'planos' not in plans_data:
            print("Erro: Não foi possível obter a lista de planos.")
            return []

        choices = [
            {"name": f"{plan.get('BI3_DESCRI')} ({plan.get('BI3_CODIGO')})", "value": plan.get('BI3_CODIGO')}
            for plan in plans_data.get('planos', [])
        ]
        print(f"Sucesso! {len(choices)} planos encontrados.")

        all_plans_option = [{"name": "TODOS OS PLANOS", "value": "ALL"}]
        return all_plans_option + choices

    except Exception as e:
        print(f"Ocorreu um erro ao buscar os planos: {e}")
        return []

def get_data(session, url, payload=None):
    """Performs a POST request and returns JSON data."""
    try:
        response = session.post(url, json=payload or {})
        response.raise_for_status()
        return response.json()
    except requests.exceptions.RequestException as e:
        print(f"Erro ao fazer requisição para {url}: {e}")
        return None
    except requests.exceptions.JSONDecodeError:
        print(f"Erro: A resposta de {url} não é um JSON válido.")
        return None

def format_address(provider):
    """Formats the address components into a single string."""
    parts = [
        provider.get('endereco', ''),
        f"nº {provider.get('numero', '')}" if provider.get('numero') else '',
        provider.get('complemento', ''),
        provider.get('bairro', ''),
        f"{provider.get('cidade', '')} - {provider.get('estado', '')}",
        f"CEP: {provider.get('cep', '')}" if provider.get('cep') else ''
    ]
    return ', '.join(filter(None, parts))


def iniciar_scraping(target_plan_code, output_filename):
    """Main function that executes the web scraping for one or all plans."""
    old_stdout = sys.stdout
    sys.stdout = captured_output = io.StringIO()

    try:
        print("Iniciando a automação de web scraping da ASSEFAZ...")

        if not output_filename.lower().endswith('.xlsx'):
            output_filename += '.xlsx'

        session = requests.Session()
        session.headers.update({
            "Accept": "application/json, text/plain, */*",
            "Origin": "https://www.assefaz.org.br",
            "Referer": "https://www.assefaz.org.br/",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/108.0.0.0 Safari/537.36"
        })

        print("Buscando listas de estados e planos...")
        states_data = get_data(session, URL_STATES)
        all_plans_response = get_data(session, URL_PLANS, payload={"data": {}})

        if not all_plans_response or 'planos' not in all_plans_response:
            print("Não foi possível obter os dados iniciais de planos. Encerrando.")
            return captured_output.getvalue(), None
        
        all_plans = all_plans_response.get('planos', [])
        all_states = states_data.get('estados', []) if states_data else []

        plans_to_process = []
        if target_plan_code == "ALL":
            print("Opção 'TODOS OS PLANOS' selecionada. A busca será feita em todos os planos.")
            plans_to_process = all_plans
        else:
            selected_plan = next((plan for plan in all_plans if plan.get('BI3_CODIGO') == target_plan_code), None)
            if selected_plan:
                plans_to_process.append(selected_plan)
                print(f"Plano selecionado: {selected_plan.get('BI3_DESCRI')}")
            else:
                print(f"Plano com código '{target_plan_code}' não encontrado. Encerrando.")
                return captured_output.getvalue(), None

        if not plans_to_process:
            print("Nenhum plano válido para processar. Encerrando.")
            return captured_output.getvalue(), None

        all_providers_data = []
        total_states = len(all_states)

        for plan_idx, current_plan in enumerate(plans_to_process):
            plan_code = current_plan.get('BI3_CODIGO')
            plan_desc = current_plan.get('BI3_DESCRI')
            print(f"\n--- Processando Plano {plan_idx + 1}/{len(plans_to_process)}: {plan_desc} ({plan_code}) ---")

            for state_idx, state in enumerate(all_states):
                state_uf = state.get('UF')
                print(f"  -> Buscando em {state_uf} ({state_idx + 1}/{total_states})...")
                time.sleep(1)

                cities_payload = {"uf": state_uf, "tipo": "hosp", "espec": "todos", "plano": plan_code}
                cities_data = get_data(session, URL_CITIES, cities_payload)
                cities = cities_data.get('municipios', []) if cities_data else []
                if not cities:
                    continue

                for city in cities:
                    providers_payload = {"plano": plan_code, "tipo": "hosp", "uf": state_uf, "codMunicipio": city.get('codigoMunicipio'), "bairro": "Todos", "codEspec": "todos"}
                    providers_data = get_data(session, URL_PROVIDERS, providers_payload)
                    providers = providers_data if providers_data else []
                    if not providers:
                        continue

                    for provider in providers:
                        telefones = ' / '.join(filter(None, [provider.get('telefone'), provider.get('telefone1'), provider.get('telefone2')]))
                        all_providers_data.append({
                            'Plano': plan_desc,
                            'Nome Prestador': provider.get('nomePrestador'),
                            'CNPJ': provider.get('codigoPrestador'),
                            'Endereço Completo': format_address(provider),
                            'Endereço': provider.get('endereco'),
                            'Bairro': provider.get('bairro'),
                            'Cidade': provider.get('cidade'),
                            'Estado': provider.get('estado'),
                            'CEP': provider.get('cep'),
                            'Telefone': telefones
                        })

        if not all_providers_data:
            print("\nNenhum prestador encontrado para os critérios selecionados.")
            return captured_output.getvalue(), None

        print(f"\nColeta finalizada. Total de {len(all_providers_data)} registros de prestadores encontrados.")
        print(f"Salvando dados no arquivo '{output_filename}'...")

        df = pd.DataFrame(all_providers_data)
        header_order = ['Plano', 'Nome Prestador', 'CNPJ', 'Endereço Completo', 'Endereço', 'Bairro', 'Cidade', 'Estado', 'CEP', 'Telefone']
        df = df[header_order]
        
        if not os.path.exists(OUTPUT_DIR):
            os.makedirs(OUTPUT_DIR)
        filepath = os.path.join(OUTPUT_DIR, output_filename)
        df.to_excel(filepath, index=False)

        print(f"\nDados salvos com sucesso no arquivo '{output_filename}'!")

    except Exception as e:
        print(f"\nOcorreu um erro inesperado: {e}")
        return captured_output.getvalue(), None
    finally:
        log_messages = captured_output.getvalue()
        sys.stdout = old_stdout

    return log_messages, output_filename




@app.route('/')
def index():
    return render_template('index.html')

@app.route('/assefaz')
def assefaz():
    plan_choices = get_plan_choices()
    return render_template('assefaz.html', plan_choices=plan_choices, now=datetime.now())

@app.route('/about')
def about():
    """Renders the about page."""
    return render_template('about.html')

@app.route('/cep')
def cep():
    return render_template('cep.html', ufs_data=PAGINAS_POR_UF)


@app.route('/start-scraping', methods=['POST'])
def start_scraping_route():
    plan_code = request.form.get('plan_code')
    output_filename = request.form.get('output_filename')
    
    log_messages, filename = iniciar_scraping(plan_code, output_filename)
    
    return jsonify({'log': log_messages, 'filename': filename})

@app.route('/start-cep-automation', methods=['POST'])
def start_cep_automation_route():
    uf = request.form.get('uf')
    paginas = int(request.form.get('paginas'))
    
    log_messages, filename = merge_automatico_por_uf(uf, paginas)
    
    return jsonify({'log': log_messages, 'filename': filename})


@app.route('/download/<path:filename>')
def download_file(filename):
    return send_from_directory(OUTPUT_DIR, filename, as_attachment=True)


if __name__ == "__main__":
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)
    app.run(debug=True)