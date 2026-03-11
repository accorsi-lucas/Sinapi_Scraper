import os
import glob
import time
import requests
import zipfile
from datetime import datetime
from dateutil.relativedelta import relativedelta

# Configuration
DOWNLOAD_DIR = r"c:\projetos\Sinapi"
BASE_URL = "https://www.caixa.gov.br/Downloads/sinapi-relatorios-mensais"
MAIN_PAGE_URL = "https://www.caixa.gov.br/site/Paginas/downloads.aspx"

def get_year_month_strs(date_obj):
    return date_obj.strftime("%Y"), date_obj.strftime("%m")

def check_local_file_exists(year, month):
    pattern = f"*{year}*{month}*.xlsx"
    search_path = os.path.join(DOWNLOAD_DIR, pattern)
    matching_files = glob.glob(search_path)
    
    pattern2 = f"*{year}{month}*.xlsx"
    matching_files.extend(glob.glob(os.path.join(DOWNLOAD_DIR, pattern2)))
    
    if matching_files:
        return True
    
    zip_path = os.path.join(DOWNLOAD_DIR, f"SINAPI-{year}-{month}-formato-xlsx.zip")
    if os.path.exists(zip_path):
        return True
        
    return False

def download_and_extract(session, year, month):
    filename = f"SINAPI-{year}-{month}-formato-xlsx.zip"
    url = f"{BASE_URL}/{filename}"
    zip_path = os.path.join(DOWNLOAD_DIR, filename)
    
    print(f"Verificando disponibilidade de: {filename}")
    
    try:
        response = session.get(url, stream=True)
        if response.status_code == 200:
            print(f"Arquivo encontrado! Baixando {filename}...")
            with open(zip_path, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    f.write(chunk)
            print("Download concluído. Extraindo arquivos...")
            
            with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                for file_info in zip_ref.infolist():
                    if file_info.filename.endswith('.xlsx'):
                        zip_ref.extract(file_info, DOWNLOAD_DIR)
                        print(f"Extraído: {file_info.filename}")
            
            print("Processo finalizado com sucesso!")
            return True
        else:
            print(f"Arquivo do mês {month}/{year} ainda não disponível (Status: {response.status_code}).")
            return False
            
    except Exception as e:
        print(f"Erro ao tentar baixar o arquivo: {e}")
        return False

def main():
    if not os.path.exists(DOWNLOAD_DIR):
        os.makedirs(DOWNLOAD_DIR)
        
    print("=" * 50)
    print("Automação de Download do SINAPI (A partir de 2025)")
    print("=" * 50)
    
    current_date = datetime.now()
    
    month_map = {
        '1': 1, '01': 1, 'jan': 1, 'janeiro': 1,
        '2': 2, '02': 2, 'fev': 2, 'fevereiro': 2,
        '3': 3, '03': 3, 'mar': 3, 'março': 3, 'marco': 3,
        '4': 4, '04': 4, 'abr': 4, 'abril': 4,
        '5': 5, '05': 5, 'mai': 5, 'maio': 5,
        '6': 6, '06': 6, 'jun': 6, 'junho': 6,
        '7': 7, '07': 7, 'jul': 7, 'julho': 7,
        '8': 8, '08': 8, 'ago': 8, 'agosto': 8,
        '9': 9, '09': 9, 'set': 9, 'setembro': 9,
        '10': 10, 'out': 10, 'outubro': 10,
        '11': 11, 'nov': 11, 'novembro': 11,
        '12': 12, 'dez': 12, 'dezembro': 12
    }

    print("Digite o mês desejado (Ex: 1, 01, jan, janeiro, ou dez).")
    user_input = input("Ou apenas pressione ENTER para buscar o mais recente: ").strip().lower()
    
    specific_month_requested = False
    
    if user_input:
        if user_input in month_map:
            target_month_num = month_map[user_input]
            current_month_num = current_date.month
            current_year_num = current_date.year
            
            # Se o mês pedido é menor ou igual ao atual, assume o mesmo ano (últimos 12 meses)
            # Se é maior, significa que o mês ocorreu no ano passado (também nos últimos 12 meses)
            if target_month_num <= current_month_num:
                target_year_num = current_year_num
            else:
                target_year_num = current_year_num - 1
                
            curr_year = str(target_year_num)
            curr_month = f"{target_month_num:02d}"
            specific_month_requested = True
        else:
            print("Entrada inválida. Será executado o comportamento padrão para buscar o mais recente.\n")
            curr_year, curr_month = get_year_month_strs(current_date)
    else:
        curr_year, curr_month = get_year_month_strs(current_date)
        
    prev_date = current_date - relativedelta(months=1)
    prev_year, prev_month = get_year_month_strs(prev_date)
    
    if specific_month_requested:
        print(f"\nMês solicitado: {curr_month}/{curr_year}")
        print("-" * 50)
    else:
        print(f"\nMês atual (automático): {curr_month}/{curr_year}")
        print(f"Mês anterior (automático): {prev_month}/{prev_year}")
        print("-" * 50)
    
    # 1. Verifica se existe do mês atual/solicitado
    if check_local_file_exists(curr_year, curr_month):
        if specific_month_requested:
            print(f"Já existe arquivo do SINAPI para o mês solicitado ({curr_month}/{curr_year}) na pasta.")
        else:
            print(f"Já existe arquivo do SINAPI para o mês atual ({curr_month}/{curr_year}) na pasta.")
        print("Finalizando...")
        time.sleep(3)
        return
        
    # Prepara a conexao (bypass de protecao Azion)
    print("Conectando ao site da Caixa...")
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36"
    })
    
    try:
        # Acessa a pagina principal primeiro para pegar os cookies da sessao
        session.get(MAIN_PAGE_URL, timeout=15)
    except Exception as e:
        print(f"Aviso: Erro ao acessar pagina base da Caixa: {e}")
        
    if specific_month_requested:
        print(f"Tentando baixar o mês solicitado ({curr_month}/{curr_year})...")
        success = download_and_extract(session, curr_year, curr_month)
        if not success:
            print(f"AVISO: Não foi possível encontrar o arquivo para o mês solicitado no site da Caixa.")
            print("=" * 50)
            input("Pressione ENTER para fechar a tela...")
        else:
            time.sleep(5)
        return
    
    # === COMPORTAMENTO PADRÃO (SEM MÊS ESPECIFICADO) ===
    # 2. Verifica se existe do mês anterior (apenas para não baixar novamente se o atual não saiu)
    if check_local_file_exists(prev_year, prev_month):
        print(f"Já existe arquivo do SINAPI para o mês anterior ({prev_month}/{prev_year}) na pasta.")
        
        print("Verificando se o mês atual já está disponível...")
        success = download_and_extract(session, curr_year, curr_month)
        if not success:
            print("Nenhum arquivo novo para baixar. Mantendo o do mês anterior.")
            print("=" * 50)
            input("Pressione ENTER para fechar a tela...")
        else:
            time.sleep(5)
        return
        
    # 3. Se não tem nenhum dos dois localmente, tenta baixar o atual
    print("Nenhum arquivo recente encontrado localmente. Tentando baixar o mês atual...")
    success = download_and_extract(session, curr_year, curr_month)
    
    # 4. Se o atual não existir, baixa o anterior
    if not success:
        print("Tenta baixar o mês anterior...")
        success = download_and_extract(session, prev_year, prev_month)
        
        if not success:
            print("AVISO: Não foi possível encontrar nenhum arquivo para o mês atual ou anterior no site da Caixa.")
            print("Verifique manualmente se os arquivos já foram disponibilizados na página de downloads da Caixa.")
            print("=" * 50)
            input("Pressione ENTER para fechar a tela...")
            return
            
    print("=" * 50)
    time.sleep(5)

if __name__ == "__main__":
    main()
