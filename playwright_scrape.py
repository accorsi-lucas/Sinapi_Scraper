import os
import re
import zipfile
from datetime import datetime
from playwright.sync_api import sync_playwright

def parse_month_input(user_input):
    month_map = {
        '1': 1, '01': 1, 'jan': 1, 'janeiro': 1,
        '2': 2, '02': 2, 'fev': 2, 'fevereiro': 2,
        '3': 3, '03': 3, 'mar': 3, 'marco': 3, 'março': 3,
        '4': 4, '04': 4, 'abr': 4, 'abril': 4,
        '5': 5, '05': 5, 'mai': 5, 'maio': 5,
        '6': 6, '06': 6, 'jun': 6, 'junho': 6,
        '7': 7, '07': 7, 'jul': 7, 'julho': 7,
        '8': 8, '08': 8, 'ago': 8, 'agosto': 8,
        '9': 9, '09': 9, 'set': 9, 'setembro': 9,
        '10': 10, 'out': 10, 'outubro': 10,
        '11': 11, 'nov': 11, 'novembro': 11,
        '12': 12, 'dez': 12, 'dezembro': 12,
    }
    user_input = user_input.strip().lower()
    return month_map.get(user_input)

def get_target_year_month(target_month):
    now = datetime.now()
    current_year = now.year
    current_month = now.month
    
    if target_month <= current_month:
        target_year = current_year
    else:
        target_year = current_year - 1
        
    return target_year, target_month

def get_download_link(page, target_year, target_month):
    target_month_str = f"{target_month:02d}"
    
    # Possible patterns na Caixa para planilhas em zip
    # Ex: SINAPI-2026-01-formato-xlsx.zip ou SINAPI_2024_09_formato_xlsx.zip
    pattern1 = f"{target_year}-{target_month_str}-formato-xlsx"
    pattern2 = f"{target_year}_{target_month_str}_formato_xlsx"
    
    links = page.locator("a").evaluate_all(
        "els => els.map(e => ({text: e.innerText, href: e.href || ''}))"
    )
    
    for l in links:
        href = l['href'].lower()
        if 'xlsx' in href and (pattern1 in href or pattern2 in href):
            return l['href']
            
    # Fallback mais generico se os de cima nao baterem exato
    for l in links:
        href = l['href'].lower()
        if str(target_year) in href and target_month_str in href and 'xlsx' in href:
            return l['href']
    
    return None

def download_and_extract(page, link, target_year, target_month):
    print(f"Iniciando download de: {link}")
    
    # Criar pasta unica para o mes/ano para evitar sobreposicao
    out_dir = f"SINAPI_{target_year}_{target_month:02d}"
    if not os.path.exists(out_dir):
        os.makedirs(out_dir)
        
    # Quando navegamos para o link do arquivo zip, usar Javascript para não conflitar com API sincrona de navegação
    with page.expect_download() as download_info:
        page.evaluate(f"window.location.href = '{link}'")
    
    download = download_info.value
    
    zip_path = os.path.join(out_dir, "downloaded.zip")
    download.save_as(zip_path)
    
    print(f"Download concluido! Extraindo arquivos para a pasta {out_dir}...")
    try:
        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
            zip_ref.extractall(out_dir)
        print("Extração concluída com sucesso!")
        os.remove(zip_path) # Removemos o arquivo .zip para economizar espaço
    except Exception as e:
        print(f"Erro ao extrair arquivo ZIP: {e}")

def run():
    print("Iniciando navegador...")
    with sync_playwright() as p:
        try:
            # Usa o Microsoft Edge padrão do Windows (não precisa baixar Chromium)
            browser = p.chromium.launch(headless=True, channel="msedge")
        except Exception:
            try:
                # Fallback pro Chrome
                browser = p.chromium.launch(headless=True, channel="chrome")
            except Exception as e:
                print(f"Navegador compatível não encontrado. Erro: {e}")
                print("Por favor, instale o Microsoft Edge ou Google Chrome.")
                return

        page = browser.new_page()
        print("Acessando o site da Caixa...")
        page.goto('https://www.caixa.gov.br/site/Paginas/downloads.aspx', timeout=60000)
        # Ao invés de esperar o networkidle (que trava em sites complexos como o da Caixa),
        # Esperamos passivamente o documento base carregar.
        page.wait_for_load_state("domcontentloaded")
        
        # E esperamos ativamente o botão aparecer na tela
        print("Aguardando a seção SINAPI carregar na tela...")
        accordion = page.locator("text='SINAPI - Relatórios mensais - a partir de 2025'")
        
        # Espera até 20 segundos para a sanfona do Sinapi ficar visível
        accordion.first.wait_for(state="visible", timeout=20000)
        
        if accordion.count() > 0:
            print("Abrindo a seção SINAPI...")
            accordion.first.click()
            page.wait_for_timeout(3000)
        else:
            print("Seção do SINAPI não encontrada! Pode haver um problema no site.")
            browser.close()
            return

        while True:
            user_input = input("\nDigite o mês desejado dos últimos 12 meses (ex: jan, janeiro, 1) ou 'sair' para encerrar: ")
            
            if user_input.strip().lower() == 'sair':
                break
                
            target_month = parse_month_input(user_input)
            
            if not target_month:
                print("Mês inválido. Tente novamente.")
                continue
                
            target_year, target_month = get_target_year_month(target_month)
            print(f"Buscando relatório de {target_month:02d}/{target_year}...")
            
            link = get_download_link(page, target_year, target_month)
            if link:
                download_and_extract(page, link, target_year, target_month)
            else:
                print(f"Relatório de {target_month:02d}/{target_year} não encontrado na página.")
                
            continuar = input("\nDeseja buscar outro mês? (s/n): ")
            if continuar.strip().lower() != 's':
                break
        
        print("Encerrando navegador...")
        browser.close()
        print("Script finalizado.")

if __name__ == '__main__':
    try:
        run()
    except Exception as e:
        import traceback
        print("\n=== OCORREU UM ERRO INESPERADO ===")
        print(e)
        traceback.print_exc()
    finally:
        input("\nPressione ENTER para fechar a janela...")

