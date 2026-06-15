import os
import re
import zipfile
import glob
from datetime import datetime
from playwright.sync_api import sync_playwright
import processa_sinapi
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
    
    # caixa as vezes salva no ex: SINAPI-2026-01-formato-xlsx ou _2024_09_
    pattern1 = f"{target_year}-{target_month_str}-formato-xlsx"
    pattern2 = f"{target_year}_{target_month_str}_formato_xlsx"
    
    links = page.locator("a").evaluate_all(
        "els => els.map(e => ({text: e.innerText, href: e.href || ''}))"
    )
    
    for l in links:
        href = l['href'].lower()
        if 'xlsx' in href and (pattern1 in href or pattern2 in href):
            return l['href']
            
    # tentativa 2 se os nomes padroes nao derem match
    for l in links:
        href = l['href'].lower()
        if str(target_year) in href and target_month_str in href and 'xlsx' in href:
            return l['href']
    
    return None

def download_and_extract(page, link, target_year, target_month):
    print(f"baixando: {link}")
    
    out_dir = f"SINAPI_{target_year}_{target_month:02d}"
    if not os.path.exists(out_dir):
        os.makedirs(out_dir)
        
    with page.expect_download() as download_info:
        page.evaluate(f"window.location.href = '{link}'")
    
    download = download_info.value
    zip_path = os.path.join(out_dir, "downloaded.zip")
    download.save_as(zip_path)
    
    print(f"ok, extraindo pra pasta {out_dir}...")
    try:
        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
            zip_ref.extractall(out_dir)
        print("extração pronta!")
        return out_dir, zip_path
    except Exception as e:
        print(f"deu ruim na extração do zip: {e}")
        return None, None

def run():
    print("abrindo navegador...")
    with sync_playwright() as p:
        try:
            # tenta usar o edge nativo do windows
            browser = p.chromium.launch(headless=True, channel="msedge")
        except Exception:
            try:
                # se n tiver edge tenta o chrome
                browser = p.chromium.launch(headless=True, channel="chrome")
            except Exception as e:
                print(f"navegador não achado! Erro: {e}")
                print("instale o edge ou chrome")
                return

        page = browser.new_page()
        print("acessando a caixa...")
        page.goto('https://www.caixa.gov.br/site/Paginas/downloads.aspx', timeout=60000)
        
        # dom load ja basta, networkidle é pessimo pra esse site
        page.wait_for_load_state("domcontentloaded")
        
        print("esperando a tabela aparecer...")
        accordion = page.locator("text='SINAPI - Relatórios mensais - a partir de 2025'")
        
        accordion.first.wait_for(state="visible", timeout=20000)
        
        if accordion.count() > 0:
            print("abrindo accordion...")
            accordion.first.click()
            page.wait_for_timeout(3000)
        else:
            print("secao nao existe. mudaram o site?")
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
                out_dir, zip_path = download_and_extract(page, link, target_year, target_month)
                
                if out_dir:
                    print("\nprocurando planilhas extraidas pra limpar e processar dados...")
                    ref_files = glob.glob(os.path.join(out_dir, "*Referência*.xlsx"))
                    mo_files = glob.glob(os.path.join(out_dir, "*mao_de_obra*.xlsx"))
                    
                    if ref_files and mo_files:
                        ref_file = ref_files[0]
                        mo_file = mo_files[0]
                        out_file = os.path.join(out_dir, f"SINAPI_base_PR_SC_SP_{target_year}_{target_month:02d}.xlsx")
                        
                        sucesso = processa_sinapi.processar_relatorios(ref_file, mo_file, out_file)
                        if sucesso:
                            clean = input("\nDeseja apagar os arquivos originais baixados da CAIXA (zip e planilhas de 13MB) e manter apenas a planilha processada? (s/n): ")
                            if clean.strip().lower() == 's':
                                print("limpando arquivos brutos...")
                                if os.path.exists(zip_path):
                                    os.remove(zip_path)
                                for xlsx in glob.glob(os.path.join(out_dir, "*.xlsx")):
                                    if xlsx != out_file:
                                        os.remove(xlsx)
                                print("limpeza concluida!")
                    else:
                        print("nao achei os arquivos de Referencia e Mao de Obra necessarios no zip.")
                        
            else:
                print(f"Relatório de {target_month:02d}/{target_year} não encontrado na página.")
                
            continuar = input("\npegar outro mês? (s/n): ")
            if continuar.strip().lower() != 's':
                break
        
        browser.close()
        print("done.")

if __name__ == '__main__':
    try:
        run()
    except Exception as e:
        import traceback
        print("\n--- fatal crash ---")
        print(e)
        traceback.print_exc()
    finally:
        input("\nenter pra sair...")

