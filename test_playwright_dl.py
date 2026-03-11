from playwright.sync_api import sync_playwright
import os

def test_download():
    # Use user's Edge
    edge_path = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
    
    with sync_playwright() as p:
        browser = p.chromium.launch(executable_path=edge_path, headless=True)
        page = browser.new_page()
        
        # We handle download
        with page.expect_download() as download_info:
            print("Downloading...")
            # Clicking a link or simply navigating to the zip URL
            page.goto('https://www.caixa.gov.br/Downloads/sinapi-relatorios-mensais/SINAPI-2025-12-formato-xlsx.zip')
            
        download = download_info.value
        file_path = download.path()
        print(f"Downloaded temporarily to {file_path}")
        
        import shutil
        shutil.move(file_path, "playwright_test.zip")
        print("Moved to playwright_test.zip")
        
        import os
        print(f"File size: {os.path.getsize('playwright_test.zip')}")
        
        browser.close()

if __name__ == '__main__':
    test_download()
