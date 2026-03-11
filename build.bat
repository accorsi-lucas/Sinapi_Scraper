@echo off
echo Compilando script Python (Playwright) em um executavel standalone...
pyinstaller --noconfirm --onefile --console --name "Sinapi_Auto_Download" "playwright_scrape.py"
echo Concluido. O executavel estara na pasta 'dist'.
pause
