# Sinapi Scraper

Um script em Python simples feito com Playwright para automatizar o download e extração dos relatórios do SINAPI direto do site da Caixa.

A ideia aqui é evitar ter que acessar o site da Caixa, ficar procurando o sanfona de download, baixar um zip pesado pra depois ainda ter que extrair. O script já faz isso tudo e nomeia as pastas certinho.

Como a Caixa usa firewall e proteção contra robôs (Azion WAF), usar request normal não vira. O script sobe um navegador fantasma em background pra evitar os blocks deles.

## Como rodar localmente

Basta instalar o Playwright e executar:

```bash
pip install playwright
playwright install
python playwright_scrape.py
```

Vai abrir um prompt pedindo qual mês dos ultimos 12 meses você quer. Ex: `jan` ou `1`. Ele também aceita baixar os anos passados pela diferença do mês atual.

## Versão Compilada

Se não quiser instalar Python, dá pra usar a release na pasta `dist` gerada com o PyInstaller:

```bash
cd dist
Sinapi_Auto_Download.exe
```

Isso vai puxar a engine nativa do Edge do Windows pra não bugar nada.

## Ferramentas
- python
- playwright
- pyinstaller
