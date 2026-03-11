import requests

url = 'https://www.caixa.gov.br/site/Paginas/downloads.aspx'
headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}

response = requests.get(url, headers=headers)
with open('caixa.html', 'w', encoding='utf-8') as f:
    f.write(response.text)
print("Saved to caixa.html")
