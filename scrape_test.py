import requests
from bs4 import BeautifulSoup

url = 'https://www.caixa.gov.br/site/Paginas/downloads.aspx'
headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'}

response = requests.get(url, headers=headers)
soup = BeautifulSoup(response.text, 'html.parser')

print("Looking for SINAPI...")
links = soup.find_all('a', text=lambda t: t and 'SINAPI' in t.upper())
for link in links:
    print(link.text.strip(), link.get('href'))
    
if not links:
    print("No direct links found with text SINAPI. Looking at all container elements...")
    # Sometimes it's in a specific div or li
    for div in soup.find_all(lambda tag: tag.name and tag.text and 'SINAPI' in tag.text.upper()):
        if tag.name in ['div', 'li', 'span', 'p'] and len(tag.text) < 100:
            print(tag.name, tag.text.strip())
