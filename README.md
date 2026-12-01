# Sinapi Scraper

Um script em Python simples feito com Playwright para automatizar o download e extração dos relatórios do SINAPI direto do site da Caixa.

A ideia aqui é evitar ter que acessar o site da Caixa, ficar procurando o sanfona de download, baixar um zip pesado pra depois ainda ter que extrair. O script já faz isso tudo e nomeia as pastas certinho.

Como a Caixa usa firewall e proteção contra robôs (Azion WAF), usar request normal não vira. O script sobe um navegador fantasma em background pra evitar os blocks deles.

## Planilha do Excel (sem instalar nada)

O arquivo [`excel/SINAPI_atualizavel.xlsx`](excel/SINAPI_atualizavel.xlsx) faz tudo dentro do Excel, com o Power Query: lê o zip da Caixa direto da pasta Downloads, sem descompactar, e monta as abas Serviços SD, Insumos SD e Mão de Obra SD (PR, SC e SP, sem desoneração). O resultado é igual ao da base gerada pelo `processa_sinapi.py`.

Testada no Excel do Microsoft 365 para Windows. Deve funcionar no Excel 2016 ou mais novo; no Mac não foi testada.

Todo mês:

1. Abra a planilha. Na aba Início, o mês já vem preenchido com o último que a Caixa deve ter publicado (ela solta cada mês por volta do dia 10 do mês seguinte). Para outro mês, digite por cima, por exemplo `09/2026`.
2. Clique no link "Baixar o SINAPI de mm/aaaa". O navegador baixa o zip (uns 18 MB) para a pasta Downloads.
3. Use Dados > Atualizar tudo (Ctrl+Alt+F5). Leva menos de um minuto.
4. Confira o quadro "Dados carregados": o mês lido do arquivo tem de ser o que você pediu.

Na primeira vez que abrir um arquivo recebido por e-mail ou baixado, o Excel pode mostrar uma faixa amarela pedindo para habilitar a edição e o conteúdo (as conexões de dados). É preciso aceitar para a atualização funcionar.

Se o navegador salva em outra pasta, digite o caminho na célula da pasta, na aba Início. Se algo faltar (zip de outro mês, pasta errada), o Excel avisa o que fazer na própria mensagem de erro.

O único passo manual é o clique no link: o firewall da Caixa bloqueia downloads que não venham de um navegador, então o Power Query não consegue baixar o zip sozinho.

### Para mexer nas consultas

As consultas ficam em `excel/consultas/*.pq` (linguagem M do Power Query). Depois de alterar alguma, gere a planilha de novo com o script abaixo. Ele usa o Excel instalado e precisa de uma pasta com algum zip do SINAPI para criar as tabelas; no fim, deixa as tabelas vazias.

```powershell
powershell -ExecutionPolicy Bypass -File excel\montar_planilha.ps1 -PastaComZip C:\pasta\com\o\zip
```

Com `-ManterDados -Saida C:\outro\lugar.xlsx`, a planilha sai com os dados carregados, para conferir.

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
