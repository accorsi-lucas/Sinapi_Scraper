# Consolidar relatórios do SINAPI

Transforma os relatórios mensais da CAIXA em três abas prontas para filtrar e comparar. A base cobre Paraná, Santa Catarina e São Paulo no regime sem desoneração.

| Aba | O que contém |
| --- | --- |
| Serviços SD | Custo unitário das composições por UF, em reais |
| Insumos SD | Preço unitário dos insumos por UF, em reais |
| Mão de Obra SD | Participação da mão de obra por composição e UF, em fração decimal |

## Usar no Excel

1. Baixe o ZIP mensal **formato XLSX** na [página oficial do SINAPI](https://www.caixa.gov.br/poder-publico/modernizacao-gestao/sinapi/Paginas/default.aspx), na seção de relatórios a partir de 2025.
2. Abra a [planilha atualizável](excel/SINAPI_atualizavel.xlsx) no Excel para Windows com Power Query. Na aba **Início**, informe o mês e a pasta em que salvou o ZIP. Com o mês em branco, a planilha usa o ZIP de referência mais recente na pasta.
3. Use **Dados → Atualizar Tudo**. Na aba **Início**, confira se o mês lido do conteúdo corresponde ao esperado.

O Power Query lê o ZIP local sem descompactá-lo. As [consultas M](excel/consultas) estão disponíveis para revisão, e o [script de montagem](excel/montar_planilha.ps1) recria o modelo pelo Excel.

## Usar com Python

Baixe o mesmo ZIP oficial, extraia os relatórios de **Referência** e **Mão de Obra** e execute o processador. Exemplo no PowerShell, com Python 3 instalado:

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python processa_sinapi.py .\SINAPI_Referência_2026_01.xlsx .\SINAPI_mao_de_obra_2026_01.xlsx --out .\base-sinapi.xlsx
```

Sem `--out`, o arquivo sai na pasta do relatório de referência. O programa informa quantas linhas extraiu e retorna um código de erro se não conseguir gerar a base.

Um zero na saída pode representar uma célula de origem vazia ou marcada com traço. Para interpretar um preço ausente, confira o relatório da CAIXA.

## Verificação

A referência de janeiro de 2026 foi usada para conferir a atualização no Excel e o processamento por Python. Os dois caminhos extraíram 10.255 composições, 4.851 insumos e 8.238 registros de mão de obra.

```powershell
.\.venv\Scripts\python -m unittest discover -s tests -v
```

Fonte dos relatórios e da metodologia: [CAIXA / SINAPI](https://www.caixa.gov.br/poder-publico/modernizacao-gestao/sinapi/Paginas/default.aspx).
