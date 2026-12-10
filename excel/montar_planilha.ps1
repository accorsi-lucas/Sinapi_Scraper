<#
Monta a planilha SINAPI_atualizavel.xlsx a partir das consultas Power Query
da pasta .\consultas, usando o Excel instalado no computador.

O Excel só cria as tabelas depois de uma primeira atualização, então o script
precisa de uma pasta com algum zip do SINAPI (ex.: SINAPI-2026-01-formato-xlsx.zip).
Depois de criar as tabelas, ele apaga os dados e restaura a aba Início com
o mês sugerido e a pasta em branco, a menos que se use -ManterDados.

Uso:
  .\montar_planilha.ps1 -PastaComZip C:\Dados\SINAPI
  .\montar_planilha.ps1 -PastaComZip C:\Dados\SINAPI -Saida C:\Dados\teste.xlsx -ManterDados
#>
param(
    [Parameter(Mandatory = $true)][string]$PastaComZip,
    [string]$Saida = '',
    [switch]$ManterDados
)

$ErrorActionPreference = 'Stop'
# No Windows PowerShell 5.1, $PSScriptRoot ainda vem vazio dentro do param().
if ($Saida -eq '') { $Saida = Join-Path $PSScriptRoot 'SINAPI_atualizavel.xlsx' }
$Saida = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Saida)
$PastaComZip = (Resolve-Path -LiteralPath $PastaComZip).ProviderPath
$consultas = Join-Path $PSScriptRoot 'consultas'
$ordem = @(
    'fnUnzip', 'fnLocalizarCabecalho', 'fnMontarBase',
    'Config', 'ArquivoSinapi', 'ArquivosDoZip', 'Referencia', 'MaoDeObra', 'CodigosCSD',
    'Servicos_SD', 'Insumos_SD', 'MaoDeObra_SD', 'Info'
)

$formulaMes = '=DATE(YEAR(EDATE(TODAY(),IF(DAY(TODAY())>=12,-1,-2))),MONTH(EDATE(TODAY(),IF(DAY(TODAY())>=12,-1,-2))),1)'
# Mês em branco: não há zip para montar o link, então leva à página de downloads.
$formulaLinkZip = '=IF(ISNUMBER(C5),HYPERLINK("https://www.caixa.gov.br/Downloads/sinapi-relatorios-mensais/SINAPI-"&YEAR(C5)&"-"&RIGHT("0"&MONTH(C5),2)&"-formato-xlsx.zip","Baixar o SINAPI de "&RIGHT("0"&MONTH(C5),2)&"/"&YEAR(C5)),HYPERLINK("https://www.caixa.gov.br/site/Paginas/downloads.aspx","Escolher o mês na página da Caixa"))'
$formulaLinkPagina = '=HYPERLINK("https://www.caixa.gov.br/site/Paginas/downloads.aspx","Abrir a página de downloads da Caixa")'

$amareloClaro = 13431551   # RGB(255, 242, 204)
$cinza = 8421504           # RGB(128, 128, 128)

function Add-TabelaDaConsulta($planilha, [string]$consulta, [string]$celula, [string]$nomeTabela) {
    $fonte = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$consulta;Extended Properties=`"`""
    $lo = $planilha.ListObjects.Add(0, $fonte, [Type]::Missing, 1, $planilha.Range($celula))
    $qt = $lo.QueryTable
    $qt.CommandType = 2
    $qt.CommandText = "SELECT * FROM [$consulta]"
    $qt.RowNumbers = $false
    $qt.FillAdjacentFormulas = $false
    $qt.PreserveFormatting = $true
    $qt.RefreshOnFileOpen = $false
    $qt.BackgroundQuery = $false
    $qt.RefreshStyle = 1
    $qt.SaveData = $true
    $qt.AdjustColumnWidth = $true
    $qt.PreserveColumnInfo = $true
    $lo.DisplayName = $nomeTabela
    Write-Host "  atualizando $consulta..."
    $inicioRefresh = Get-Date
    [void]$qt.Refresh($false)
    Write-Host ("  {0}: {1} linhas em {2:N0} s" -f $consulta, $lo.ListRows.Count, ((Get-Date) - $inicioRefresh).TotalSeconds)
    $qt.BackgroundQuery = $true
    $qt.WorkbookConnection.Name = "Consulta - $consulta"
    return $lo
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }

    # Aba Início
    $inicio = $wb.Worksheets.Item(1)
    $inicio.Name = 'Início'
    $xl.ActiveWindow.DisplayGridlines = $false
    $inicio.Columns.Item(1).ColumnWidth = 2
    $inicio.Columns.Item(2).ColumnWidth = 34
    $inicio.Columns.Item(3).ColumnWidth = 44
    $inicio.Columns.Item(4).ColumnWidth = 90

    $inicio.Range('B2').Value2 = 'Base SINAPI: PR, SC e SP (sem desoneração)'
    $inicio.Range('B2').Font.Size = 16
    $inicio.Range('B2').Font.Bold = $true
    $inicio.Range('B3').Value2 = 'Para atualizar: baixe o zip do mês pelo link abaixo e depois use Dados > Atualizar tudo.'
    $inicio.Range('B3').Font.Color = $cinza

    $inicio.Range('B5').Value2 = '1. Mês de referência'
    $inicio.Range('C5').Formula = $formulaMes
    # Chamado pelo PowerShell, o Excel lê o formato no idioma do Windows
    # ("yyyy" virava texto no Excel em português). Monta com os códigos locais.
    $codigoMes = [string]$xl.International(20)   # xlMonthCode
    $codigoAno = [string]$xl.International(19)   # xlYearCode
    $inicio.Range('C5').NumberFormatLocal = ($codigoMes * 2) + '/' + ($codigoAno * 4)
    $inicio.Range('C5').HorizontalAlignment = -4131
    $inicio.Range('D5').Value2 = 'Já vem com o último mês que deve ter saído. Para outro mês, digite por cima (ex.: 09/2026). Em branco, vale o zip mais recente da pasta. A Caixa publica cada mês por volta do dia 10 do mês seguinte.'

    $inicio.Range('B6').Value2 = '2. Baixar o arquivo da Caixa'
    $inicio.Range('C6').Formula = $formulaLinkZip
    $inicio.Range('D6').Value2 = 'Abre o navegador e baixa o zip (uns 18 MB) para a pasta Downloads. Não precisa descompactar.'

    $inicio.Range('B7').Value2 = '    Se o link não funcionar'
    $inicio.Range('C7').Formula = $formulaLinkPagina
    $inicio.Range('D7').Value2 = 'Na página, abra "SINAPI - Relatórios mensais - a partir de 2025" e clique no arquivo do mês que termina em formato-xlsx.'

    $inicio.Range('B8').Value2 = '3. Pasta onde o zip foi salvo'
    $inicio.Range('D8').Value2 = 'Digite o caminho da pasta onde salvou o ZIP. O arquivo pode continuar compactado.'

    $inicio.Range('B9').Value2 = '4. Atualizar'
    $inicio.Range('C9').Value2 = 'Dados > Atualizar tudo (Ctrl+Alt+F5)'
    $inicio.Range('D9').Value2 = 'Leva cerca de um minuto. Depois confira o quadro abaixo: o mês lido tem de ser o que você pediu.'

    $inicio.Range('B5:B9').Font.Bold = $true
    $inicio.Range('B7').Font.Bold = $false
    $inicio.Range('D5:D9').Font.Color = $cinza
    $inicio.Range('D5:D9').WrapText = $true
    $inicio.Range('B5:D9').VerticalAlignment = -4108
    foreach ($c in 'C5', 'C8') {
        $inicio.Range($c).Interior.Color = $amareloClaro
    }

    $inicio.Range('B11').Value2 = 'Dados carregados'
    $inicio.Range('B11').Font.Bold = $true
    $inicio.Range('B11').Font.Size = 12

    [void]$wb.Names.Add('MesReferencia', "='Início'!`$C`$5")
    [void]$wb.Names.Add('PastaDownloads', "='Início'!`$C`$8")

    # Consultas
    foreach ($nome in $ordem) {
        $m = Get-Content -Raw -Encoding UTF8 (Join-Path $consultas "$nome.pq")
        [void]$wb.Queries.Add($nome, $m)
    }
    # Ignora os níveis de privacidade só neste arquivo: as consultas juntam
    # células da própria planilha com a pasta de downloads, o que o Excel
    # bloquearia com o erro "Formula.Firewall".
    $wb.Queries.FastCombine = $true

    # Para criar as tabelas: pasta com o zip de teste e mês em branco (= mais recente).
    # Não use "Value2 = $null" aqui: no PowerShell isso faz o Excel ignorar as
    # gravações seguintes de Value2 (a pasta ficava vazia).
    [void]$inicio.Range('C5').ClearContents()
    $inicio.Range('C8').Value2 = $PastaComZip

    $abas = @(
        @{ Aba = 'Serviços SD';    Consulta = 'Servicos_SD';  Tabela = 'tbServicos' },
        @{ Aba = 'Insumos SD';     Consulta = 'Insumos_SD';   Tabela = 'tbInsumos' },
        @{ Aba = 'Mão de Obra SD'; Consulta = 'MaoDeObra_SD'; Tabela = 'tbMaoDeObra' }
    )
    $tabelas = @()
    foreach ($a in $abas) {
        $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
        $ws.Name = $a.Aba
        $lo = Add-TabelaDaConsulta $ws $a.Consulta 'A1' $a.Tabela
        $lo.HeaderRowRange.WrapText = $true
        $ws.Activate()
        $xl.ActiveWindow.SplitRow = 1
        $xl.ActiveWindow.FreezePanes = $true
        $tabelas += $lo
    }
    $info = Add-TabelaDaConsulta $inicio 'Info' 'B12' 'tbInfo'
    $tabelas += $info
    $inicio.Columns.Item(2).ColumnWidth = 34
    $inicio.Columns.Item(3).ColumnWidth = 44

    if (-not $ManterDados) {
        foreach ($lo in $tabelas) {
            # $null à esquerda: com a faixa à esquerda, o PowerShell compara célula por célula.
            if ($null -ne $lo.DataBodyRange) { [void]$lo.DataBodyRange.Delete() }
        }
        $inicio.Range('C5').Formula = $formulaMes
        [void]$inicio.Range('C8').ClearContents()
    }

    $inicio.Activate()
    [void]$inicio.Range('C5').Select()
    $wb.SaveAs($Saida, 51)
}
finally {
    if ($null -ne $wb) { $wb.Close($false) }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

if (-not $ManterDados) {
    # O Excel também registra a pasta de criação nos metadados do XLSX.
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($Saida, 'Update')
    try {
        $entrada = $zip.GetEntry('xl/workbook.xml')
        $xml = [System.Xml.XmlDocument]::new()
        $xml.PreserveWhitespace = $true
        $stream = $entrada.Open()
        try { $xml.Load($stream) } finally { $stream.Dispose() }

        $namespaces = [System.Xml.XmlNamespaceManager]::new($xml.NameTable)
        $namespaces.AddNamespace('x15ac', 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac')
        $namespaces.AddNamespace('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006')
        $metadado = $xml.DocumentElement.SelectSingleNode('mc:AlternateContent[count(*) = 1 and mc:Choice[count(*) = 1 and x15ac:absPath]]', $namespaces)
        if ($null -ne $metadado) {
            [void]$xml.DocumentElement.RemoveChild($metadado)
            $entrada.Delete()
            $stream = $zip.CreateEntry('xl/workbook.xml').Open()
            try { $xml.Save($stream) } finally { $stream.Dispose() }
        }
    }
    finally { $zip.Dispose() }
}
Write-Host "Planilha salva em $Saida"
