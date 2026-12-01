// Quadro da aba Início: qual arquivo foi lido e de que mês ele é de verdade.
// O mês é lido de dentro da planilha da Caixa e comparado com o nome do zip.
let
    Planilha = Excel.Workbook(MaoDeObra, false, true),
    Aba = Table.SelectRows(Planilha, each [Kind] = "Sheet"){0}[Data],
    Topo = Table.ToRecords(Table.FirstN(Aba, 10)),
    Valor = (rotulo as text) as any =>
        let
            Achados = List.Select(
                Topo,
                each [Column1] <> null and Text.StartsWith(Text.Lower(Text.Trim(Text.From([Column1]))), rotulo))
        in
            if List.IsEmpty(Achados) then null else Achados{0}[Column2],
    ComoTexto = (v as any, formato as text) as text =>
        if v = null then ""
        else if Value.Is(v, type date) or Value.Is(v, type datetime) then Date.ToText(Date.From(v), formato)
        else Text.Trim(Text.From(v)),
    MesCaixa = ComoTexto(Valor("mês de refer"), "MM/yyyy"),
    Emissao = ComoTexto(Valor("data de emiss"), "dd/MM/yyyy"),
    MesDoZip = Text.End(ArquivoSinapi[Mes], 2) & "/" & Text.Start(ArquivoSinapi[Mes], 4)
in
    // A comparação obriga a ler o arquivo antes de montar o quadro. Sem ela, um erro
    // (zip ausente, pasta errada) viraria célula em branco em vez de aviso na tela.
    if MesCaixa = null or MesDoZip = null or Emissao = null then
        error "Não consegui ler o mês do arquivo da Caixa."
    else
    #table(
        type table [Item = text, Valor = text],
        {
            {"Mês de referência (lido do arquivo)", MesCaixa},
            {"Bate com o nome do zip?", if MesCaixa = MesDoZip then "Sim" else "NÃO: o zip " & ArquivoSinapi[Nome] & " traz outro mês"},
            {"Data de emissão pela Caixa", Emissao},
            {"Arquivo lido", ArquivoSinapi[Nome]},
            {"Pasta", Config[Pasta]},
            {"Atualizado em", DateTime.ToText(DateTime.LocalNow(), "dd/MM/yyyy HH:mm")}
        })
