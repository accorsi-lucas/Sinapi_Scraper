// Escolhe, na pasta informada na aba Início, o zip do SINAPI do mês pedido
// (ex.: SINAPI-2026-10-formato-xlsx.zip). Sem mês, pega o mais recente.
// Cópias repetidas como "... (1).zip" também valem; fica a mais nova.
let
    Pasta = Config[Pasta],
    Conteudo = Folder.Contents(Pasta),
    Verificado =
        if (try Table.RowCount(Conteudo))[HasError] then
            error ("Não encontrei a pasta " & Pasta & ". Confira o caminho na aba Início.")
        else
            Conteudo,
    Zips = Table.SelectRows(
        Verificado,
        each Text.Lower([Extension]) = ".zip"
            and Text.StartsWith(Text.Lower([Name]), "sinapi-")
            and Text.Contains(Text.Lower([Name]), "-formato-xlsx")),
    ComMes = Table.AddColumn(Zips, "Mes", each Text.Middle([Name], 7, 7), type text),
    DoMes = if Config[Mes] = null then ComMes else Table.SelectRows(ComMes, each [Mes] = Config[Mes]),
    Ordenado = Table.Sort(DoMes, {{"Mes", Order.Descending}, {"Date modified", Order.Descending}}),
    MesLegivel = if Config[Mes] = null then "" else " de " & Text.End(Config[Mes], 2) & "/" & Text.Start(Config[Mes], 4),
    Escolhido =
        if Table.IsEmpty(Ordenado) then
            error (
                "Não achei o zip do SINAPI" & MesLegivel & " na pasta " & Pasta
                & ". Baixe pelo link da aba Início e mande atualizar de novo.")
        else
            Ordenado{0}
in
    [Nome = Escolhido[Name], Mes = Escolhido[Mes], Conteudo = Escolhido[Content]]
