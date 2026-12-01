// Converte uma aba da Caixa na tabela de saída: só as linhas com código,
// nas colunas Grupo (ou Classificação), Código, Descrição, Unidade, PR, SC, SP.
// "codigosCSD" só é usado na aba CSD, onde o código está dentro de uma fórmula
// e precisa vir da consulta CodigosCSD.
(dados as table, nomes as list, optional codigosCSD as nullable record) as table =>
let
    Cabecalho = fnLocalizarCabecalho(dados),

    Texto = (v as any) as text => if v = null then "" else Text.From(v),
    Numero = (v as any) as number =>
        if v = null then 0
        else if Value.Is(v, type number) then v
        else
            let t = Text.Trim(Text.From(v))
            in if t = "" or t = "-" then 0 else try Number.From(Text.Replace(t, ",", "."), "en-US") otherwise 0,
    Codigo = (v as any) as nullable number =>
        if v = null then null
        else if Value.Is(v, type number) then (if v = 0 then null else Number.RoundDown(v))
        else
            let t = Text.Trim(Text.From(v))
            in if t <> "" and Text.Select(t, {"0".."9"}) = t then Number.From(t) else null,

    ComIndice = Table.AddIndexColumn(dados, "_Indice", 0, 1, Int64.Type),
    Corpo = Table.Skip(ComIndice, Cabecalho[Linha] + 1),

    ComFormula =
        if codigosCSD = null then
            Table.AddColumn(Corpo, "CodigoFormula", each null)
        else
            let
                // Confere se a numeração de linhas do Power Query bate com a do XML:
                // o primeiro código da fórmula tem de estar logo abaixo do cabeçalho.
                PrimeiraLinhaDados = Cabecalho[Linha] + 1 + codigosCSD[PrimeiraLinha],
                PrimeiraLinhaComCodigo = List.Min(codigosCSD[Codigos][Linha]),
                ComLinha = Table.AddColumn(Corpo, "_LinhaExcel", each [_Indice] + codigosCSD[PrimeiraLinha]),
                Unido = Table.Join(ComLinha, "_LinhaExcel", codigosCSD[Codigos], "Linha", JoinKind.LeftOuter)
            in
                if PrimeiraLinhaComCodigo <> PrimeiraLinhaDados then
                    error "Os códigos da aba CSD não bateram com as linhas da planilha. A Caixa pode ter mudado o formato."
                else
                    Table.Sort(Unido, {{"_Indice", Order.Ascending}}),

    Linhas = List.RemoveNulls(
        Table.TransformRows(
            ComFormula,
            (r) =>
                let
                    Direto = Codigo(r[Column2]),
                    Cod = if Direto <> null then Direto else r[CodigoFormula]
                in
                    if Cod = null then null
                    else {
                        Texto(r[Column1]),
                        Cod,
                        Texto(r[Column3]),
                        Texto(r[Column4]),
                        Numero(Record.Field(r, Cabecalho[PR])),
                        Numero(Record.Field(r, Cabecalho[SC])),
                        Numero(Record.Field(r, Cabecalho[SP]))
                    })),
    Tabela = Table.FromRows(Linhas, nomes),
    Tipada = Table.TransformColumnTypes(
        Tabela,
        List.Zip({nomes, {type text, Int64.Type, type text, type text, type number, type number, type number}}))
in
    Tipada
