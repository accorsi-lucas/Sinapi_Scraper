// Na aba CSD a Caixa grava o código de cada composição dentro de uma fórmula
// HYPERLINK(...; 104658), e o valor salvo na célula é 0. O Power Query só
// enxerga o valor salvo, então aqui o código é lido do XML interno da planilha.
// Devolve a primeira linha da área usada e uma tabela Linha -> CodigoFormula.
let
    Partes = fnUnzip(Referencia),
    Texto = (caminho as text) as text =>
        let Achado = Table.SelectRows(Partes, each [Name] = caminho)
        in
            if Table.IsEmpty(Achado) then
                error ("Não achei " & caminho & " dentro da planilha de referência.")
            else
                Text.FromBinary(Achado{0}[Content], TextEncoding.Utf8),
    Atributo = (tag as text, nome as text) as nullable text =>
        let p = Text.PositionOf(tag, nome & "=""")
        in if p < 0 then null else Text.BeforeDelimiter(Text.Range(tag, p + Text.Length(nome) + 2), """"),
    SoDigitos = (t as text) as logical => t <> "" and Text.Select(t, {"0".."9"}) = t,

    // workbook.xml diz qual relação (r:id) é a aba CSD; o .rels diz qual arquivo ela é.
    TagsAbas = List.Skip(Text.Split(Texto("xl/workbook.xml"), "<sheet "), 1),
    TagCSD = List.First(List.Select(TagsAbas, each Atributo(_, "name") = "CSD"), null),
    RelId =
        if TagCSD = null then error "A planilha de referência não tem a aba CSD."
        else if Atributo(TagCSD, "r:id") <> null then Atributo(TagCSD, "r:id")
        else Atributo(TagCSD, ":id"),
    TagsRel = List.Skip(Text.Split(Texto("xl/_rels/workbook.xml.rels"), "<Relationship "), 1),
    TagRel = List.First(List.Select(TagsRel, each Atributo(" " & _, " Id") = RelId), null),
    Alvo = if TagRel = null then error "Não achei o arquivo da aba CSD." else Atributo(TagRel, "Target"),
    Caminho = if Text.StartsWith(Alvo, "/") then Text.Middle(Alvo, 1) else "xl/" & Alvo,
    Xml = Texto(Caminho),

    // Primeira linha da área usada (o Power Query começa a contar dali).
    Dimensao = Atributo(Xml, "<dimension ref"),
    PrimeiraLinha =
        if Dimensao = null then 1
        else Number.From(Text.Select(Text.BeforeDelimiter(Dimensao, ":"), {"0".."9"})),

    // Cada pedaço começa logo depois de <c r="B; as colunas BA, BB... ficam de fora
    // porque o "número da linha" delas começa com letra.
    Pedacos = List.Skip(Text.Split(Xml, "<c r=""B"), 1),
    Pares = List.Transform(
        Pedacos,
        (p) =>
            let
                Linha = Text.Start(p, Text.PositionOf(p, """")),
                FimTag = Text.PositionOf(p, ">"),
                Vazia = FimTag < 1 or Text.Middle(p, FimTag - 1, 1) = "/",
                Corpo =
                    if not SoDigitos(Linha) or Vazia then ""
                    else Text.Range(p, FimTag + 1, Text.PositionOf(p, "</c>") - FimTag - 1),
                Formula = if Text.StartsWith(Corpo, "<f>") then Text.BetweenDelimiters(Corpo, "<f>", "</f>") else "",
                UltimaVirgula = Text.PositionOf(Formula, ",", Occurrence.Last),
                Final = if UltimaVirgula < 0 then "" else Text.BeforeDelimiter(Text.Range(Formula, UltimaVirgula + 1), ")")
            in
                if SoDigitos(Final) then {Number.From(Linha), Number.From(Final)} else null),
    Codigos = Table.FromRows(List.RemoveNulls(Pares), type table [Linha = number, CodigoFormula = number])
in
    if Table.IsEmpty(Codigos) then
        error "Não achei os códigos das composições na aba CSD. A Caixa pode ter mudado o formato."
    else
        [PrimeiraLinha = PrimeiraLinha, Codigos = Codigos]
