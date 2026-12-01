// Lê da aba Início a pasta onde o zip da Caixa foi salvo (célula PastaDownloads)
// e o mês escolhido (célula MesReferencia). Mês vazio = o zip mais recente da pasta.
let
    Celula = (nome as text) as any =>
        let Achado = Table.SelectRows(Excel.CurrentWorkbook(), each [Name] = nome)
        in if Table.IsEmpty(Achado) then null else Achado{0}[Content]{0}[Column1],

    PastaBruta = Celula("PastaDownloads"),
    PastaTexto = if PastaBruta = null then "" else Text.Trim(Text.From(PastaBruta)),
    Pasta =
        if PastaTexto = "" then
            error "Preencha na aba Início a pasta onde o zip da Caixa foi salvo."
        else
            PastaTexto,

    MesBruto = Celula("MesReferencia"),
    MesData =
        if MesBruto = null then null
        else if Value.Is(MesBruto, type date) or Value.Is(MesBruto, type datetime) then Date.From(MesBruto)
        else if Value.Is(MesBruto, type number) then Date.From(MesBruto)
        else
            let
                Digitado = Text.Trim(Text.From(MesBruto)),
                Partes = Text.Split(Digitado, "/")
            in
                if Digitado = "" then null
                else
                    try #date(Number.From(List.Last(Partes)), Number.From(Partes{List.Count(Partes) - 2}), 1)
                    otherwise error ("Mês inválido na aba Início: " & Digitado & ". Use mm/aaaa, por exemplo 10/2026."),
    Mes =
        if MesData = null then null
        else Text.From(Date.Year(MesData)) & "-" & Text.PadStart(Text.From(Date.Month(MesData)), 2, "0")
in
    [Pasta = Pasta, Mes = Mes]
