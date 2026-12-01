// Acha, numa aba da Caixa, a linha de cabeçalho (a que tem "Código..." na
// coluna B) e as colunas de PR, SC e SP. Na CSD as siglas dos estados ficam
// na linha de cima do cabeçalho; nas outras abas, no próprio cabeçalho.
(dados as table) as record =>
let
    Topo = List.Buffer(Table.ToRecords(Table.FirstN(dados, 40))),
    EhCabecalho = (r as record) as logical =>
        let v = Record.FieldOrDefault(r, "Column2", null)
        in v <> null and Text.StartsWith(Text.Lower(Text.Trim(Text.From(v))), "código"),
    Linha = List.PositionOf(List.Transform(Topo, EhCabecalho), true),
    ColunaDaUF = (uf as text) as text =>
        let
            LinhasCandidatas = List.Select({Linha, Linha - 1, Linha - 2}, each _ >= 0),
            PorLinha = List.Transform(
                LinhasCandidatas,
                (i) =>
                    let
                        Registro = Topo{i},
                        Achadas = List.Select(
                            Record.FieldNames(Registro),
                            (campo) =>
                                let v = Record.Field(Registro, campo)
                                in v <> null and Text.Upper(Text.Trim(Text.From(v))) = uf)
                    in
                        List.First(Achadas, null)),
            Coluna = List.First(List.RemoveNulls(PorLinha), null)
        in
            if Coluna = null then
                error ("Não achei a coluna de " & uf & " na planilha da Caixa. A Caixa pode ter mudado o formato.")
            else
                Coluna
in
    if Linha < 0 then
        error "Não achei a linha de cabeçalho (Código...) na planilha da Caixa. A Caixa pode ter mudado o formato."
    else
        [Linha = Linha, PR = ColunaDaUF("PR"), SC = ColunaDaUF("SC"), SP = ColunaDaUF("SP")]
