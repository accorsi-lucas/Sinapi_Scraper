// Aba "Insumos SD": preços dos insumos (aba ISD, sem desoneração).
let
    Planilha = Excel.Workbook(Referencia, false, true),
    Aba = Table.SelectRows(Planilha, each [Kind] = "Sheet" and [Item] = "ISD"),
    Dados = if Table.IsEmpty(Aba) then error "A planilha de referência não tem a aba ISD." else Aba{0}[Data]
in
    fnMontarBase(
        Dados,
        {"Classificação", "Código do#(lf)Insumo", "Descrição do Insumo", "Unidade", "PR", "SC", "SP"})
