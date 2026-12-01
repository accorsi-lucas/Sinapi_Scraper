// Aba "Serviços SD": custos das composições (aba CSD, sem desoneração).
let
    Planilha = Excel.Workbook(Referencia, false, true),
    Aba = Table.SelectRows(Planilha, each [Kind] = "Sheet" and [Item] = "CSD"),
    Dados = if Table.IsEmpty(Aba) then error "A planilha de referência não tem a aba CSD." else Aba{0}[Data]
in
    fnMontarBase(
        Dados,
        {"Grupo", "Código da#(lf)Composição", "Descrição", "Unidade", "PR - Custos (R$)", "SC - Custos (R$)", "SP - Custo (R$)"},
        CodigosCSD)
