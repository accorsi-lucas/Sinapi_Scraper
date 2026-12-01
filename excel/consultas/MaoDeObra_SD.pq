// Aba "Mão de Obra SD": porcentagem de mão de obra das composições,
// aba "SEM Desoneração" da planilha de mão de obra.
let
    Planilha = Excel.Workbook(MaoDeObra, false, true),
    Aba = Table.SelectRows(
        Planilha,
        each [Kind] = "Sheet" and Text.Contains(Text.Upper([Item]), "SEM") and Text.Contains(Text.Upper([Item]), "DESONERA")),
    Dados =
        if Table.IsEmpty(Aba) then error "A planilha de mão de obra não tem a aba SEM Desoneração."
        else Aba{0}[Data]
in
    fnMontarBase(
        Dados,
        {"Grupo", "Código da#(lf)Composição", "Descrição", "Unidade", "PR", "SC", "SP"})
