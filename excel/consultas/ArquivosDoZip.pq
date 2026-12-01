// Arquivos de dentro do zip do SINAPI, com o nome sem a pasta (coluna Arquivo).
let
    Arquivos = fnUnzip(ArquivoSinapi[Conteudo]),
    ComNome = Table.AddColumn(Arquivos, "Arquivo", each List.Last(Text.Split([Name], "/")), type text)
in
    ComNome
