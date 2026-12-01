// A planilha SINAPI_mao_de_obra_AAAA_MM.xlsx de dentro do zip.
let
    Achados = Table.SelectRows(
        ArquivosDoZip,
        each Text.StartsWith(Text.Lower([Arquivo]), "sinapi_mao_de_obra") and Text.EndsWith(Text.Lower([Arquivo]), ".xlsx"))
in
    if Table.IsEmpty(Achados) then
        error ("O zip " & ArquivoSinapi[Nome] & " não tem a planilha SINAPI_mao_de_obra.")
    else
        Binary.Buffer(Achados{0}[Content])
