// A planilha SINAPI_Referência_AAAA_MM.xlsx de dentro do zip (abas CSD e ISD).
let
    Achados = Table.SelectRows(
        ArquivosDoZip,
        each Text.StartsWith(Text.Lower([Arquivo]), "sinapi_refer") and Text.EndsWith(Text.Lower([Arquivo]), ".xlsx"))
in
    if Table.IsEmpty(Achados) then
        error ("O zip " & ArquivoSinapi[Nome] & " não tem a planilha SINAPI_Referência.")
    else
        Binary.Buffer(Achados{0}[Content])
