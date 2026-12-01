// Lê um arquivo .zip (ou um .xlsx, que também é um zip) e devolve uma tabela
// com o caminho de cada arquivo interno (Name) e o conteúdo já descompactado
// (Content). Lê o diretório central do zip, então funciona também quando o zip
// foi gerado com "data descriptors" (tamanhos gravados depois dos dados).
(ArquivoZip as binary) as table =>
let
    Zip = Binary.Buffer(ArquivoZip),
    Tamanho = Binary.Length(Zip),
    Bytes = (b as binary, posicao as number, quantidade as number) as list =>
        Binary.ToList(Binary.Range(b, posicao, quantidade)),
    U16 = (b as binary, posicao as number) as number =>
        let x = Bytes(b, posicao, 2) in x{0} + x{1} * 256,
    U32 = (b as binary, posicao as number) as number =>
        let x = Bytes(b, posicao, 4) in x{0} + x{1} * 256 + x{2} * 65536 + x{3} * 16777216,

    // Fim do diretório central (assinatura 0x06054b50). Sem comentário no zip,
    // ele fica exatamente 22 bytes antes do fim; senão, procura nos últimos 64 KB.
    AssinaturaFim = 101010256,
    InicioCauda = List.Max({0, Tamanho - 65557}),
    FimDiretorio =
        if Tamanho < 22 then
            error "O arquivo baixado não é um zip válido (talvez o download não tenha terminado)."
        else if U32(Zip, Tamanho - 22) = AssinaturaFim then
            Tamanho - 22
        else
            let
                Cauda = List.Buffer(Bytes(Zip, InicioCauda, Tamanho - InicioCauda)),
                Candidatos = List.Select(
                    List.Numbers(List.Count(Cauda) - 22, List.Count(Cauda) - 21, -1),
                    (i) => Cauda{i} = 80 and Cauda{i + 1} = 75 and Cauda{i + 2} = 5 and Cauda{i + 3} = 6)
            in
                if List.IsEmpty(Candidatos) then
                    error "O arquivo baixado não é um zip válido (talvez o download não tenha terminado)."
                else
                    InicioCauda + Candidatos{0},

    TotalArquivos = U16(Zip, FimDiretorio + 10),
    TamanhoDiretorio = U32(Zip, FimDiretorio + 12),
    InicioDiretorio = U32(Zip, FimDiretorio + 16),
    Diretorio = Binary.Buffer(Binary.Range(Zip, InicioDiretorio, TamanhoDiretorio)),

    // Cada entrada do diretório central tem 46 bytes fixos + nome + extra + comentário.
    Posicoes = List.Generate(
        () => [n = 0, p = 0],
        each [n] < TotalArquivos,
        each [
            n = [n] + 1,
            p = [p] + 46 + U16(Diretorio, [p] + 28) + U16(Diretorio, [p] + 30) + U16(Diretorio, [p] + 32)
        ],
        each [p]),
    Entradas = List.Transform(Posicoes, (p) => [
        Name = Text.FromBinary(Binary.Range(Diretorio, p + 46, U16(Diretorio, p + 28)), TextEncoding.Utf8),
        Metodo = U16(Diretorio, p + 10),
        TamanhoCompactado = U32(Diretorio, p + 20),
        Cabecalho = U32(Diretorio, p + 42)
    ]),
    Tabela = Table.FromRecords(
        Entradas,
        type table [Name = text, Metodo = number, TamanhoCompactado = number, Cabecalho = number]),
    SoArquivos = Table.SelectRows(Tabela, each not Text.EndsWith([Name], "/")),

    // Os dados começam depois do cabeçalho local: 30 bytes + nome + extra.
    ComConteudo = Table.AddColumn(
        SoArquivos,
        "Content",
        (r) =>
            let
                InicioDados = r[Cabecalho] + 30 + U16(Zip, r[Cabecalho] + 26) + U16(Zip, r[Cabecalho] + 28),
                Bruto = Binary.Range(Zip, InicioDados, r[TamanhoCompactado])
            in
                if r[Metodo] = 0 then Bruto
                else if r[Metodo] = 8 then Binary.Decompress(Bruto, Compression.Deflate)
                else error ("Tipo de compressão não suportado no arquivo " & r[Name] & "."),
        type binary)
in
    Table.SelectColumns(ComConteudo, {"Name", "Content"})
