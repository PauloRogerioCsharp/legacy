Attribute VB_Name = "modTestes"
Option Explicit

' Testes dos módulos comuns, sem tela. Usa um banco próprio (testes\dados), apagado e recriado a cada execução,
' e grava o resultado em testes\resultado.txt.

Private mArquivo As Integer
Private mPassaram As Long
Private mFalharam As Long

Public Sub Main()
    On Error GoTo Falha

    mArquivo = FreeFile
    Open App.Path & "\resultado.txt" For Output As #mArquivo

    TestarFormatos
    TestarLeituraDeMoeda
    TestarDocumentos
    TestarCriacaoDoBanco
    TestarParametros
    TestarTransacao
    TestarErrosDoBanco
    TestarResumo
    TestarSegundaExecucao
    TestarBancoComProblema

Fim:
    Print #mArquivo, ""
    Print #mArquivo, mPassaram & " passaram, " & mFalharam & " falharam"
    Close #mArquivo
    Exit Sub

Falha:
    mFalharam = mFalharam + 1
    Print #mArquivo, "FALHOU  interrompido pelo erro " & Err.Number & ": " & Err.Description
    Resume Fim
End Sub

Private Sub Conferir(ByVal nome As String, ByVal obtido As Variant, ByVal esperado As Variant)
    If obtido = esperado Then
        mPassaram = mPassaram + 1
        Print #mArquivo, "passou  " & nome
    Else
        mFalharam = mFalharam + 1
        Print #mArquivo, "FALHOU  " & nome & ": esperado [" & esperado & "], obtido [" & obtido & "]"
    End If
End Sub

Private Sub ConferirTrecho(ByVal nome As String, ByVal texto As String, ByVal trecho As String)
    Conferir nome & " -> " & Replace$(texto, vbCrLf, " "), InStr(texto, trecho) > 0, True
End Sub

' ---------- Formatos

Private Sub TestarFormatos()
    Conferir "moeda com milhar", FormatarMoeda(1486.3), "R$ 1.486,30"
    Conferir "moeda zero", FormatarMoeda(0), "R$ 0,00"
    Conferir "valor de centavos", FormatarValor(0.05), "0,05"
    Conferir "valor negativo", FormatarValor(-5.5), "-5,50"
    Conferir "valor de milhões", FormatarValor(1234567.89), "1.234.567,89"
    Conferir "data", FormatarData(#3/14/2026#), "14/03/2026"
    Conferir "hora", FormatarHora(#5:21:00 PM#), "17:21"
    Conferir "número da venda", FormatarNumeroDaVenda(129), "000129"
    Conferir "caixa", FormatarCaixa(1), "Caixa 01"
End Sub

Private Sub TestarLeituraDeMoeda()
    ConferirMoeda "1.486,30", True, 1486.3
    ConferirMoeda "R$ 1.486,30", True, 1486.3
    ConferirMoeda "1486,3", True, 1486.3
    ConferirMoeda "150.50", True, 150.5
    ConferirMoeda "1.500", True, 1500
    ConferirMoeda "-5,50", True, -5.5
    ConferirMoeda "", False, 0
    ConferirMoeda "abc", False, 0
    ConferirMoeda "1,2,3", False, 0
    ConferirMoeda "10,555", False, 0
    ConferirMoeda "12.34.56", False, 0
End Sub

Private Sub ConferirMoeda(ByVal texto As String, ByVal valida As Boolean, ByVal esperado As Currency)
    Dim valor As Currency

    Conferir "lê [" & texto & "]", LerMoeda(texto, valor), valida
    Conferir "valor de [" & texto & "]", valor, esperado
End Sub

' ---------- CPF e CNPJ

Private Sub TestarDocumentos()
    Conferir "CPF válido com pontuação", CpfValido("529.982.247-25"), True
    Conferir "CPF válido sem pontuação", CpfValido("52998224725"), True
    Conferir "CPF com dígito errado", CpfValido("529.982.247-24"), False
    Conferir "CPF repetido", CpfValido("111.111.111-11"), False
    Conferir "CPF curto", CpfValido("5299822472"), False
    Conferir "CPF com letra", CpfValido("529a982247-25"), False
    Conferir "CPF vazio", CpfValido(""), False
    Conferir "CNPJ válido com pontuação", CnpjValido("11.222.333/0001-81"), True
    Conferir "CNPJ válido sem pontuação", CnpjValido("11222333000181"), True
    Conferir "CNPJ alfanumérico válido", CnpjValido("12.ABC.345/01DE-35"), True
    Conferir "CNPJ com dígito errado", CnpjValido("11.222.333/0001-82"), False
    Conferir "CNPJ repetido", CnpjValido("00.000.000/0000-00"), False
    Conferir "CNPJ curto", CnpjValido("1122233300018"), False
    Conferir "CNPJ com letra no dígito", CnpjValido("112223330001A1"), False
    Conferir "formata CPF", FormatarDocumento("52998224725"), "529.982.247-25"
    Conferir "formata CNPJ", FormatarDocumento("11222333000181"), "11.222.333/0001-81"
End Sub

' ---------- Banco

Private Sub TestarCriacaoDoBanco()
    ApagarBanco
    Conferir "antes, sem banco", ArquivoExiste(CaminhoDoBanco()), False
    CriarBanco
    Conferir "banco criado", ArquivoExiste(CaminhoDoBanco()), True
    Conferir "sem arquivo temporário", ArquivoExiste(PastaDoBanco() & "\legacy.tmp"), False
    AbrirBanco
    Conferir "nove produtos de exemplo", LerValor("SELECT COUNT(*) FROM produtos"), 9
    Conferir "preço do produto 1007", LerValor("SELECT preco FROM produtos WHERE codigo = ?", 1007), 24.9
    Conferir "acento do produto 1001", LerValor("SELECT descricao FROM produtos WHERE codigo = ?", 1001), "Ração cães adultos 3 kg"
    Conferir "produto pelo código de barras", LerValor("SELECT codigo FROM produtos WHERE codigo_barras = ?", "2000000010335"), 1033
End Sub

Private Sub TestarParametros()
    Dim longo As String

    longo = String$(600, "x")
    Conferir "aspas e SQL no valor", IncluirFornecedor("11222333000181", "D'Ávila'; DROP TABLE vendas; --", longo), 1
    Conferir "código gerado", UltimoCodigo(), 1
    Conferir "texto guardado como veio", LerValor("SELECT razao_social FROM fornecedores WHERE id = ?", 1), "D'Ávila'; DROP TABLE vendas; --"
    Conferir "a tabela continua lá", LerValor("SELECT COUNT(*) FROM vendas"), 0
    Conferir "memo com mais de 255 caracteres", LerValor("SELECT observacoes FROM fornecedores WHERE id = ?", 1), longo
    Conferir "vazio vira nulo", IsNull(LerValor("SELECT email FROM fornecedores WHERE id = ?", 1)), True
    Conferir "sem registro devolve nulo", IsNull(LerValor("SELECT id FROM fornecedores WHERE id = ?", 999)), True
End Sub

Private Function IncluirFornecedor(ByVal documento As String, ByVal razao As String, ByVal observacoes As String) As Long
    IncluirFornecedor = Executar("INSERT INTO fornecedores (ativo, pessoa, documento, razao_social, cadastrado_em, " & _
        "cidade, uf, email, observacoes) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)", _
        True, "J", documento, razao, Now, "Goiânia", "GO", NuloSeVazio(" "), NuloSeVazio(observacoes))
End Function

Private Sub TestarTransacao()
    IniciarTransacao
    IncluirFornecedor "11444777000161", "Desfeito", ""
    DesfazerTransacao
    Conferir "desfazer apaga a gravação", LerValor("SELECT COUNT(*) FROM fornecedores"), 1

    IniciarTransacao
    IncluirFornecedor "11444777000161", "Confirmado", ""
    ConfirmarTransacao
    Conferir "confirmar mantém a gravação", LerValor("SELECT COUNT(*) FROM fornecedores"), 2

    DesfazerTransacao
    Conferir "desfazer sem transação não faz nada", LerValor("SELECT COUNT(*) FROM fornecedores"), 2
End Sub

Private Sub TestarErrosDoBanco()
    ConferirTrecho "documento repetido", ErroAoIncluir("11222333000181"), "Já existe"
    ConferirTrecho "item sem venda", ErroAoExecutar("INSERT INTO itens_venda (venda_id, item, produto_codigo, " & _
        "descricao, unidade, quantidade, preco_unitario, total) VALUES (99, 1, 1001, 'x', 'UN', 1, 1, 1)"), "não existe"
    ConferirTrecho "campo obrigatório", ErroAoExecutar("INSERT INTO produtos (codigo, ativo) VALUES (1, True)"), "obrigatório"
    ConferirTrecho "transação dentro de outra", ErroDeTransacaoDupla(), "gravação em andamento"
End Sub

' O DesfazerTransacao no tratamento não pode perder o erro que MostrarErro vai ler.
Private Function ErroAoIncluir(ByVal documento As String) As String
    On Error GoTo Falha
    IniciarTransacao
    IncluirFornecedor documento, "Repetido", ""
    ConfirmarTransacao
    Exit Function
Falha:
    DesfazerTransacao
    ErroAoIncluir = MensagemDoErro(Err.Number, Err.Description)
End Function

Private Function ErroAoExecutar(ByVal sql As String) As String
    On Error GoTo Falha
    Executar sql
    Exit Function
Falha:
    ErroAoExecutar = MensagemDoErro(Err.Number, Err.Description)
End Function

Private Function ErroDeTransacaoDupla() As String
    On Error GoTo Falha
    IniciarTransacao
    IniciarTransacao
    Exit Function
Falha:
    ErroDeTransacaoDupla = MensagemDoErro(Err.Number, Err.Description)
    DesfazerTransacao
End Function

' ---------- Resumo do dia

Private Sub TestarResumo()
    Dim resumo As ResumoDoDia
    Dim ultimas As ADODB.Recordset
    Dim i As Integer

    resumo = LerResumo(Date)
    Conferir "sem vendas, quantidade zero", resumo.Vendas, 0
    Conferir "sem vendas, total zero", resumo.Total, 0
    Conferir "sem vendas, lista vazia", LerUltimasVendas(Date).EOF, True

    For i = 1 To 7
        IncluirVenda VENDA_FINALIZADA, Date + TimeSerial(9, i, 0), 10.5
    Next i
    IncluirVenda VENDA_FINALIZADA, Date - 1 + TimeSerial(23, 59, 59), 100
    IncluirVenda VENDA_FINALIZADA, Date + 1, 100
    IncluirVenda VENDA_CANCELADA, Date + TimeSerial(10, 0, 0), 100
    IncluirVenda VENDA_ABERTA, Null, 100
    Executar "UPDATE fornecedores SET ativo = ? WHERE id = ?", False, 1

    resumo = LerResumo(Date)
    Conferir "conta só as finalizadas de hoje", resumo.Vendas, 7
    Conferir "soma só as finalizadas de hoje", resumo.Total, 73.5
    Conferir "conta só os fornecedores ativos", resumo.FornecedoresAtivos, 1
    Set ultimas = LerUltimasVendas(Date)
    Conferir "últimas vendas são seis", ultimas.RecordCount, 6
    Conferir "a mais nova vem primeiro", FormatarHora(ultimas!finalizada_em), "09:07"
    ultimas.Close
End Sub

Private Sub IncluirVenda(ByVal situacao As String, ByVal finalizada As Variant, ByVal total As Currency)
    Executar "INSERT INTO vendas (situacao, caixa, aberta_em, finalizada_em, subtotal, total) VALUES (?, ?, ?, ?, ?, ?)", _
        situacao, 1, Now, finalizada, total, total
End Sub

' ---------- Abertura

Private Sub TestarSegundaExecucao()
    FecharBanco
    AbrirBanco
    Conferir "segunda execução mantém as vendas", LerValor("SELECT COUNT(*) FROM vendas"), 11
    Conferir "segunda execução mantém os fornecedores", LerValor("SELECT COUNT(*) FROM fornecedores"), 2
    Conferir "segunda execução não repete os produtos", LerValor("SELECT COUNT(*) FROM produtos"), 9
    ConferirTrecho "não recria por cima", ErroAoCriar(), "já existe"
    Conferir "o banco continua com os dados", LerValor("SELECT COUNT(*) FROM vendas"), 11
End Sub

Private Sub TestarBancoComProblema()
    Dim outro As ADODB.Connection
    Dim arquivo As Integer

    FecharBanco
    Set outro = New ADODB.Connection
    outro.Mode = adModeShareExclusive
    outro.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & CaminhoDoBanco()
    ConferirTrecho "banco bloqueado", ErroAoAbrir(), "bloqueado"
    outro.Execute "DROP TABLE pagamentos"
    outro.Close
    ConferirTrecho "banco sem uma tabela", ErroAoAbrir(), "não tem as tabelas"

    ApagarBanco
    ConferirTrecho "banco ausente", ErroAoAbrir(), "não foi encontrado"

    MkDir PastaDoBanco()
    arquivo = FreeFile
    Open CaminhoDoBanco() For Output As #arquivo
    Print #arquivo, "isto não é um banco"
    Close #arquivo
    ConferirTrecho "arquivo que não é banco", ErroAoAbrir(), "não é um banco de dados válido"
    ApagarBanco
End Sub

Private Function ErroAoAbrir() As String
    On Error GoTo Falha
    AbrirBanco
    Exit Function
Falha:
    ErroAoAbrir = MensagemDoErro(Err.Number, Err.Description)
End Function

Private Function ErroAoCriar() As String
    On Error GoTo Falha
    CriarBanco
    Exit Function
Falha:
    ErroAoCriar = MensagemDoErro(Err.Number, Err.Description)
End Function

Private Sub ApagarBanco()
    FecharBanco
    If ArquivoExiste(CaminhoDoBanco()) Then Kill CaminhoDoBanco()
    If PastaExiste(PastaDoBanco()) Then RmDir PastaDoBanco()
End Sub
