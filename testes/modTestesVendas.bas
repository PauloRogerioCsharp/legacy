Attribute VB_Name = "modTestesVendas"
Option Explicit

' Testes do PDV, sem tela: cálculo, recusas, gravação, baixa de estoque e recibo. Usa um banco próprio
' (testes\dados), apagado e recriado a cada execução, e grava o resultado em testes\resultado-vendas.log.
' Não execute junto com o LegacyTestes: os dois usam a mesma pasta de dados.

Private mArquivo As Integer
Private mPassaram As Long
Private mFalharam As Long

Public Sub Main()
    On Error GoTo Falha

    mArquivo = FreeFile
    Open App.Path & "\resultado-vendas.log" For Output As #mArquivo

    ApagarBanco
    CriarBanco
    AbrirBanco
    TestarBuscaDeProduto
    TestarLancamento
    TestarDesconto
    TestarRemocao
    TestarPagamento
    TestarCliente
    TestarCancelamento
    TestarFalhaNoEstoque
    TestarFalhaNoPagamento
    TestarExemploDaProposta
    TestarNumeroOcupado
    ApagarBanco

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

Private Sub ConferirRecusa(ByVal nome As String, ByVal obtido As String, ByVal trecho As String)
    Conferir nome & " -> " & obtido, Len(obtido) > 0 And InStr(obtido, trecho) > 0, True
End Sub

' ---------- Produtos

Private Sub TestarBuscaDeProduto()
    Conferir "produto pelo código", BuscarProduto("1007").Descricao, "Shampoo neutro cães e gatos 500 ml"
    Conferir "produto pelo código de barras", BuscarProduto("2000000010335").Codigo, 1033
    ConferirRecusa "produto inexistente", ErroAoLancar("9999", "1"), "não encontrado"
    ConferirRecusa "código de barras inexistente", ErroAoLancar("99999999999999", "1"), "não encontrado"
    ConferirRecusa "código com letra", ErroAoLancar("10a7", "1"), "não encontrado"
    ConferirRecusa "código vazio", ErroAoLancar(" ", "1"), "Informe o código"

    Executar "UPDATE produtos SET ativo = ? WHERE codigo = ?", False, 1004
    ConferirRecusa "produto inativo", ErroAoLancar("1004", "1"), "não encontrado"
    Conferir "inativo fora da busca", CodigosDaBusca("peixes"), ""
    Executar "UPDATE produtos SET ativo = ? WHERE codigo = ?", True, 1004

    Conferir "busca da proposta", CodigosDaBusca("ra"), "1001 1002 1003 1004 1019"
    Conferir "busca sem acento", CodigosDaBusca("racao g"), "1003"
    Conferir "busca por palavra do meio", CodigosDaBusca("higi"), "1012"
    Conferir "busca pelo código", CodigosDaBusca("103"), "1033"
    Conferir "busca pelo código de barras", CodigosDaBusca("2000000010205"), "1020"
    Conferir "busca vazia traz todos", LerProdutos("").RecordCount, 9
    Conferir "curinga vale como texto", CodigosDaBusca("%"), ""
    Conferir "aspas na busca", CodigosDaBusca("' OR 1=1 --"), ""
End Sub

Private Function CodigosDaBusca(ByVal texto As String) As String
    Dim dados As ADODB.Recordset

    Set dados = LerProdutos(texto)
    Do Until dados.EOF
        CodigosDaBusca = Trim$(CodigosDaBusca & " " & dados!codigo)
        dados.MoveNext
    Loop
    dados.Close
End Function

' ---------- Itens

Private Sub TestarLancamento()
    Dim venda As VendaDoPdv

    ConferirRecusa "quantidade zero", ErroAoLancar("1001", "0"), "maior que zero"
    ConferirRecusa "quantidade negativa", ErroAoLancar("1001", "-1"), "número inteiro"
    ConferirRecusa "quantidade quebrada", ErroAoLancar("1001", "1,5"), "número inteiro"
    ConferirRecusa "quantidade vazia", ErroAoLancar("1001", ""), "número inteiro"
    ConferirRecusa "estoque zerado", ErroAoLancar("1019", "1"), "Estoque insuficiente"
    ConferirRecusa "acima do estoque", ErroAoLancar("1020", "13"), "Estoque insuficiente"

    IniciarVenda venda, 1
    Conferir "primeira venda é a 1", venda.Numero, 1
    Lancar venda, "1020", "10"
    ConferirRecusa "o estoque conta o que já está na venda", TentarLancar(venda, "1020", "3"), "10 já nesta venda"
    Conferir "item recusado não entra", venda.QuantidadeDeItens, 1
    Conferir "o resto do estoque entra", TentarLancar(venda, "1020", "2"), ""
    Conferir "volumes", CalcularTotais(venda).Volumes, 12
End Sub

Private Sub Lancar(ByRef venda As VendaDoPdv, ByVal codigo As String, ByVal quantidade As String)
    LancarItem venda, BuscarProduto(codigo), LerQuantidade(quantidade)
End Sub

Private Function ErroAoLancar(ByVal codigo As String, ByVal quantidade As String) As String
    Dim venda As VendaDoPdv

    IniciarVenda venda, 1
    ErroAoLancar = TentarLancar(venda, codigo, quantidade)
End Function

Private Function TentarLancar(ByRef venda As VendaDoPdv, ByVal codigo As String, ByVal quantidade As String) As String
    On Error GoTo Falha
    Lancar venda, codigo, quantidade
    Exit Function
Falha:
    TentarLancar = Err.Description
End Function

Private Sub TestarDesconto()
    Dim venda As VendaDoPdv

    IniciarVenda venda, 1
    Lancar venda, "1012", "3"
    ConferirRecusa "desconto maior que o item", ErroAoDescontar(venda, 1, "55,51"), "não pode passar"
    ConferirRecusa "desconto negativo", ErroAoDescontar(venda, 1, "-1"), "negativo"
    ConferirRecusa "desconto que não é valor", ErroAoDescontar(venda, 1, "abc"), "valor em reais"
    ConferirRecusa "desconto sem item", ErroAoDescontar(venda, 2, "1"), "Selecione"
    Conferir "desconto recusado não fica", CalcularTotais(venda).Desconto, 0
    Conferir "desconto aceito", ErroAoDescontar(venda, 1, "5,50"), ""
    Conferir "total do item com desconto", TotalDoItem(venda.Itens(1)), 50
    Conferir "desconto do item inteiro", ErroAoDescontar(venda, 1, "55,50"), ""
    Conferir "total zerado pelo desconto", CalcularTotais(venda).Total, 0
End Sub

Private Function ErroAoDescontar(ByRef venda As VendaDoPdv, ByVal item As Long, ByVal texto As String) As String
    On Error GoTo Falha
    DarDesconto venda, item, LerDinheiro(texto)
    Exit Function
Falha:
    ErroAoDescontar = Err.Description
End Function

Private Sub TestarRemocao()
    Dim venda As VendaDoPdv

    IniciarVenda venda, 1
    Lancar venda, "1001", "1"
    Lancar venda, "1012", "1"
    Lancar venda, "1020", "1"
    RemoverItem venda, 2
    Conferir "remover deixa dois itens", venda.QuantidadeDeItens, 2
    Conferir "o seguinte sobe", venda.Itens(2).ProdutoCodigo, 1020
    Conferir "total sem o removido", CalcularTotais(venda).Total, 96.9
    RemoverItem venda, 2
    RemoverItem venda, 1
    Conferir "remover todos zera", CalcularTotais(venda).Total, 0
    Conferir "lança depois de esvaziar", TentarLancar(venda, "1001", "1"), ""
End Sub

' ---------- Pagamento

Private Sub TestarPagamento()
    Dim venda As VendaDoPdv

    IniciarVenda venda, 1
    ConferirRecusa "venda sem itens", ErroAoGravar(venda), "não tem itens"
    Lancar venda, "1020", "1"
    ConferirRecusa "sem pagamento", ErroAoGravar(venda), "Falta receber R$ 32,00"
    ConferirRecusa "pagamento zero", ErroAoPagar(venda, FORMA_DINHEIRO, 1, 0), "maior que zero"
    ConferirRecusa "débito acima da falta", ErroAoPagar(venda, FORMA_DEBITO, 1, 32.01), "Só dinheiro gera troco"
    ConferirRecusa "crédito acima da falta", ErroAoPagar(venda, FORMA_CREDITO, 1, 40), "Só dinheiro gera troco"
    ConferirRecusa "Pix acima da falta", ErroAoPagar(venda, FORMA_PIX, 1, 40), "Só dinheiro gera troco"
    ConferirRecusa "parcelas demais", ErroAoPagar(venda, FORMA_CREDITO, 13, 10), "parcelas"
    ConferirRecusa "forma que não existe", ErroAoPagar(venda, 9, 1, 10), "forma de pagamento"

    Conferir "crédito em três vezes", ErroAoPagar(venda, FORMA_CREDITO, 3, 20), ""
    Conferir "parcelas do crédito", venda.Pagamentos(1).Parcelas, 3
    Conferir "falta depois do crédito", CalcularTotais(venda).Falta, 12
    ConferirRecusa "não confirma com valor faltando", ErroAoGravar(venda), "Falta receber R$ 12,00"
    Conferir "nada gravado com valor faltando", LerValor("SELECT COUNT(*) FROM vendas"), 0
    Conferir "Pix no valor exato", ErroAoPagar(venda, FORMA_PIX, 5, 12), ""
    Conferir "Pix não tem parcelas", venda.Pagamentos(2).Parcelas, 1
    Conferir "sem dinheiro não há troco", CalcularTotais(venda).Troco, 0
    ConferirRecusa "venda já paga", ErroAoPagar(venda, FORMA_DINHEIRO, 1, 1), "já está paga"

    RetirarPagamento venda, 1
    Conferir "retirar deixa o outro", venda.Pagamentos(1).Forma, FORMA_PIX
    Conferir "falta depois de retirar", CalcularTotais(venda).Falta, 20
    Conferir "dinheiro com troco", ErroAoPagar(venda, FORMA_DINHEIRO, 1, 50), ""
    Conferir "troco do dinheiro", CalcularTotais(venda).Troco, 30
End Sub

Private Function ErroAoPagar(ByRef venda As VendaDoPdv, ByVal forma As Integer, ByVal parcelas As Integer, _
        ByVal valor As Currency) As String
    On Error GoTo Falha
    AdicionarPagamento venda, forma, parcelas, valor
    Exit Function
Falha:
    ErroAoPagar = Err.Description
End Function

Private Function ErroAoGravar(ByRef venda As VendaDoPdv) As String
    On Error GoTo Falha
    GravarVenda venda
    Exit Function
Falha:
    ErroAoGravar = Err.Description
End Function

Private Sub TestarCliente()
    Dim venda As VendaDoPdv

    IniciarVenda venda, 1
    ConferirRecusa "CPF inválido", ErroNoCliente(venda, "Ana", "529.982.247-24"), "CPF"
    Conferir "CPF é opcional", ErroNoCliente(venda, " ", ""), ""
    Conferir "nome vazio vira consumidor final", venda.ClienteNome, "Consumidor final"
    Conferir "CPF válido", ErroNoCliente(venda, "Ana", "529.982.247-25"), ""
    Conferir "CPF guardado sem pontuação", venda.ClienteCpf, "52998224725"
End Sub

Private Function ErroNoCliente(ByRef venda As VendaDoPdv, ByVal nome As String, ByVal cpf As String) As String
    On Error GoTo Falha
    DefinirCliente venda, nome, cpf
    Exit Function
Falha:
    ErroNoCliente = Err.Description
End Function

' ---------- Gravação

Private Sub TestarCancelamento()
    Dim venda As VendaDoPdv
    Dim antes As Long

    antes = SomaDoEstoque()
    IniciarVenda venda, 1
    Lancar venda, "1001", "2"
    AdicionarPagamento venda, FORMA_DINHEIRO, 1, 200
    EsvaziarVenda venda
    Conferir "cancelada fica sem itens", venda.QuantidadeDeItens, 0
    Conferir "cancelada fica sem pagamentos", venda.QuantidadeDePagamentos, 0
    Conferir "cancelar não altera o estoque", SomaDoEstoque(), antes
    ConferirNadaGravado "cancelar"
End Sub

' O estoque do segundo item acaba depois do lançamento: a venda e a baixa do primeiro já foram feitas na transação.
Private Sub TestarFalhaNoEstoque()
    Dim venda As VendaDoPdv

    MontarVendaPaga venda
    Executar "UPDATE produtos SET estoque = ? WHERE codigo = ?", 1, 1012
    ConferirRecusa "estoque acabou antes de confirmar", ErroAoGravar(venda), "Estoque insuficiente de Areia"
    ConferirNadaGravado "falha no estoque"
    Conferir "falha no estoque não baixa o primeiro item", EstoqueDe(1001), 18
    Conferir "falha no estoque não baixa o segundo item", EstoqueDe(1012), 1
    Executar "UPDATE produtos SET estoque = ? WHERE codigo = ?", 25, 1012
End Sub

' A última gravação falha: venda, itens e estoque já foram feitos na transação.
Private Sub TestarFalhaNoPagamento()
    Dim venda As VendaDoPdv
    Dim antes As Long

    antes = SomaDoEstoque()
    MontarVendaPaga venda
    Executar "ALTER TABLE pagamentos ADD COLUMN trava TEXT(1) NOT NULL"
    ConferirRecusa "falha ao gravar o pagamento", ErroAoGravar(venda), "obrigatório"
    Executar "ALTER TABLE pagamentos DROP COLUMN trava"
    ConferirNadaGravado "falha no pagamento"
    Conferir "falha no pagamento não baixa estoque", SomaDoEstoque(), antes
    Conferir "a mesma venda grava depois da falha", ErroAoGravar(venda), ""
    Conferir "e baixa o estoque uma vez", SomaDoEstoque(), antes - 4
End Sub

Private Sub MontarVendaPaga(ByRef venda As VendaDoPdv)
    IniciarVenda venda, 1
    Lancar venda, "1001", "1"
    Lancar venda, "1012", "3"
    AdicionarPagamento venda, FORMA_PIX, 1, CalcularTotais(venda).Total
End Sub

Private Sub ConferirNadaGravado(ByVal caso As String)
    Conferir caso & ": sem venda", LerValor("SELECT COUNT(*) FROM vendas"), 0
    Conferir caso & ": sem itens", LerValor("SELECT COUNT(*) FROM itens_venda"), 0
    Conferir caso & ": sem pagamentos", LerValor("SELECT COUNT(*) FROM pagamentos"), 0
End Sub

Private Function SomaDoEstoque() As Long
    SomaDoEstoque = LerValor("SELECT SUM(estoque) FROM produtos")
End Function

Private Function EstoqueDe(ByVal codigo As Long) As Long
    EstoqueDe = LerValor("SELECT estoque FROM produtos WHERE codigo = ?", codigo)
End Function

' A venda das propostas do PDV, do pagamento e do recibo.
Private Sub TestarExemploDaProposta()
    Dim venda As VendaDoPdv
    Dim totais As TotaisDaVenda
    Dim antes As ResumoDoDia
    Dim depois As ResumoDoDia
    Dim ultimas As ADODB.Recordset

    antes = LerResumo(Date)
    IniciarVenda venda, 1
    Lancar venda, "1001", "1"
    Lancar venda, "1012", "3"
    DarDesconto venda, 2, 5.5
    Lancar venda, "1020", "1"
    Lancar venda, "1033", "2"
    Lancar venda, "2000000010076", "2"
    AdicionarPagamento venda, FORMA_DEBITO, 1, 100
    Conferir "falta depois do débito", CalcularTotais(venda).Falta, 128.2
    AdicionarPagamento venda, FORMA_DINHEIRO, 1, 150

    totais = CalcularTotais(venda)
    Conferir "itens do exemplo", totais.Itens, 5
    Conferir "volumes do exemplo", totais.Volumes, 9
    Conferir "subtotal do exemplo", FormatarValor(totais.Subtotal), "233,70"
    Conferir "desconto do exemplo", FormatarValor(totais.Desconto), "5,50"
    Conferir "total do exemplo", FormatarMoeda(totais.Total), "R$ 228,20"
    Conferir "pago do exemplo", FormatarValor(totais.Pago), "250,00"
    Conferir "falta do exemplo", FormatarValor(totais.Falta), "0,00"
    Conferir "troco do exemplo", FormatarMoeda(totais.Troco), "R$ 21,80"

    Conferir "exemplo gravado", ErroAoGravar(venda), ""
    Conferir "situação gravada", LerValor("SELECT situacao FROM vendas WHERE id = ?", venda.Numero), VENDA_FINALIZADA
    Conferir "total gravado", LerValor("SELECT total FROM vendas WHERE id = ?", venda.Numero), 228.2
    Conferir "troco gravado", LerValor("SELECT troco FROM vendas WHERE id = ?", venda.Numero), 21.8
    Conferir "itens gravados", LerValor("SELECT COUNT(*) FROM itens_venda WHERE venda_id = ?", venda.Numero), 5
    Conferir "soma dos itens gravados", LerValor("SELECT SUM(total) FROM itens_venda WHERE venda_id = ?", venda.Numero), 228.2
    Conferir "pagamentos gravados", LerValor("SELECT SUM(valor) FROM pagamentos WHERE venda_id = ?", venda.Numero), 250
    Conferir "estoque do 1007 baixou dois", EstoqueDe(1007), 32
    Conferir "estoque do 1033 baixou dois", EstoqueDe(1033), 28

    depois = LerResumo(Date)
    Conferir "resumo do dia conta a venda", depois.Vendas, antes.Vendas + 1
    Conferir "resumo do dia soma a venda", depois.Total, antes.Total + 228.2
    Set ultimas = LerUltimasVendas(Date)
    Conferir "a venda abre a lista das últimas", ultimas!id, venda.Numero
    ultimas.Close

    ConferirRecibo venda
End Sub

Private Sub ConferirRecibo(ByRef venda As VendaDoPdv)
    Dim linhas() As String
    Dim i As Long

    venda.Numero = 129
    venda.FinalizadaEm = #12/27/2026 5:42:00 PM#
    linhas = Split(TextoDoRecibo(venda), vbCrLf)
    Conferir "recibo, aviso", linhas(1), "        RECIBO SEM VALOR FISCAL"
    Conferir "recibo, venda", linhas(3), "Venda 000129       27/12/2026  17:42"
    Conferir "recibo, caixa", linhas(4), "Caixa 01           Consumidor final"
    Conferir "recibo, produto sem acento", linhas(6), "1 Racao caes adultos 3 kg"
    Conferir "recibo, item com desconto", linhas(9), "     3 UN x 18,50  desc. 5,50      50,00"
    Conferir "recibo, total", linhas(19), "TOTAL                             228,20"
    Conferir "recibo, débito", linhas(20), "Cartao de debito                  100,00"
    Conferir "recibo, troco", linhas(22), "Troco                              21,80"

    Print #mArquivo, ""
    For i = 0 To UBound(linhas)
        Print #mArquivo, "        " & linhas(i)
        If Len(linhas(i)) > 40 Then Conferir "recibo, linha com até 40 colunas", Len(linhas(i)), 40
    Next i
End Sub

' Outra venda usa o número da tela antes da confirmação: a gravação pega o seguinte.
Private Sub TestarNumeroOcupado()
    Dim primeira As VendaDoPdv
    Dim segunda As VendaDoPdv
    Dim numero As Long

    MontarVendaPaga primeira
    MontarVendaPaga segunda
    numero = primeira.Numero
    Conferir "as duas mostram o mesmo número", segunda.Numero, numero
    Conferir "a primeira grava", ErroAoGravar(primeira), ""
    Conferir "a segunda grava", ErroAoGravar(segunda), ""
    Conferir "a primeira fica com o número", primeira.Numero, numero
    Conferir "a segunda pega o seguinte", segunda.Numero, numero + 1
End Sub

Private Sub ApagarBanco()
    FecharBanco
    If ArquivoExiste(CaminhoDoBanco()) Then Kill CaminhoDoBanco()
    If PastaExiste(PastaDoBanco()) Then RmDir PastaDoBanco()
End Sub
