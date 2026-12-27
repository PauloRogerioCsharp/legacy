Attribute VB_Name = "modVendas"
Option Explicit

' Regras e dados da venda no PDV, sem tela. Regra recusada sai como ERRO_LEGACY, com o motivo pronto para o usuário.

Public Const CLIENTE_PADRAO As String = "Consumidor final"
Public Const PARCELAS_MAXIMAS As Integer = 12

Private Const COLUNAS_DO_RECIBO As Long = 40

Public Type ProdutoDoPdv
    Codigo As Long
    Descricao As String
    Unidade As String
    Preco As Currency
    Estoque As Long
End Type

Public Type ItemDoPdv
    ProdutoCodigo As Long
    Descricao As String
    Unidade As String
    Quantidade As Long
    PrecoUnitario As Currency
    Desconto As Currency
End Type

Public Type PagamentoDoPdv
    Forma As Integer
    Parcelas As Integer
    Valor As Currency
End Type

' Itens e Pagamentos começam em 1 e só existem quando a quantidade é maior que zero.
Public Type VendaDoPdv
    Numero As Long
    Caixa As Integer
    AbertaEm As Date
    FinalizadaEm As Date
    ClienteNome As String
    ClienteCpf As String
    QuantidadeDeItens As Long
    Itens() As ItemDoPdv
    QuantidadeDePagamentos As Long
    Pagamentos() As PagamentoDoPdv
End Type

Public Type TotaisDaVenda
    Itens As Long
    Volumes As Long
    Subtotal As Currency
    Desconto As Currency
    Total As Currency
    Pago As Currency
    Falta As Currency
    Troco As Currency
End Type

Private Sub RecusarVenda(ByVal motivo As String)
    Err.Raise ERRO_LEGACY, "modVendas", motivo
End Sub

' ---------- Venda em andamento: fica na memória até GravarVenda

Public Sub IniciarVenda(ByRef venda As VendaDoPdv, ByVal caixa As Integer)
    Dim nova As VendaDoPdv

    nova.Numero = ProximoNumero()
    nova.Caixa = caixa
    nova.AbertaEm = Now
    nova.ClienteNome = CLIENTE_PADRAO
    venda = nova
End Sub

Public Sub EsvaziarVenda(ByRef venda As VendaDoPdv)
    venda.QuantidadeDeItens = 0
    Erase venda.Itens
    LimparPagamentos venda
End Sub

Public Sub DefinirCliente(ByRef venda As VendaDoPdv, ByVal nome As String, ByVal cpf As String)
    Dim limpo As String

    limpo = LimparDocumento(cpf)
    If Len(limpo) > 0 And Not CpfValido(limpo) Then RecusarVenda "O CPF não é válido. Corrija-o ou deixe em branco."
    venda.ClienteCpf = limpo
    venda.ClienteNome = Trim$(nome)
    If Len(venda.ClienteNome) = 0 Then venda.ClienteNome = CLIENTE_PADRAO
End Sub

Public Function LerQuantidade(ByVal texto As String) As Long
    Dim limpo As String

    limpo = Trim$(texto)
    If Len(limpo) = 0 Or Len(limpo) > 5 Or limpo Like "*[!0-9]*" Then
        RecusarVenda "Informe a quantidade em número inteiro, de 1 a 99999."
    End If
    ConferirQuantidade CLng(limpo)
    LerQuantidade = CLng(limpo)
End Function

Public Function LerDinheiro(ByVal texto As String) As Currency
    Dim valor As Currency

    If Not LerMoeda(texto, valor) Then RecusarVenda "Informe o valor em reais, como 10,50."
    LerDinheiro = valor
End Function

Private Sub ConferirQuantidade(ByVal quantidade As Long)
    If quantidade <= 0 Then RecusarVenda "A quantidade deve ser maior que zero."
End Sub

Public Sub LancarItem(ByRef venda As VendaDoPdv, ByRef produto As ProdutoDoPdv, ByVal quantidade As Long)
    Dim lancado As Long
    Dim i As Long

    ConferirQuantidade quantidade
    For i = 1 To venda.QuantidadeDeItens
        If venda.Itens(i).ProdutoCodigo = produto.Codigo Then lancado = lancado + venda.Itens(i).Quantidade
    Next i
    If quantidade > produto.Estoque - lancado Then
        RecusarVenda "Estoque insuficiente de " & produto.Descricao & ": há " & produto.Estoque & _
            IIf(lancado > 0, ", e " & lancado & " já nesta venda.", ".")
    End If

    venda.QuantidadeDeItens = venda.QuantidadeDeItens + 1
    ReDim Preserve venda.Itens(1 To venda.QuantidadeDeItens)
    With venda.Itens(venda.QuantidadeDeItens)
        .ProdutoCodigo = produto.Codigo
        .Descricao = produto.Descricao
        .Unidade = produto.Unidade
        .Quantidade = quantidade
        .PrecoUnitario = produto.Preco
    End With
End Sub

' O desconto é em reais, sobre o item inteiro, e substitui o anterior.
Public Sub DarDesconto(ByRef venda As VendaDoPdv, ByVal item As Long, ByVal desconto As Currency)
    ConferirItem venda, item
    If desconto < 0 Then RecusarVenda "O desconto não pode ser negativo."
    If desconto > BrutoDoItem(venda.Itens(item)) Then
        RecusarVenda "O desconto não pode passar do valor do item, " & FormatarMoeda(BrutoDoItem(venda.Itens(item))) & "."
    End If
    venda.Itens(item).Desconto = desconto
End Sub

Public Sub RemoverItem(ByRef venda As VendaDoPdv, ByVal item As Long)
    Dim i As Long

    ConferirItem venda, item
    For i = item To venda.QuantidadeDeItens - 1
        venda.Itens(i) = venda.Itens(i + 1)
    Next i
    venda.QuantidadeDeItens = venda.QuantidadeDeItens - 1
    If venda.QuantidadeDeItens = 0 Then
        Erase venda.Itens
    Else
        ReDim Preserve venda.Itens(1 To venda.QuantidadeDeItens)
    End If
End Sub

Private Sub ConferirItem(ByRef venda As VendaDoPdv, ByVal item As Long)
    If item < 1 Or item > venda.QuantidadeDeItens Then RecusarVenda "Selecione um item da venda."
End Sub

' ---------- Pagamento

Public Sub AdicionarPagamento(ByRef venda As VendaDoPdv, ByVal forma As Integer, ByVal parcelas As Integer, _
        ByVal valor As Currency)
    Dim falta As Currency

    If Len(NomeDaForma(forma)) = 0 Then RecusarVenda "Escolha a forma de pagamento."
    If valor <= 0 Then RecusarVenda "O valor do pagamento deve ser maior que zero."
    falta = CalcularTotais(venda).Falta
    If falta = 0 Then RecusarVenda "A venda já está paga. Confirme-a ou retire um pagamento."
    If forma <> FORMA_DINHEIRO And valor > falta Then
        RecusarVenda "Só dinheiro gera troco. Em " & NomeDaForma(forma) & ", informe até " & FormatarMoeda(falta) & "."
    End If
    If forma <> FORMA_CREDITO Then parcelas = 1
    If parcelas < 1 Or parcelas > PARCELAS_MAXIMAS Then RecusarVenda "O crédito vai de 1 a " & PARCELAS_MAXIMAS & " parcelas."

    venda.QuantidadeDePagamentos = venda.QuantidadeDePagamentos + 1
    ReDim Preserve venda.Pagamentos(1 To venda.QuantidadeDePagamentos)
    With venda.Pagamentos(venda.QuantidadeDePagamentos)
        .Forma = forma
        .Parcelas = parcelas
        .Valor = valor
    End With
End Sub

Public Sub RetirarPagamento(ByRef venda As VendaDoPdv, ByVal sequencia As Long)
    Dim i As Long

    If sequencia < 1 Or sequencia > venda.QuantidadeDePagamentos Then RecusarVenda "Selecione um pagamento."
    For i = sequencia To venda.QuantidadeDePagamentos - 1
        venda.Pagamentos(i) = venda.Pagamentos(i + 1)
    Next i
    venda.QuantidadeDePagamentos = venda.QuantidadeDePagamentos - 1
    If venda.QuantidadeDePagamentos = 0 Then
        Erase venda.Pagamentos
    Else
        ReDim Preserve venda.Pagamentos(1 To venda.QuantidadeDePagamentos)
    End If
End Sub

Public Sub LimparPagamentos(ByRef venda As VendaDoPdv)
    venda.QuantidadeDePagamentos = 0
    Erase venda.Pagamentos
End Sub

' Vazio quando a forma não existe.
Public Function NomeDaForma(ByVal forma As Integer) As String
    Select Case forma
        Case FORMA_DINHEIRO
            NomeDaForma = "Dinheiro"
        Case FORMA_DEBITO
            NomeDaForma = "Cartão de débito"
        Case FORMA_CREDITO
            NomeDaForma = "Cartão de crédito"
        Case FORMA_PIX
            NomeDaForma = "Pix"
    End Select
End Function

' ---------- Cálculo

Public Function BrutoDoItem(ByRef item As ItemDoPdv) As Currency
    BrutoDoItem = item.PrecoUnitario * item.Quantidade
End Function

Public Function TotalDoItem(ByRef item As ItemDoPdv) As Currency
    TotalDoItem = BrutoDoItem(item) - item.Desconto
End Function

Public Function CalcularTotais(ByRef venda As VendaDoPdv) As TotaisDaVenda
    Dim totais As TotaisDaVenda
    Dim i As Long

    totais.Itens = venda.QuantidadeDeItens
    For i = 1 To venda.QuantidadeDeItens
        totais.Volumes = totais.Volumes + venda.Itens(i).Quantidade
        totais.Subtotal = totais.Subtotal + BrutoDoItem(venda.Itens(i))
        totais.Desconto = totais.Desconto + venda.Itens(i).Desconto
    Next i
    totais.Total = totais.Subtotal - totais.Desconto

    For i = 1 To venda.QuantidadeDePagamentos
        totais.Pago = totais.Pago + venda.Pagamentos(i).Valor
    Next i
    If totais.Pago < totais.Total Then
        totais.Falta = totais.Total - totais.Pago
    Else
        totais.Troco = totais.Pago - totais.Total
    End If
    CalcularTotais = totais
End Function

' ---------- Produtos

' Pelo código ou pelo código de barras; só os ativos.
Public Function BuscarProduto(ByVal texto As String) As ProdutoDoPdv
    Dim limpo As String
    Dim codigo As Long
    Dim produto As ProdutoDoPdv
    Dim dados As ADODB.Recordset

    limpo = Trim$(texto)
    If Len(limpo) = 0 Then RecusarVenda "Informe o código do produto."
    If limpo Like "*[!0-9]*" Then RecusarVenda "Produto não encontrado: " & limpo & "."
    ' Com mais de nove dígitos só pode ser código de barras, e não caberia num Long.
    If Len(limpo) <= 9 Then codigo = CLng(limpo)

    Set dados = AbrirConsulta("SELECT codigo, descricao, unidade, preco, estoque FROM produtos " & _
        "WHERE ativo = ? AND (codigo = ? OR codigo_barras = ?)", True, codigo, limpo)
    If dados.EOF Then RecusarVenda "Produto não encontrado: " & limpo & "."
    produto.Codigo = dados!codigo
    produto.Descricao = dados!descricao
    produto.Unidade = dados!unidade
    produto.Preco = dados!preco
    produto.Estoque = dados!estoque
    dados.Close
    BuscarProduto = produto
End Function

' Produtos ativos com uma palavra da descrição, o código ou o código de barras começando pelo texto. Vazio traz todos.
Public Function LerProdutos(ByVal texto As String) As ADODB.Recordset
    Dim padrao As String

    padrao = PadraoDeBusca(Trim$(texto)) & "%"
    Set LerProdutos = AbrirConsulta("SELECT codigo, descricao, unidade, estoque, preco FROM produtos " & _
        "WHERE ativo = ? AND (descricao LIKE ? OR descricao LIKE ? OR (codigo & '') LIKE ? OR codigo_barras LIKE ?) " & _
        "ORDER BY codigo", True, padrao, "% " & padrao, padrao, padrao)
End Function

' O Jet distingue acento: cada letra acentuável vira uma lista, e "racao" acha "Ração". Os curingas digitados valem como texto.
Private Function PadraoDeBusca(ByVal texto As String) As String
    Dim letra As String
    Dim i As Long

    texto = LCase$(SemAcento(texto))
    For i = 1 To Len(texto)
        letra = Mid$(texto, i, 1)
        Select Case letra
            Case "a": letra = "[aáàâã]"
            Case "e": letra = "[eéê]"
            Case "i": letra = "[ií]"
            Case "o": letra = "[oóôõ]"
            Case "u": letra = "[uúü]"
            Case "c": letra = "[cç]"
            Case "%", "_", "[": letra = "[" & letra & "]"
        End Select
        PadraoDeBusca = PadraoDeBusca & letra
    Next i
End Function

Private Function SemAcento(ByVal texto As String) As String
    Const ACENTUADAS As String = "áàâãäéèêëíìîïóòôõöúùûüçñÁÀÂÃÄÉÈÊËÍÌÎÏÓÒÔÕÖÚÙÛÜÇÑ"
    Const SIMPLES As String = "aaaaaeeeeiiiiooooouuuucnAAAAAEEEEIIIIOOOOOUUUUCN"
    Dim posicao As Long
    Dim i As Long

    For i = 1 To Len(texto)
        posicao = InStr(1, ACENTUADAS, Mid$(texto, i, 1), vbBinaryCompare)
        If posicao > 0 Then Mid$(texto, i, 1) = Mid$(SIMPLES, posicao, 1)
    Next i
    SemAcento = texto
End Function

' ---------- Gravação

' O número é o da tela enquanto ninguém grava antes; por isso GravarVenda o confere de novo dentro da transação.
Private Function ProximoNumero() As Long
    Dim ultimo As Variant

    ultimo = LerValor("SELECT MAX(id) FROM vendas")
    If IsNull(ultimo) Then ProximoNumero = 1 Else ProximoNumero = ultimo + 1
End Function

' Venda, itens, pagamentos e baixa do estoque numa transação só. Número e hora só mudam na venda depois de confirmada.
Public Sub GravarVenda(ByRef venda As VendaDoPdv)
    Dim numero As Long
    Dim momento As Date
    Dim descricao As String

    ConferirPagamento venda

    On Error GoTo Falha
    momento = Now
    IniciarTransacao
    numero = ProximoNumero()
    IncluirVenda venda, numero, momento
    IncluirItens venda, numero
    IncluirPagamentos venda, numero
    ConfirmarTransacao

    venda.Numero = numero
    venda.FinalizadaEm = momento
    Exit Sub

Falha:
    descricao = MensagemDoErro(Err.Number, Err.Description)
    DesfazerTransacao
    RecusarVenda descricao
End Sub

Private Sub ConferirPagamento(ByRef venda As VendaDoPdv)
    Dim totais As TotaisDaVenda
    Dim dinheiro As Currency
    Dim i As Long

    If venda.QuantidadeDeItens = 0 Then RecusarVenda "A venda não tem itens."
    totais = CalcularTotais(venda)
    If totais.Falta > 0 Then RecusarVenda "Falta receber " & FormatarMoeda(totais.Falta) & "."
    For i = 1 To venda.QuantidadeDePagamentos
        If venda.Pagamentos(i).Forma = FORMA_DINHEIRO Then dinheiro = dinheiro + venda.Pagamentos(i).Valor
    Next i
    If totais.Troco > dinheiro Then RecusarVenda "Só dinheiro gera troco. Corrija os pagamentos."
End Sub

Private Sub IncluirVenda(ByRef venda As VendaDoPdv, ByVal numero As Long, ByVal momento As Date)
    Dim totais As TotaisDaVenda

    totais = CalcularTotais(venda)
    Executar "INSERT INTO vendas (id, situacao, caixa, aberta_em, finalizada_em, cliente_nome, cliente_cpf, " & _
        "subtotal, desconto, total, troco) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", _
        numero, VENDA_FINALIZADA, venda.Caixa, venda.AbertaEm, momento, NuloSeVazio(venda.ClienteNome), _
        NuloSeVazio(venda.ClienteCpf), totais.Subtotal, totais.Desconto, totais.Total, totais.Troco
End Sub

Private Sub IncluirItens(ByRef venda As VendaDoPdv, ByVal numero As Long)
    Dim i As Long

    For i = 1 To venda.QuantidadeDeItens
        With venda.Itens(i)
            Executar "INSERT INTO itens_venda (venda_id, item, produto_codigo, descricao, unidade, quantidade, " & _
                "preco_unitario, desconto, total) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)", _
                numero, i, .ProdutoCodigo, .Descricao, .Unidade, .Quantidade, .PrecoUnitario, .Desconto, _
                TotalDoItem(venda.Itens(i))
            ' A condição recusa o estoque que baixou depois do lançamento, em vez de deixá-lo negativo.
            If Executar("UPDATE produtos SET estoque = estoque - ? WHERE codigo = ? AND estoque >= ?", _
                .Quantidade, .ProdutoCodigo, .Quantidade) <> 1 Then
                RecusarVenda "Estoque insuficiente de " & .Descricao & "."
            End If
        End With
    Next i
End Sub

Private Sub IncluirPagamentos(ByRef venda As VendaDoPdv, ByVal numero As Long)
    Dim i As Long

    For i = 1 To venda.QuantidadeDePagamentos
        With venda.Pagamentos(i)
            Executar "INSERT INTO pagamentos (venda_id, sequencia, forma, parcelas, valor) VALUES (?, ?, ?, ?, ?)", _
                numero, i, .Forma, .Parcelas, .Valor
        End With
    Next i
End Sub

' ---------- Recibo

' Texto de 40 colunas, sem acento, igual na tela e na impressora. Não é documento fiscal.
Public Function TextoDoRecibo(ByRef venda As VendaDoPdv) As String
    Dim totais As TotaisDaVenda
    Dim separador As String
    Dim texto As String
    Dim detalhe As String
    Dim i As Long

    totais = CalcularTotais(venda)
    separador = String$(COLUNAS_DO_RECIBO, "-") & vbCrLf

    texto = Centralizar("LOJA DE DEMONSTRACAO") & Centralizar("RECIBO SEM VALOR FISCAL") & separador
    texto = texto & DuasColunas("Venda " & FormatarNumeroDaVenda(venda.Numero), _
        FormatarData(venda.FinalizadaEm) & "  " & FormatarHora(venda.FinalizadaEm))
    texto = texto & DuasColunas(FormatarCaixa(venda.Caixa), venda.ClienteNome)
    If Len(venda.ClienteCpf) > 0 Then texto = texto & DuasColunas("", "CPF " & FormatarDocumento(venda.ClienteCpf))
    texto = texto & separador

    For i = 1 To venda.QuantidadeDeItens
        With venda.Itens(i)
            texto = texto & Left$(i & " " & .Descricao, COLUNAS_DO_RECIBO) & vbCrLf
            detalhe = AlinharADireita(CStr(.Quantidade), 6) & " " & .Unidade & " x " & FormatarValor(.PrecoUnitario)
            If .Desconto > 0 Then detalhe = detalhe & "  desc. " & FormatarValor(.Desconto)
        End With
        texto = texto & LinhaDeValor(detalhe, TotalDoItem(venda.Itens(i)))
    Next i
    texto = texto & separador

    texto = texto & LinhaDeValor("Subtotal", totais.Subtotal) & LinhaDeValor("Desconto", totais.Desconto) & _
        LinhaDeValor("TOTAL", totais.Total)
    For i = 1 To venda.QuantidadeDePagamentos
        With venda.Pagamentos(i)
            detalhe = NomeDaForma(.Forma)
            If .Parcelas > 1 Then detalhe = detalhe & " " & .Parcelas & " x"
            texto = texto & LinhaDeValor(detalhe, .Valor)
        End With
    Next i
    texto = texto & LinhaDeValor("Troco", totais.Troco) & separador & Centralizar("Obrigado pela preferencia")
    TextoDoRecibo = SemAcento(texto)
End Function

Private Function Centralizar(ByVal texto As String) As String
    Centralizar = Space$(CLng((COLUNAS_DO_RECIBO - Len(texto)) / 2)) & texto & vbCrLf
End Function

Private Function DuasColunas(ByVal esquerda As String, ByVal direita As String) As String
    DuasColunas = Left$(esquerda & Space$(19), 19) & Left$(direita, COLUNAS_DO_RECIBO - 19) & vbCrLf
End Function

' O valor fecha a linha à direita; sem espaço para os dois, ele desce para a linha seguinte.
Private Function LinhaDeValor(ByVal rotulo As String, ByVal valor As Currency) As String
    Dim numero As String

    numero = FormatarValor(valor)
    If Len(rotulo) + 1 + Len(numero) > COLUNAS_DO_RECIBO Then
        LinhaDeValor = rotulo & vbCrLf & AlinharADireita(numero, COLUNAS_DO_RECIBO) & vbCrLf
    Else
        LinhaDeValor = rotulo & AlinharADireita(numero, COLUNAS_DO_RECIBO - Len(rotulo)) & vbCrLf
    End If
End Function

Private Function AlinharADireita(ByVal texto As String, ByVal colunas As Long) As String
    If Len(texto) >= colunas Then
        AlinharADireita = texto
    Else
        AlinharADireita = Space$(colunas - Len(texto)) & texto
    End If
End Function
