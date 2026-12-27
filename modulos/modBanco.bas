Attribute VB_Name = "modBanco"
Option Explicit

' Banco local dados\legacy.mdb: caminho, criação na primeira execução e abertura.

Private Const PROVEDOR As String = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source="
Private Const TABELAS As String = "fornecedores,produtos,vendas,itens_venda,pagamentos"

Public Const BANCO_RELATIVO As String = "dados\legacy.mdb"

' Situação da venda (vendas.situacao)
Public Const VENDA_ABERTA As String = "A"
Public Const VENDA_FINALIZADA As String = "F"
Public Const VENDA_CANCELADA As String = "C"

' Forma de pagamento (pagamentos.forma)
Public Const FORMA_DINHEIRO As Integer = 1
Public Const FORMA_DEBITO As Integer = 2
Public Const FORMA_CREDITO As Integer = 3
Public Const FORMA_PIX As Integer = 4

Public Function CaminhoDoBanco() As String
    CaminhoDoBanco = PastaDoSistema() & BANCO_RELATIVO
End Function

Public Function PastaDoBanco() As String
    PastaDoBanco = PastaDoSistema() & "dados"
End Function

Private Function PastaDoSistema() As String
    PastaDoSistema = App.Path
    If Right$(PastaDoSistema, 1) <> "\" Then PastaDoSistema = PastaDoSistema & "\"
End Function

Public Function ArquivoExiste(ByVal caminho As String) As Boolean
    On Error Resume Next
    ArquivoExiste = ((GetAttr(caminho) And vbDirectory) = 0)
    If Err.Number <> 0 Then ArquivoExiste = False
End Function

Public Function PastaExiste(ByVal caminho As String) As Boolean
    On Error Resume Next
    PastaExiste = ((GetAttr(caminho) And vbDirectory) <> 0)
    If Err.Number <> 0 Then PastaExiste = False
End Function

Public Sub AbrirBanco()
    Conectar CaminhoDoBanco()
    ConferirTabelas
End Sub

Private Sub ConferirTabelas()
    Dim tabela As Variant

    On Error GoTo Falha
    For Each tabela In Split(TABELAS, ",")
        LerValor "SELECT COUNT(*) FROM " & tabela
    Next tabela
    Exit Sub

Falha:
    FecharBanco
    Err.Raise ERRO_LEGACY, "modBanco", "O arquivo não tem as tabelas do sistema. Restaure uma cópia do banco:" & _
        vbCrLf & CaminhoDoBanco()
End Sub

' Cria num arquivo temporário e só no fim o renomeia: uma falha no meio não deixa um banco pela metade.
Public Sub CriarBanco()
    Dim temporario As String
    Dim pastaNova As Boolean
    Dim numero As Long
    Dim descricao As String

    If ArquivoExiste(CaminhoDoBanco()) Then
        Err.Raise ERRO_LEGACY, "modBanco", "O banco de dados já existe:" & vbCrLf & CaminhoDoBanco()
    End If
    temporario = PastaDoBanco() & "\legacy.tmp"

    On Error GoTo Falha
    If Not PastaExiste(PastaDoBanco()) Then
        MkDir PastaDoBanco()
        pastaNova = True
    End If
    If ArquivoExiste(temporario) Then Kill temporario

    CriarArquivo temporario
    Conectar temporario
    CriarTabelas
    IniciarTransacao
    IncluirProdutosDeExemplo
    ConfirmarTransacao
    FecharBanco

    Name temporario As CaminhoDoBanco()
    Exit Sub

Falha:
    numero = Err.Number
    descricao = MensagemDoErro(numero, Err.Description)
    LimparCriacao temporario, pastaNova
    Err.Raise ERRO_LEGACY, "modBanco", descricao
End Sub

Private Sub LimparCriacao(ByVal temporario As String, ByVal pastaNova As Boolean)
    On Error Resume Next
    FecharBanco
    Kill temporario
    If pastaNova Then RmDir PastaDoBanco()
End Sub

' ADOX por CreateObject: só é usado aqui, e o projeto fica sem mais uma referência a resolver.
Private Sub CriarArquivo(ByVal caminho As String)
    Dim catalogo As Object

    Set catalogo = CreateObject("ADOX.Catalog")
    catalogo.Create PROVEDOR & caminho & ";Jet OLEDB:Engine Type=5"
    catalogo.ActiveConnection.Close
    Set catalogo = Nothing
End Sub

Private Sub CriarTabelas()
    ' documento: só os caracteres, sem pontuação. pessoa: F ou J.
    Executar "CREATE TABLE fornecedores (" & _
        "id COUNTER CONSTRAINT pk_fornecedores PRIMARY KEY, " & _
        "ativo YESNO NOT NULL, " & _
        "pessoa TEXT(1) NOT NULL, " & _
        "documento TEXT(14) NOT NULL, " & _
        "razao_social TEXT(100) NOT NULL, " & _
        "nome_fantasia TEXT(100), " & _
        "inscricao_estadual TEXT(20), " & _
        "cadastrado_em DATETIME NOT NULL, " & _
        "cep TEXT(8), " & _
        "logradouro TEXT(100), " & _
        "numero TEXT(10), " & _
        "complemento TEXT(50), " & _
        "bairro TEXT(60), " & _
        "cidade TEXT(60) NOT NULL, " & _
        "uf TEXT(2) NOT NULL, " & _
        "contato TEXT(60), " & _
        "telefone TEXT(20), " & _
        "email TEXT(100), " & _
        "celular TEXT(20), " & _
        "prazo_dias SHORT DEFAULT 0 NOT NULL, " & _
        "pedido_minimo CURRENCY DEFAULT 0 NOT NULL, " & _
        "observacoes MEMO)"
    Executar "CREATE UNIQUE INDEX ux_fornecedores_documento ON fornecedores (documento)"
    Executar "CREATE INDEX ix_fornecedores_razao ON fornecedores (razao_social)"

    Executar "CREATE TABLE produtos (" & _
        "codigo LONG CONSTRAINT pk_produtos PRIMARY KEY, " & _
        "codigo_barras TEXT(14), " & _
        "descricao TEXT(100) NOT NULL, " & _
        "unidade TEXT(3) NOT NULL, " & _
        "preco CURRENCY NOT NULL, " & _
        "estoque LONG DEFAULT 0 NOT NULL, " & _
        "ativo YESNO NOT NULL)"
    Executar "CREATE UNIQUE INDEX ux_produtos_barras ON produtos (codigo_barras)"
    Executar "CREATE INDEX ix_produtos_descricao ON produtos (descricao)"

    Executar "CREATE TABLE vendas (" & _
        "id COUNTER CONSTRAINT pk_vendas PRIMARY KEY, " & _
        "situacao TEXT(1) NOT NULL, " & _
        "caixa SHORT NOT NULL, " & _
        "aberta_em DATETIME NOT NULL, " & _
        "finalizada_em DATETIME, " & _
        "cliente_nome TEXT(100), " & _
        "cliente_cpf TEXT(11), " & _
        "subtotal CURRENCY DEFAULT 0 NOT NULL, " & _
        "desconto CURRENCY DEFAULT 0 NOT NULL, " & _
        "total CURRENCY DEFAULT 0 NOT NULL, " & _
        "troco CURRENCY DEFAULT 0 NOT NULL)"
    Executar "CREATE INDEX ix_vendas_finalizada ON vendas (finalizada_em, situacao)"

    ' descricao, unidade e preco_unitario são os do momento da venda.
    Executar "CREATE TABLE itens_venda (" & _
        "venda_id LONG NOT NULL, " & _
        "item SHORT NOT NULL, " & _
        "produto_codigo LONG NOT NULL, " & _
        "descricao TEXT(100) NOT NULL, " & _
        "unidade TEXT(3) NOT NULL, " & _
        "quantidade LONG NOT NULL, " & _
        "preco_unitario CURRENCY NOT NULL, " & _
        "desconto CURRENCY DEFAULT 0 NOT NULL, " & _
        "total CURRENCY NOT NULL, " & _
        "CONSTRAINT pk_itens_venda PRIMARY KEY (venda_id, item), " & _
        "CONSTRAINT fk_itens_venda FOREIGN KEY (venda_id) REFERENCES vendas (id), " & _
        "CONSTRAINT fk_itens_produto FOREIGN KEY (produto_codigo) REFERENCES produtos (codigo))"

    Executar "CREATE TABLE pagamentos (" & _
        "venda_id LONG NOT NULL, " & _
        "sequencia SHORT NOT NULL, " & _
        "forma SHORT NOT NULL, " & _
        "parcelas SHORT DEFAULT 1 NOT NULL, " & _
        "valor CURRENCY NOT NULL, " & _
        "CONSTRAINT pk_pagamentos PRIMARY KEY (venda_id, sequencia), " & _
        "CONSTRAINT fk_pagamentos_venda FOREIGN KEY (venda_id) REFERENCES vendas (id))"
End Sub

' Produtos fictícios das propostas do PDV e da busca; o código de barras usa o prefixo 2, de uso interno.
Private Sub IncluirProdutosDeExemplo()
    IncluirProduto 1001, "2000000010014", "Ração cães adultos 3 kg", "UN", 64.9, 18
    IncluirProduto 1002, "2000000010021", "Ração cães filhotes 3 kg", "UN", 69.9, 11
    IncluirProduto 1003, "2000000010038", "Ração gatos castrados 1,5 kg", "UN", 48.5, 22
    IncluirProduto 1004, "2000000010045", "Ração para peixes 50 g", "UN", 12.9, 40
    IncluirProduto 1007, "2000000010076", "Shampoo neutro cães e gatos 500 ml", "UN", 24.9, 34
    IncluirProduto 1012, "2000000010120", "Areia higiênica 4 kg", "UN", 18.5, 25
    IncluirProduto 1019, "2000000010199", "Raspadeira de pelos", "UN", 27, 0
    IncluirProduto 1020, "2000000010205", "Coleira ajustável média", "UN", 32, 12
    IncluirProduto 1033, "2000000010335", "Petisco dental pacote", "PC", 15.75, 30
End Sub

Private Sub IncluirProduto(ByVal codigo As Long, ByVal barras As String, ByVal descricao As String, _
        ByVal unidade As String, ByVal preco As Currency, ByVal estoque As Long)
    Executar "INSERT INTO produtos (codigo, codigo_barras, descricao, unidade, preco, estoque, ativo) " & _
        "VALUES (?, ?, ?, ?, ?, ?, ?)", codigo, barras, descricao, unidade, preco, estoque, True
End Sub
