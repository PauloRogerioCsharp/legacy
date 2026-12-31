Attribute VB_Name = "modFornecedores"
Option Explicit

' Regras e dados do cadastro de fornecedores.

Public Const PESSOA_FISICA As String = "F"
Public Const PESSOA_JURIDICA As String = "J"
Public Const UFS As String = "AC,AL,AM,AP,BA,CE,DF,ES,GO,MA,MG,MS,MT,PA,PB,PE,PI,PR,RJ,RN,RO,RR,RS,SC,SE,SP,TO"

' Na ordem da lista "Por" da tela.
Public Enum BuscaDeFornecedor
    buscaRazaoSocial = 0
    buscaDocumento = 1
    buscaCidade = 2
End Enum

' Campo recusado pela validação, para a tela levar o foco até ele.
Public Enum CampoDoFornecedor
    campoNenhum
    campoDocumento
    campoRazaoSocial
    campoCep
    campoCidade
    campoUf
    campoPrazo
    campoPedidoMinimo
End Enum

' Documento e Cep vão sem pontuação. PrazoDias e PedidoMinimo são o texto da tela, e vazio vale zero.
Public Type Fornecedor
    Id As Long
    Ativo As Boolean
    Pessoa As String
    Documento As String
    RazaoSocial As String
    NomeFantasia As String
    InscricaoEstadual As String
    CadastradoEm As Date
    Cep As String
    Logradouro As String
    Numero As String
    Complemento As String
    Bairro As String
    Cidade As String
    Uf As String
    Contato As String
    Telefone As String
    Email As String
    Celular As String
    PrazoDias As String
    PedidoMinimo As String
    Observacoes As String
End Type

' ---------- Consulta

' Sem texto, traz todos.
Public Function ListarFornecedores(ByVal busca As BuscaDeFornecedor, ByVal texto As String, _
        ByVal comInativos As Boolean) As ADODB.Recordset
    Dim coluna As String

    Select Case busca
        Case buscaDocumento
            coluna = "documento"
            texto = LimparDocumento(texto)
        Case buscaCidade
            coluna = "cidade"
        Case Else
            coluna = "razao_social"
    End Select

    Set ListarFornecedores = AbrirConsulta("SELECT id, razao_social, cidade, uf, ativo FROM fornecedores " & _
        "WHERE " & coluna & " LIKE ? AND (ativo = ? OR ativo = ?) ORDER BY razao_social, id", _
        "%" & SemCuringas(Trim$(texto)) & "%", True, Not comInativos)
End Function

' O que o usuário digita é texto: %, _ e [ não podem valer como curinga do LIKE.
Private Function SemCuringas(ByVal texto As String) As String
    SemCuringas = Replace$(texto, "[", "[[]")
    SemCuringas = Replace$(SemCuringas, "%", "[%]")
    SemCuringas = Replace$(SemCuringas, "_", "[_]")
End Function

' 7 e 1 -> 7 fornecedores encontrados, 1 inativo
Public Function DescreverResultado(ByVal total As Long, ByVal inativos As Long) As String
    Select Case total
        Case 0
            DescreverResultado = "Nenhum fornecedor encontrado"
        Case 1
            DescreverResultado = "1 fornecedor encontrado"
        Case Else
            DescreverResultado = total & " fornecedores encontrados"
    End Select
    If inativos = 1 Then DescreverResultado = DescreverResultado & ", 1 inativo"
    If inativos > 1 Then DescreverResultado = DescreverResultado & ", " & inativos & " inativos"
End Function

' Devolve False quando o fornecedor não existe mais.
Public Function LerFornecedor(ByVal id As Long, ByRef ficha As Fornecedor) As Boolean
    Dim dados As ADODB.Recordset

    Set dados = AbrirConsulta("SELECT * FROM fornecedores WHERE id = ?", id)
    If Not dados.EOF Then
        ficha.Id = dados!id
        ficha.Ativo = dados!ativo
        ficha.Pessoa = dados!pessoa
        ficha.Documento = dados!documento
        ficha.RazaoSocial = dados!razao_social
        ficha.NomeFantasia = "" & dados!nome_fantasia
        ficha.InscricaoEstadual = "" & dados!inscricao_estadual
        ficha.CadastradoEm = dados!cadastrado_em
        ficha.Cep = "" & dados!cep
        ficha.Logradouro = "" & dados!logradouro
        ficha.Numero = "" & dados!numero
        ficha.Complemento = "" & dados!complemento
        ficha.Bairro = "" & dados!bairro
        ficha.Cidade = dados!cidade
        ficha.Uf = dados!uf
        ficha.Contato = "" & dados!contato
        ficha.Telefone = "" & dados!telefone
        ficha.Email = "" & dados!email
        ficha.Celular = "" & dados!celular
        ficha.PrazoDias = CStr(dados!prazo_dias)
        ficha.PedidoMinimo = FormatarValor(dados!pedido_minimo)
        ficha.Observacoes = "" & dados!observacoes
        LerFornecedor = True
    End If
    dados.Close
End Function

Public Function FornecedorNovo() As Fornecedor
    FornecedorNovo.Ativo = True
    FornecedorNovo.Pessoa = PESSOA_JURIDICA
    FornecedorNovo.CadastradoEm = Date
    FornecedorNovo.PrazoDias = "0"
    FornecedorNovo.PedidoMinimo = FormatarValor(0)
End Function

' 74000000 -> 74000-000; outro tamanho volta como veio.
Public Function FormatarCep(ByVal cep As String) As String
    FormatarCep = cep
    If LimparDocumento(cep) Like "########" Then
        FormatarCep = Format$(LimparDocumento(cep), "@@@@@-@@@")
    End If
End Function

' ---------- Validação

' Devolve a mensagem do primeiro erro, na ordem da tela, e o campo dele. Vazio: pode gravar.
Public Function ValidarFornecedor(ByRef ficha As Fornecedor, ByRef campo As CampoDoFornecedor) As String
    Dim prazo As Integer
    Dim valor As Currency

    campo = campoDocumento
    ValidarFornecedor = ErroNoDocumento(ficha)
    If Len(ValidarFornecedor) > 0 Then Exit Function

    If Len(Trim$(ficha.RazaoSocial)) = 0 Then
        campo = campoRazaoSocial
        ValidarFornecedor = "Informe a razão social."
    ElseIf Len(ficha.Cep) > 0 And Not ficha.Cep Like "########" Then
        campo = campoCep
        ValidarFornecedor = "O CEP deve ter 8 números."
    ElseIf Len(Trim$(ficha.Cidade)) = 0 Then
        campo = campoCidade
        ValidarFornecedor = "Informe a cidade."
    ElseIf Not UfValida(ficha.Uf) Then
        campo = campoUf
        ValidarFornecedor = "Escolha a UF."
    ElseIf Not LerPrazo(ficha.PrazoDias, prazo) Then
        campo = campoPrazo
        ValidarFornecedor = "O prazo deve ser um número inteiro de dias, de 0 a 999."
    ElseIf Not LerPedidoMinimo(ficha.PedidoMinimo, valor) Then
        campo = campoPedidoMinimo
        ValidarFornecedor = "O pedido mínimo deve ser um valor em reais, sem sinal negativo. Exemplo: 350,00."
    Else
        campo = campoNenhum
    End If
End Function

Private Function ErroNoDocumento(ByRef ficha As Fornecedor) As String
    Dim nome As String
    Dim valido As Boolean
    Dim outro As ADODB.Recordset

    If ficha.Pessoa = PESSOA_FISICA Then
        nome = "CPF"
        valido = CpfValido(ficha.Documento)
    Else
        nome = "CNPJ"
        valido = CnpjValido(ficha.Documento)
    End If

    If Len(ficha.Documento) = 0 Then
        ErroNoDocumento = "Informe o " & nome & "."
        Exit Function
    End If
    If Not valido Then
        ErroNoDocumento = "O " & nome & " não é válido. Confira os números digitados."
        Exit Function
    End If

    Set outro = AbrirConsulta("SELECT id, razao_social FROM fornecedores WHERE documento = ? AND id <> ?", _
        ficha.Documento, ficha.Id)
    If Not outro.EOF Then
        ErroNoDocumento = "Este " & nome & " já é do fornecedor " & outro!id & ", " & outro!razao_social & "."
    End If
    outro.Close
End Function

Private Function UfValida(ByVal uf As String) As Boolean
    UfValida = uf Like "[A-Z][A-Z]" And InStr("," & UFS & ",", "," & uf & ",") > 0
End Function

Private Function LerPrazo(ByVal texto As String, ByRef prazo As Integer) As Boolean
    texto = Trim$(texto)
    If Len(texto) > 3 Or texto Like "*[!0-9]*" Then Exit Function
    prazo = Val(texto)
    LerPrazo = True
End Function

Private Function LerPedidoMinimo(ByVal texto As String, ByRef valor As Currency) As Boolean
    valor = 0
    If Len(Trim$(texto)) = 0 Then
        LerPedidoMinimo = True
    ElseIf LerMoeda(texto, valor) Then
        LerPedidoMinimo = (valor >= 0)
    End If
End Function

' ---------- Gravação

' Inclui quando Id é zero e altera nos outros casos. Confere a ficha de novo: nada inválido chega ao banco.
Public Sub SalvarFornecedor(ByRef ficha As Fornecedor)
    Dim campo As CampoDoFornecedor
    Dim mensagem As String
    Dim prazo As Integer
    Dim valor As Currency

    mensagem = ValidarFornecedor(ficha, campo)
    If Len(mensagem) > 0 Then Err.Raise ERRO_LEGACY, "modFornecedores", mensagem
    LerPrazo ficha.PrazoDias, prazo
    LerPedidoMinimo ficha.PedidoMinimo, valor

    If ficha.Id = 0 Then
        ficha.CadastradoEm = Now
        Executar "INSERT INTO fornecedores (ativo, pessoa, documento, razao_social, nome_fantasia, " & _
            "inscricao_estadual, cep, logradouro, numero, complemento, bairro, cidade, uf, contato, telefone, " & _
            "email, celular, prazo_dias, pedido_minimo, observacoes, cadastrado_em) " & _
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", _
            ficha.Ativo, ficha.Pessoa, ficha.Documento, Trim$(ficha.RazaoSocial), NuloSeVazio(ficha.NomeFantasia), _
            NuloSeVazio(ficha.InscricaoEstadual), NuloSeVazio(ficha.Cep), NuloSeVazio(ficha.Logradouro), _
            NuloSeVazio(ficha.Numero), NuloSeVazio(ficha.Complemento), NuloSeVazio(ficha.Bairro), _
            Trim$(ficha.Cidade), ficha.Uf, NuloSeVazio(ficha.Contato), NuloSeVazio(ficha.Telefone), _
            NuloSeVazio(ficha.Email), NuloSeVazio(ficha.Celular), prazo, valor, NuloSeVazio(ficha.Observacoes), _
            ficha.CadastradoEm
        ficha.Id = UltimoCodigo()
    Else
        If Executar("UPDATE fornecedores SET ativo = ?, pessoa = ?, documento = ?, razao_social = ?, " & _
            "nome_fantasia = ?, inscricao_estadual = ?, cep = ?, logradouro = ?, numero = ?, complemento = ?, " & _
            "bairro = ?, cidade = ?, uf = ?, contato = ?, telefone = ?, email = ?, celular = ?, " & _
            "prazo_dias = ?, pedido_minimo = ?, observacoes = ? WHERE id = ?", _
            ficha.Ativo, ficha.Pessoa, ficha.Documento, Trim$(ficha.RazaoSocial), NuloSeVazio(ficha.NomeFantasia), _
            NuloSeVazio(ficha.InscricaoEstadual), NuloSeVazio(ficha.Cep), NuloSeVazio(ficha.Logradouro), _
            NuloSeVazio(ficha.Numero), NuloSeVazio(ficha.Complemento), NuloSeVazio(ficha.Bairro), _
            Trim$(ficha.Cidade), ficha.Uf, NuloSeVazio(ficha.Contato), NuloSeVazio(ficha.Telefone), _
            NuloSeVazio(ficha.Email), NuloSeVazio(ficha.Celular), prazo, valor, NuloSeVazio(ficha.Observacoes), _
            ficha.Id) = 0 Then
            Err.Raise ERRO_LEGACY, "modFornecedores", "O fornecedor " & ficha.Id & " não existe mais no cadastro."
        End If
    End If
End Sub

Public Sub ExcluirFornecedor(ByVal id As Long)
    Executar "DELETE FROM fornecedores WHERE id = ?", id
End Sub
