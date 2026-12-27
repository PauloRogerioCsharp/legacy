Attribute VB_Name = "modConexao"
Option Explicit

' Conexão única com o banco, comandos com parâmetros e transação.
' O texto do SQL nunca recebe valor concatenado: cada "?" é preenchido, na ordem, por um argumento.

Private mConexao As ADODB.Connection
Private mEmTransacao As Boolean

Public Sub Conectar(ByVal caminho As String)
    Dim nova As ADODB.Connection
    Dim estado As String
    Dim descricao As String

    FecharBanco
    If Not ArquivoExiste(caminho) Then
        Err.Raise ERRO_LEGACY, "modConexao", "O banco de dados não foi encontrado:" & vbCrLf & caminho
    End If

    Set nova = New ADODB.Connection
    On Error GoTo Falha
    nova.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & caminho
    Set mConexao = nova
    Exit Sub

Falha:
    descricao = Err.Description
    If nova.Errors.Count > 0 Then estado = nova.Errors(0).SQLState
    Err.Raise ERRO_LEGACY, "modConexao", MensagemDoBanco(estado, descricao) & vbCrLf & vbCrLf & caminho
End Sub

Public Sub FecharBanco()
    If Not mConexao Is Nothing Then
        DesfazerTransacao
        If mConexao.State <> adStateClosed Then mConexao.Close
        Set mConexao = Nothing
    End If
End Sub

' ---------- Comandos

' Consulta desligada da conexão: pode ficar aberta sem prender registro no banco.
Public Function AbrirConsulta(ByVal sql As String, ParamArray valores() As Variant) As ADODB.Recordset
    Dim lista As Variant
    Dim dados As ADODB.Recordset

    lista = valores
    Set dados = New ADODB.Recordset
    dados.CursorLocation = adUseClient
    dados.Open NovoComando(sql, lista), , adOpenStatic, adLockReadOnly
    Set dados.ActiveConnection = Nothing
    Set AbrirConsulta = dados
End Function

' Devolve a quantidade de registros afetados.
Public Function Executar(ByVal sql As String, ParamArray valores() As Variant) As Long
    Dim lista As Variant
    Dim afetados As Long

    lista = valores
    NovoComando(sql, lista).Execute afetados, , adCmdText Or adExecuteNoRecords
    Executar = afetados
End Function

' Primeiro campo do primeiro registro, ou Null quando não há registro.
Public Function LerValor(ByVal sql As String, ParamArray valores() As Variant) As Variant
    Dim lista As Variant
    Dim dados As ADODB.Recordset

    lista = valores
    Set dados = NovoComando(sql, lista).Execute()
    If dados.EOF Then
        LerValor = Null
    Else
        LerValor = dados.Fields(0).Value
    End If
    dados.Close
End Function

' Código automático gerado pelo último INSERT desta conexão.
Public Function UltimoCodigo() As Long
    UltimoCodigo = LerValor("SELECT @@IDENTITY")
End Function

Public Function NuloSeVazio(ByVal texto As String) As Variant
    If Len(Trim$(texto)) = 0 Then
        NuloSeVazio = Null
    Else
        NuloSeVazio = Trim$(texto)
    End If
End Function

Private Function NovoComando(ByVal sql As String, ByVal valores As Variant) As ADODB.Command
    Dim comando As ADODB.Command
    Dim i As Long

    If mConexao Is Nothing Then Err.Raise ERRO_LEGACY, "modConexao", "O banco de dados não está aberto."

    Set comando = New ADODB.Command
    Set comando.ActiveConnection = mConexao
    comando.CommandType = adCmdText
    comando.CommandText = sql
    For i = LBound(valores) To UBound(valores)
        comando.Parameters.Append NovoParametro(comando, valores(i))
    Next i
    Set NovoComando = comando
End Function

Private Function NovoParametro(ByVal comando As ADODB.Command, ByVal valor As Variant) As ADODB.Parameter
    Dim tipo As ADODB.DataTypeEnum
    Dim tamanho As Long

    Select Case VarType(valor)
        Case vbNull
            tipo = adVarWChar
            tamanho = 1
        Case vbString
            tamanho = Len(valor)
            If tamanho = 0 Then tamanho = 1
            If tamanho > 255 Then tipo = adLongVarWChar Else tipo = adVarWChar
        Case vbByte, vbInteger, vbLong
            tipo = adInteger
        Case vbCurrency, vbDecimal
            tipo = adCurrency
        Case vbSingle, vbDouble
            tipo = adDouble
        Case vbDate
            tipo = adDate
        Case vbBoolean
            tipo = adBoolean
        Case Else
            Err.Raise ERRO_LEGACY, "modConexao", "Tipo de parâmetro não previsto: " & TypeName(valor)
    End Select

    Set NovoParametro = comando.CreateParameter(, tipo, adParamInput, tamanho, valor)
End Function

' ---------- Transação

Public Sub IniciarTransacao()
    If mConexao Is Nothing Then Err.Raise ERRO_LEGACY, "modConexao", "O banco de dados não está aberto."
    If mEmTransacao Then Err.Raise ERRO_LEGACY, "modConexao", "Já existe uma gravação em andamento."
    mConexao.BeginTrans
    mEmTransacao = True
End Sub

Public Sub ConfirmarTransacao()
    If Not mEmTransacao Then Err.Raise ERRO_LEGACY, "modConexao", "Não há gravação em andamento para confirmar."
    mConexao.CommitTrans
    mEmTransacao = False
End Sub

' Sem transação aberta não faz nada: pode ser chamada em qualquer tratamento de erro, antes de MostrarErro.
Public Sub DesfazerTransacao()
    If Not mEmTransacao Then Exit Sub
    mEmTransacao = False
    mConexao.RollbackTrans
End Sub

' ---------- Erro do banco

' Código do Jet (3022, 3045...) quando o erro informado veio mesmo desta conexão; senão, vazio.
Public Function EstadoDoErro(ByVal numero As Long) As String
    If mConexao Is Nothing Then Exit Function
    If mConexao.Errors.Count = 0 Then Exit Function
    If mConexao.Errors(0).Number = numero Then EstadoDoErro = mConexao.Errors(0).SQLState
End Function
