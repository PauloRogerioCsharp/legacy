Attribute VB_Name = "modErros"
Option Explicit

' Tratamento de erro comum. ERRO_LEGACY marca o erro cuja descrição já está pronta para o usuário.
' Uso, no tratamento de cada rotina de tela:
'   Falha:
'       DesfazerTransacao
'       MostrarErro "gravar o fornecedor"

Public Const ERRO_LEGACY As Long = vbObjectError + 1000

' Chame antes de qualquer outro "On Error": ele limparia o Err.
Public Sub MostrarErro(ByVal acao As String)
    Dim numero As Long
    Dim descricao As String

    numero = Err.Number
    descricao = Err.Description
    Screen.MousePointer = vbDefault
    MsgBox "Não foi possível " & acao & "." & vbCrLf & vbCrLf & MensagemDoErro(numero, descricao), _
        vbExclamation, App.Title
End Sub

Public Function MensagemDoErro(ByVal numero As Long, ByVal descricao As String) As String
    Dim estado As String

    If numero = ERRO_LEGACY Then
        MensagemDoErro = descricao
        Exit Function
    End If

    estado = EstadoDoErro(numero)
    If Len(estado) > 0 Then
        MensagemDoErro = MensagemDoBanco(estado, descricao)
        Exit Function
    End If

    Select Case numero
        Case 70, 75
            MensagemDoErro = "Sem permissão para gravar na pasta de dados, ou o arquivo está em uso:" & vbCrLf & PastaDoBanco()
        Case 61
            MensagemDoErro = "O disco está cheio."
        Case 429
            MensagemDoErro = "Falta um componente do Windows (ADO, ADOX ou Jet 4.0). Veja os requisitos no README."
        Case Else
            MensagemDoErro = descricao & " (erro " & numero & ")"
    End Select
End Function

' Traduz os códigos do Jet 4.0.
Public Function MensagemDoBanco(ByVal estado As String, ByVal descricao As String) As String
    Select Case estado
        Case "3022"
            MensagemDoBanco = "Já existe um registro com esses dados."
        Case "3200"
            MensagemDoBanco = "O registro está em uso por outros registros e não pode ser excluído."
        Case "3201"
            MensagemDoBanco = "O registro depende de outro que não existe."
        Case "3314"
            MensagemDoBanco = "Falta preencher um campo obrigatório."
        Case "3024", "3044"
            MensagemDoBanco = "O banco de dados não foi encontrado."
        Case "3006", "3045", "3051", "3196", "3356", "3704", "3734"
            MensagemDoBanco = "O banco de dados está bloqueado: outro programa o abriu com uso exclusivo, ou falta permissão no arquivo. " & _
                "Feche o outro programa e tente de novo."
        Case "3008", "3009", "3186", "3187", "3188", "3189", "3197", "3202", "3211", "3218", "3260"
            MensagemDoBanco = "O registro está sendo alterado por outro usuário. Tente de novo em instantes."
        Case "3027", "3073"
            MensagemDoBanco = "O banco de dados está aberto somente para leitura."
        Case "3049", "3343"
            MensagemDoBanco = "O arquivo não é um banco de dados válido ou está danificado. Restaure uma cópia."
        Case Else
            MensagemDoBanco = "Erro do banco de dados: " & descricao
    End Select
End Function
