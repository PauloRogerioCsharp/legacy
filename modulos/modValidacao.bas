Attribute VB_Name = "modValidacao"
Option Explicit

' CPF e CNPJ pelos dígitos verificadores. Aceitam o documento com ou sem pontuação.

' Tira só a pontuação: outro caractere fica e faz a validação recusar.
Public Function LimparDocumento(ByVal documento As String) As String
    Dim marca As Variant

    LimparDocumento = UCase$(documento)
    For Each marca In Array(".", "-", "/", " ")
        LimparDocumento = Replace$(LimparDocumento, marca, "")
    Next marca
End Function

Public Function CpfValido(ByVal documento As String) As Boolean
    Dim cpf As String

    cpf = LimparDocumento(documento)
    If Not cpf Like String$(11, "#") Then Exit Function
    If cpf = String$(11, Left$(cpf, 1)) Then Exit Function

    If DigitoVerificador(Left$(cpf, 9), 11) <> Mid$(cpf, 10, 1) Then Exit Function
    CpfValido = (DigitoVerificador(Left$(cpf, 10), 11) = Right$(cpf, 1))
End Function

' Aceita também o CNPJ alfanumérico (letras nas 12 primeiras posições), emitido desde julho de 2026.
Public Function CnpjValido(ByVal documento As String) As Boolean
    Dim cnpj As String

    cnpj = LimparDocumento(documento)
    If Len(cnpj) <> 14 Then Exit Function
    If Left$(cnpj, 12) Like "*[!0-9A-Z]*" Then Exit Function
    If Not Right$(cnpj, 2) Like "##" Then Exit Function
    If cnpj = String$(14, Left$(cnpj, 1)) Then Exit Function

    If DigitoVerificador(Left$(cnpj, 12), 9) <> Mid$(cnpj, 13, 1) Then Exit Function
    CnpjValido = (DigitoVerificador(Left$(cnpj, 13), 9) = Right$(cnpj, 1))
End Function

' Módulo 11, com os pesos crescendo da direita para a esquerda, de 2 até pesoMaximo, e recomeçando.
' O valor de cada caractere é o código ASCII menos 48: 0 a 9 valem 0 a 9, e A vale 17.
Private Function DigitoVerificador(ByVal corpo As String, ByVal pesoMaximo As Integer) As String
    Dim soma As Long
    Dim peso As Integer
    Dim resto As Integer
    Dim i As Integer

    peso = 2
    For i = Len(corpo) To 1 Step -1
        soma = soma + (Asc(Mid$(corpo, i, 1)) - 48) * peso
        peso = peso + 1
        If peso > pesoMaximo Then peso = 2
    Next i

    resto = soma Mod 11
    If resto < 2 Then
        DigitoVerificador = "0"
    Else
        DigitoVerificador = CStr(11 - resto)
    End If
End Function
