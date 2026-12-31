Attribute VB_Name = "modFormatos"
Option Explicit

' Formatos brasileiros, iguais em qualquer configuração regional do Windows.

' 1486.3 -> 1.486,30
Public Function FormatarValor(ByVal valor As Currency) As String
    Dim digitos As String
    Dim inteiro As String
    Dim resultado As String

    digitos = Format$(Abs(valor) * 100, "000")
    inteiro = Left$(digitos, Len(digitos) - 2)
    resultado = "," & Right$(digitos, 2)
    Do While Len(inteiro) > 3
        resultado = "." & Right$(inteiro, 3) & resultado
        inteiro = Left$(inteiro, Len(inteiro) - 3)
    Loop
    resultado = inteiro & resultado
    If valor < 0 And digitos <> "000" Then resultado = "-" & resultado
    FormatarValor = resultado
End Function

' 1486.3 -> R$ 1.486,30
Public Function FormatarMoeda(ByVal valor As Currency) As String
    FormatarMoeda = "R$ " & FormatarValor(valor)
End Function

' Lê o valor digitado: 1.486,30, 1486,30, 1486.30 e R$ 1.486,30. Devolve False se não for um valor
' com até duas casas.
Public Function LerMoeda(ByVal texto As String, ByRef valor As Currency) As Boolean
    Dim limpo As String
    Dim partes() As String
    Dim negativo As Boolean

    limpo = Replace$(Replace$(texto, "R$", ""), " ", "")
    If Left$(limpo, 1) = "-" Then
        negativo = True
        limpo = Mid$(limpo, 2)
    End If

    ' Um ponto só, seguido de uma ou duas casas, é a vírgula de quem digita pelo teclado numérico.
    If InStr(limpo, ",") = 0 Then
        If limpo Like "*#.#" Or limpo Like "*#.##" Then
            If InStr(limpo, ".") = InStrRev(limpo, ".") Then limpo = Replace$(limpo, ".", ",")
        End If
    End If

    partes = Split(limpo, ",")
    If UBound(partes) < 0 Or UBound(partes) > 1 Then Exit Function
    If Not MilharValido(partes(0)) Then Exit Function
    limpo = Replace$(partes(0), ".", "")
    If Len(limpo) > 12 Then Exit Function
    If UBound(partes) = 1 Then
        If Not (partes(1) Like "#" Or partes(1) Like "##") Then Exit Function
        limpo = limpo & "." & partes(1)
    End If

    ' Val lê sempre com ponto decimal, seja qual for a configuração regional.
    valor = CCur(Val(limpo))
    If negativo Then valor = -valor
    LerMoeda = True
End Function

' Só dígitos, ou grupos de três separados por ponto.
Private Function MilharValido(ByVal texto As String) As Boolean
    Dim grupos() As String
    Dim i As Long

    If Len(texto) = 0 Then Exit Function
    grupos = Split(texto, ".")
    For i = 0 To UBound(grupos)
        If Len(grupos(i)) = 0 Or grupos(i) Like "*[!0-9]*" Then Exit Function
        If i > 0 And Len(grupos(i)) <> 3 Then Exit Function
        If i = 0 And UBound(grupos) > 0 And Len(grupos(i)) > 3 Then Exit Function
    Next i
    MilharValido = True
End Function

Public Function FormatarData(ByVal momento As Date) As String
    FormatarData = Format$(momento, "dd\/mm\/yyyy")
End Function

Public Function FormatarHora(ByVal momento As Date) As String
    FormatarHora = Format$(momento, "hh\:nn")
End Function

' 129 -> 000129
Public Function FormatarNumeroDaVenda(ByVal numero As Long) As String
    FormatarNumeroDaVenda = Format$(numero, "000000")
End Function

' 1 -> Caixa 01
Public Function FormatarCaixa(ByVal caixa As Integer) As String
    FormatarCaixa = "Caixa " & Format$(caixa, "00")
End Function

' CPF ou CNPJ com a pontuação; outro tamanho volta como veio.
Public Function FormatarDocumento(ByVal documento As String) As String
    Dim limpo As String

    limpo = LimparDocumento(documento)
    Select Case Len(limpo)
        Case 11
            FormatarDocumento = Left$(limpo, 3) & "." & Mid$(limpo, 4, 3) & "." & Mid$(limpo, 7, 3) & "-" & Right$(limpo, 2)
        Case 14
            FormatarDocumento = Left$(limpo, 2) & "." & Mid$(limpo, 3, 3) & "." & Mid$(limpo, 6, 3) & "/" & _
                Mid$(limpo, 9, 4) & "-" & Right$(limpo, 2)
        Case Else
            FormatarDocumento = documento
    End Select
End Function
