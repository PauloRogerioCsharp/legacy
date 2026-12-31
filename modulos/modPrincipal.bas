Attribute VB_Name = "modPrincipal"
Option Explicit

' Partida do sistema.

Public Const CAIXA_ATUAL As Integer = 1

Public Sub Main()
    On Error GoTo Falha

    If Not ArquivoExiste(CaminhoDoBanco()) Then
        If Not PodeCriarBanco() Then Exit Sub
        CriarBanco
    End If
    AbrirBanco

    frmPrincipal.Show
    Exit Sub

Falha:
    MostrarErro "iniciar o sistema"
    FecharBanco
End Sub

' Sem a pasta de dados é a primeira execução. Com a pasta e sem o arquivo, o banco sumiu: criar outro
' calado esconderia a perda dos dados, então o usuário decide.
Private Function PodeCriarBanco() As Boolean
    If Not PastaExiste(PastaDoBanco()) Then
        PodeCriarBanco = True
        Exit Function
    End If

    PodeCriarBanco = (MsgBox("O banco de dados não foi encontrado:" & vbCrLf & CaminhoDoBanco() & vbCrLf & vbCrLf & _
        "Se o sistema já estava em uso, responda Não e restaure o arquivo antes de abrir de novo." & vbCrLf & vbCrLf & _
        "Criar um banco novo, sem vendas nem fornecedores?", _
        vbExclamation + vbYesNo + vbDefaultButton2, App.Title) = vbYes)
End Function
