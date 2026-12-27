VERSION 5.00
Begin VB.Form frmRecibo 
   BackColor       =   &H00C8D0D4&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Recibo da venda"
   ClientHeight    =   8100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8100
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtRecibo 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7080
      Left            =   180
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   180
      Width           =   5640
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Imprimir"
      Height          =   480
      Left            =   1350
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   7440
      Width           =   2100
   End
   Begin VB.CommandButton cmdNova 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Nova venda (Enter)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   3570
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   7440
      Width           =   2250
   End
End
Attribute VB_Name = "frmRecibo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Recibo da venda na tela e na impressora. Não é documento fiscal.

Private mTexto As String
Private mNumero As Long
Private mNovaVenda As Boolean

' Devolve True quando o caixa pede uma nova venda.
Friend Function Mostrar(ByRef venda As VendaDoPdv, ByVal dono As Form) As Boolean
    mTexto = TextoDoRecibo(venda)
    mNumero = venda.Numero
    mNovaVenda = False
    Show vbModal, dono
    Mostrar = mNovaVenda
End Function

Private Sub Form_Load()
    Caption = "Recibo da venda " & FormatarNumeroDaVenda(mNumero)
    txtRecibo.Text = mTexto
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then Unload Me
End Sub

' O texto abre com o foco: Enter nele já pede a próxima venda.
Private Sub txtRecibo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then cmdNova_Click
End Sub

Private Sub cmdNova_Click()
    mNovaVenda = True
    Unload Me
End Sub

Private Sub cmdImprimir_Click()
    On Error GoTo Falha

    If Printers.Count = 0 Then Err.Raise ERRO_LEGACY, Name, "Nenhuma impressora está instalada no Windows."
    Screen.MousePointer = vbHourglass
    Imprimir
    Screen.MousePointer = vbDefault
    cmdNova.SetFocus
    Exit Sub

Falha:
    MostrarErro "imprimir o recibo"
    DescartarImpressao
End Sub

Private Sub Imprimir()
    Dim linha As Variant

    Printer.FontName = txtRecibo.FontName
    Printer.FontSize = txtRecibo.FontSize
    For Each linha In Split(mTexto, vbCrLf)
        If Printer.CurrentY + Printer.TextHeight(linha) > Printer.ScaleHeight Then Printer.NewPage
        Printer.Print linha
    Next linha
    Printer.EndDoc
End Sub

Private Sub DescartarImpressao()
    On Error Resume Next
    Printer.KillDoc
End Sub
