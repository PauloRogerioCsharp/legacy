VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPagamento 
   BackColor       =   &H00C8D0D4&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Finalizar venda"
   ClientHeight    =   7050
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8400
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   8400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picTotal 
      BackColor       =   &H00172A0B&
      BorderStyle     =   0   'None
      Height          =   1080
      Left            =   0
      ScaleHeight     =   1080
      ScaleWidth      =   8400
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   8400
      Begin VB.Label lblTotalRot 
         BackStyle       =   0   'Transparent
         Caption         =   "TOTAL A PAGAR"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00B5E09F&
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   375
         Width           =   3000
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   "R$ 0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0093FF5D&
         Height          =   675
         Left            =   3300
         TabIndex        =   2
         Top             =   180
         Width           =   4830
      End
   End
   Begin VB.Frame fraForma 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Forma de pagamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H005F3A1F&
      Height          =   2145
      Left            =   150
      TabIndex        =   3
      Top             =   1200
      Width           =   3015
      Begin VB.OptionButton optForma 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&1 Dinheiro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   210
         TabIndex        =   4
         Top             =   360
         Value           =   -1  'True
         Width           =   2550
      End
      Begin VB.OptionButton optForma 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&2 Cartão de débito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   210
         TabIndex        =   5
         Top             =   780
         Width           =   2550
      End
      Begin VB.OptionButton optForma 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&3 Cartão de crédito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   210
         TabIndex        =   6
         Top             =   1200
         Width           =   2550
      End
      Begin VB.OptionButton optForma 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&4 Pix"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   210
         TabIndex        =   7
         Top             =   1620
         Width           =   2550
      End
   End
   Begin VB.Frame fraValor 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Valor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H005F3A1F&
      Height          =   2145
      Left            =   3270
      TabIndex        =   8
      Top             =   1200
      Width           =   4980
      Begin VB.Label lblValor 
         BackStyle       =   0   'Transparent
         Caption         =   "Valor recebido R$:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   210
         TabIndex        =   9
         Top             =   360
         Width           =   1650
      End
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E6FBFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   1950
         MaxLength       =   15
         TabIndex        =   10
         Text            =   ""
         Top             =   300
         Width           =   2820
      End
      Begin VB.Label lblParcelas 
         BackStyle       =   0   'Transparent
         Caption         =   "Parcelas:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   210
         TabIndex        =   11
         Top             =   975
         Width           =   1650
      End
      Begin VB.ComboBox cboParcelas 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1950
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   975
         Width           =   2820
      End
      Begin VB.CommandButton cmdAdicionar 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&Adicionar pagamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1950
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   1470
         Width           =   2820
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdPagamentos 
      _ExtentX        =   14287
      _ExtentY        =   2646
      _Version        =   393216
      AllowUserResizing=   0
      BackColorBkg    =   8421504
      BackColorFixed  =   13160660
      Cols            =   3
      FixedCols       =   0
      FocusRect       =   0
      FormatString    =   "<Forma                                                                              |^       Parcelas        |>                                   Valor"
      Height          =   1500
      HighLight       =   1
      Left            =   150
      RowHeightMin    =   300
      Rows            =   1
      ScrollBars      =   2  'Vertical
      SelectionMode   =   1
      TabIndex        =   14
      Top             =   3450
      Width           =   8100
   End
   Begin VB.CommandButton cmdRetirar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Retirar pagamento"
      Height          =   420
      Left            =   150
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   5040
      Width           =   2250
   End
   Begin VB.Label lblPagoRot 
      BackStyle       =   0   'Transparent
      Caption         =   "Pago"
      Height          =   255
      Left            =   3960
      TabIndex        =   16
      Top             =   5130
      Width           =   900
   End
   Begin VB.Label lblPago 
      Alignment       =   1  'Right Justify
      BackStyle       =   0   'Transparent
      Caption         =   "0,00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4590
      TabIndex        =   17
      Top             =   5130
      Width           =   1200
   End
   Begin VB.Label lblFaltaRot 
      BackStyle       =   0   'Transparent
      Caption         =   "Falta"
      Height          =   255
      Left            =   6375
      TabIndex        =   18
      Top             =   5130
      Width           =   600
   End
   Begin VB.Label lblFalta 
      Alignment       =   1  'Right Justify
      BackStyle       =   0   'Transparent
      Caption         =   "0,00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6990
      TabIndex        =   19
      Top             =   5130
      Width           =   1200
   End
   Begin VB.PictureBox picTroco 
      BackColor       =   &H00FFFFFF&
      Height          =   690
      Left            =   150
      ScaleHeight     =   630
      ScaleWidth      =   8040
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   5550
      Width           =   8100
      Begin VB.Label lblTrocoRot 
         BackStyle       =   0   'Transparent
         Caption         =   "TROCO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   210
         TabIndex        =   21
         Top             =   210
         Width           =   1500
      End
      Begin VB.Label lblTroco 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   "R$ 0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H003C6E1B&
         Height          =   420
         Left            =   4500
         TabIndex        =   22
         Top             =   120
         Width           =   3330
      End
   End
   Begin VB.CommandButton cmdConfirmar 
      BackColor       =   &H00C8E6BF&
      Caption         =   "&Confirmar (F10)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   4170
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   6390
      Width           =   2550
   End
   Begin VB.CommandButton cmdVoltar 
      BackColor       =   &H00C8D0D4&
      Cancel          =   -1  'True
      Caption         =   "Voltar"
      Height          =   510
      Left            =   6840
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   6390
      Width           =   1410
   End
End
Attribute VB_Name = "frmPagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Pagamento da venda em uma ou mais formas. É só registro: não fala com máquina de cartão nem com banco.

Private mVenda As VendaDoPdv
Private mConfirmada As Boolean

' Trabalha numa cópia: a venda do PDV só muda depois de gravada. Devolve False quando o caixa volta sem confirmar.
Friend Function Receber(ByRef venda As VendaDoPdv, ByVal dono As Form) As Boolean
    mVenda = venda
    LimparPagamentos mVenda
    mConfirmada = False
    Show vbModal, dono
    If mConfirmada Then venda = mVenda
    Receber = mConfirmada
End Function

Private Sub Form_Load()
    Dim i As Integer

    Caption = "Finalizar venda " & FormatarNumeroDaVenda(mVenda.Numero)
    grdPagamentos.ColWidth(0) = 4065
    grdPagamentos.ColWidth(1) = 1500
    grdPagamentos.ColWidth(2) = 2130
    For i = 1 To PARCELAS_MAXIMAS
        cboParcelas.AddItem i & " x"
    Next i
    cboParcelas.ListIndex = 0
    MostrarPagamentos
End Sub

Private Sub Form_Activate()
    txtValor.SetFocus
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mConfirmada Or mVenda.QuantidadeDePagamentos = 0 Then Exit Sub
    If MsgBox("Voltar à venda e descartar os pagamentos informados?", _
        vbQuestion + vbYesNo + vbDefaultButton2, App.Title) = vbNo Then Cancel = True
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode <> vbKeyF10 Or Shift <> 0 Then Exit Sub
    KeyCode = 0
    cmdConfirmar_Click
End Sub

Private Sub optForma_Click(Index As Integer)
    cboParcelas.Enabled = (Index = FORMA_CREDITO)
    If Index <> FORMA_CREDITO And cboParcelas.ListCount > 0 Then cboParcelas.ListIndex = 0
End Sub

Private Function FormaEscolhida() As Integer
    Dim i As Integer

    For i = FORMA_DINHEIRO To FORMA_PIX
        If optForma(i).Value Then FormaEscolhida = i
    Next i
End Function

Private Sub cmdAdicionar_Click()
    On Error GoTo Falha

    AdicionarPagamento mVenda, FormaEscolhida(), cboParcelas.ListIndex + 1, LerDinheiro(txtValor.Text)
    MostrarPagamentos
    If CalcularTotais(mVenda).Falta > 0 Then
        txtValor.SetFocus
    Else
        cmdConfirmar.SetFocus
    End If
    Exit Sub

Falha:
    MostrarErro "adicionar o pagamento"
    txtValor.SetFocus
    SelecionarValor
End Sub

Private Sub cmdRetirar_Click()
    If mVenda.QuantidadeDePagamentos = 0 Then Exit Sub
    RetirarPagamento mVenda, grdPagamentos.Row
    MostrarPagamentos
    txtValor.SetFocus
End Sub

Private Sub cmdConfirmar_Click()
    On Error GoTo Falha

    Screen.MousePointer = vbHourglass
    GravarVenda mVenda
    Screen.MousePointer = vbDefault
    mConfirmada = True
    Unload Me
    Exit Sub

Falha:
    MostrarErro "confirmar a venda"
End Sub

Private Sub cmdVoltar_Click()
    Unload Me
End Sub

Private Sub MostrarPagamentos()
    Dim totais As TotaisDaVenda
    Dim i As Long

    grdPagamentos.Rows = 1
    For i = 1 To mVenda.QuantidadeDePagamentos
        With mVenda.Pagamentos(i)
            grdPagamentos.AddItem NomeDaForma(.Forma) & vbTab & IIf(.Forma = FORMA_DINHEIRO Or .Forma = FORMA_PIX, "-", .Parcelas & " x") & _
                vbTab & FormatarValor(.Valor)
        End With
    Next i
    If grdPagamentos.Rows > 1 Then
        grdPagamentos.Row = grdPagamentos.Rows - 1
        grdPagamentos.Col = 0
        grdPagamentos.ColSel = grdPagamentos.Cols - 1
        If Not grdPagamentos.RowIsVisible(grdPagamentos.Row) Then grdPagamentos.TopRow = grdPagamentos.Row
    End If
    ' Sem linhas a seleção cairia no cabeçalho.
    grdPagamentos.HighLight = IIf(grdPagamentos.Rows > 1, flexHighlightAlways, flexHighlightNever)

    totais = CalcularTotais(mVenda)
    lblTotal.Caption = FormatarMoeda(totais.Total)
    lblPago.Caption = FormatarValor(totais.Pago)
    lblFalta.Caption = FormatarValor(totais.Falta)
    lblTroco.Caption = FormatarMoeda(totais.Troco)
    ' Sugere o que falta: na maioria das vendas basta teclar Enter.
    txtValor.Text = FormatarValor(totais.Falta)
End Sub

Private Sub txtValor_GotFocus()
    SelecionarValor
End Sub

Private Sub SelecionarValor()
    txtValor.SelStart = 0
    txtValor.SelLength = Len(txtValor.Text)
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
    If KeyAscii <> vbKeyReturn Then Exit Sub
    KeyAscii = 0
    cmdAdicionar_Click
End Sub
