VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPdv 
   BackColor       =   &H00C8D0D4&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PDV - Caixa 01"
   ClientHeight    =   10200
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   16500
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   -1  'True
   ScaleHeight     =   10200
   ScaleWidth      =   16500
   Begin VB.PictureBox picTopo 
      BackColor       =   &H005F3A1F&
      BorderStyle     =   0   'None
      Height          =   750
      Left            =   0
      ScaleHeight     =   750
      ScaleWidth      =   16500
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   16500
      Begin VB.Label lblVenda 
         BackStyle       =   0   'Transparent
         Caption         =   "Venda 000000"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   210
         TabIndex        =   1
         Top             =   195
         Width           =   4500
      End
      Begin VB.PictureBox picSituacao 
         BackColor       =   &H004AD5FF&
         BorderStyle     =   0   'None
         Height          =   360
         Left            =   4950
         ScaleHeight     =   360
         ScaleWidth      =   2550
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   195
         Width           =   2550
         Begin VB.Label lblSituacao 
            Alignment       =   2  'Center
            BackStyle       =   0   'Transparent
            Caption         =   "VENDA ABERTA"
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
            Left            =   0
            TabIndex        =   3
            Top             =   60
            Width           =   2550
         End
      End
      Begin VB.Label lblCaixa 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   "Caixa 01  -  Balcão"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   12000
         TabIndex        =   4
         Top             =   120
         Width           =   4290
      End
      Begin VB.Label lblRelogio 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   ""
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   12000
         TabIndex        =   5
         Top             =   390
         Width           =   4290
      End
      Begin VB.Timer tmrRelogio 
         Interval        =   10000
         Left            =   0
         Top             =   0
      End
   End
   Begin VB.Frame fraLancar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Lançar produto"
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
      Height          =   1185
      Left            =   120
      TabIndex        =   6
      Top             =   840
      Width           =   10875
      Begin VB.Label lblCodigo 
         BackStyle       =   0   'Transparent
         Caption         =   "Código ou código de barras"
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
         Left            =   180
         TabIndex        =   7
         Top             =   300
         Width           =   3600
      End
      Begin VB.TextBox txtCodigo 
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
         Height          =   450
         Left            =   180
         MaxLength       =   14
         TabIndex        =   8
         Text            =   ""
         Top             =   570
         Width           =   4050
      End
      Begin VB.Label lblQuantidade 
         BackStyle       =   0   'Transparent
         Caption         =   "Quantidade"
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
         Left            =   4410
         TabIndex        =   9
         Top             =   300
         Width           =   1350
      End
      Begin VB.TextBox txtQuantidade 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   4410
         MaxLength       =   5
         TabIndex        =   10
         Text            =   "1"
         Top             =   570
         Width           =   1350
      End
      Begin VB.CommandButton cmdLancar 
         BackColor       =   &H00C8D0D4&
         Caption         =   "Lançar (Enter)"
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
         Left            =   5940
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   555
         Width           =   1800
      End
      Begin VB.CommandButton cmdBuscar 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&Buscar produto (F4)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   7830
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   555
         Width           =   2850
      End
   End
   Begin VB.PictureBox picProduto 
      BackColor       =   &H00FFFFFF&
      Height          =   840
      Left            =   120
      ScaleHeight     =   780
      ScaleWidth      =   10800
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   2100
      Width           =   10860
      Begin VB.Label lblProduto 
         BackStyle       =   0   'Transparent
         Caption         =   ""
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H005F3A1F&
         Height          =   315
         Left            =   165
         TabIndex        =   14
         Top             =   120
         Width           =   7800
      End
      Begin VB.Label lblDetalhe 
         BackStyle       =   0   'Transparent
         Caption         =   ""
         ForeColor       =   &H00555555&
         Height          =   255
         Left            =   165
         TabIndex        =   15
         Top             =   435
         Width           =   7800
      End
      Begin VB.Label lblPreco 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   ""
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
         Height          =   375
         Left            =   8100
         TabIndex        =   16
         Top             =   210
         Width           =   2550
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdItens 
      _ExtentX        =   19156
      _ExtentY        =   10530
      _Version        =   393216
      AllowUserResizing=   0
      BackColorBkg    =   8421504
      BackColorFixed  =   13160660
      Cols            =   8
      FixedCols       =   0
      FocusRect       =   0
      FormatString    =   ">    Item|<Código      |<Descrição                                                                            |^  Un.   |>         Qtd.|>        Unitário|>         Desc.|>               Total"
      Height          =   5970
      HighLight       =   1
      Left            =   120
      RowHeightMin    =   300
      Rows            =   1
      ScrollBars      =   2  'Vertical
      SelectionMode   =   1
      TabIndex        =   17
      Top             =   3030
      Width           =   10860
   End
   Begin VB.Frame fraCliente 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Cliente"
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
      Height          =   1185
      Left            =   11100
      TabIndex        =   18
      Top             =   840
      Width           =   5295
      Begin VB.Label lblNome 
         BackStyle       =   0   'Transparent
         Caption         =   "Nome:"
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
         Left            =   180
         TabIndex        =   19
         Top             =   360
         Width           =   900
      End
      Begin VB.TextBox txtNome 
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
         Left            =   1140
         MaxLength       =   100
         TabIndex        =   20
         Text            =   "Consumidor final"
         Top             =   300
         Width           =   3960
      End
      Begin VB.Label lblCpf 
         BackStyle       =   0   'Transparent
         Caption         =   "CPF:"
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
         Left            =   180
         TabIndex        =   21
         Top             =   765
         Width           =   900
      End
      Begin VB.TextBox txtCpf 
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
         Left            =   1140
         MaxLength       =   14
         TabIndex        =   22
         Text            =   ""
         Top             =   705
         Width           =   2250
      End
      Begin VB.Label lblOpcional 
         BackStyle       =   0   'Transparent
         Caption         =   "(opcional)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00555555&
         Height          =   255
         Left            =   3510
         TabIndex        =   23
         Top             =   765
         Width           =   1500
      End
   End
   Begin VB.Frame fraResumo 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Resumo"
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
      Height          =   2595
      Left            =   11100
      TabIndex        =   24
      Top             =   2100
      Width           =   5295
      Begin VB.Label lblVolumesRot 
         BackStyle       =   0   'Transparent
         Caption         =   "Itens / volumes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   210
         TabIndex        =   25
         Top             =   420
         Width           =   2250
      End
      Begin VB.Label lblVolumes 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   "0 / 0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2640
         TabIndex        =   26
         Top             =   420
         Width           =   2400
      End
      Begin VB.Label lblSubtotalRot 
         BackStyle       =   0   'Transparent
         Caption         =   "Subtotal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   210
         TabIndex        =   27
         Top             =   870
         Width           =   2250
      End
      Begin VB.Label lblSubtotal 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2640
         TabIndex        =   28
         Top             =   870
         Width           =   2400
      End
      Begin VB.Label lblDescontoRot 
         BackStyle       =   0   'Transparent
         Caption         =   "Desconto nos itens"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   210
         TabIndex        =   29
         Top             =   1320
         Width           =   2250
      End
      Begin VB.Label lblDesconto 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H002020A0&
         Height          =   300
         Left            =   2640
         TabIndex        =   30
         Top             =   1320
         Width           =   2400
      End
      Begin VB.Line linResumo 
         BorderColor     =   &H00808080&
         X1              =   210
         X2              =   5070
         Y1              =   1770
         Y2              =   1770
      End
      Begin VB.CommandButton cmdDesconto 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&Desconto no item (F6)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   210
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   1950
         Width           =   4860
      End
   End
   Begin VB.PictureBox picTotal 
      BackColor       =   &H00172A0B&
      Height          =   1860
      Left            =   11100
      ScaleHeight     =   1800
      ScaleWidth      =   5220
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   4800
      Width           =   5280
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
         Left            =   210
         TabIndex        =   33
         Top             =   165
         Width           =   3000
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         BackStyle       =   0   'Transparent
         Caption         =   "R$ 0,00"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   30
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0093FF5D&
         Height          =   840
         Left            =   150
         TabIndex        =   34
         Top             =   570
         Width           =   4830
      End
   End
   Begin VB.CommandButton cmdFinalizar 
      BackColor       =   &H00C8E6BF&
      Caption         =   "&Finalizar venda (F10)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   11100
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   6780
      Width           =   5280
   End
   Begin VB.CommandButton cmdRemover 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Remover item (Del)"
      Height          =   540
      Left            =   11100
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   7800
      Width           =   2580
   End
   Begin VB.CommandButton cmdCancelar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Cancelar venda (F8)"
      Height          =   540
      Left            =   13800
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   7800
      Width           =   2580
   End
   Begin VB.CommandButton cmdNova 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Nova venda (F2)"
      Enabled         =   0   'False
      Height          =   540
      Left            =   11100
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   8460
      Width           =   2580
   End
   Begin VB.CommandButton cmdFechar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Fechar PD&V"
      Height          =   540
      Left            =   13800
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   8460
      Width           =   2580
   End
   Begin VB.PictureBox picMensagem 
      BackColor       =   &H00E6FBFF&
      Height          =   600
      Left            =   120
      ScaleHeight     =   540
      ScaleWidth      =   16200
      TabIndex        =   40
      TabStop         =   0   'False
      Top             =   9120
      Width           =   16260
      Begin VB.Label lblMensagem 
         BackStyle       =   0   'Transparent
         Caption         =   ""
         Height          =   255
         Left            =   165
         TabIndex        =   41
         Top             =   135
         Width           =   15900
      End
   End
   Begin VB.Label lblTeclas 
      BackStyle       =   0   'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " F2 Nova  |  F4 Buscar  |  F6 Desconto  |  Del Remover  |  F8 Cancelar  |  F10 Finalizar"
      Height          =   270
      Left            =   60
      TabIndex        =   42
      Top             =   9885
      Width           =   12900
   End
   Begin VB.Label lblAviso 
      BackStyle       =   0   'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Demonstração, sem valor fiscal"
      Height          =   270
      Left            =   13020
      TabIndex        =   43
      Top             =   9885
      Width           =   3420
   End
End
Attribute VB_Name = "frmPdv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' PDV: lança, desconta e remove itens, e leva a venda ao pagamento e ao recibo. As regras ficam em modVendas.
' As janelas que ele abre têm a principal como dona: o VB6 não aceita uma janela filha de MDI nesse papel (erro 371).

Private Const COR_AVISO As Long = &H0&
Private Const COR_RECUSA As Long = &H2020A0
Private Const COR_ABERTA As Long = &H4AD5FF
Private Const COR_FINALIZADA As Long = &HC8E6BF
Private Const COR_CANCELADA As Long = &HC3C7F4

Private mVenda As VendaDoPdv
' VENDA_ABERTA, VENDA_FINALIZADA ou VENDA_CANCELADA: só a aberta aceita alteração.
Private mSituacao As String

Private Sub Form_Load()
    Dim larguras As Variant
    Dim i As Long

    larguras = Array(600, 900, 4350, 570, 840, 1110, 960, 1200)
    For i = 0 To UBound(larguras)
        grdItens.ColWidth(i) = larguras(i)
    Next i

    Caption = "PDV - " & FormatarCaixa(CAIXA_ATUAL)
    lblCaixa.Caption = FormatarCaixa(CAIXA_ATUAL) & "  -  Balcão"
    MostrarRelogio
    ' Se a abertura falhar, a tela fica só com Nova venda.
    mSituacao = VENDA_CANCELADA
    ComecarVenda
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mSituacao <> VENDA_ABERTA Or mVenda.QuantidadeDeItens = 0 Then Exit Sub
    If MsgBox("A venda " & FormatarNumeroDaVenda(mVenda.Numero) & " está aberta e será descartada." & vbCrLf & vbCrLf & _
        "Fechar o PDV mesmo assim?", vbQuestion + vbYesNo + vbDefaultButton2, App.Title) = vbNo Then Cancel = True
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If Shift <> 0 Then Exit Sub
    Select Case KeyCode
        Case vbKeyF2
            Acionar cmdNova, KeyCode
        Case vbKeyF4
            Acionar cmdBuscar, KeyCode
        Case vbKeyF6
            Acionar cmdDesconto, KeyCode
        Case vbKeyF8
            Acionar cmdCancelar, KeyCode
        Case vbKeyF10
            Acionar cmdFinalizar, KeyCode
        Case vbKeyDelete
            If Not EditandoTexto() Then Acionar cmdRemover, KeyCode
    End Select
End Sub

' Zera a tecla antes do clique: o F10 não pode chegar ao menu da janela principal.
Private Sub Acionar(ByVal botao As CommandButton, ByRef tecla As Integer)
    tecla = 0
    If botao.Enabled Then botao.Value = True
End Sub

' Com o foco num campo, Del edita o texto. O código vazio não tem o que apagar, e ali Del remove o item.
Private Function EditandoTexto() As Boolean
    If ActiveControl Is Nothing Then Exit Function
    If Not TypeOf ActiveControl Is TextBox Then Exit Function
    EditandoTexto = Not (ActiveControl Is txtCodigo And Len(txtCodigo.Text) = 0)
End Function

' ---------- Venda

Private Sub ComecarVenda()
    On Error GoTo Falha

    IniciarVenda mVenda, CAIXA_ATUAL
    mSituacao = VENDA_ABERTA
    LimparLancamento
    LimparProduto
    txtNome.Text = CLIENTE_PADRAO
    txtCpf.Text = ""
    MostrarVenda
    Avisar "Venda " & FormatarNumeroDaVenda(mVenda.Numero) & " aberta. Informe o código do produto."
    Focar txtCodigo
    Exit Sub

Falha:
    MostrarErro "iniciar a venda"
    MostrarVenda
End Sub

Private Sub cmdNova_Click()
    ComecarVenda
End Sub

Private Sub cmdCancelar_Click()
    If mVenda.QuantidadeDeItens > 0 Then
        If MsgBox("Cancelar a venda " & FormatarNumeroDaVenda(mVenda.Numero) & " e descartar os itens?", _
            vbQuestion + vbYesNo + vbDefaultButton2, App.Title) = vbNo Then Exit Sub
    End If

    EsvaziarVenda mVenda
    mSituacao = VENDA_CANCELADA
    LimparLancamento
    LimparProduto
    MostrarVenda
    Avisar "Venda cancelada, sem alterar o estoque. Tecle F2 para uma nova venda."
    Focar cmdNova
End Sub

Private Sub cmdFinalizar_Click()
    Dim campo As Control

    On Error GoTo Falha
    Set campo = txtCodigo
    If mVenda.QuantidadeDeItens = 0 Then Err.Raise ERRO_LEGACY, Name, "Lance ao menos um item antes de finalizar."
    Set campo = txtCpf
    DefinirCliente mVenda, txtNome.Text, txtCpf.Text
    Set campo = txtCodigo

    If Not frmPagamento.Receber(mVenda, frmPrincipal) Then
        Avisar "Pagamento não confirmado. A venda continua aberta."
        Focar txtCodigo
        Exit Sub
    End If

    mSituacao = VENDA_FINALIZADA
    MostrarVenda
    Avisar "Venda " & FormatarNumeroDaVenda(mVenda.Numero) & " finalizada. Tecle F2 para uma nova venda."
    Focar cmdNova
    frmPrincipal.AtualizarResumo
    frmPrincipal.MostrarSituacao "Venda " & FormatarNumeroDaVenda(mVenda.Numero) & " finalizada"
    MostrarRecibo
    Exit Sub

Falha:
    Recusar "finalizar a venda", campo
End Sub

' Tratamento próprio: neste ponto a venda já está gravada, e a falha é só do recibo.
Private Sub MostrarRecibo()
    Dim novaVenda As Boolean

    On Error GoTo Falha
    novaVenda = frmRecibo.Mostrar(mVenda, frmPrincipal)
    If novaVenda Then ComecarVenda
    Exit Sub

Falha:
    MostrarErro "mostrar o recibo"
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

' ---------- Itens

Private Sub cmdLancar_Click()
    Dim produto As ProdutoDoPdv
    Dim quantidade As Long
    Dim campo As Control

    On Error GoTo Falha
    Set campo = txtCodigo
    produto = BuscarProduto(txtCodigo.Text)
    MostrarProduto produto
    Set campo = txtQuantidade
    quantidade = LerQuantidade(txtQuantidade.Text)
    LancarItem mVenda, produto, quantidade

    MostrarVenda mVenda.QuantidadeDeItens
    LimparLancamento
    Avisar "Item " & mVenda.QuantidadeDeItens & " lançado: " & quantidade & " x " & produto.Descricao & " = " & _
        FormatarMoeda(TotalDoItem(mVenda.Itens(mVenda.QuantidadeDeItens)))
    Focar txtCodigo
    Exit Sub

Falha:
    Recusar "lançar o item", campo
End Sub

Private Sub cmdBuscar_Click()
    Dim codigo As Long

    On Error GoTo Falha
    codigo = frmBuscaProduto.Escolher(frmPrincipal)
    If codigo = 0 Then
        Focar txtCodigo
        Exit Sub
    End If

    txtCodigo.Text = CStr(codigo)
    MostrarProduto BuscarProduto(txtCodigo.Text)
    Avisar "Confira a quantidade e tecle Enter para lançar."
    Focar txtQuantidade
    Exit Sub

Falha:
    Recusar "buscar o produto", txtCodigo
End Sub

Private Sub cmdDesconto_Click()
    Dim item As Long
    Dim texto As String

    On Error GoTo Falha
    item = ItemSelecionado()
    With mVenda.Itens(item)
        texto = InputBox("Desconto em R$ no item " & item & ", " & .Descricao & "." & vbCrLf & _
            "Valor sem desconto: " & FormatarMoeda(BrutoDoItem(mVenda.Itens(item))) & "." & vbCrLf & vbCrLf & _
            "Digite 0 para tirar o desconto.", "Desconto no item", FormatarValor(.Desconto))
    End With
    ' Cancelar devolve vazio.
    If Len(Trim$(texto)) > 0 Then
        DarDesconto mVenda, item, LerDinheiro(texto)
        MostrarVenda item
        Avisar "Item " & item & ": desconto de " & FormatarMoeda(mVenda.Itens(item).Desconto) & "."
    End If
    Focar txtCodigo
    Exit Sub

Falha:
    Recusar "dar o desconto", txtCodigo
End Sub

Private Sub cmdRemover_Click()
    Dim item As Long
    Dim descricao As String

    On Error GoTo Falha
    item = ItemSelecionado()
    descricao = mVenda.Itens(item).Descricao
    RemoverItem mVenda, item
    MostrarVenda item
    Avisar "Item removido: " & descricao & "."
    Focar txtCodigo
    Exit Sub

Falha:
    Recusar "remover o item", txtCodigo
End Sub

Private Function ItemSelecionado() As Long
    If mVenda.QuantidadeDeItens = 0 Then Err.Raise ERRO_LEGACY, Name, "A venda não tem itens."
    ItemSelecionado = grdItens.Row
End Function

' ---------- Apresentação

Private Sub MostrarVenda(Optional ByVal item As Long = 0)
    Dim totais As TotaisDaVenda
    Dim aberta As Boolean

    totais = CalcularTotais(mVenda)
    lblVenda.Caption = "Venda " & FormatarNumeroDaVenda(mVenda.Numero)
    PreencherItens item
    lblVolumes.Caption = totais.Itens & " / " & totais.Volumes
    lblSubtotal.Caption = FormatarValor(totais.Subtotal)
    lblDesconto.Caption = FormatarValor(-totais.Desconto)
    lblTotal.Caption = FormatarMoeda(totais.Total)

    Select Case mSituacao
        Case VENDA_ABERTA
            lblSituacao.Caption = "VENDA ABERTA"
            picSituacao.BackColor = COR_ABERTA
        Case VENDA_FINALIZADA
            lblSituacao.Caption = "VENDA FINALIZADA"
            picSituacao.BackColor = COR_FINALIZADA
        Case VENDA_CANCELADA
            lblSituacao.Caption = "VENDA CANCELADA"
            picSituacao.BackColor = COR_CANCELADA
    End Select

    aberta = (mSituacao = VENDA_ABERTA)
    txtCodigo.Enabled = aberta
    txtQuantidade.Enabled = aberta
    txtNome.Enabled = aberta
    txtCpf.Enabled = aberta
    cmdLancar.Enabled = aberta
    cmdBuscar.Enabled = aberta
    cmdDesconto.Enabled = aberta
    cmdRemover.Enabled = aberta
    cmdFinalizar.Enabled = aberta
    cmdCancelar.Enabled = aberta
    cmdNova.Enabled = Not aberta
End Sub

Private Sub PreencherItens(ByVal selecionado As Long)
    Dim i As Long

    grdItens.Redraw = False
    grdItens.Rows = 1
    For i = 1 To mVenda.QuantidadeDeItens
        With mVenda.Itens(i)
            grdItens.AddItem i & vbTab & .ProdutoCodigo & vbTab & .Descricao & vbTab & .Unidade & vbTab & _
                .Quantidade & vbTab & FormatarValor(.PrecoUnitario) & vbTab & FormatarValor(.Desconto) & vbTab & _
                FormatarValor(TotalDoItem(mVenda.Itens(i)))
        End With
    Next i

    If selecionado > mVenda.QuantidadeDeItens Then selecionado = mVenda.QuantidadeDeItens
    If selecionado > 0 Then
        grdItens.Row = selecionado
        grdItens.Col = 0
        grdItens.ColSel = grdItens.Cols - 1
        If Not grdItens.RowIsVisible(selecionado) Then grdItens.TopRow = selecionado
    End If
    ' Sem linhas a seleção cairia no cabeçalho.
    grdItens.HighLight = IIf(mVenda.QuantidadeDeItens > 0, flexHighlightAlways, flexHighlightNever)
    grdItens.Redraw = True
End Sub

Private Sub MostrarProduto(ByRef produto As ProdutoDoPdv)
    lblProduto.Caption = UCase$(produto.Descricao)
    lblDetalhe.Caption = "Código " & produto.Codigo & "  |  Unidade " & produto.Unidade & "  |  Estoque " & produto.Estoque
    lblPreco.Caption = FormatarMoeda(produto.Preco)
End Sub

Private Sub LimparProduto()
    lblProduto.Caption = ""
    lblDetalhe.Caption = ""
    lblPreco.Caption = ""
End Sub

Private Sub LimparLancamento()
    txtCodigo.Text = ""
    txtQuantidade.Text = "1"
End Sub

Private Sub Avisar(ByVal texto As String)
    lblMensagem.ForeColor = COR_AVISO
    lblMensagem.Caption = texto
End Sub

' Chame no tratamento de erro. A recusa de uma regra sai na faixa de mensagem, sem parar o caixa; outro erro abre a caixa comum.
Private Sub Recusar(ByVal acao As String, ByVal campo As Control)
    If Err.Number = ERRO_LEGACY Then
        lblMensagem.ForeColor = COR_RECUSA
        lblMensagem.Caption = Err.Description
        Beep
    Else
        MostrarErro acao
    End If
    Focar campo
End Sub

' Durante o Load a janela ainda não aceita foco.
Private Sub Focar(ByVal campo As Control)
    If Visible And campo.Enabled Then campo.SetFocus
End Sub

Private Sub MostrarRelogio()
    Dim agora As Date

    agora = Now
    lblRelogio.Caption = FormatarData(agora) & "  " & FormatarHora(agora)
End Sub

Private Sub tmrRelogio_Timer()
    MostrarRelogio
End Sub

' ---------- Campos

Private Sub txtCodigo_GotFocus()
    SelecionarTexto txtCodigo
End Sub

Private Sub txtQuantidade_GotFocus()
    SelecionarTexto txtQuantidade
End Sub

Private Sub txtNome_GotFocus()
    SelecionarTexto txtNome
End Sub

Private Sub txtCpf_GotFocus()
    SelecionarTexto txtCpf
End Sub

Private Sub SelecionarTexto(ByVal campo As TextBox)
    campo.SelStart = 0
    campo.SelLength = Len(campo.Text)
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
    TeclaDeLancamento KeyAscii
End Sub

Private Sub txtQuantidade_KeyPress(KeyAscii As Integer)
    TeclaDeLancamento KeyAscii
End Sub

' Enter lança (o leitor de código de barras também o envia); fora dele, só dígito e tecla de edição.
Private Sub TeclaDeLancamento(ByRef tecla As Integer)
    If tecla = vbKeyReturn Then
        tecla = 0
        cmdLancar_Click
    ElseIf tecla >= vbKeySpace And Not Chr$(tecla) Like "#" Then
        tecla = 0
    End If
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
    VoltarAoCodigo KeyAscii
End Sub

Private Sub txtCpf_KeyPress(KeyAscii As Integer)
    VoltarAoCodigo KeyAscii
End Sub

Private Sub VoltarAoCodigo(ByRef tecla As Integer)
    If tecla <> vbKeyReturn Then Exit Sub
    tecla = 0
    Focar txtCodigo
End Sub

Private Sub txtCpf_LostFocus()
    txtCpf.Text = FormatarDocumento(txtCpf.Text)
End Sub
