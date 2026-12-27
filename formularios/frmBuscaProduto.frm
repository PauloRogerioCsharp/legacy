VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmBuscaProduto 
   BackColor       =   &H00C8D0D4&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Buscar produto"
   ClientHeight    =   6300
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9300
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   9300
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label lblBusca 
      BackStyle       =   0   'Transparent
      Caption         =   "Descrição ou código:"
      Height          =   255
      Left            =   180
      TabIndex        =   0
      Top             =   240
      Width           =   1950
   End
   Begin VB.TextBox txtBusca 
      Height          =   330
      Left            =   2190
      MaxLength       =   60
      TabIndex        =   1
      Text            =   ""
      Top             =   180
      Width           =   5100
   End
   Begin VB.CommandButton cmdPesquisar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Pesquisar"
      Height          =   420
      Left            =   7440
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   135
      Width           =   1680
   End
   Begin MSFlexGridLib.MSFlexGrid grdProdutos 
      _ExtentX        =   15769
      _ExtentY        =   8414
      _Version        =   393216
      AllowUserResizing=   0
      BackColorBkg    =   8421504
      BackColorFixed  =   13160660
      Cols            =   5
      FixedCols       =   0
      FocusRect       =   0
      FormatString    =   "<Código        |<Descrição                                                                                 |^   Un.    |>       Estoque|>                Preço"
      Height          =   4770
      HighLight       =   1
      Left            =   180
      RowHeightMin    =   300
      Rows            =   1
      ScrollBars      =   2  'Vertical
      SelectionMode   =   1
      TabIndex        =   3
      Top             =   690
      Width           =   8940
   End
   Begin VB.Label lblQuantidade 
      BackStyle       =   0   'Transparent
      Caption         =   ""
      ForeColor       =   &H00555555&
      Height          =   255
      Left            =   180
      TabIndex        =   4
      Top             =   5760
      Width           =   4500
   End
   Begin VB.CommandButton cmdSelecionar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Selecionar (Enter)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   5640
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   5670
      Width           =   1980
   End
   Begin VB.CommandButton cmdCancelar 
      BackColor       =   &H00C8D0D4&
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   420
      Left            =   7710
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5670
      Width           =   1410
   End
End
Attribute VB_Name = "frmBuscaProduto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Busca de produto aberta pelo PDV, por início de palavra da descrição, código ou código de barras.

Private Const COLUNA_CODIGO As Long = 0
Private Const COR_SEM_ESTOQUE As Long = &H2020A0

Private mCodigo As Long
' Texto da lista mostrada: Enter pesquisa se ele mudou, e seleciona se não mudou.
Private mPesquisado As String

' Código do produto escolhido, ou 0 quando a busca é cancelada.
Friend Function Escolher(ByVal dono As Form) As Long
    mCodigo = 0
    Show vbModal, dono
    Escolher = mCodigo
End Function

Private Sub Form_Load()
    Dim larguras As Variant
    Dim i As Long

    larguras = Array(975, 4560, 660, 1050, 1320)
    For i = 0 To UBound(larguras)
        grdProdutos.ColWidth(i) = larguras(i)
    Next i
    Pesquisar
End Sub

Private Sub Pesquisar()
    Dim produtos As ADODB.Recordset

    On Error GoTo Falha
    Screen.MousePointer = vbHourglass
    Set produtos = LerProdutos(txtBusca.Text)
    mPesquisado = txtBusca.Text
    Preencher produtos
    produtos.Close
    Screen.MousePointer = vbDefault
    Exit Sub

Falha:
    grdProdutos.Redraw = True
    MostrarErro "pesquisar os produtos"
End Sub

Private Sub Preencher(ByVal produtos As ADODB.Recordset)
    Dim quantidade As Long

    grdProdutos.Redraw = False
    grdProdutos.Rows = 1
    Do Until produtos.EOF
        grdProdutos.AddItem produtos!codigo & vbTab & produtos!descricao & vbTab & produtos!unidade & vbTab & _
            produtos!estoque & vbTab & FormatarValor(produtos!preco)
        If produtos!estoque <= 0 Then PintarLinha grdProdutos.Rows - 1
        produtos.MoveNext
    Loop

    quantidade = grdProdutos.Rows - 1
    If quantidade > 0 Then
        grdProdutos.Row = 1
        grdProdutos.Col = 0
        grdProdutos.ColSel = grdProdutos.Cols - 1
    End If
    ' Sem linhas a seleção cairia no cabeçalho.
    grdProdutos.HighLight = IIf(quantidade > 0, flexHighlightAlways, flexHighlightNever)
    grdProdutos.Redraw = True

    cmdSelecionar.Enabled = (quantidade > 0)
    Select Case quantidade
        Case 0
            lblQuantidade.Caption = "Nenhum produto encontrado"
        Case 1
            lblQuantidade.Caption = "1 produto encontrado"
        Case Else
            lblQuantidade.Caption = quantidade & " produtos encontrados"
    End Select
End Sub

Private Sub PintarLinha(ByVal linha As Long)
    Dim i As Long

    grdProdutos.Row = linha
    For i = 0 To grdProdutos.Cols - 1
        grdProdutos.Col = i
        grdProdutos.CellForeColor = COR_SEM_ESTOQUE
    Next i
End Sub

Private Sub Selecionar()
    If grdProdutos.Rows = 1 Then Exit Sub
    mCodigo = CLng(grdProdutos.TextMatrix(grdProdutos.Row, COLUNA_CODIGO))
    Unload Me
End Sub

Private Sub cmdPesquisar_Click()
    Pesquisar
End Sub

Private Sub cmdSelecionar_Click()
    Selecionar
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub txtBusca_KeyPress(KeyAscii As Integer)
    If KeyAscii <> vbKeyReturn Then Exit Sub
    KeyAscii = 0
    If txtBusca.Text = mPesquisado Then Selecionar Else Pesquisar
End Sub

' As setas andam na lista sem tirar o foco do texto.
Private Sub txtBusca_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim linha As Long

    Select Case KeyCode
        Case vbKeyDown
            linha = grdProdutos.Row + 1
        Case vbKeyUp
            linha = grdProdutos.Row - 1
        Case Else
            Exit Sub
    End Select
    KeyCode = 0
    If linha < 1 Or linha >= grdProdutos.Rows Then Exit Sub

    grdProdutos.Row = linha
    grdProdutos.Col = 0
    grdProdutos.ColSel = grdProdutos.Cols - 1
    If Not grdProdutos.RowIsVisible(linha) Then grdProdutos.TopRow = linha
End Sub

Private Sub grdProdutos_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then Selecionar
End Sub

Private Sub grdProdutos_DblClick()
    If grdProdutos.MouseRow > 0 Then Selecionar
End Sub
