VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.MDIForm frmPrincipal 
   BackColor       =   &H00808080&
   Caption         =   "Legacy - Gestão da Loja"
   ClientHeight    =   10200
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   16500
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picFerramentas 
      Align           =   1  'Align Top
      BackColor       =   &H00C8D0D4&
      BorderStyle     =   0  'None
      Height          =   870
      Left            =   0
      ScaleHeight     =   870
      ScaleWidth      =   16500
      TabIndex        =   0
      Top             =   0
      Width           =   16500
      Begin VB.CommandButton cmdFornecedores 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&Fornecedores Ctrl+F"
         Height          =   660
         Left            =   90
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   90
         Width           =   1920
      End
      Begin VB.CommandButton cmdPdv 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&PDV Ctrl+P"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   2070
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   90
         Width           =   1920
      End
      Begin VB.CommandButton cmdSobre 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&Sobre"
         Height          =   660
         Left            =   4050
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   90
         Width           =   1500
      End
      Begin VB.CommandButton cmdSair 
         BackColor       =   &H00C8D0D4&
         Caption         =   "Sai&r"
         Height          =   660
         Left            =   5610
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   90
         Width           =   1500
      End
   End
   Begin VB.PictureBox picStatus 
      Align           =   2  'Align Bottom
      BackColor       =   &H00C8D0D4&
      BorderStyle     =   0  'None
      Height          =   360
      Left            =   0
      ScaleHeight     =   360
      ScaleWidth      =   16500
      TabIndex        =   5
      Top             =   9840
      Width           =   16500
      Begin VB.Label lblSituacao 
         BackStyle       =   0   'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Pronto"
         Height          =   270
         Left            =   60
         TabIndex        =   6
         Top             =   45
         Width           =   8400
      End
      Begin VB.Label lblBanco 
         BackStyle       =   0   'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Banco: dados\legacy.mdb"
         Height          =   270
         Left            =   8520
         TabIndex        =   7
         Top             =   45
         Width           =   4500
      End
      Begin VB.Label lblCaixa 
         BackStyle       =   0   'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Caixa 01"
         Height          =   270
         Left            =   13080
         TabIndex        =   8
         Top             =   45
         Width           =   1350
      End
      Begin VB.Label lblData 
         BackStyle       =   0   'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   ""
         Height          =   270
         Left            =   14490
         TabIndex        =   9
         Top             =   45
         Width           =   1920
      End
      Begin VB.Timer tmrRelogio 
         Interval        =   10000
         Left            =   0
         Top             =   0
      End
   End
   Begin VB.PictureBox picResumo 
      Align           =   3  'Align Left
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   8970
      Left            =   0
      ScaleHeight     =   8970
      ScaleWidth      =   3750
      TabIndex        =   10
      Top             =   870
      Width           =   3750
      Begin VB.PictureBox picResumoTopo 
         BackColor       =   &H005F3A1F&
         BorderStyle     =   0  'None
         Height          =   510
         Left            =   0
         ScaleHeight     =   510
         ScaleWidth      =   3690
         TabIndex        =   11
         Top             =   0
         Width           =   3690
         Begin VB.Label lblResumo 
            BackStyle       =   0   'Transparent
            Caption         =   "Resumo de hoje"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   180
            TabIndex        =   12
            Top             =   135
            Width           =   3300
         End
      End
      Begin VB.Label lblVendasRot 
         BackStyle       =   0   'Transparent
         Caption         =   "Vendas finalizadas"
         ForeColor       =   &H00555555&
         Height          =   255
         Left            =   210
         TabIndex        =   13
         Top             =   750
         Width           =   3150
      End
      Begin VB.Label lblVendas 
         BackStyle       =   0   'Transparent
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H005F3A1F&
         Height          =   480
         Left            =   210
         TabIndex        =   14
         Top             =   990
         Width           =   3150
      End
      Begin VB.Label lblTotalRot 
         BackStyle       =   0   'Transparent
         Caption         =   "Total vendido"
         ForeColor       =   &H00555555&
         Height          =   255
         Left            =   210
         TabIndex        =   15
         Top             =   1650
         Width           =   3150
      End
      Begin VB.Label lblTotal 
         BackStyle       =   0   'Transparent
         Caption         =   "R$ 0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H003C6E1B&
         Height          =   480
         Left            =   210
         TabIndex        =   16
         Top             =   1890
         Width           =   3300
      End
      Begin VB.Label lblFornRot 
         BackStyle       =   0   'Transparent
         Caption         =   "Fornecedores ativos"
         ForeColor       =   &H00555555&
         Height          =   255
         Left            =   210
         TabIndex        =   17
         Top             =   2550
         Width           =   3150
      End
      Begin VB.Label lblForn 
         BackStyle       =   0   'Transparent
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H005F3A1F&
         Height          =   480
         Left            =   210
         TabIndex        =   18
         Top             =   2790
         Width           =   3150
      End
      Begin VB.Line linResumo 
         BorderColor     =   &H00808080&
         X1              =   210
         X2              =   3450
         Y1              =   3510
         Y2              =   3510
      End
      Begin VB.Label lblUltimasRot 
         BackStyle       =   0   'Transparent
         Caption         =   "Últimas vendas"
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
         TabIndex        =   19
         Top             =   3690
         Width           =   3150
      End
      Begin MSFlexGridLib.MSFlexGrid grdUltimas 
         _ExtentX        =   5980
         _ExtentY        =   4710
         _Version        =   393216
         BackColorBkg    =   8421504
         BackColorFixed  =   13160660
         Cols            =   3
         FixedCols       =   0
         FocusRect       =   0
         FormatString    =   "<Venda        |^    Hora    |>             Total"
         Height          =   2670
         HighLight       =   0
         Left            =   150
         RowHeightMin    =   300
         Rows            =   1
         ScrollBars      =   2
         TabIndex        =   20
         Top             =   4020
         Width           =   3390
      End
      Begin VB.CommandButton cmdAtualizar 
         BackColor       =   &H00C8D0D4&
         Caption         =   "A&tualizar resumo"
         Height          =   420
         Left            =   150
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   6840
         Width           =   3390
      End
   End
   Begin VB.Menu mnuCadastros 
      Caption         =   "&Cadastros"
      Begin VB.Menu mnuFornecedores 
         Caption         =   "&Fornecedores..."
         Shortcut        =   ^F
      End
      Begin VB.Menu mnuSair 
         Caption         =   "Sai&r"
      End
   End
   Begin VB.Menu mnuVendas 
      Caption         =   "&Vendas"
      Begin VB.Menu mnuPdv 
         Caption         =   "&PDV..."
         Shortcut        =   ^P
      End
   End
   Begin VB.Menu mnuJanela 
      Caption         =   "&Janela"
      WindowList      =   -1  'True
      Begin VB.Menu mnuCascata 
         Caption         =   "&Cascata"
      End
      Begin VB.Menu mnuLadoALado 
         Caption         =   "Lado a lado"
      End
   End
   Begin VB.Menu mnuAjuda 
      Caption         =   "Aj&uda"
      Begin VB.Menu mnuSobre 
         Caption         =   "&Sobre..."
      End
   End
End
Attribute VB_Name = "frmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Janela principal: menu, atalhos, resumo do dia e barra de estado.

Private Const COLUNA_VENDA As Long = 0
Private Const COLUNA_HORA As Long = 1
Private Const COLUNA_TOTAL As Long = 2

' Dia que o resumo mostra: quando a data vira, o relógio o refaz.
Private mDiaDoResumo As Date

' Usadas também pelas outras telas: AtualizarResumo depois de gravar e MostrarSituacao para a barra de estado.
Public Sub AtualizarResumo()
    On Error GoTo Falha

    Screen.MousePointer = vbHourglass
    mDiaDoResumo = Date
    PreencherResumo LerResumo(mDiaDoResumo)
    PreencherUltimasVendas LerUltimasVendas(mDiaDoResumo)
    Screen.MousePointer = vbDefault
    Exit Sub

Falha:
    MostrarSituacao "Resumo não atualizado"
    MostrarErro "atualizar o resumo de hoje"
End Sub

Public Sub MostrarSituacao(ByVal texto As String)
    lblSituacao.Caption = " " & texto
End Sub

Private Sub MDIForm_Load()
    ' A quebra de linha não cabe no texto do .frm sem um .frx.
    cmdFornecedores.Caption = "&Fornecedores" & vbCrLf & "Ctrl+F"
    cmdPdv.Caption = "&PDV" & vbCrLf & "Ctrl+P"

    lblBanco.Caption = " Banco: " & BANCO_RELATIVO
    lblCaixa.Caption = " " & FormatarCaixa(CAIXA_ATUAL)
    grdUltimas.ColWidth(COLUNA_VENDA) = 900
    grdUltimas.ColWidth(COLUNA_HORA) = 840
    grdUltimas.ColWidth(COLUNA_TOTAL) = 1260

    MostrarRelogio
    AtualizarResumo
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    FecharBanco
End Sub

' A situação ocupa a sobra; banco, caixa e data ficam à direita.
Private Sub picStatus_Resize()
    Dim sobra As Single

    sobra = picStatus.ScaleWidth - 16500
    If sobra < -7000 Then sobra = -7000
    lblSituacao.Width = 8400 + sobra
    lblBanco.Left = 8520 + sobra
    lblCaixa.Left = 13080 + sobra
    lblData.Left = 14490 + sobra
End Sub

Private Sub PreencherResumo(ByRef resumo As ResumoDoDia)
    lblVendas.Caption = CStr(resumo.Vendas)
    lblTotal.Caption = FormatarMoeda(resumo.Total)
    lblForn.Caption = CStr(resumo.FornecedoresAtivos)
End Sub

Private Sub PreencherUltimasVendas(ByVal vendas As ADODB.Recordset)
    grdUltimas.Redraw = False
    grdUltimas.Rows = 1
    Do Until vendas.EOF
        grdUltimas.AddItem FormatarNumeroDaVenda(vendas!id) & vbTab & FormatarHora(vendas!finalizada_em) & _
            vbTab & FormatarValor(vendas!total)
        vendas.MoveNext
    Loop
    vendas.Close
    grdUltimas.Redraw = True
End Sub

Private Sub MostrarRelogio()
    Dim agora As Date

    agora = Now
    lblData.Caption = " " & FormatarData(agora) & "  " & FormatarHora(agora)
End Sub

Private Sub tmrRelogio_Timer()
    MostrarRelogio
    If mDiaDoResumo <> Date Then AtualizarResumo
End Sub

' ---------- Abertura das telas

Private Sub AbrirFornecedores()
    On Error GoTo Falha
    MostrarTela frmFornecedores
    Exit Sub
Falha:
    MostrarErro "abrir o cadastro de fornecedores"
End Sub

Private Sub AbrirPdv()
    On Error GoTo Falha
    MostrarTela frmPdv
    Exit Sub
Falha:
    MostrarErro "abrir o PDV"
End Sub

Private Sub MostrarTela(ByVal tela As Form)
    If WindowState = vbNormal And (tela.Width > ScaleWidth Or tela.Height > ScaleHeight) Then
        WindowState = vbMaximized
    End If
    tela.Show
    If tela.WindowState = vbMinimized Then tela.WindowState = vbNormal
    tela.SetFocus
End Sub

Private Sub MostrarSobre()
    MsgBox "Legacy - Gestão da Loja" & vbCrLf & "Versão " & App.Major & "." & App.Minor & "." & App.Revision & _
        vbCrLf & vbCrLf & "Cadastro de fornecedores e PDV de vendas." & vbCrLf & "Demonstração, sem valor fiscal.", _
        vbInformation, "Sobre"
End Sub

' ---------- Botões

Private Sub cmdFornecedores_Click()
    AbrirFornecedores
End Sub

Private Sub cmdPdv_Click()
    AbrirPdv
End Sub

Private Sub cmdSobre_Click()
    MostrarSobre
End Sub

Private Sub cmdSair_Click()
    Unload Me
End Sub

Private Sub cmdAtualizar_Click()
    MostrarSituacao "Resumo atualizado às " & FormatarHora(Now)
    AtualizarResumo
End Sub

' ---------- Menu

Private Sub mnuFornecedores_Click()
    AbrirFornecedores
End Sub

Private Sub mnuSair_Click()
    Unload Me
End Sub

Private Sub mnuPdv_Click()
    AbrirPdv
End Sub

Private Sub mnuCascata_Click()
    Arrange vbCascade
End Sub

Private Sub mnuLadoALado_Click()
    Arrange vbTileVertical
End Sub

Private Sub mnuSobre_Click()
    MostrarSobre
End Sub
