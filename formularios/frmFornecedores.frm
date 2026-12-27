VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmFornecedores 
   BackColor       =   &H00C8D0D4&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Fornecedores"
   ClientHeight    =   9600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14100
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   -1  'True
   ScaleHeight     =   9600
   ScaleWidth      =   14100
   Begin VB.PictureBox picTopo 
      Align           =   1  'Align Top
      BackColor       =   &H005F3A1F&
      BorderStyle     =   0  'None
      Height          =   750
      Left            =   0
      ScaleHeight     =   750
      ScaleWidth      =   14100
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   14100
      Begin VB.Label lblTitulo 
         BackStyle       =   0   'Transparent
         Caption         =   "Fornecedores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   210
         TabIndex        =   1
         Top             =   75
         Width           =   6000
      End
      Begin VB.Label lblSubtitulo 
         BackStyle       =   0   'Transparent
         Caption         =   "Localize à esquerda, confira e altere os dados à direita"
         ForeColor       =   &H00F2E6DC&
         Height          =   255
         Left            =   210
         TabIndex        =   2
         Top             =   405
         Width           =   9000
      End
   End
   Begin VB.CommandButton cmdNovo 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Novo (F2)"
      Height          =   420
      Left            =   120
      Style           =   1   'Graphical
      TabIndex        =   3
      Top             =   870
      Width           =   1380
   End
   Begin VB.CommandButton cmdEditar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Editar (F3)"
      Enabled         =   0   'False
      Height          =   420
      Left            =   1560
      Style           =   1   'Graphical
      TabIndex        =   4
      Top             =   870
      Width           =   1380
   End
   Begin VB.CommandButton cmdSalvar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Salvar (F5)"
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
      Left            =   3000
      Style           =   1   'Graphical
      TabIndex        =   5
      Top             =   870
      Width           =   1380
   End
   Begin VB.CommandButton cmdCancelar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Cancelar (Esc)"
      Height          =   420
      Left            =   4440
      Style           =   1   'Graphical
      TabIndex        =   6
      Top             =   870
      Width           =   1380
   End
   Begin VB.CommandButton cmdExcluir 
      BackColor       =   &H00C8D0D4&
      Caption         =   "E&xcluir"
      Enabled         =   0   'False
      Height          =   420
      Left            =   5880
      Style           =   1   'Graphical
      TabIndex        =   7
      Top             =   870
      Width           =   1380
   End
   Begin VB.CommandButton cmdFechar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "&Fechar"
      Height          =   420
      Left            =   12600
      Style           =   1   'Graphical
      TabIndex        =   8
      Top             =   870
      Width           =   1380
   End
   Begin VB.Frame fraLocalizar 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Localizar"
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
      Height          =   7710
      Left            =   120
      TabIndex        =   9
      Top             =   1410
      Width           =   5880
      Begin VB.Label lblPor 
         BackStyle       =   0   'Transparent
         Caption         =   "Por:"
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
         TabIndex        =   10
         Top             =   330
         Width           =   840
      End
      Begin VB.ComboBox cboPor 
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
         Left            =   1110
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   300
         Width           =   1950
      End
      Begin VB.Label lblTexto 
         BackStyle       =   0   'Transparent
         Caption         =   "Texto:"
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
         TabIndex        =   12
         Top             =   750
         Width           =   840
      End
      Begin VB.TextBox txtTexto 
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
         Left            =   1110
         MaxLength       =   60
         TabIndex        =   13
         Top             =   720
         Width           =   3120
      End
      Begin VB.CommandButton cmdPesquisar 
         BackColor       =   &H00C8D0D4&
         Caption         =   "&Pesquisar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4350
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   690
         Width           =   1350
      End
      Begin VB.CheckBox chkInativos 
         BackColor       =   &H00C8D0D4&
         Caption         =   "Mostrar também os inativos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1110
         TabIndex        =   15
         Top             =   1125
         Value           =   1  'Checked
         Width           =   3300
      End
      Begin MSFlexGridLib.MSFlexGrid grdLista 
         _ExtentX        =   9737
         _ExtentY        =   10054
         _Version        =   393216
         AllowBigSelection=   0   'False
         BackColorBkg    =   8421504
         BackColorFixed  =   13160660
         BackColorSel    =   6956042
         Cols            =   4
         FixedCols       =   0
         FocusRect       =   0
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColorSel    =   16777215
         FormatString    =   ">   Cód.|<Razão social                              |<Cidade/UF             |<Situação "
         Height          =   5700
         HighLight       =   1
         Left            =   180
         RowHeightMin    =   300
         Rows            =   1
         ScrollBars      =   2
         SelectionMode   =   1
         TabIndex        =   16
         Top             =   1530
         Width           =   5520
      End
      Begin VB.Label lblResultado 
         BackStyle       =   0   'Transparent
         Caption         =   "Nenhum fornecedor encontrado"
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
         Left            =   180
         TabIndex        =   17
         Top             =   7290
         Width           =   5520
      End
   End
   Begin VB.Frame fraIdentificacao 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Identificação"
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
      Height          =   2505
      Left            =   6120
      TabIndex        =   18
      Top             =   1410
      Width           =   7860
      Begin VB.Label lblCodigo 
         BackStyle       =   0   'Transparent
         Caption         =   "Código:"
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
         Top             =   330
         Width           =   1350
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E2E9EC&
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
         Left            =   1620
         Locked          =   -1  'True
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   300
         Width           =   1050
      End
      Begin VB.Label lblSituacao 
         BackStyle       =   0   'Transparent
         Caption         =   "Situação:"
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
         Left            =   4020
         TabIndex        =   21
         Top             =   315
         Width           =   870
      End
      Begin VB.OptionButton optAtivo 
         BackColor       =   &H00C8D0D4&
         Caption         =   "Ativo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4950
         TabIndex        =   22
         Top             =   315
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optInativo 
         BackColor       =   &H00C8D0D4&
         Caption         =   "Inativo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6060
         TabIndex        =   23
         Top             =   315
         Width           =   1200
      End
      Begin VB.Label lblPessoa 
         BackStyle       =   0   'Transparent
         Caption         =   "Pessoa:"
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
         TabIndex        =   24
         Top             =   735
         Width           =   1350
      End
      Begin VB.ComboBox cboPessoa 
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
         Left            =   1620
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   705
         Width           =   2100
      End
      Begin VB.Label lblDocumento 
         BackStyle       =   0   'Transparent
         Caption         =   "CNPJ: *"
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
         Left            =   4020
         TabIndex        =   26
         Top             =   735
         Width           =   870
      End
      Begin VB.TextBox txtDocumento 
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
         Left            =   4950
         MaxLength       =   18
         TabIndex        =   27
         Top             =   705
         Width           =   2730
      End
      Begin VB.Label lblRazaoSocial 
         BackStyle       =   0   'Transparent
         Caption         =   "Razão social: *"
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
         TabIndex        =   28
         Top             =   1140
         Width           =   1410
      End
      Begin VB.TextBox txtRazaoSocial 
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
         Left            =   1620
         MaxLength       =   100
         TabIndex        =   29
         Top             =   1110
         Width           =   6060
      End
      Begin VB.Label lblNomeFantasia 
         BackStyle       =   0   'Transparent
         Caption         =   "Nome fantasia:"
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
         TabIndex        =   30
         Top             =   1545
         Width           =   1410
      End
      Begin VB.TextBox txtNomeFantasia 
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
         Left            =   1620
         MaxLength       =   100
         TabIndex        =   31
         Top             =   1515
         Width           =   6060
      End
      Begin VB.Label lblInscricao 
         BackStyle       =   0   'Transparent
         Caption         =   "Inscr. estadual:"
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
         TabIndex        =   32
         Top             =   1950
         Width           =   1410
      End
      Begin VB.TextBox txtInscricao 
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
         Left            =   1620
         MaxLength       =   20
         TabIndex        =   33
         Top             =   1920
         Width           =   2100
      End
      Begin VB.Label lblCadastrado 
         BackStyle       =   0   'Transparent
         Caption         =   "Cadastrado em:"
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
         Left            =   4020
         TabIndex        =   34
         Top             =   1950
         Width           =   1500
      End
      Begin VB.TextBox txtCadastrado 
         BackColor       =   &H00E2E9EC&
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
         Left            =   5580
         Locked          =   -1  'True
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   1920
         Width           =   2100
      End
   End
   Begin VB.Frame fraEndereco 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Endereço"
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
      Height          =   1695
      Left            =   6120
      TabIndex        =   36
      Top             =   3990
      Width           =   7860
      Begin VB.Label lblCep 
         BackStyle       =   0   'Transparent
         Caption         =   "CEP:"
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
         TabIndex        =   37
         Top             =   330
         Width           =   1350
      End
      Begin VB.TextBox txtCep 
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
         Left            =   1620
         MaxLength       =   9
         TabIndex        =   38
         Top             =   300
         Width           =   1350
      End
      Begin VB.Label lblNumero 
         BackStyle       =   0   'Transparent
         Caption         =   "Número:"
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
         Left            =   5970
         TabIndex        =   39
         Top             =   330
         Width           =   780
      End
      Begin VB.TextBox txtNumero 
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
         Left            =   6780
         MaxLength       =   10
         TabIndex        =   40
         Top             =   300
         Width           =   900
      End
      Begin VB.Label lblLogradouro 
         BackStyle       =   0   'Transparent
         Caption         =   "Logradouro:"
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
         TabIndex        =   41
         Top             =   735
         Width           =   1350
      End
      Begin VB.TextBox txtLogradouro 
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
         Left            =   1620
         MaxLength       =   100
         TabIndex        =   42
         Top             =   705
         Width           =   3300
      End
      Begin VB.Label lblComplemento 
         BackStyle       =   0   'Transparent
         Caption         =   "Compl.:"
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
         Left            =   5070
         TabIndex        =   43
         Top             =   735
         Width           =   780
      End
      Begin VB.TextBox txtComplemento 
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
         Left            =   5880
         MaxLength       =   50
         TabIndex        =   44
         Top             =   705
         Width           =   1800
      End
      Begin VB.Label lblBairro 
         BackStyle       =   0   'Transparent
         Caption         =   "Bairro:"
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
         TabIndex        =   45
         Top             =   1140
         Width           =   1350
      End
      Begin VB.TextBox txtBairro 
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
         Left            =   1620
         MaxLength       =   60
         TabIndex        =   46
         Top             =   1110
         Width           =   2100
      End
      Begin VB.Label lblCidade 
         BackStyle       =   0   'Transparent
         Caption         =   "Cidade: *"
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
         Left            =   3840
         TabIndex        =   47
         Top             =   1140
         Width           =   750
      End
      Begin VB.TextBox txtCidade 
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
         Left            =   4620
         MaxLength       =   60
         TabIndex        =   48
         Top             =   1110
         Width           =   1740
      End
      Begin VB.Label lblUf 
         BackStyle       =   0   'Transparent
         Caption         =   "UF: *"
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
         Left            =   6480
         TabIndex        =   49
         Top             =   1140
         Width           =   435
      End
      Begin VB.ComboBox cboUf 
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
         Left            =   6930
         Style           =   2  'Dropdown List
         TabIndex        =   50
         Top             =   1110
         Width           =   750
      End
   End
   Begin VB.Frame fraContato 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Contato"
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
      Height          =   1305
      Left            =   6120
      TabIndex        =   51
      Top             =   5760
      Width           =   7860
      Begin VB.Label lblContato 
         BackStyle       =   0   'Transparent
         Caption         =   "Falar com:"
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
         TabIndex        =   52
         Top             =   330
         Width           =   1350
      End
      Begin VB.TextBox txtContato 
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
         Left            =   1620
         MaxLength       =   60
         TabIndex        =   53
         Top             =   300
         Width           =   2550
      End
      Begin VB.Label lblTelefone 
         BackStyle       =   0   'Transparent
         Caption         =   "Telefone:"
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
         Left            =   4350
         TabIndex        =   54
         Top             =   330
         Width           =   900
      End
      Begin VB.TextBox txtTelefone 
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
         Left            =   5310
         MaxLength       =   20
         TabIndex        =   55
         Top             =   300
         Width           =   2370
      End
      Begin VB.Label lblEmail 
         BackStyle       =   0   'Transparent
         Caption         =   "E-mail:"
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
         TabIndex        =   56
         Top             =   735
         Width           =   1350
      End
      Begin VB.TextBox txtEmail 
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
         Left            =   1620
         MaxLength       =   100
         TabIndex        =   57
         Top             =   705
         Width           =   2550
      End
      Begin VB.Label lblCelular 
         BackStyle       =   0   'Transparent
         Caption         =   "Celular:"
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
         Left            =   4350
         TabIndex        =   58
         Top             =   735
         Width           =   900
      End
      Begin VB.TextBox txtCelular 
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
         Left            =   5310
         MaxLength       =   20
         TabIndex        =   59
         Top             =   705
         Width           =   2370
      End
   End
   Begin VB.Frame fraCondicoes 
      BackColor       =   &H00C8D0D4&
      Caption         =   "Condições comerciais"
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
      Height          =   1995
      Left            =   6120
      TabIndex        =   60
      Top             =   7140
      Width           =   7860
      Begin VB.Label lblPrazo 
         BackStyle       =   0   'Transparent
         Caption         =   "Prazo (dias):"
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
         TabIndex        =   61
         Top             =   330
         Width           =   1350
      End
      Begin VB.TextBox txtPrazo 
         Alignment       =   1  'Right Justify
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
         Left            =   1620
         MaxLength       =   3
         TabIndex        =   62
         Top             =   300
         Width           =   900
      End
      Begin VB.Label lblPedidoMinimo 
         BackStyle       =   0   'Transparent
         Caption         =   "Pedido mínimo R$:"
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
         Left            =   4020
         TabIndex        =   63
         Top             =   330
         Width           =   1530
      End
      Begin VB.TextBox txtPedidoMinimo 
         Alignment       =   1  'Right Justify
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
         Left            =   5580
         MaxLength       =   20
         TabIndex        =   64
         Top             =   300
         Width           =   2100
      End
      Begin VB.Label lblObservacoes 
         BackStyle       =   0   'Transparent
         Caption         =   "Observações:"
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
         TabIndex        =   65
         Top             =   735
         Width           =   1350
      End
      Begin VB.TextBox txtObservacoes 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   1620
         MultiLine       =   -1  'True
         TabIndex        =   66
         Top             =   705
         Width           =   6060
      End
      Begin VB.Label lblObrigatorios 
         BackStyle       =   0   'Transparent
         Caption         =   "* campos obrigatórios"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H002020A0&
         Height          =   255
         Left            =   1620
         TabIndex        =   67
         Top             =   1590
         Width           =   3000
      End
   End
   Begin VB.Label lblModo 
      BackStyle       =   0   'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Nenhum fornecedor aberto"
      Height          =   270
      Left            =   60
      TabIndex        =   68
      Top             =   9285
      Width           =   6300
   End
   Begin VB.Label lblRegistro 
      BackStyle       =   0   'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Nenhum registro"
      Height          =   270
      Left            =   6420
      TabIndex        =   69
      Top             =   9285
      Width           =   3000
   End
   Begin VB.Label lblTeclas 
      BackStyle       =   0   'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " F2 Novo  |  F3 Editar  |  F5 Salvar  |  Esc Cancelar"
      Height          =   270
      Left            =   9480
      TabIndex        =   70
      Top             =   9285
      Width           =   4560
   End
End
Attribute VB_Name = "frmFornecedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Cadastro de fornecedores: a lista à esquerda abre a ficha à direita.
' As regras e o banco ficam em modFornecedores.

Private Enum ModoDaTela
    modoConsulta
    modoInclusao
    modoEdicao
End Enum

Private Const COLUNA_CODIGO As Long = 0
Private Const COLUNA_RAZAO As Long = 1
Private Const COLUNA_CIDADE As Long = 2
Private Const COLUNA_SITUACAO As Long = 3

Private Const LARGURA_DA_RAZAO As Long = 2640
Private Const LARGURA_DA_ROLAGEM As Long = 255
Private Const LINHAS_SEM_ROLAGEM As Long = 17

Private Const COR_EDITAVEL As Long = &HFFFFFF
Private Const COR_SO_LEITURA As Long = &HE2E9EC

Private Const CB_GETDROPPEDSTATE As Long = &H157
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal mensagem As Long, _
    ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal tecla As Long) As Integer

Private mModo As ModoDaTela
' Fornecedor da ficha; zero quando ela está vazia ou é uma inclusão.
Private mId As Long
' A ficha como foi aberta, para saber se há alteração não salva.
Private mOriginal As String
' Enquanto a tela é preenchida pelo código, a caixa dos inativos não refaz a pesquisa.
Private mPronta As Boolean
' Enquanto o código muda a linha da lista, a ficha não a acompanha.
Private mMarcando As Boolean

' ---------- Janela

Private Sub Form_Load()
    On Error GoTo Falha

    PrepararControles
    LimparFicha
    AtualizarLista
    AbrirPrimeiro
    mPronta = True
    Exit Sub

Falha:
    mPronta = True
    MostrarErro "carregar os fornecedores"
End Sub

Private Sub PrepararControles()
    Dim uf As Variant

    ' As opções das listas não cabem no .frm sem um .frx.
    cboPor.AddItem "Razão social", buscaRazaoSocial
    cboPor.AddItem "Documento", buscaDocumento
    cboPor.AddItem "Cidade", buscaCidade
    cboPor.ListIndex = buscaRazaoSocial
    cboPessoa.AddItem "Jurídica"
    cboPessoa.AddItem "Física"
    For Each uf In Split(UFS, ",")
        cboUf.AddItem uf
    Next uf

    grdLista.ColWidth(COLUNA_CODIGO) = 675
    grdLista.ColWidth(COLUNA_RAZAO) = LARGURA_DA_RAZAO
    grdLista.ColWidth(COLUNA_CIDADE) = 1380
    grdLista.ColWidth(COLUNA_SITUACAO) = 780
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If Shift <> 0 Then Exit Sub

    Select Case KeyCode
        Case vbKeyF2
            If cmdNovo.Enabled Then Novo
        Case vbKeyF3
            If cmdEditar.Enabled Then Editar
        Case vbKeyF5
            If cmdSalvar.Enabled Then Salvar
        Case vbKeyEscape
            ' Com uma lista aberta, o Esc só fecha a lista.
            If ListaAberta() Then Exit Sub
            If cmdCancelar.Enabled Then Cancelar
        Case Else
            Exit Sub
    End Select
    KeyCode = 0
End Sub

Private Function ListaAberta() As Boolean
    If TypeOf ActiveControl Is ComboBox Then
        ListaAberta = (SendMessage(ActiveControl.hWnd, CB_GETDROPPEDSTATE, 0, 0) <> 0)
    End If
End Function

' Vale também para o fechamento da janela principal.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not PodeDescartar() Then Cancel = True
End Sub

' ---------- Botões

Private Sub cmdNovo_Click()
    Novo
End Sub

Private Sub cmdEditar_Click()
    Editar
End Sub

Private Sub cmdSalvar_Click()
    Salvar
End Sub

Private Sub cmdCancelar_Click()
    Cancelar
End Sub

Private Sub cmdExcluir_Click()
    Excluir
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub cmdPesquisar_Click()
    Pesquisar
End Sub

Private Sub Novo()
    If Not PodeDescartar() Then Exit Sub

    MostrarFicha FornecedorNovo()
    MudarModo modoInclusao
    Focar cboPessoa
End Sub

Private Sub Editar()
    On Error GoTo Falha

    ' Relê a ficha: outra máquina pode ter alterado o fornecedor desde que ele foi aberto.
    If Not AbrirFicha(mId) Then Exit Sub
    MudarModo modoEdicao
    Focar txtRazaoSocial
    Exit Sub

Falha:
    MostrarErro "editar o fornecedor"
End Sub

Private Sub Salvar()
    Dim ficha As Fornecedor
    Dim campo As CampoDoFornecedor
    Dim mensagem As String

    On Error GoTo Falha

    ficha = LerFicha()
    mensagem = ValidarFornecedor(ficha, campo)
    If Len(mensagem) > 0 Then
        MsgBox mensagem, vbExclamation, App.Title
        Focar ControleDoCampo(campo)
        Exit Sub
    End If

    SalvarFornecedor ficha
    AbrirFicha ficha.Id
    AtualizarLista
    Focar grdLista
    AvisarPrincipal "Fornecedor " & ficha.Id & " salvo"
    Exit Sub

Falha:
    MostrarErro "salvar o fornecedor"
End Sub

' Volta ao último dado salvo: o da ficha em edição ou, na inclusão, o fornecedor marcado na lista.
Private Sub Cancelar()
    On Error GoTo Falha

    If mModo = modoInclusao Then
        AbrirMarcado
    Else
        AbrirFicha mId
    End If
    Focar grdLista
    Exit Sub

Falha:
    MostrarErro "cancelar a alteração"
End Sub

Private Sub Excluir()
    Dim id As Long

    On Error GoTo Falha

    id = mId
    If MsgBox("Excluir o fornecedor " & id & ", " & txtRazaoSocial.Text & "?" & vbCrLf & vbCrLf & _
        "A exclusão não pode ser desfeita.", vbQuestion + vbYesNo + vbDefaultButton2, App.Title) = vbNo Then Exit Sub

    ExcluirFornecedor id
    LimparFicha
    AtualizarLista
    AbrirPrimeiro
    Focar grdLista
    AvisarPrincipal "Fornecedor " & id & " excluído"
    Exit Sub

Falha:
    MostrarErro "excluir o fornecedor"
End Sub

Private Sub AvisarPrincipal(ByVal texto As String)
    frmPrincipal.MostrarSituacao texto
    frmPrincipal.AtualizarResumo
End Sub

' ---------- Localizar

Private Sub Pesquisar()
    On Error GoTo Falha

    If Not PodeDescartar() Then Exit Sub
    AtualizarLista
    AbrirPrimeiro
    Exit Sub

Falha:
    MostrarErro "pesquisar os fornecedores"
End Sub

Private Sub txtTexto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Pesquisar
    End If
End Sub

Private Sub chkInativos_Click()
    If Not mPronta Then Exit Sub

    If PodeDescartar() Then
        Pesquisar
    Else
        ' Ficou na ficha: a caixa volta a dizer o que a lista mostra.
        mPronta = False
        chkInativos.Value = IIf(chkInativos.Value = vbChecked, vbUnchecked, vbChecked)
        mPronta = True
    End If
End Sub

' Pelo teclado, a ficha acompanha a linha; o grid não avisa as setas em KeyDown nem em KeyUp.
' Pelo mouse, ela abre ao soltar o botão: a pergunta das alterações não pode interromper o clique no meio.
Private Sub grdLista_RowColChange()
    If mMarcando Or GetKeyState(vbKeyLButton) < 0 Then Exit Sub
    AbrirDaLista
End Sub

Private Sub grdLista_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim ultima As Long

    ultima = grdLista.Rows - 1
    If ultima < 1 Or Y < grdLista.RowHeight(0) Then Exit Sub
    If Y > grdLista.RowPos(ultima) + grdLista.RowHeight(ultima) Then Exit Sub
    AbrirDaLista
End Sub

Private Sub AbrirDaLista()
    Dim id As Long

    On Error GoTo Falha

    id = IdMarcado()
    If id = 0 Then Exit Sub
    If id = mId Then
        MarcarNaLista mId
        Exit Sub
    End If
    If PodeDescartar() Then
        If AbrirFicha(id) Then MarcarNaLista id
    Else
        MarcarNaLista mId
    End If
    Exit Sub

Falha:
    MostrarErro "abrir o fornecedor"
End Sub

' Depois de uma pesquisa: mantém a ficha se ela continua na lista; senão, abre a primeira linha.
Private Sub AbrirPrimeiro()
    If mId <> 0 And LinhaDoId(mId) > 0 Then
        AbrirFicha mId
    ElseIf grdLista.Rows > 1 Then
        MarcarNaLista grdLista.RowData(1)
        AbrirMarcado
    Else
        LimparFicha
    End If
End Sub

Private Sub AbrirMarcado()
    Dim id As Long

    id = IdMarcado()
    If id = 0 Then
        LimparFicha
    ElseIf AbrirFicha(id) Then
        MarcarNaLista id
    End If
End Sub

Private Sub AtualizarLista()
    Dim dados As ADODB.Recordset
    Dim linha As Long
    Dim inativos As Long

    Set dados = ListarFornecedores(cboPor.ListIndex, txtTexto.Text, chkInativos.Value = vbChecked)
    mMarcando = True
    grdLista.Redraw = False
    grdLista.Rows = 1
    grdLista.Rows = dados.RecordCount + 1
    Do Until dados.EOF
        linha = linha + 1
        grdLista.RowData(linha) = dados!id
        grdLista.TextMatrix(linha, COLUNA_CODIGO) = dados!id
        grdLista.TextMatrix(linha, COLUNA_RAZAO) = dados!razao_social
        grdLista.TextMatrix(linha, COLUNA_CIDADE) = dados!cidade & "/" & dados!uf
        If dados!ativo Then
            grdLista.TextMatrix(linha, COLUNA_SITUACAO) = "Ativo"
        Else
            grdLista.TextMatrix(linha, COLUNA_SITUACAO) = "Inativo"
            inativos = inativos + 1
        End If
        dados.MoveNext
    Loop
    dados.Close

    ' Com a barra de rolagem, a razão social cede o espaço dela.
    grdLista.ColWidth(COLUNA_RAZAO) = LARGURA_DA_RAZAO - IIf(linha > LINHAS_SEM_ROLAGEM, LARGURA_DA_ROLAGEM, 0)
    lblResultado.Caption = DescreverResultado(linha, inativos)
    MarcarNaLista mId
    grdLista.Redraw = True
End Sub

' Sem o fornecedor na lista, nenhuma linha fica marcada.
Private Sub MarcarNaLista(ByVal id As Long)
    Dim linha As Long

    mMarcando = True
    linha = LinhaDoId(id)
    If linha > 0 Then
        grdLista.Row = linha
        grdLista.Col = 0
        grdLista.RowSel = linha
        grdLista.ColSel = grdLista.Cols - 1
        If Not grdLista.RowIsVisible(linha) Then grdLista.TopRow = linha
        grdLista.HighLight = flexHighlightAlways
        lblRegistro.Caption = " Registro " & linha & " de " & (grdLista.Rows - 1)
    Else
        grdLista.HighLight = flexHighlightNever
        If id <> 0 Then
            lblRegistro.Caption = " Fora da pesquisa atual"
        ElseIf mModo = modoInclusao Then
            lblRegistro.Caption = " Novo registro"
        Else
            lblRegistro.Caption = " Nenhum registro"
        End If
    End If
    mMarcando = False
End Sub

Private Function LinhaDoId(ByVal id As Long) As Long
    Dim linha As Long

    For linha = 1 To grdLista.Rows - 1
        If grdLista.RowData(linha) = id Then
            LinhaDoId = linha
            Exit Function
        End If
    Next linha
End Function

Private Function IdMarcado() As Long
    If grdLista.Rows > 1 And grdLista.Row > 0 Then IdMarcado = grdLista.RowData(grdLista.Row)
End Function

' ---------- Ficha

' Lê do banco e mostra em consulta. Se o fornecedor foi excluído por outra máquina, avisa e refaz a lista.
Private Function AbrirFicha(ByVal id As Long) As Boolean
    Dim ficha As Fornecedor

    If LerFornecedor(id, ficha) Then
        MostrarFicha ficha
        MudarModo modoConsulta
        AbrirFicha = True
    Else
        LimparFicha
        AtualizarLista
        MsgBox "O fornecedor " & id & " não existe mais no cadastro.", vbExclamation, App.Title
    End If
End Function

Private Sub LimparFicha()
    Dim vazia As Fornecedor

    vazia.Ativo = True
    vazia.Pessoa = PESSOA_JURIDICA
    MostrarFicha vazia
    MudarModo modoConsulta
End Sub

Private Sub MostrarFicha(ByRef ficha As Fornecedor)
    mId = ficha.Id
    txtCodigo.Text = IIf(ficha.Id = 0, "", ficha.Id)
    optAtivo.Value = ficha.Ativo
    optInativo.Value = Not ficha.Ativo
    cboPessoa.ListIndex = IIf(ficha.Pessoa = PESSOA_FISICA, 1, 0)
    txtDocumento.Text = FormatarDocumento(ficha.Documento)
    txtRazaoSocial.Text = ficha.RazaoSocial
    txtNomeFantasia.Text = ficha.NomeFantasia
    txtInscricao.Text = ficha.InscricaoEstadual
    txtCadastrado.Text = IIf(ficha.CadastradoEm = 0, "", FormatarData(ficha.CadastradoEm))
    txtCep.Text = FormatarCep(ficha.Cep)
    txtNumero.Text = ficha.Numero
    txtLogradouro.Text = ficha.Logradouro
    txtComplemento.Text = ficha.Complemento
    txtBairro.Text = ficha.Bairro
    txtCidade.Text = ficha.Cidade
    EscolherUf ficha.Uf
    txtContato.Text = ficha.Contato
    txtTelefone.Text = ficha.Telefone
    txtEmail.Text = ficha.Email
    txtCelular.Text = ficha.Celular
    txtPrazo.Text = ficha.PrazoDias
    txtPedidoMinimo.Text = ficha.PedidoMinimo
    txtObservacoes.Text = ficha.Observacoes
    mOriginal = RetratoDaFicha()
End Sub

Private Sub EscolherUf(ByVal uf As String)
    Dim i As Integer

    cboUf.ListIndex = -1
    For i = 0 To cboUf.ListCount - 1
        If cboUf.List(i) = uf Then cboUf.ListIndex = i
    Next i
End Sub

Private Function LerFicha() As Fornecedor
    LerFicha.Id = mId
    LerFicha.Ativo = optAtivo.Value
    LerFicha.Pessoa = PessoaEscolhida()
    LerFicha.Documento = LimparDocumento(txtDocumento.Text)
    LerFicha.RazaoSocial = txtRazaoSocial.Text
    LerFicha.NomeFantasia = txtNomeFantasia.Text
    LerFicha.InscricaoEstadual = txtInscricao.Text
    LerFicha.Cep = LimparDocumento(txtCep.Text)
    LerFicha.Numero = txtNumero.Text
    LerFicha.Logradouro = txtLogradouro.Text
    LerFicha.Complemento = txtComplemento.Text
    LerFicha.Bairro = txtBairro.Text
    LerFicha.Cidade = txtCidade.Text
    LerFicha.Uf = cboUf.Text
    LerFicha.Contato = txtContato.Text
    LerFicha.Telefone = txtTelefone.Text
    LerFicha.Email = txtEmail.Text
    LerFicha.Celular = txtCelular.Text
    LerFicha.PrazoDias = txtPrazo.Text
    LerFicha.PedidoMinimo = txtPedidoMinimo.Text
    LerFicha.Observacoes = txtObservacoes.Text
End Function

Private Function PessoaEscolhida() As String
    PessoaEscolhida = IIf(cboPessoa.ListIndex = 1, PESSOA_FISICA, PESSOA_JURIDICA)
End Function

Private Function RetratoDaFicha() As String
    Dim ficha As Fornecedor

    ficha = LerFicha()
    RetratoDaFicha = Join(Array(ficha.Ativo, ficha.Pessoa, ficha.Documento, ficha.RazaoSocial, ficha.NomeFantasia, _
        ficha.InscricaoEstadual, ficha.Cep, ficha.Numero, ficha.Logradouro, ficha.Complemento, ficha.Bairro, _
        ficha.Cidade, ficha.Uf, ficha.Contato, ficha.Telefone, ficha.Email, ficha.Celular, ficha.PrazoDias, _
        ficha.PedidoMinimo, ficha.Observacoes), vbNullChar)
End Function

' Sem alteração não pergunta nada.
Private Function PodeDescartar() As Boolean
    PodeDescartar = True
    If mModo = modoConsulta Then Exit Function
    If RetratoDaFicha() = mOriginal Then Exit Function
    PodeDescartar = (MsgBox("Há alterações não salvas nesta ficha." & vbCrLf & vbCrLf & "Descartar as alterações?", _
        vbQuestion + vbYesNo + vbDefaultButton2, App.Title) = vbYes)
End Function

Private Sub cboPessoa_Click()
    If PessoaEscolhida() = PESSOA_FISICA Then
        lblDocumento.Caption = "CPF: *"
    Else
        lblDocumento.Caption = "CNPJ: *"
    End If
End Sub

Private Sub txtDocumento_LostFocus()
    If mModo <> modoConsulta Then txtDocumento.Text = FormatarDocumento(txtDocumento.Text)
End Sub

Private Sub txtCep_LostFocus()
    If mModo <> modoConsulta Then txtCep.Text = FormatarCep(txtCep.Text)
End Sub

' ---------- Modo

Private Sub MudarModo(ByVal modo As ModoDaTela)
    Dim editando As Boolean

    mModo = modo
    editando = (modo <> modoConsulta)

    cmdNovo.Enabled = (modo <> modoInclusao)
    cmdEditar.Enabled = (Not editando And mId <> 0)
    cmdSalvar.Enabled = editando
    cmdCancelar.Enabled = editando
    cmdExcluir.Enabled = (Not editando And mId <> 0)
    LiberarFicha editando

    Select Case modo
        Case modoInclusao
            lblModo.Caption = " Incluindo um fornecedor"
        Case modoEdicao
            lblModo.Caption = " Editando o fornecedor " & mId
        Case Else
            lblModo.Caption = IIf(mId = 0, " Nenhum fornecedor aberto", " Consultando o fornecedor " & mId)
    End Select
    MarcarNaLista mId
End Sub

' Em consulta os textos ficam só para leitura, e ainda podem ser copiados.
Private Sub LiberarFicha(ByVal liberada As Boolean)
    Dim controle As Control

    For Each controle In Controls
        If TypeOf controle Is TextBox Then
            If Not (controle Is txtTexto Or controle Is txtCodigo Or controle Is txtCadastrado) Then
                controle.Locked = Not liberada
                controle.BackColor = IIf(liberada, COR_EDITAVEL, COR_SO_LEITURA)
            End If
        End If
    Next controle
    optAtivo.Enabled = liberada
    optInativo.Enabled = liberada
    cboPessoa.Enabled = liberada
    cboUf.Enabled = liberada
End Sub

Private Function ControleDoCampo(ByVal campo As CampoDoFornecedor) As Control
    Select Case campo
        Case campoRazaoSocial
            Set ControleDoCampo = txtRazaoSocial
        Case campoCep
            Set ControleDoCampo = txtCep
        Case campoCidade
            Set ControleDoCampo = txtCidade
        Case campoUf
            Set ControleDoCampo = cboUf
        Case campoPrazo
            Set ControleDoCampo = txtPrazo
        Case campoPedidoMinimo
            Set ControleDoCampo = txtPedidoMinimo
        Case Else
            Set ControleDoCampo = txtDocumento
    End Select
End Function

' O texto fica todo selecionado, pronto para digitar por cima.
Private Sub Focar(ByVal controle As Control)
    If Not Visible Then Exit Sub
    controle.SetFocus
    If TypeOf controle Is TextBox Then
        controle.SelStart = 0
        controle.SelLength = Len(controle.Text)
    End If
End Sub
