Attribute VB_Name = "modTestesFornecedores"
Option Explicit

' Testes do cadastro de fornecedores: as regras, o banco e a própria tela, acionada pelos botões e pelas teclas.
' Usa um banco próprio (testes\dados), apagado e recriado a cada execução, e grava testes\fornecedores.log.
' Com o argumento /demo, só abre a tela com fornecedores fictícios.
' As caixas de mensagem são respondidas por um temporizador, que guarda o texto delas em mMensagem.

' O mesmo de modPrincipal, que fica fora deste projeto porque a partida aqui é outra.
Public Const CAIXA_ATUAL As Integer = 1

Private Const CPF_VALIDO As String = "52998224725"
Private Const CNPJ_VALIDO As String = "11222333000181"
Private Const OUTRO_CNPJ As String = "11444777000161"

Private Const ID_OK As Long = 1
Private Const ID_CANCELA As Long = 2
Private Const ID_SIM As Long = 6
Private Const ID_NAO As Long = 7
Private Const ID_TEXTO As Long = &HFFFF&
Private Const WM_COMMAND As Long = &H111
Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101

Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal id As Long, ByVal intervalo As Long, ByVal rotina As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal id As Long) As Long
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal classe As String, ByVal titulo As String) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As Long, ByRef processo As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetDlgItem Lib "user32" (ByVal hWnd As Long, ByVal id As Long) As Long
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hWnd As Long, ByVal texto As String, ByVal tamanho As Long) As Long
Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal mensagem As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private mArquivo As Integer
Private mPassaram As Long
Private mFalharam As Long
Private mTemporizador As Long
Private mMensagem As String
Private mMensagens As Long
Private mResponderSim As Boolean

Public Sub Main()
    On Error GoTo Falha

    If InStr(Command$, "/demo") > 0 Then
        PrepararBanco
        IncluirExemplos
        frmPrincipal.Show
        frmFornecedores.Show
        frmFornecedores.grdLista.Row = 3
        Exit Sub
    End If

    mArquivo = FreeFile
    Open App.Path & "\fornecedores.log" For Output As #mArquivo
    PrepararBanco

    TestarValidacao
    TestarGravacao
    TestarBusca
    TestarTextos

    PrepararBanco
    mTemporizador = SetTimer(0, 0, 50, AddressOf ResponderMensagem)
    TestarTela

Fim:
    On Error Resume Next
    If mTemporizador <> 0 Then KillTimer 0, mTemporizador
    Unload frmPrincipal
    ApagarBanco
    Print #mArquivo, ""
    Print #mArquivo, mPassaram & " passaram, " & mFalharam & " falharam"
    Close #mArquivo
    Exit Sub

Falha:
    mFalharam = mFalharam + 1
    Print #mArquivo, "FALHOU  interrompido pelo erro " & Err.Number & ": " & Err.Description
    Resume Fim
End Sub

Private Sub Conferir(ByVal nome As String, ByVal obtido As Variant, ByVal esperado As Variant)
    If obtido = esperado Then
        mPassaram = mPassaram + 1
        Print #mArquivo, "passou  " & nome
    Else
        mFalharam = mFalharam + 1
        Print #mArquivo, "FALHOU  " & nome & ": esperado [" & esperado & "], obtido [" & obtido & "]"
    End If
End Sub

Private Sub ConferirTrecho(ByVal nome As String, ByVal texto As String, ByVal trecho As String)
    Conferir nome & " -> " & Replace$(texto, vbCrLf, " "), InStr(texto, trecho) > 0, True
End Sub

' ---------- Banco

Private Sub PrepararBanco()
    ApagarBanco
    CriarBanco
    AbrirBanco
End Sub

Private Sub ApagarBanco()
    FecharBanco
    If ArquivoExiste(CaminhoDoBanco()) Then Kill CaminhoDoBanco()
    If PastaExiste(PastaDoBanco()) Then RmDir PastaDoBanco()
End Sub

Private Function Exemplo(ByVal documento As String, ByVal razao As String) As Fornecedor
    Exemplo = FornecedorNovo()
    Exemplo.Documento = documento
    Exemplo.RazaoSocial = razao
    Exemplo.Cidade = "Goiânia"
    Exemplo.Uf = "GO"
End Function

Private Function Incluir(ByVal documento As String, ByVal razao As String, ByVal cidade As String, _
        ByVal uf As String, ByVal ativo As Boolean) As Long
    Dim ficha As Fornecedor

    ficha = Exemplo(documento, razao)
    ficha.Cidade = cidade
    ficha.Uf = uf
    ficha.Ativo = ativo
    SalvarFornecedor ficha
    Incluir = ficha.Id
End Function

' Documentos fictícios, com dígito verificador certo.
Private Sub IncluirExemplos()
    Dim ficha As Fornecedor

    Incluir "11222333000181", "Agro Campo Verde Ltda", "Goiânia", "GO", True
    Incluir "11444777000161", "Bicho Bom Distribuidora", "Anápolis", "GO", True

    ficha = Exemplo("12ABC34501DE35", "Casa das Rações Central Ltda")
    ficha.NomeFantasia = "Casa das Rações"
    ficha.InscricaoEstadual = "ISENTO"
    ficha.Cep = "00000000"
    ficha.Numero = "1200"
    ficha.Logradouro = "Av. do Exemplo"
    ficha.Complemento = "Galpão 2"
    ficha.Bairro = "Setor Central"
    ficha.Contato = "Setor de vendas"
    ficha.Telefone = "(00) 0000-0000"
    ficha.Email = "vendas@exemplo.com"
    ficha.Celular = "(00) 00000-0000"
    ficha.PrazoDias = "28"
    ficha.PedidoMinimo = "350,00"
    ficha.Observacoes = "Entrega às terças e quintas, pela manhã. Conferir a validade das rações no recebimento."
    SalvarFornecedor ficha

    ficha = Exemplo("52998224725", "Higiene Animal do Sul")
    ficha.Pessoa = PESSOA_FISICA
    ficha.Cidade = "Curitiba"
    ficha.Uf = "PR"
    SalvarFornecedor ficha

    Incluir "00000000000191", "Importadora Aquário Azul", "Santos", "SP", False
    Incluir "11111111000191", "Patas & Cia Acessórios", "Uberlândia", "MG", True
    Incluir "22222222000191", "Vet Linha Farmacêutica", "Brasília", "DF", True
End Sub

' ---------- Regras

Private Sub ConferirRecusa(ByVal nome As String, ByRef ficha As Fornecedor, ByVal esperado As CampoDoFornecedor, ByVal trecho As String)
    Dim campo As CampoDoFornecedor

    ConferirTrecho nome, ValidarFornecedor(ficha, campo), trecho
    Conferir nome & ", campo", campo, esperado
    ConferirTrecho nome & ", a gravação também recusa", ErroAoSalvar(ficha), trecho
End Sub

Private Sub TestarValidacao()
    Dim ficha As Fornecedor
    Dim campo As CampoDoFornecedor

    ficha = Exemplo(CNPJ_VALIDO, "Completo")
    Conferir "ficha com os obrigatórios é aceita", ValidarFornecedor(ficha, campo), ""
    Conferir "sem campo recusado", campo, campoNenhum

    ficha.Documento = ""
    ConferirRecusa "CNPJ vazio", ficha, campoDocumento, "Informe o CNPJ"
    ficha.Documento = "11222333000182"
    ConferirRecusa "CNPJ inválido", ficha, campoDocumento, "CNPJ não é válido"
    ficha.Documento = CPF_VALIDO
    ConferirRecusa "CPF em pessoa jurídica", ficha, campoDocumento, "CNPJ não é válido"
    ficha.Pessoa = PESSOA_FISICA
    Conferir "CPF em pessoa física é aceito", ValidarFornecedor(ficha, campo), ""
    ficha.Documento = "52998224724"
    ConferirRecusa "CPF inválido", ficha, campoDocumento, "CPF não é válido"

    ficha = Exemplo(CNPJ_VALIDO, "  ")
    ConferirRecusa "razão social em branco", ficha, campoRazaoSocial, "razão social"
    ficha = Exemplo(CNPJ_VALIDO, "Teste")
    ficha.Cep = "7400000"
    ConferirRecusa "CEP curto", ficha, campoCep, "CEP"
    ficha.Cep = "74000000"
    ficha.Cidade = " "
    ConferirRecusa "cidade em branco", ficha, campoCidade, "cidade"
    ficha.Cidade = "Goiânia"
    ficha.Uf = ""
    ConferirRecusa "UF vazia", ficha, campoUf, "UF"
    ficha.Uf = "XX"
    ConferirRecusa "UF que não existe", ficha, campoUf, "UF"
    ficha.Uf = "GO"
    ficha.PrazoDias = "2,5"
    ConferirRecusa "prazo com vírgula", ficha, campoPrazo, "prazo"
    ficha.PrazoDias = "-1"
    ConferirRecusa "prazo negativo", ficha, campoPrazo, "prazo"
    ficha.PrazoDias = "1000"
    ConferirRecusa "prazo acima do limite", ficha, campoPrazo, "prazo"
    ficha.PrazoDias = ""
    ficha.PedidoMinimo = "abc"
    ConferirRecusa "valor que não é número", ficha, campoPedidoMinimo, "pedido mínimo"
    ficha.PedidoMinimo = "-1,00"
    ConferirRecusa "valor negativo", ficha, campoPedidoMinimo, "pedido mínimo"
    ficha.PedidoMinimo = ""
    Conferir "prazo e valor vazios valem zero", ValidarFornecedor(ficha, campo), ""
    Conferir "nada recusado foi gravado", LerValor("SELECT COUNT(*) FROM fornecedores"), 0
End Sub

Private Function ErroAoSalvar(ByRef ficha As Fornecedor) As String
    On Error GoTo Falha
    SalvarFornecedor ficha
    Exit Function
Falha:
    ErroAoSalvar = MensagemDoErro(Err.Number, Err.Description)
End Function

Private Sub TestarGravacao()
    Dim ficha As Fornecedor
    Dim lida As Fornecedor

    ficha = Exemplo(CNPJ_VALIDO, "Ração D'Ávila & Irmãos")
    ficha.NomeFantasia = "Casa d'Água"
    ficha.Cep = "74000000"
    ficha.PrazoDias = "28"
    ficha.PedidoMinimo = "1.350,50"
    ficha.Observacoes = "Linha 1" & vbCrLf & String$(400, "ç")
    SalvarFornecedor ficha
    Conferir "inclusão recebe código", ficha.Id > 0, True

    FecharBanco
    AbrirBanco
    Conferir "inclusão persiste após reabrir", LerFornecedor(ficha.Id, lida), True
    Conferir "apóstrofo e acento na razão social", lida.RazaoSocial, "Ração D'Ávila & Irmãos"
    Conferir "apóstrofo no nome fantasia", lida.NomeFantasia, "Casa d'Água"
    Conferir "prazo", lida.PrazoDias, "28"
    Conferir "pedido mínimo", lida.PedidoMinimo, "1.350,50"
    Conferir "observações longas", lida.Observacoes, ficha.Observacoes
    Conferir "campo opcional vazio", lida.Email, ""
    Conferir "data do cadastro", FormatarData(lida.CadastradoEm), FormatarData(Date)

    lida.Ativo = False
    lida.Cidade = "Anápolis"
    lida.Observacoes = ""
    SalvarFornecedor lida
    FecharBanco
    AbrirBanco
    LerFornecedor ficha.Id, lida
    Conferir "edição persiste após reabrir", lida.Cidade, "Anápolis"
    Conferir "inativação persiste após reabrir", lida.Ativo, False
    Conferir "campo opcional apagado", lida.Observacoes, ""
    Conferir "a edição não cria outro", LerValor("SELECT COUNT(*) FROM fornecedores"), 1

    ficha = Exemplo(CNPJ_VALIDO, "Repetido")
    ConferirRecusa "documento repetido, mesmo de inativo", ficha, campoDocumento, "já é do fornecedor"
    Conferir "o repetido não foi gravado", LerValor("SELECT COUNT(*) FROM fornecedores"), 1

    ExcluirFornecedor lida.Id
    FecharBanco
    AbrirBanco
    Conferir "exclusão persiste após reabrir", LerFornecedor(lida.Id, ficha), False
    ConferirTrecho "salvar um excluído", ErroAoSalvar(lida), "não existe mais"
End Sub

Private Function Achados(ByVal busca As BuscaDeFornecedor, ByVal texto As String, ByVal comInativos As Boolean) As String
    Dim dados As ADODB.Recordset

    Set dados = ListarFornecedores(busca, texto, comInativos)
    Do Until dados.EOF
        Achados = Achados & "|" & dados!razao_social
        dados.MoveNext
    Loop
    dados.Close
    Achados = Mid$(Achados, 2)
End Function

Private Sub TestarBusca()
    Incluir CNPJ_VALIDO, "D'Ávila Rações", "Goiânia", "GO", True
    Incluir OUTRO_CNPJ, "Campo 100% Verde", "São Luís", "MA", True
    Incluir "11111111000191", "Aquário Azul", "Santos", "SP", False

    Conferir "sem texto, em ordem de nome", Achados(buscaRazaoSocial, "", True), "Aquário Azul|Campo 100% Verde|D'Ávila Rações"
    Conferir "sem os inativos", Achados(buscaRazaoSocial, "", False), "Campo 100% Verde|D'Ávila Rações"
    Conferir "razão social com apóstrofo e acento", Achados(buscaRazaoSocial, "d'ávila", True), "D'Ávila Rações"
    Conferir "por cidade com acento", Achados(buscaCidade, "são", True), "Campo 100% Verde"
    Conferir "documento com pontuação", Achados(buscaDocumento, "11.222.333/0001-81", True), "D'Ávila Rações"
    Conferir "parte do documento", Achados(buscaDocumento, "444777", True), "Campo 100% Verde"
    Conferir "% é texto, e não curinga", Achados(buscaRazaoSocial, "%", True), "Campo 100% Verde"
    Conferir "_ é texto, e não curinga", Achados(buscaRazaoSocial, "_", True), ""
    Conferir "[ é texto, e não curinga", Achados(buscaRazaoSocial, "[a", True), ""
    Conferir "inativo não aparece sem a opção", Achados(buscaCidade, "Santos", False), ""
End Sub

Private Sub TestarTextos()
    Conferir "resultado vazio", DescreverResultado(0, 0), "Nenhum fornecedor encontrado"
    Conferir "resultado com um", DescreverResultado(1, 0), "1 fornecedor encontrado"
    Conferir "resultado da proposta", DescreverResultado(7, 1), "7 fornecedores encontrados, 1 inativo"
    Conferir "resultado com dois inativos", DescreverResultado(7, 2), "7 fornecedores encontrados, 2 inativos"
    Conferir "CEP com hífen", FormatarCep("74000000"), "74000-000"
    Conferir "CEP incompleto fica como veio", FormatarCep("7400"), "7400"
End Sub

' ---------- Tela

' Chamada pelo Windows a cada 50 ms, também enquanto uma caixa de mensagem está aberta.
Public Sub ResponderMensagem(ByVal hWnd As Long, ByVal mensagem As Long, ByVal id As Long, ByVal momento As Long)
    Dim caixa As Long
    Dim processo As Long
    Dim texto As String
    Dim botao As Long

    caixa = FindWindow("#32770", App.Title)
    If caixa = 0 Then Exit Sub
    GetWindowThreadProcessId caixa, processo
    If processo <> GetCurrentProcessId() Then Exit Sub

    texto = String$(500, vbNullChar)
    GetWindowText GetDlgItem(caixa, ID_TEXTO), texto, 500
    mMensagem = Left$(texto, InStr(texto, vbNullChar) - 1)
    mMensagens = mMensagens + 1

    If GetDlgItem(caixa, ID_SIM) <> 0 Then
        botao = IIf(mResponderSim, ID_SIM, ID_NAO)
    ElseIf GetDlgItem(caixa, ID_OK) <> 0 Then
        botao = ID_OK
    Else
        botao = ID_CANCELA
    End If
    PostMessage caixa, WM_COMMAND, botao, GetDlgItem(caixa, botao)
End Sub

Private Sub Preparar(ByVal responderSim As Boolean)
    mResponderSim = responderSim
    mMensagem = ""
    mMensagens = 0
End Sub

Private Sub Clicar(ByVal botao As CommandButton)
    botao.Value = True
    DoEvents
End Sub

Private Sub Teclar(ByVal tecla As Long)
    Dim alvo As Long

    alvo = frmFornecedores.ActiveControl.hWnd
    PostMessage alvo, WM_KEYDOWN, tecla, 1
    PostMessage alvo, WM_KEYUP, tecla, &HC0000001
    DoEvents
    DoEvents
End Sub

Private Function Foco() As String
    Foco = frmFornecedores.ActiveControl.Name
End Function

' Os controles por onde o Tab passa, até voltar ao primeiro.
Private Function PercorrerComTab() As String
    Dim primeiro As String
    Dim i As Integer

    primeiro = Foco()
    For i = 1 To 40
        Teclar vbKeyTab
        PercorrerComTab = PercorrerComTab & " " & Foco()
        If Foco() = primeiro Then Exit For
    Next i
    PercorrerComTab = Mid$(PercorrerComTab, 2)
End Function

' Novo, Editar, Salvar, Cancelar e Excluir, na ordem: 1 é habilitado.
Private Function Botoes() As String
    With frmFornecedores
        Botoes = Abs(.cmdNovo.Enabled) & Abs(.cmdEditar.Enabled) & Abs(.cmdSalvar.Enabled) & _
            Abs(.cmdCancelar.Enabled) & Abs(.cmdExcluir.Enabled)
    End With
End Function

Private Sub Preencher(ByVal documento As String, ByVal razao As String, ByVal cidade As String)
    With frmFornecedores
        .txtDocumento.Text = documento
        .txtRazaoSocial.Text = razao
        .txtCidade.Text = cidade
        .cboUf.ListIndex = 8
    End With
End Sub

Private Sub TestarTela()
    Dim tela As frmFornecedores

    frmPrincipal.Show
    Clicar frmPrincipal.cmdFornecedores
    Set tela = frmFornecedores
    Conferir "o botão da janela principal abre a tela", frmPrincipal.ActiveForm.Name, "frmFornecedores"

    Conferir "tela vazia: só o Novo", Botoes(), "10000"
    Conferir "tela vazia: resultado", tela.lblResultado.Caption, "Nenhum fornecedor encontrado"
    Conferir "consulta: texto só para leitura", tela.txtRazaoSocial.Locked, True

    Teclar vbKeyF2
    Conferir "F2 inclui", tela.lblModo.Caption, " Incluindo um fornecedor"
    Conferir "inclusão: botões", Botoes(), "00110"
    Conferir "inclusão: UF de GO na posição 8", tela.cboUf.List(8), "GO"
    Conferir "pessoa jurídica pede CNPJ", tela.lblDocumento.Caption, "CNPJ: *"
    tela.cboPessoa.ListIndex = 1
    Conferir "pessoa física pede CPF", tela.lblDocumento.Caption, "CPF: *"
    tela.cboPessoa.ListIndex = 0

    tela.cboUf.SetFocus
    Teclar vbKeyF4
    Teclar vbKeyEscape
    Conferir "Esc com a lista aberta só fecha a lista", Botoes(), "00110"

    TestarFocoDosErros tela
    TestarFichaNaTela tela
    TestarListaNaTela tela
    TestarExclusaoESaida tela
End Sub

Private Sub ConferirFoco(ByVal nome As String, ByVal controle As String)
    Preparar False
    Teclar vbKeyF5
    Conferir nome & ": avisa uma vez", mMensagens, 1
    Conferir nome & ": foco", Foco(), controle
    Conferir nome & ": continua na inclusão", Botoes(), "00110"
End Sub

Private Sub TestarFocoDosErros(ByVal tela As frmFornecedores)
    ConferirFoco "documento vazio", "txtDocumento"
    tela.txtDocumento.Text = "11.222.333/0001-82"
    ConferirFoco "documento inválido", "txtDocumento"
    tela.txtDocumento.Text = "11.222.333/0001-81"
    ConferirFoco "razão social vazia", "txtRazaoSocial"
    tela.txtRazaoSocial.Text = "Joana D'Arc Rações"
    tela.txtCep.Text = "123"
    ConferirFoco "CEP curto", "txtCep"
    tela.txtCep.Text = "74000000"
    ConferirFoco "cidade vazia", "txtCidade"
    tela.txtCidade.Text = "Goiânia"
    ConferirFoco "UF vazia", "cboUf"
    tela.cboUf.ListIndex = 8
    tela.txtPrazo.Text = "x"
    ConferirFoco "prazo inválido", "txtPrazo"
    tela.txtPrazo.Text = "28"
    tela.txtPedidoMinimo.Text = "1,2,3"
    ConferirFoco "valor inválido", "txtPedidoMinimo"
    tela.txtPedidoMinimo.Text = "350"
End Sub

Private Sub TestarFichaNaTela(ByVal tela As frmFornecedores)
    Preparar False
    Teclar vbKeyF5
    Conferir "F5 salva sem mensagem", mMensagens, 0
    Conferir "salvo: volta à consulta", Botoes(), "11001"
    Conferir "salvo: código na ficha", tela.txtCodigo.Text, "1"
    Conferir "salvo: valor formatado", tela.txtPedidoMinimo.Text, "350,00"
    Conferir "salvo: CEP formatado", tela.txtCep.Text, "74000-000"
    Conferir "salvo: na lista", tela.grdLista.TextMatrix(1, 1), "Joana D'Arc Rações"
    Conferir "salvo: registro", tela.lblRegistro.Caption, " Registro 1 de 1"
    Conferir "salvo: resumo da janela principal", frmPrincipal.lblForn.Caption, "1"

    Teclar vbKeyF3
    Conferir "F3 edita", tela.lblModo.Caption, " Editando o fornecedor 1"
    Conferir "edição: botões da proposta", Botoes(), "10110"
    Conferir "edição: foco", Foco(), "txtRazaoSocial"
    Conferir "Tab segue a tela", PercorrerComTab(), "txtNomeFantasia txtInscricao txtCep txtNumero txtLogradouro " & _
        "txtComplemento txtBairro txtCidade cboUf txtContato txtTelefone txtEmail txtCelular txtPrazo " & _
        "txtPedidoMinimo txtObservacoes cmdNovo cmdSalvar cmdCancelar cmdFechar cboPor txtTexto cmdPesquisar " & _
        "chkInativos grdLista optAtivo cboPessoa txtDocumento txtRazaoSocial"
    tela.txtRazaoSocial.Text = "Outro nome"
    tela.optInativo.Value = True
    Teclar vbKeyEscape
    Conferir "Esc volta ao último dado salvo", tela.txtRazaoSocial.Text, "Joana D'Arc Rações"
    Conferir "Esc volta à situação salva", tela.optAtivo.Value, True
    Conferir "Esc volta à consulta", Botoes(), "11001"
    Conferir "Esc não grava", LerValor("SELECT razao_social FROM fornecedores WHERE id = 1"), "Joana D'Arc Rações"

    Clicar tela.cmdNovo
    Preencher "11222333000181", "Repetido", "Goiânia"
    Clicar tela.cmdSalvar
    ConferirTrecho "documento repetido é recusado na tela", mMensagem, "já é do fornecedor 1"
    Conferir "documento repetido: foco", Foco(), "txtDocumento"
    Clicar tela.cmdCancelar
    Conferir "cancelar a inclusão volta ao fornecedor marcado", tela.txtCodigo.Text, "1"

    Clicar tela.cmdNovo
    Preencher OUTRO_CNPJ, "Bicho Bom", "Anápolis"
    Clicar tela.cmdSalvar
    Conferir "segundo fornecedor salvo", tela.lblRegistro.Caption, " Registro 1 de 2"
End Sub

Private Sub TestarListaNaTela(ByVal tela As frmFornecedores)
    ' A lista está em ordem de nome: Bicho Bom (2) e Joana D'Arc (1).
    Preparar False
    tela.grdLista.SetFocus
    Teclar vbKeyDown
    Conferir "a lista abre a ficha", tela.txtCodigo.Text, "1"

    Clicar tela.cmdEditar
    tela.txtBairro.Text = "Centro"
    tela.grdLista.SetFocus
    Teclar vbKeyUp
    ConferirTrecho "trocar de ficha com alteração pergunta", mMensagem, "Descartar"
    Conferir "Não: fica na ficha", tela.txtBairro.Text, "Centro"
    Conferir "Não: a lista volta à linha da ficha", tela.grdLista.Row, 2
    Preparar False
    Clicar tela.cmdNovo
    Conferir "Novo com alteração pergunta", mMensagens, 1
    Conferir "Novo com Não: continua a edição", tela.lblModo.Caption, " Editando o fornecedor 1"
    tela.chkInativos.Value = vbUnchecked
    DoEvents
    Conferir "inativos com Não: a caixa volta", tela.chkInativos.Value, vbChecked
    Preparar True
    Teclar vbKeyUp
    Conferir "Sim: abre a outra ficha", tela.txtCodigo.Text, "2"

    Clicar tela.cmdEditar
    tela.optInativo.Value = True
    Clicar tela.cmdSalvar
    Conferir "inativo na lista", tela.grdLista.TextMatrix(1, 3), "Inativo"
    Conferir "conta o inativo", tela.lblResultado.Caption, "2 fornecedores encontrados, 1 inativo"
    Preparar False
    tela.chkInativos.Value = vbUnchecked
    DoEvents
    Conferir "sem os inativos", tela.lblResultado.Caption, "1 fornecedor encontrado"
    Conferir "sem os inativos: abre o que ficou", tela.txtCodigo.Text, "1"
    Clicar tela.cmdEditar
    tela.optInativo.Value = True
    Clicar tela.cmdSalvar
    Conferir "inativado some da lista e fica na ficha", tela.lblRegistro.Caption, " Fora da pesquisa atual"
    tela.chkInativos.Value = vbChecked
    DoEvents

    tela.txtTexto.Text = "d'arc"
    tela.txtTexto.SetFocus
    tela.cmdPesquisar.Value = True
    Conferir "busca com apóstrofo", tela.lblResultado.Caption, "1 fornecedor encontrado, 1 inativo"
    tela.cboPor.ListIndex = 2
    tela.txtTexto.Text = "anápolis"
    Clicar tela.cmdPesquisar
    Conferir "busca por cidade abre a ficha", tela.txtCodigo.Text, "2"
    tela.txtTexto.Text = "nada"
    Clicar tela.cmdPesquisar
    Conferir "busca sem resultado limpa a ficha", tela.txtRazaoSocial.Text & Botoes(), "10000"
    tela.txtTexto.Text = ""
    Clicar tela.cmdPesquisar
    Conferir "nenhuma pergunta sem alteração", mMensagens, 0
End Sub

Private Sub TestarExclusaoESaida(ByVal tela As frmFornecedores)
    Dim outra As Fornecedor

    Preparar False
    Clicar tela.cmdExcluir
    ConferirTrecho "excluir pergunta", mMensagem, "Excluir o fornecedor 2"
    Conferir "excluir com Não mantém", LerValor("SELECT COUNT(*) FROM fornecedores"), 2
    Preparar True
    Clicar tela.cmdExcluir
    Conferir "excluir com Sim apaga", LerValor("SELECT COUNT(*) FROM fornecedores WHERE id = 2"), 0
    Conferir "excluir abre o que ficou", tela.txtCodigo.Text, "1"

    Clicar tela.cmdEditar
    tela.txtRazaoSocial.Text = "Não salvo"
    Preparar False
    Clicar tela.cmdFechar
    ConferirTrecho "sair com alteração pergunta", mMensagem, "Descartar"
    Conferir "sair com Não mantém a tela", tela.txtRazaoSocial.Text, "Não salvo"
    Preparar False
    Unload frmPrincipal
    Conferir "fechar a principal também pergunta", mMensagens, 1
    Conferir "fechar a principal com Não mantém a edição", tela.lblModo.Caption, " Editando o fornecedor 1"
    Preparar True
    Clicar tela.cmdFechar
    LerFornecedor 1, outra
    Conferir "sair com Sim não grava", outra.RazaoSocial, "Joana D'Arc Rações"

    Preparar False
    frmFornecedores.Show
    DoEvents
    Conferir "reabrir mostra o que foi salvo", frmFornecedores.txtRazaoSocial.Text, "Joana D'Arc Rações"
    Conferir "reabrir mantém a inativação", frmFornecedores.optInativo.Value, True
    Clicar frmFornecedores.cmdEditar
    Clicar frmFornecedores.cmdFechar
    Conferir "sair sem alteração não pergunta", mMensagens, 0

    frmFornecedores.Show
    DoEvents
    ExcluirFornecedor 1
    Clicar frmFornecedores.cmdEditar
    ConferirTrecho "editar um excluído por outra máquina avisa", mMensagem, "não existe mais"
    Conferir "excluído por outra máquina: ficha limpa", frmFornecedores.txtRazaoSocial.Text & Botoes(), "10000"
End Sub
