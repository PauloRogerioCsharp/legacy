# legacy

Gestão da Loja: aplicação de demonstração em Visual Basic 6, com cadastro de fornecedores e PDV de vendas.
Os dados ficam num arquivo Access local, sem servidor. Produtos e documentos são fictícios, e nada aqui tem valor fiscal.

## Requisitos

- Windows com o Visual Basic 6.0 (SP6), para abrir e compilar.
- `MSFLXGRD.OCX` registrado. Acompanha o VB6.
- ADO, ADOX e o provedor Jet 4.0 (32 bits). Já vêm no Windows.
- Permissão de gravação na pasta do sistema, onde nasce `dados\legacy.mdb`.

## Abrir e executar

1. Abra `Legacy.vbp` no VB6 e tecle F5. A partida é em `Sub Main`.
2. Na primeira execução o sistema cria a pasta `dados`, o banco, as tabelas e nove produtos de exemplo.
3. Nas seguintes, abre o banco que já existe e preserva os dados.

Se a pasta `dados` existe e o arquivo sumiu, o sistema pergunta antes de criar um banco novo, para a perda não passar despercebida.
Para recomeçar do zero, feche o sistema e apague a pasta `dados`.

## Compilar

Na raiz do repositório:

```
"C:\Program Files (x86)\Microsoft Visual Studio\VB98\vb6.exe" /make Legacy.vbp /out compilacao.log
```

O resultado é `Legacy.exe`, na raiz. O executável, o log e o banco não são versionados.

## Testar

Os módulos comuns têm testes sem tela, que usam um banco próprio em `testes\dados`:

```
"C:\Program Files (x86)\Microsoft Visual Studio\VB98\vb6.exe" /make testes\LegacyTestes.vbp /out testes.log
testes\LegacyTestes.exe
```

O resultado sai em `testes\resultado.txt`; a última linha traz a contagem. As telas seguem o
[roteiro de teste manual](testes/ROTEIRO.md).

## Organização

| Pasta | Conteúdo |
|---|---|
| `modulos` | `modPrincipal` (partida), `modConexao`, `modBanco`, `modErros`, `modFormatos`, `modValidacao`, `modResumo`, `modFornecedores`, `modVendas` |
| `formularios` | `frmPrincipal` (janela MDI), `frmFornecedores`, `frmPdv`, `frmBuscaProduto`, `frmPagamento`, `frmRecibo` |
| `testes` | Testes dos módulos comuns e o roteiro manual |

`modFornecedores`, `modVendas` e os cinco formulários além da janela principal ainda são esqueletos já registrados no
projeto e no menu: completá-los não exige mexer no `.vbp`.

### O que os módulos comuns oferecem

| Para | Use |
|---|---|
| Consultar | `AbrirConsulta(sql, valores...)`, `LerValor(sql, valores...)` |
| Gravar | `Executar(sql, valores...)`, `UltimoCodigo()`, `NuloSeVazio(texto)` |
| Agrupar gravações | `IniciarTransacao`, `ConfirmarTransacao`, `DesfazerTransacao` |
| Tratar erro | `DesfazerTransacao` e depois `MostrarErro "gravar o fornecedor"`; mensagem própria com `Err.Raise ERRO_LEGACY` |
| Formatar | `FormatarMoeda`, `FormatarValor`, `LerMoeda`, `FormatarData`, `FormatarHora`, `FormatarNumeroDaVenda`, `FormatarCaixa`, `FormatarDocumento` |
| Validar | `CpfValido`, `CnpjValido`, `LimparDocumento` |
| Atualizar a janela principal | `frmPrincipal.AtualizarResumo`, `frmPrincipal.MostrarSituacao "texto"` |

Valores entram no SQL só por `?`, na ordem, nunca concatenados:

```vb
Executar "UPDATE fornecedores SET ativo = ? WHERE id = ?", False, 3
```

## Regras dos fontes

- `.vbp`, `.bas` e `.frm` em Windows-1252 com CRLF. O `.gitattributes` guarda os bytes como estão.
- `Option Explicit` em todo módulo.
- Só controles nativos e o `MSFLXGRD.OCX`, sem `.frx`.
