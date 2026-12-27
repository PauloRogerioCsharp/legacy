# Roteiro de teste manual: cadastro de fornecedores

Antes: compile `Legacy.vbp`, ou abra-o no VB6 e use F5. Feche o sistema e apague a pasta `dados`.
Documentos fictícios para usar: CNPJ `11.222.333/0001-81` e `11.444.777/0001-61`, CPF `529.982.247-25`.

## Gravação

| # | Passo | Resultado esperado |
|---|---|---|
| 1 | Abrir Cadastros > Fornecedores | Lista vazia, `Nenhum fornecedor encontrado`, e só o Novo habilitado |
| 2 | F2 | Barra `Incluindo um fornecedor`, foco em Pessoa, Salvar e Cancelar habilitados, os outros três não |
| 3 | Preencher CNPJ `11222333000181`, razão social `Ração D'Ávila`, cidade `Goiânia`, UF `GO`, prazo `28`, pedido mínimo `350` e F5 | Volta à consulta com código 1, CNPJ com pontuação e valor `350,00`. A lista e o resumo da janela principal mostram o fornecedor |
| 4 | F3, mudar a razão social e a situação para Inativo, Esc | Os dois voltam ao que estava salvo |
| 5 | F3, mudar o bairro, F5. Fechar o sistema e abrir de novo | O bairro novo continua |
| 6 | F3, marcar Inativo, F5. Fechar o sistema e abrir de novo | A lista mostra `Inativo`, e o resumo conta 0 ativos |
| 7 | Excluir e responder Não | Nada muda |
| 8 | Excluir e responder Sim. Fechar o sistema e abrir de novo | O fornecedor não volta |

## Validação

Em F2, com F5 a cada passo. Cada recusa mostra uma mensagem, leva o foco ao campo e não grava.

| # | Passo | Resultado esperado |
|---|---|---|
| 9 | Ficha vazia | Pede o CNPJ |
| 10 | CNPJ `11.222.333/0001-82` | CNPJ não é válido |
| 11 | Pessoa Física | O rótulo passa a `CPF: *`; o CNPJ digitado é recusado como CPF |
| 12 | CPF `529.982.247-25`, sem razão social | Pede a razão social |
| 13 | Razão social preenchida, CEP `123` | O CEP deve ter 8 números |
| 14 | CEP vazio, sem cidade; depois com cidade e sem UF | Pede a cidade; depois, a UF |
| 15 | Prazo `x` | O prazo deve ser um número inteiro, de 0 a 999 |
| 16 | Pedido mínimo `1,2,3` e depois `-1` | Valor recusado nos dois |
| 17 | Tudo certo e salvo. Novo com o mesmo CPF | Recusa e diz de qual fornecedor é o documento |

## Localizar

Com três fornecedores, um deles inativo e outro com apóstrofo e acento no nome.

| # | Passo | Resultado esperado |
|---|---|---|
| 18 | Clicar numa linha; andar com as setas | A ficha acompanha a linha, e a barra mostra `Registro N de 3` |
| 19 | Por Razão social, `d'ávila` e Enter | Só o fornecedor com esse nome |
| 20 | Por Documento, com e sem pontuação, e só um pedaço | Encontra nos três casos |
| 21 | Por Cidade, `goiânia` | Só os dessa cidade |
| 22 | Desmarcar Mostrar também os inativos | O inativo sai da lista e da contagem |
| 23 | Texto que não existe | `Nenhum fornecedor encontrado`, ficha vazia e só o Novo habilitado |

## Alteração não salva e Tab

| # | Passo | Resultado esperado |
|---|---|---|
| 24 | F3, mudar um campo e clicar em outra linha. Não; repetir com Sim | Não: fica na ficha, e a lista volta à linha dela. Sim: abre a outra |
| 25 | F3, mudar um campo e: Novo, Pesquisar, Fechar, o X da janela, Sair da principal | Todos perguntam antes de descartar |
| 26 | F3 sem mudar nada e Fechar | Fecha sem perguntar |
| 27 | F2, abrir a lista de UF e Esc | Só a lista fecha; a inclusão continua |
| 28 | F3 e Tab até voltar | Segue a tela, de cima para baixo e da esquerda para a direita, e pula Código e Cadastrado em |

## Testes automáticos

Cobrem as regras, o banco e a tela, com um banco próprio em `testes\dados`. Não rode junto com `LegacyTestes.exe`, que usa a mesma pasta.

```
"C:\Program Files (x86)\Microsoft Visual Studio\VB98\vb6.exe" /make testes\FornecedoresTestes.vbp /out testes.log
testes\FornecedoresTestes.exe
```

O resultado fica em `testes\fornecedores.log`. Com `/demo`, o programa só abre a tela com sete fornecedores fictícios.
