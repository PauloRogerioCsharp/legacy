# Roteiro de teste manual do PDV

Antes: compile `Legacy.vbp`, ou abra-o no VB6 e use F5. Feche o sistema e apague a pasta `dados`, para começar com os
nove produtos de exemplo. Os cálculos, as recusas e a gravação também têm testes automáticos, no fim desta página.

## Venda do exemplo

| # | Passo | Resultado esperado |
|---|---|---|
| 1 | Abrir o PDV (Ctrl+P) | `Venda 000001`, faixa `VENDA ABERTA`, foco no código, `Nova venda (F2)` desabilitado |
| 2 | Digitar `1001` e Enter | Item 1, R$ 64,90. O painel mostra o nome, a unidade e o estoque 18. O código fica vazio, com o foco |
| 3 | Código `1012`, quantidade `3`, Enter | Item 2, total 55,50 |
| 4 | F6, digitar `5,50`, OK | Desconto 5,50 e total 50,00 no item 2 |
| 5 | Lançar `1020` com 1, `1033` com 2 e `2000000010076` com 2 | O código de barras traz o 1007. Itens / volumes `5 / 9` |
| 6 | Conferir o resumo | Subtotal 233,70, desconto -5,50, total **R$ 228,20** |
| 7 | F10 | Abre `Finalizar venda 000001` com R$ 228,20 e a falta já sugerida no valor |
| 8 | Alt+2, valor `100`, Enter | Cartão de débito, 1 x, 100,00. Falta 128,20 |
| 9 | Alt+1, valor `150`, Enter | Pago 250,00, falta 0,00, troco **R$ 21,80** |
| 10 | F10 | Abre o recibo, com `RECIBO SEM VALOR FISCAL`, os cinco itens, os dois pagamentos e o troco |
| 11 | Olhar a janela principal | O resumo já conta a venda; `Atualizar resumo` mantém 1 venda e R$ 228,20 |
| 12 | Enter no recibo | Começa a `Venda 000002`, vazia |
| 13 | Lançar `1007` | O painel mostra estoque 32 |

## Recusas

Na tela do PDV a recusa sai em vermelho na faixa de mensagem, com um aviso sonoro, e nada é lançado.

| # | Passo | Resultado esperado |
|---|---|---|
| 14 | Código `9999` e Enter | `Produto não encontrado: 9999.` |
| 15 | Código `1001`, quantidade `0` | `A quantidade deve ser maior que zero.` |
| 16 | Código `1019` (sem estoque) | `Estoque insuficiente` |
| 17 | `1020` com quantidade 10, depois mais 10 | A segunda é recusada: conta o que já está na venda |
| 18 | F6 com um valor maior que o do item | `O desconto não pode passar do valor do item` |
| 19 | F10 sem nenhum item | `Lance ao menos um item antes de finalizar.` |
| 20 | CPF `111.111.111-11` e F10 | CPF recusado, com o foco no campo |
| 21 | No pagamento, F10 com valor faltando | `Falta receber R$ ...`, e a venda não é gravada |
| 22 | Cartão ou Pix acima da falta | `Só dinheiro gera troco`, com o valor máximo |

## Teclas e janelas

| # | Passo | Resultado esperado |
|---|---|---|
| 23 | F4, digitar `ra`, Enter | Cinco produtos; `Raspadeira de pelos`, sem estoque, em vermelho |
| 24 | Seta para baixo e Enter | O código volta ao PDV, com o foco na quantidade |
| 25 | Selecionar um item na lista e teclar Del com o código vazio | O item sai, e os seguintes sobem |
| 26 | Del dentro do nome, do CPF ou da quantidade | Só edita o texto |
| 27 | Forma `Cartão de crédito` | `Parcelas` habilita, de 1 x a 12 x; nas outras formas fica desabilitado |
| 28 | Retirar pagamento | A linha sai, e a falta é recalculada |
| 29 | Voltar (Esc) com pagamento informado | Pergunta antes de descartar. A venda continua aberta |
| 30 | F8 com itens, Sim | Faixa `VENDA CANCELADA`, só `Nova venda` e `Fechar PDV` habilitados. O estoque não muda |
| 31 | Fechar o PDV, ou o sistema, com itens lançados | Pergunta antes de descartar. Com Não, tudo continua aberto |

## Impressão e falha na gravação

| # | Passo | Resultado esperado |
|---|---|---|
| 32 | No recibo, Imprimir, com `Microsoft Print to PDF` como impressora padrão | O PDF traz o mesmo texto da tela, sem acento e com o aviso de sem valor fiscal |
| 33 | Imprimir sem nenhuma impressora instalada | Mensagem de impressora ausente; o recibo continua aberto |
| 34 | Com a venda no pagamento, zerar em outro programa o estoque de um item e confirmar | `Estoque insuficiente`. `vendas`, `itens_venda`, `pagamentos` e os estoques ficam como estavam |

## Testes automáticos

Na raiz do repositório. Usam um banco próprio em `testes\dados`, o mesmo do `LegacyTestes`: execute um de cada vez.

```
"C:\Program Files (x86)\Microsoft Visual Studio\VB98\vb6.exe" /make testes\VendasTestes.vbp /out testes-vendas.log
testes\VendasTestes.exe
```

O resultado sai em `testes\resultado-vendas.log`; a última linha traz a contagem.
