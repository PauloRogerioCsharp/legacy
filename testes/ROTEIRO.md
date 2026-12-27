# Roteiro de teste manual

Antes: compile `Legacy.vbp`, ou abra-o no VB6 e use F5. Feche o sistema e apague a pasta `dados`.

| # | Passo | Resultado esperado |
|---|---|---|
| 1 | Abrir `Legacy.vbp` no VB6 | Abre sem aviso de referência ou componente ausente |
| 2 | Executar sem a pasta `dados` | A janela abre, e `dados\legacy.mdb` passa a existir |
| 3 | Olhar o resumo de hoje | Vendas `0`, total `R$ 0,00`, fornecedores `0`, lista só com o cabeçalho |
| 4 | Olhar a barra de estado | `Pronto`, `Banco: dados\legacy.mdb`, `Caixa 01`, data e hora atuais |
| 5 | Cadastros > Fornecedores, o botão e Ctrl+F | Os três abrem a mesma janela de fornecedores |
| 6 | Vendas > PDV, o botão e Ctrl+P | Os três abrem a mesma janela do PDV; se ela não couber, a principal é maximizada |
| 7 | Com as duas abertas, Janela > Cascata e Lado a lado | As janelas se reorganizam, e o menu Janela lista as duas |
| 8 | Ajuda > Sobre e o botão Sobre | Mostram o nome e a versão |
| 9 | Atualizar resumo | A barra mostra `Resumo atualizado às` e a hora |
| 10 | Mudar o tamanho da janela | Banco, caixa e data seguem a margem direita |
| 11 | Sair pelo botão, abrir de novo | O banco é o mesmo: a data de criação do arquivo não muda, e os dados gravados continuam |
| 12 | Fechar, renomear `dados\legacy.mdb` e abrir | Pergunta se cria um banco novo. Com Não, o sistema encerra sem criar nada. Volte o nome depois |
| 13 | Abrir `dados\legacy.mdb` no Access em modo exclusivo e executar o sistema | Mensagem de banco bloqueado, com o caminho, e o sistema encerra |
| 14 | Trocar `dados\legacy.mdb` por um arquivo de texto e executar | Mensagem de arquivo que não é um banco válido, e o sistema encerra |

CPF e CNPJ ainda não têm tela: os casos válidos e inválidos estão nos testes automáticos (`LegacyTestes.vbp`).
