Attribute VB_Name = "modResumo"
Option Explicit

' Consultas do painel "Resumo de hoje" da janela principal.

Public Type ResumoDoDia
    Vendas As Long
    Total As Currency
    FornecedoresAtivos As Long
End Type

Public Function LerResumo(ByVal dia As Date) As ResumoDoDia
    Dim resumo As ResumoDoDia
    Dim dados As ADODB.Recordset

    Set dados = AbrirConsulta("SELECT COUNT(*) AS quantidade, SUM(total) AS soma FROM vendas " & _
        "WHERE situacao = ? AND finalizada_em >= ? AND finalizada_em < ?", _
        VENDA_FINALIZADA, InicioDoDia(dia), InicioDoDia(dia) + 1)
    resumo.Vendas = dados!quantidade
    ' SUM sem nenhuma venda é Null.
    If Not IsNull(dados!soma) Then resumo.Total = dados!soma
    dados.Close

    resumo.FornecedoresAtivos = LerValor("SELECT COUNT(*) FROM fornecedores WHERE ativo = ?", True)
    LerResumo = resumo
End Function

' As seis últimas vendas finalizadas no dia, da mais nova para a mais antiga.
Public Function LerUltimasVendas(ByVal dia As Date) As ADODB.Recordset
    Set LerUltimasVendas = AbrirConsulta("SELECT TOP 6 id, finalizada_em, total FROM vendas " & _
        "WHERE situacao = ? AND finalizada_em >= ? AND finalizada_em < ? " & _
        "ORDER BY finalizada_em DESC, id DESC", _
        VENDA_FINALIZADA, InicioDoDia(dia), InicioDoDia(dia) + 1)
End Function

Private Function InicioDoDia(ByVal dia As Date) As Date
    InicioDoDia = DateSerial(Year(dia), Month(dia), Day(dia))
End Function
