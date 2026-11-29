Attribute VB_Name = "modFaturaTarifa"
Option Explicit

'Tarifas e taxas da fatura de agua. Vem da tabela FATURA_TARIFA (cadastro em Fatura_Tarifa):
'vale a linha de VIGENCIA mais recente que ja comecou na data de referencia.
'Se a tabela estiver vazia/inexistente, usa os valores padrao abaixo (os que eram fixos no sistema).

Public Type TTarifa
    Codigo As Long          'CODIGO da linha usada (0 = valores padrao, sem cadastro)
    Limite As Long          'consumo minimo cobrado, em m3
    PFAte As Currency       'pessoa fisica: R$/m3 ate o limite
    PFAcima As Currency     'pessoa fisica: R$/m3 acima do limite
    PJAte As Currency       'pessoa juridica: R$/m3 ate o limite
    PJAcima As Currency     'pessoa juridica: R$/m3 acima do limite
    TxHidrometro As Currency
    TxReligacao As Currency
    TxDesligamento As Currency
    MultaPerc As Double     'multa por atraso (% do total)
    JurosDia As Double      'juros por dia de atraso (% do total)
    DiaVenc As Long         'dia do vencimento
    DiaCorte As Long        'leitura depois deste dia vence no mes seguinte
End Type

Private Function Tarifa_Padrao() As TTarifa
Dim t As TTarifa

t.Codigo = 0
t.Limite = 10
t.PFAte = 6
t.PFAcima = 6.5
t.PJAte = 7
t.PJAcima = 7.5
t.TxHidrometro = 56
t.TxReligacao = 10
t.TxDesligamento = 10
t.MultaPerc = 2
t.JurosDia = 0.2
t.DiaVenc = 10
t.DiaCorte = 5
Tarifa_Padrao = t
End Function

Public Function Tarifa_Vigente(Optional ByVal dRef As Variant) As TTarifa
'tarifa em vigor na data dRef (padrao: hoje)
Dim t As TTarifa
Dim r As ADODB.Recordset
Dim d As Date

t = Tarifa_Padrao()
If IsMissing(dRef) Then
    d = Date
ElseIf IsDate(dRef) Then
    d = CDate(dRef)
Else
    d = Date
End If

On Error GoTo semTabela
Set r = dbData.OpenRecordset("SELECT TOP 1 * FROM FATURA_TARIFA WHERE VIGENCIA <= '" & Format$(d, "yyyymmdd") & "' ORDER BY VIGENCIA DESC, CODIGO DESC")
If r.EOF Then
    'nenhuma vigencia ja comecada nessa data (fatura antiga): usa a mais antiga cadastrada
    If r.State <> 0 Then r.Close
    Set r = dbData.OpenRecordset("SELECT TOP 1 * FROM FATURA_TARIFA ORDER BY VIGENCIA ASC, CODIGO ASC")
End If
If Not r.EOF Then
    t.Codigo = CLng(r("CODIGO"))
    t.Limite = CLng(r("LIMITE_M3"))
    t.PFAte = CCur(r("PF_ATE"))
    t.PFAcima = CCur(r("PF_ACIMA"))
    t.PJAte = CCur(r("PJ_ATE"))
    t.PJAcima = CCur(r("PJ_ACIMA"))
    t.TxHidrometro = CCur(r("TX_HIDROMETRO"))
    t.TxReligacao = CCur(r("TX_RELIGACAO"))
    t.TxDesligamento = CCur(r("TX_DESLIGAMENTO"))
    t.MultaPerc = CDbl(r("MULTA_PERC"))
    t.JurosDia = CDbl(r("JUROS_DIA_PERC"))
    t.DiaVenc = CLng(r("DIA_VENCIMENTO"))
    t.DiaCorte = CLng(r("DIA_CORTE"))
End If
If r.State <> 0 Then r.Close
Set r = Nothing
Tarifa_Vigente = t
Exit Function

semTabela:
'tabela ainda nao criada (script Fatura_Tarifa.sql): segue com os valores padrao
Tarifa_Vigente = Tarifa_Padrao()
End Function

Public Function Tarifa_MultaPerc() As Double
Dim t As TTarifa
t = Tarifa_Vigente()
Tarifa_MultaPerc = t.MultaPerc
End Function

Public Function Tarifa_JurosDia() As Double
Dim t As TTarifa
t = Tarifa_Vigente()
Tarifa_JurosDia = t.JurosDia
End Function

Public Function Tarifa_TextoMultaJuros() As String
'texto impresso na fatura sobre o atraso, com a multa e o juros da tarifa vigente (ex.: "multa de 2% e juros ao dia de 0,2%.")
Dim tr As TTarifa
tr = Tarifa_Vigente()
Tarifa_TextoMultaJuros = "   multa de " & CStr(Round(tr.MultaPerc, 3)) & "% e juros ao dia de " & CStr(Round(tr.JurosDia, 3)) & "%."
End Function
