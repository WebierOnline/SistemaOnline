Attribute VB_Name = "modExportarProdutos"
Option Explicit
'Exportação dos produtos para planilha (.csv separado por ";", abre direto no Excel).
'Usado pelo botão Exportar do Produtos_Cadastro (OnlineCommerce, PDV e Ordem de Serviço).
'Cada produto sai com o último custo e o último preço de venda (produtos_precos mais recente).
'Coluna que não existe no banco do cliente (ex.: cAtivSN/AnexoSN sem o script do Simples) sai em branco.

Private Const CAMPOS As String = "CODIGO,COD_BARRA,EAN,DESCRICAO,UNID_MEDIDA,QUANT_ESTOQUE,NCM,CFOP,ICMSCST,ICMSAliq,PISCST,PISAliq," & _
                                 "COFINSCST,COFINSAliq,IPICST,IPIAliq,CEST,IBSCBSCST,cClassTrib,ISCST,cClassTrib_IS," & _
                                 "fator_conversao_IS,tipo_calculo_is,cAtivSN,AnexoSN"

'Códigos que o Excel estragaria (tira zero à esquerda ou mostra 7,89E+12): saem como ="valor" (texto no Excel)
Private Const CAMPOS_TEXTO As String = ",COD_BARRA,EAN,NCM,CEST,ICMSCST,PISCST,COFINSCST,IPICST,IBSCBSCST,cClassTrib,ISCST,cClassTrib_IS,cAtivSN,"

'Alíquotas: sempre com 2 casas decimais na planilha
Private Const CAMPOS_ALIQ As String = ",ICMSAliq,PISAliq,COFINSAliq,IPIAliq,"

Public Sub ExportarProdutos()
Dim nEscolha As Integer
Dim sArquivo As String, sPasta As String, sDestino As String, sMsg As String
Dim nQtd As Long

On Error GoTo Falha
nEscolha = frmExportarProdutos.Perguntar()
Unload frmExportarProdutos
If nEscolha = 0 Then Exit Sub

Select Case nEscolha
   Case 1   'Salvar
      sPasta = ExpEscolherPasta()
      If sPasta = "" Then Exit Sub
   Case 2   'E-mail
      sDestino = ExpPedirEmail()
      If sDestino = "" Then Exit Sub
      sPasta = Environ$("TEMP")
   Case 3   'WhatsApp
      If Not LicTemWhatsApp() Then   'recurso WHATSAPP marcado no painel de licenças
         MsgBox LicMsgForaDoPlano("O envio pelo WhatsApp"), vbInformation, LIC_TITULO_RECURSO
         Exit Sub
      End If
      sDestino = ExpPedirCelular()
      If sDestino = "" Then Exit Sub
      sPasta = Environ$("TEMP")
End Select

If Right$(sPasta, 1) <> "\" Then sPasta = sPasta & "\"
sArquivo = sPasta & "Produtos_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".csv"

Screen.MousePointer = vbHourglass
nQtd = ExpGerarCsv(sArquivo)
Screen.MousePointer = vbDefault
If nQtd < 0 Then Exit Sub

Select Case nEscolha
   Case 1
      If MsgBox(nQtd & " produto(s) exportado(s) para:" & vbCrLf & vbCrLf & sArquivo & vbCrLf & vbCrLf & _
                "Abrir a planilha agora?", vbInformation + vbYesNo, "Exportar produtos") = vbYes Then
         CreateObject("WScript.Shell").Run """" & sArquivo & """", 1, False
      End If
   Case 2
      Screen.MousePointer = vbHourglass
      If ExpEnviarEmail(sDestino, sArquivo, sMsg) Then
         Screen.MousePointer = vbDefault
         MsgBox "Planilha com " & nQtd & " produto(s) enviada para " & sDestino & ".", vbInformation, "Exportar produtos"
      Else
         Screen.MousePointer = vbDefault
         MsgBox "Não foi possível enviar o e-mail:" & vbCrLf & vbCrLf & sMsg, vbExclamation, "Exportar produtos"
      End If
   Case 3
      Screen.MousePointer = vbHourglass
      If ZapOnlineEnviar(sDestino, "Planilha de produtos (" & nQtd & " produtos) - " & ExpEmpresa() & " - " & _
                         Format$(Now, "dd/mm/yyyy hh:nn"), sArquivo, sMsg) Then
         Screen.MousePointer = vbDefault
         MsgBox "Planilha com " & nQtd & " produto(s) enviada pelo WhatsApp.", vbInformation, "Exportar produtos"
      Else
         Screen.MousePointer = vbDefault
         MsgBox "Não foi possível enviar pelo WhatsApp:" & vbCrLf & vbCrLf & sMsg, vbExclamation, "Exportar produtos"
      End If
End Select
If nEscolha <> 1 Then
   On Error Resume Next
   Kill sArquivo   'arquivo temporário do envio
End If
Exit Sub

Falha:
Screen.MousePointer = vbDefault
MsgBox "Falha ao exportar os produtos: " & Err.Description, vbExclamation, "Exportar produtos"
End Sub

'Gera o .csv. Retorna quantos produtos (ou -1 se falhou, já avisando).
Private Function ExpGerarCsv(ByVal sArquivo As String) As Long
Dim r As ADODB.Recordset
Dim vCampos As Variant, i As Integer, n As Integer
Dim sSQL As String, sLinha As String, sExiste As String
Dim nQtd As Long

On Error GoTo Falha
ExpGerarCsv = -1

'Colunas que existem na tabela produtos deste banco
Set r = dbData.OpenRecordset("SELECT name FROM sys.columns WHERE object_id = OBJECT_ID('produtos')")
sExiste = ","
Do While Not r.EOF
   sExiste = sExiste & UCase$(r("name")) & ","
   r.MoveNext
Loop
r.Close

vCampos = Split(CAMPOS, ",")
sSQL = "SELECT "
For i = 0 To UBound(vCampos)
   If InStr(sExiste, "," & UCase$(vCampos(i)) & ",") > 0 Then
      sSQL = sSQL & "p." & vCampos(i) & ", "
   Else
      sSQL = sSQL & "NULL AS " & vCampos(i) & ", "
   End If
Next
sSQL = sSQL & "pr.CUSTO, pr.VALOR_VV FROM produtos p " & _
       "OUTER APPLY (SELECT TOP 1 x.CUSTO, x.VALOR_VV FROM produtos_precos x WHERE x.COD_PRODUTO = p.CODIGO " & _
       "ORDER BY x.DATA DESC, x.CODIGO DESC) pr ORDER BY p.DESCRICAO"
Set r = dbData.OpenRecordset(sSQL)

n = FreeFile
Open sArquivo For Output As #n
Print #n, Replace(CAMPOS, ",", ";") & ";CUSTO;VALOR_VV"
Do While Not r.EOF
   sLinha = ""
   For i = 0 To r.Fields.Count - 1
      If i > 0 Then sLinha = sLinha & ";"
      sLinha = sLinha & ExpValor(r.Fields(i))
   Next
   Print #n, sLinha
   nQtd = nQtd + 1
   r.MoveNext
Loop
Close #n
r.Close
Set r = Nothing
ExpGerarCsv = nQtd
Exit Function

Falha:
Screen.MousePointer = vbDefault
On Error Resume Next
Close #n
MsgBox "Falha ao gerar a planilha: " & Err.Description, vbExclamation, "Exportar produtos"
End Function

'Valor de uma coluna no formato do Excel brasileiro (decimal com vírgula; texto entre aspas quando precisa)
Private Function ExpValor(ByVal f As ADODB.Field) As String
Dim v As Variant, s As String
v = f.Value
If IsNull(v) Then Exit Function
Select Case f.Type
   Case adDecimal, adNumeric, adDouble, adSingle, adCurrency
      If InStr(1, CAMPOS_ALIQ, "," & f.Name & ",", vbTextCompare) > 0 Then
         'alíquota: sempre 2 casas e como texto, para o Excel mostrar 0,00 / 18,00 (e não 0 / 18)
         ExpValor = "=""" & Replace(Format$(v, "0.00"), ".", ",") & """"
      Else
         s = Format$(v, "0.00####")
         s = Replace(s, ".", ",")   'garante vírgula mesmo em Windows com ponto decimal
         ExpValor = s
      End If
   Case adInteger, adSmallInt, adTinyInt, adBigInt, adUnsignedTinyInt
      ExpValor = CStr(v)
   Case Else
      s = Trim$(CStr(v))
      If s = "" Then Exit Function
      If InStr(1, CAMPOS_TEXTO, "," & f.Name & ",", vbTextCompare) > 0 Then
         ExpValor = "=""" & Replace(s, """", "") & """"
      ElseIf InStr(s, ";") > 0 Or InStr(s, """") > 0 Or InStr(s, vbCr) > 0 Or InStr(s, vbLf) > 0 Then
         ExpValor = """" & Replace(Replace(Replace(s, """", """"""), vbCr, " "), vbLf, " ") & """"
      Else
         ExpValor = s
      End If
End Select
End Function

'Pasta onde salvar (padrão: Área de Trabalho). "" = cancelou.
Private Function ExpEscolherPasta() As String
Dim oShell As Object, oPasta As Object
On Error GoTo SemDialogo
Set oShell = CreateObject("Shell.Application")
Set oPasta = oShell.BrowseForFolder(0, "Escolha a pasta onde salvar a planilha de produtos:", &H41, 0)   '0 = Área de Trabalho
If oPasta Is Nothing Then Exit Function
ExpEscolherPasta = oPasta.Self.Path
Exit Function
SemDialogo:
ExpEscolherPasta = CreateObject("WScript.Shell").SpecialFolders("Desktop")
End Function

Private Function ExpPedirEmail() As String
Dim s As String
Do
   s = Trim$(InputBox("Informe o e-mail para enviar a planilha de produtos:", "Exportar produtos", s))
   If s = "" Then Exit Function
   If InStr(s, "@") > 1 And InStr(InStr(s, "@"), s, ".") > InStr(s, "@") + 1 And InStr(s, " ") = 0 Then
      ExpPedirEmail = s
      Exit Function
   End If
   MsgBox "E-mail inválido. Verifique e digite novamente.", vbExclamation, "Exportar produtos"
Loop
End Function

Private Function ExpPedirCelular() As String
Dim s As String, d As String, i As Integer
Do
   s = Trim$(InputBox("Informe o celular (com DDD) para enviar a planilha de produtos pelo WhatsApp:", "Exportar produtos", s))
   If s = "" Then Exit Function
   d = ""
   For i = 1 To Len(s)
      If Mid$(s, i, 1) Like "#" Then d = d & Mid$(s, i, 1)
   Next
   If Len(d) >= 10 And Len(d) <= 13 Then
      ExpPedirCelular = d
      Exit Function
   End If
   MsgBox "Celular inválido. Informe o número com DDD, ex.: (89) 9 9999-8888.", vbExclamation, "Exportar produtos"
Loop
End Function

Private Function ExpEmpresa() As String
ExpEmpresa = Trim$(CStr(SQLExecutaRetorno("SELECT TOP 1 FANTASIA FROM empresa", "FANTASIA", "")))
End Function

'Envia pela DLL da NF-e (mesmo caminho do e-mail das notas e do Resumo Fiscal)
Private Function ExpEnviarEmail(ByVal sPara As String, ByVal sAnexo As String, ByRef sMsg As String) As Boolean
Dim sistNFe As snfe.Util
Dim pathAnexo() As String, emailCC() As String
Dim sCorpo As String

On Error GoTo Falha
Set sistNFe = New snfe.Util
Call ConfiguraDLLNFeNFCe(55, "1", sistNFe, True)
ReDim emailCC(0)
emailCC(0) = sPara
ReDim pathAnexo(0)
pathAnexo(0) = sAnexo
sCorpo = "Segue em anexo a planilha de produtos (abre no Excel), gerada em " & Format$(Now, "dd/mm/yyyy hh:nn") & "." & _
         "<br><br>Atenciosamente, <br><br>" & Trim$(CStr(SQLExecutaRetorno("SELECT TOP 1 RAZAO FROM empresa", "RAZAO", "")))
ExpEnviarEmail = sistNFe.EmailEnviar(sPara, "Planilha de produtos - " & ExpEmpresa(), sCorpo, pathAnexo, emailCC)
If Not ExpEnviarEmail Then sMsg = "Confira o e-mail de envio na Configuração da NF-e (servidor SMTP, usuário e senha)."
Set sistNFe = Nothing
Exit Function
Falha:
sMsg = Err.Description
Set sistNFe = Nothing
End Function
