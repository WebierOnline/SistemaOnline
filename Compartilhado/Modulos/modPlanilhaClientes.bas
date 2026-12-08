Attribute VB_Name = "modPlanilhaClientes"
Option Explicit
'Planilha de clientes (.csv separado por ";", abre no Excel) - botões Exportar e Importar do Clientes_Cadastro.
'Exportar: só os clientes ativos (identificação, endereço e contato); salvar, e-mail ou WhatsApp (WhatsApp só com o recurso no plano).
'Importar (só usuário 1):
'  Atualizar lista: pelo CODIGO, grava o que mudou (não mexe no CODIGO; célula vazia = não altera).
'  Outro sistema:   cria os clientes com código novo; CPF/CNPJ que já existe (ou repetido na planilha) pula a linha.
'CPF/CNPJ, CEP e telefones voltam no formato do cadastro. Resumo para confirmar e relatório .csv ao lado da planilha.

Private Type CliOFN
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type
Private Declare Function CliGetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As CliOFN) As Long

Private Const TITULO As String = "Planilha de clientes"
Private Const CAMPOS As String = "CODIGO,Nome,CPF,RG,IE,TipoContribuinte,Tipo,Endereco,Numero,Complemento,Bairro,Cidade," & _
                                 "Estado,CEP,CodigoIBGE,Ponto_de_referencia,TELEFONE1,CELULAR,Correio_eletronico"
'Saem como ="valor" para o Excel não comer zeros nem virar 1,23E+13
Private Const CAMPOS_TEXTO As String = ",CPF,RG,IE,CEP,TELEFONE1,CELULAR,"

Private mCab As Object          'cabeçalho da planilha: NOME (maiúsculo) -> índice
Private mColTipo As Object      'colunas da tabela cliente: NOME -> "N"/"I"/"T"
Private mColTam As Object
Private mColNome As Object
Private mRel As String

'=============================================================================
' EXPORTAR
'=============================================================================
Public Sub ExportarClientes()
Dim nEscolha As Integer, sArquivo As String, sPasta As String, sDestino As String, sMsg As String
Dim nQtd As Long

On Error GoTo Falha
nEscolha = frmExportarProdutos.Perguntar(" Planilha de clientes (.csv do Excel) ", "Exportar clientes")
Unload frmExportarProdutos
If nEscolha = 0 Then Exit Sub

Select Case nEscolha
   Case 1
      sPasta = CliEscolherPasta()
      If sPasta = "" Then Exit Sub
   Case 2
      sDestino = CliPedirEmail()
      If sDestino = "" Then Exit Sub
      sPasta = Environ$("TEMP")
   Case 3
      If Not LicTemWhatsApp() Then
         MsgBox LicMsgForaDoPlano("O envio pelo WhatsApp"), vbInformation, LIC_TITULO_RECURSO
         Exit Sub
      End If
      sDestino = CliPedirCelular()
      If sDestino = "" Then Exit Sub
      sPasta = Environ$("TEMP")
End Select
If Right$(sPasta, 1) <> "\" Then sPasta = sPasta & "\"
sArquivo = sPasta & "Clientes_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".csv"

Screen.MousePointer = vbHourglass
nQtd = CliGerarCsv(sArquivo)
Screen.MousePointer = vbDefault
If nQtd < 0 Then Exit Sub

Select Case nEscolha
   Case 1
      If MsgBox(nQtd & " cliente(s) exportado(s) para:" & vbCrLf & vbCrLf & sArquivo & vbCrLf & vbCrLf & _
                "Abrir a planilha agora?", vbInformation + vbYesNo, TITULO) = vbYes Then
         CreateObject("WScript.Shell").Run """" & sArquivo & """", 1, False
      End If
   Case 2
      Screen.MousePointer = vbHourglass
      If CliEnviarEmail(sDestino, sArquivo, sMsg) Then
         Screen.MousePointer = vbDefault
         MsgBox "Planilha com " & nQtd & " cliente(s) enviada para " & sDestino & ".", vbInformation, TITULO
      Else
         Screen.MousePointer = vbDefault
         MsgBox "Não foi possível enviar o e-mail:" & vbCrLf & vbCrLf & sMsg, vbExclamation, TITULO
      End If
   Case 3
      Screen.MousePointer = vbHourglass
      If ZapOnlineEnviar(sDestino, "Planilha de clientes (" & nQtd & " clientes) - " & CliEmpresa() & " - " & _
                         Format$(Now, "dd/mm/yyyy hh:nn"), sArquivo, sMsg) Then
         Screen.MousePointer = vbDefault
         MsgBox "Planilha com " & nQtd & " cliente(s) enviada pelo WhatsApp.", vbInformation, TITULO
      Else
         Screen.MousePointer = vbDefault
         MsgBox "Não foi possível enviar pelo WhatsApp:" & vbCrLf & vbCrLf & sMsg, vbExclamation, TITULO
      End If
End Select
If nEscolha <> 1 Then
   On Error Resume Next
   Kill sArquivo
End If
Exit Sub
Falha:
Screen.MousePointer = vbDefault
MsgBox "Falha ao exportar os clientes: " & Err.Description, vbExclamation, TITULO
End Sub

Private Function CliGerarCsv(ByVal sArquivo As String) As Long
Dim r As ADODB.Recordset, vCampos As Variant, i As Integer, n As Integer
Dim sSQL As String, sLinha As String, nQtd As Long

On Error GoTo Falha
CliGerarCsv = -1
CliLerColunas
vCampos = Split(CAMPOS, ",")
sSQL = "SELECT "
For i = 0 To UBound(vCampos)
   If i > 0 Then sSQL = sSQL & ", "
   If mColTipo.Exists(UCase$(vCampos(i))) Then sSQL = sSQL & mColNome(UCase$(vCampos(i))) Else sSQL = sSQL & "NULL AS " & vCampos(i)
Next
sSQL = sSQL & " FROM cliente WHERE ISNULL(STATUS, 1) = 1 ORDER BY Nome"   'só os clientes ativos
Set r = dbData.OpenRecordset(sSQL)
n = FreeFile
Open sArquivo For Output As #n
Print #n, Replace(CAMPOS, ",", ";")
Do While Not r.EOF
   sLinha = ""
   For i = 0 To r.Fields.Count - 1
      If i > 0 Then sLinha = sLinha & ";"
      sLinha = sLinha & CliValorCsv(r.Fields(i), vCampos(i))
   Next
   Print #n, sLinha
   nQtd = nQtd + 1
   r.MoveNext
Loop
Close #n
r.Close
CliGerarCsv = nQtd
Exit Function
Falha:
Screen.MousePointer = vbDefault
On Error Resume Next
Close #n
MsgBox "Falha ao gerar a planilha: " & Err.Description, vbExclamation, TITULO
End Function

Private Function CliValorCsv(ByVal f As ADODB.Field, ByVal sCampo As String) As String
Dim v As Variant, s As String
v = f.Value
If IsNull(v) Then Exit Function
If UCase$(sCampo) = "STATUS" Then
   CliValorCsv = IIf(CBool(v), "ATIVO", "INATIVO")
   Exit Function
End If
Select Case f.Type
   Case adDecimal, adNumeric, adDouble, adSingle, adCurrency
      CliValorCsv = Replace(Format$(v, "0.00"), ".", ",")
   Case adInteger, adSmallInt, adTinyInt, adBigInt, adUnsignedTinyInt, adBoolean
      CliValorCsv = CStr(CLng(v))
   Case Else
      s = Trim$(Replace(Replace(CStr(v), vbCr, " "), vbLf, " "))
      If s = "" Then Exit Function
      If InStr(1, CAMPOS_TEXTO, "," & sCampo & ",", vbTextCompare) > 0 Then
         CliValorCsv = "=""" & Replace(s, """", "") & """"
      Else
         CliValorCsv = CliCsv(s)
      End If
End Select
End Function

'=============================================================================
' IMPORTAR
'=============================================================================
Public Sub ImportarClientes()
Dim nEscolha As Integer, sArquivo As String, vLinhas As Variant

On Error GoTo Falha
If vCodFunc <> 1 Then
   MsgBox "A importação de clientes é só para o usuário programador.", vbInformation, TITULO
   Exit Sub
End If
nEscolha = frmExportarProdutos.PerguntarImportacao("clientes")
Unload frmExportarProdutos
If nEscolha = 0 Then Exit Sub
sArquivo = CliEscolherArquivo()
If sArquivo = "" Then Exit Sub

Screen.MousePointer = vbHourglass
If Not CliLerPlanilha(sArquivo, vLinhas) Then Screen.MousePointer = vbDefault: Exit Sub
CliLerColunas
Screen.MousePointer = vbDefault
If nEscolha = 1 Then CliAtualizarLista sArquivo, vLinhas Else CliOutroSistema sArquivo, vLinhas
Exit Sub
Falha:
Screen.MousePointer = vbDefault
MsgBox "Falha na importação: " & Err.Description, vbExclamation, TITULO
End Sub

Private Sub CliAtualizarLista(ByVal sArquivo As String, vLinhas As Variant)
Dim r As ADODB.Recordset, vCampos As Variant, vCel As Variant
Dim i As Long, k As Integer, nCod As Long
Dim sCampo As String, sNovo As String, sAtual As String, sSet As String, sNome As String
Dim colSQL As New Collection, vSQL As Variant
Dim nClientes As Long, nCampos As Long, nNaoAchou As Long, nInvalidos As Long, nIgual As Long, bTrans As Boolean

If Not mCab.Exists("CODIGO") Then
   MsgBox "A planilha não tem a coluna CODIGO.", vbExclamation, TITULO
   Exit Sub
End If
vCampos = Split(CAMPOS, ",")
mRel = "CODIGO;NOME;SITUACAO;CAMPO;ANTES;DEPOIS" & vbCrLf

Screen.MousePointer = vbHourglass
For i = 1 To UBound(vLinhas)
   vCel = CliSepararCampos(vLinhas(i))
   nCod = Val(CliCel(vCel, "CODIGO"))
   If nCod <= 0 Then GoTo Proxima
   Set r = dbData.OpenRecordset("SELECT * FROM cliente WHERE codigo = " & nCod)
   If r.EOF Then
      nNaoAchou = nNaoAchou + 1
      CliRel nCod, CliCel(vCel, "NOME"), "NAO ENCONTRADO", "", "", ""
      r.Close
      GoTo Proxima
   End If
   sNome = "" & r("Nome")
   sSet = ""
   For k = 1 To UBound(vCampos)   '0 = CODIGO, não altera
      sCampo = UCase$(vCampos(k))
      If mCab.Exists(sCampo) And mColTipo.Exists(sCampo) Then
         sNovo = CliCel(vCel, sCampo)
         If sNovo <> "" Then
            sAtual = CliTextoBanco(r(mColNome(sCampo)), sCampo)
            If Not CliValido(sCampo, sNovo) Then
               nInvalidos = nInvalidos + 1
               CliRel nCod, sNome, "VALOR INVALIDO (nao alterado)", mColNome(sCampo), sAtual, sNovo
            ElseIf sAtual <> CliNormalizar(sCampo, sNovo) Then
               If sSet <> "" Then sSet = sSet & ", "
               sSet = sSet & mColNome(sCampo) & " = " & CliLiteral(sCampo, sNovo)
               nCampos = nCampos + 1
               CliRel nCod, sNome, "ALTERADO", mColNome(sCampo), sAtual, CliNormalizar(sCampo, sNovo)
            End If
         End If
      End If
   Next
   r.Close
   If sSet <> "" Then
      colSQL.Add "UPDATE cliente SET " & sSet & " WHERE codigo = " & nCod
      nClientes = nClientes + 1
   Else
      nIgual = nIgual + 1
   End If
Proxima:
Next
Screen.MousePointer = vbDefault

CliSalvarRelatorio sArquivo
If nClientes = 0 Then
   MsgBox "Nenhuma alteração encontrada na planilha." & vbCrLf & vbCrLf & "Clientes iguais: " & nIgual & vbCrLf & _
          "Não encontrados: " & nNaoAchou & vbCrLf & "Valores inválidos: " & nInvalidos & vbCrLf & vbCrLf & _
          "Relatório: " & CliArquivoRelatorio(sArquivo), vbInformation, TITULO
   Exit Sub
End If
If MsgBox("ATUALIZAR LISTA DE CLIENTES" & vbCrLf & vbCrLf & _
          "Clientes com alteração: " & nClientes & " (" & nCampos & " campo(s))" & vbCrLf & _
          "Clientes sem alteração: " & nIgual & vbCrLf & "Códigos não encontrados: " & nNaoAchou & vbCrLf & _
          "Valores inválidos (ignorados): " & nInvalidos & vbCrLf & vbCrLf & _
          "Relatório para conferir: " & CliArquivoRelatorio(sArquivo) & vbCrLf & vbCrLf & _
          "Gravar as alterações agora?", vbQuestion + vbYesNo + vbDefaultButton2, TITULO) = vbNo Then Exit Sub

On Error GoTo Falha
Screen.MousePointer = vbHourglass
dbData.Execute "BEGIN TRANSACTION"
bTrans = True
For Each vSQL In colSQL
   dbData.Execute CStr(vSQL)
Next
dbData.Execute "COMMIT TRANSACTION"
bTrans = False
Screen.MousePointer = vbDefault
CliFim nClientes & " cliente(s) atualizado(s).", sArquivo
Exit Sub
Falha:
Screen.MousePointer = vbDefault
If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
MsgBox "Falha ao gravar (nada foi alterado): " & Err.Description, vbExclamation, TITULO
End Sub

Private Sub CliOutroSistema(ByVal sArquivo As String, vLinhas As Variant)
Dim r As ADODB.Recordset, vCel As Variant, i As Long, k As Integer
Dim dicDocs As Object, sNome As String, sDoc As String
Dim colLinhas As New Collection, vItem As Variant
Dim nNovos As Long, nPulados As Long, nCod As Long, bTrans As Boolean

If Not mCab.Exists("NOME") Then
   MsgBox "A planilha não tem a coluna Nome.", vbExclamation, TITULO
   Exit Sub
End If
mRel = "LINHA;NOME;SITUACAO;CPF_CNPJ;MOTIVO" & vbCrLf

Screen.MousePointer = vbHourglass
Set dicDocs = CreateObject("Scripting.Dictionary")
Set r = dbData.OpenRecordset("SELECT codigo, nome, ISNULL(CPF, '') AS CPF FROM cliente")
Do While Not r.EOF
   sDoc = CliDigitos("" & r("CPF"))
   If CliDocValido(sDoc) And Not dicDocs.Exists(sDoc) Then dicDocs.Add sDoc, r("codigo") & " - " & r("nome")
   r.MoveNext
Loop
r.Close

For i = 1 To UBound(vLinhas)
   vCel = CliSepararCampos(vLinhas(i))
   sNome = UCase$(CliCel(vCel, "NOME"))
   If sNome = "" Then GoTo Proxima
   sDoc = CliDigitos(CliCel(vCel, "CPF"))
   If CliDocValido(sDoc) Then
      If dicDocs.Exists(sDoc) Then
         nPulados = nPulados + 1
         mRel = mRel & (i + 1) & ";" & CliCsv(sNome) & ";PULADO;" & CliDoc(sDoc) & ";" & CliCsv("CPF/CNPJ ja existe em " & dicDocs(sDoc)) & vbCrLf
         GoTo Proxima
      End If
      dicDocs.Add sDoc, "linha " & (i + 1) & " da planilha"
   End If
   colLinhas.Add vCel
   nNovos = nNovos + 1
   mRel = mRel & (i + 1) & ";" & CliCsv(sNome) & ";NOVO;" & CliDoc(sDoc) & ";" & vbCrLf
Proxima:
Next
Screen.MousePointer = vbDefault

CliSalvarRelatorio sArquivo
If nNovos = 0 Then
   MsgBox "Nenhum cliente novo para importar." & vbCrLf & vbCrLf & "Linhas puladas: " & nPulados & vbCrLf & vbCrLf & _
          "Relatório: " & CliArquivoRelatorio(sArquivo), vbInformation, TITULO
   Exit Sub
End If
If MsgBox("IMPORTAR CLIENTES DE OUTRO SISTEMA" & vbCrLf & vbCrLf & "Clientes novos: " & nNovos & vbCrLf & _
          "Linhas puladas (CPF/CNPJ já existente ou repetido): " & nPulados & vbCrLf & vbCrLf & _
          "Relatório para conferir: " & CliArquivoRelatorio(sArquivo) & vbCrLf & vbCrLf & _
          "Importar agora?", vbQuestion + vbYesNo + vbDefaultButton2, TITULO) = vbNo Then Exit Sub

On Error GoTo Falha
Screen.MousePointer = vbHourglass
dbData.Execute "BEGIN TRANSACTION"
bTrans = True
Set r = dbData.OpenRecordset("SELECT ISNULL(MAX(codigo), 0) AS m FROM cliente WITH (UPDLOCK, HOLDLOCK)")
nCod = r("m")
r.Close
For Each vItem In colLinhas
   nCod = nCod + 1
   dbData.Execute CliSqlNovo(nCod, vItem)
Next
dbData.Execute "COMMIT TRANSACTION"
bTrans = False
Screen.MousePointer = vbDefault
CliFim nNovos & " cliente(s) importado(s).", sArquivo
Exit Sub
Falha:
Screen.MousePointer = vbDefault
If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
MsgBox "Falha ao importar (nenhum cliente foi gravado): " & Err.Description, vbExclamation, TITULO
End Sub

Private Function CliSqlNovo(ByVal nCod As Long, vCel As Variant) As String
Dim sCols As String, sVals As String, vCampos As Variant, k As Integer, sCampo As String, sValor As String
Dim sDoc As String, nIbge As Long

sDoc = CliDigitos(CliCel(vCel, "CPF"))
CliAdd sCols, sVals, "CODIGO", CStr(nCod)
CliAdd sCols, sVals, "DATA_CADASTRO", "CONVERT(DATETIME, '" & Format$(Date, "dd/mm/yyyy") & "', 103)"
CliAdd sCols, sVals, "STATUS", "1"   'cliente importado entra sempre ativo
If CliCel(vCel, "TIPO") = "" Then CliAdd sCols, sVals, "TIPO", "N'" & IIf(Len(sDoc) = 14, "JURÍDICA", "FÍSICA") & "'"
If CliCel(vCel, "NUMERO") = "" Or Not CliValido("NUMERO", CliCel(vCel, "NUMERO")) Then CliAdd sCols, sVals, "NUMERO", "0"
If CliCel(vCel, "TIPOCONTRIBUINTE") = "" Or Not CliValido("TIPOCONTRIBUINTE", CliCel(vCel, "TIPOCONTRIBUINTE")) Then CliAdd sCols, sVals, "TIPOCONTRIBUINTE", "9"
If CliCel(vCel, "CODIGOIBGE") = "" Or Not CliValido("CODIGOIBGE", CliCel(vCel, "CODIGOIBGE")) Then
   nIbge = CliIbge(CliCel(vCel, "CIDADE"), CliCel(vCel, "ESTADO"))   'pela cidade/UF da tabela Cidade
   CliAdd sCols, sVals, "CODIGOIBGE", CStr(nIbge)
End If
CliAdd sCols, sVals, "LIMITE_CREDITO", "0"

vCampos = Split(CAMPOS, ",")
For k = 1 To UBound(vCampos)
   sCampo = UCase$(vCampos(k))
   sValor = CliCel(vCel, sCampo)
   If sValor <> "" Then
      If CliValido(sCampo, sValor) Then CliAdd sCols, sVals, sCampo, CliLiteral(sCampo, sValor)
   End If
Next
CliSqlNovo = "INSERT INTO cliente (" & sCols & ") VALUES (" & sVals & ")"
End Function

Private Sub CliAdd(sCols As String, sVals As String, ByVal sCampo As String, ByVal sLiteral As String)
sCampo = UCase$(sCampo)
If Not mColTipo.Exists(sCampo) Then Exit Sub
If InStr(1, "," & sCols & ",", "," & mColNome(sCampo) & ",", vbTextCompare) > 0 Then Exit Sub
If sCols <> "" Then sCols = sCols & ",": sVals = sVals & ", "
sCols = sCols & mColNome(sCampo)
sVals = sVals & sLiteral
End Sub

Private Function CliIbge(ByVal sCidade As String, ByVal sUF As String) As Long
Dim r As ADODB.Recordset
On Error GoTo Falha
If sCidade = "" Or sUF = "" Then Exit Function
Set r = dbData.OpenRecordset("SELECT TOP 1 CodigoMunicipio FROM Cidade WHERE Nome = N'" & Replace(sCidade, "'", "''") & "' AND UF = '" & Replace(UCase$(sUF), "'", "") & "'")
If Not r.EOF Then CliIbge = Val("" & r("CodigoMunicipio"))
r.Close
Falha:
End Function

'=============================================================================
' VALORES
'=============================================================================
Private Function CliDigitos(ByVal s As String) As String
Dim i As Long, c As String
For i = 1 To Len(s)
   c = Mid$(s, i, 1)
   If c Like "#" Then CliDigitos = CliDigitos & c
Next
End Function

Private Function CliDocValido(ByVal sDig As String) As Boolean
CliDocValido = (Len(sDig) = 11 Or Len(sDig) = 14) And Replace(sDig, "0", "") <> ""
End Function

'CPF 000.000.000-00 / CNPJ 00.000.000/0000-00 (como o cadastro grava)
Private Function CliDoc(ByVal sDig As String) As String
Select Case Len(sDig)
   Case 11: CliDoc = Mid$(sDig, 1, 3) & "." & Mid$(sDig, 4, 3) & "." & Mid$(sDig, 7, 3) & "-" & Mid$(sDig, 10, 2)
   Case 14: CliDoc = Mid$(sDig, 1, 2) & "." & Mid$(sDig, 3, 3) & "." & Mid$(sDig, 6, 3) & "/" & Mid$(sDig, 9, 4) & "-" & Mid$(sDig, 13, 2)
   Case Else: CliDoc = sDig
End Select
End Function

Private Function CliValido(ByVal sCampo As String, ByVal s As String) As Boolean
Dim d As String
d = CliDigitos(s)
Select Case sCampo
   Case "CPF": CliValido = (Len(d) = 11 Or Len(d) = 14 Or Len(d) = 0) And Len(s) > 0
   Case "CEP": CliValido = (Len(d) = 8)
   Case "TELEFONE1", "CELULAR": CliValido = (Len(d) >= 10 And Len(d) <= 11)
   Case "CODIGOIBGE": CliValido = (Len(d) = 7 And d = s)
   Case "NUMERO": CliValido = (d = s And Len(d) > 0 And Len(d) <= 9) Or UCase$(Replace(Replace(s, "/", ""), " ", "")) = "SN"
   Case "TIPOCONTRIBUINTE": CliValido = (s = "1" Or s = "2" Or s = "9")
   Case "STATUS": CliValido = InStr(",ATIVO,INATIVO,1,0,", "," & UCase$(s) & ",") > 0
   Case "TIPO": CliValido = InStr(",F,J,FISICA,JURIDICA,FÍSICA,JURÍDICA,", "," & UCase$(s) & ",") > 0
   Case "ESTADO": CliValido = (Len(s) = 2)
   Case "CORREIO_ELETRONICO": CliValido = (InStr(s, "@") > 1 And InStr(s, " ") = 0)
   Case Else: CliValido = True
End Select
If CliValido And sCampo = "CPF" And Len(d) = 0 Then CliValido = False
End Function

'Como o valor fica gravado
Private Function CliNormalizar(ByVal sCampo As String, ByVal s As String) As String
Dim d As String
d = CliDigitos(s)
Select Case sCampo
   Case "CPF": s = CliDoc(d)
   Case "CEP": s = Mid$(d, 1, 2) & "." & Mid$(d, 3, 3) & "-" & Mid$(d, 6, 3)
   Case "TELEFONE1", "CELULAR"
      If Len(d) = 11 Then s = "(" & Left$(d, 2) & ") " & Mid$(d, 3, 5) & "-" & Mid$(d, 8, 4) Else s = "(" & Left$(d, 2) & ") " & Mid$(d, 3, 4) & "-" & Mid$(d, 7, 4)
   Case "NUMERO": If d = "" Then s = "0" Else s = CStr(CLng(d))
   Case "STATUS": s = IIf(UCase$(s) = "ATIVO" Or s = "1", "1", "0")
   Case "TIPO": s = IIf(Left$(UCase$(s), 1) = "J", "JURÍDICA", "FÍSICA")
   Case "ESTADO": s = UCase$(s)
   Case Else   'nome, endereço, cidade etc. ficam como vieram (não muda maiúscula/minúscula do cadastro)
End Select
If mColTam.Exists(sCampo) Then
   If mColTam(sCampo) > 0 And Len(s) > mColTam(sCampo) Then s = Left$(s, mColTam(sCampo))
End If
CliNormalizar = s
End Function

Private Function CliLiteral(ByVal sCampo As String, ByVal s As String) As String
sCampo = UCase$(sCampo)
s = CliNormalizar(sCampo, s)
If mColTipo(sCampo) = "T" Then CliLiteral = "N'" & Replace(s, "'", "''") & "'" Else CliLiteral = s
End Function

'Valor do banco no mesmo formato de CliNormalizar (para comparar)
Private Function CliTextoBanco(ByVal f As ADODB.Field, ByVal sCampo As String) As String
If IsNull(f.Value) Then Exit Function
If sCampo = "STATUS" Then
   CliTextoBanco = IIf(CBool(f.Value), "1", "0")
Else
   CliTextoBanco = Trim$(CStr(f.Value))
End If
End Function

'=============================================================================
' PLANILHA / ARQUIVOS
'=============================================================================
Private Sub CliLerColunas()
Dim r As ADODB.Recordset, sNome As String, sTipo As String
Set mColTipo = CreateObject("Scripting.Dictionary")
Set mColTam = CreateObject("Scripting.Dictionary")
Set mColNome = CreateObject("Scripting.Dictionary")
Set r = dbData.OpenRecordset("SELECT COLUMN_NAME, DATA_TYPE, ISNULL(CHARACTER_MAXIMUM_LENGTH, 0) AS TAM FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'cliente'")
Do While Not r.EOF
   sNome = UCase$(r("COLUMN_NAME"))
   Select Case LCase$(r("DATA_TYPE"))
      Case "int", "smallint", "tinyint", "bigint", "bit": sTipo = "I"
      Case "decimal", "numeric", "money", "smallmoney", "float", "real": sTipo = "N"
      Case Else: sTipo = "T"
   End Select
   mColTipo(sNome) = sTipo
   mColTam(sNome) = CLng(r("TAM"))
   mColNome(sNome) = "" & r("COLUMN_NAME")
   r.MoveNext
Loop
r.Close
End Sub

Private Function CliEscolherArquivo() As String
Dim o As CliOFN
o.lStructSize = Len(o)
o.hwndOwner = Screen.ActiveForm.hWnd
o.lpstrFilter = "Planilha CSV (*.csv)" & vbNullChar & "*.csv" & vbNullChar & "Todos os arquivos (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
o.lpstrFile = String$(512, vbNullChar)
o.nMaxFile = 512
o.lpstrInitialDir = CreateObject("WScript.Shell").SpecialFolders("Desktop")
o.lpstrTitle = "Escolha a planilha de clientes (.csv)"
o.flags = &H1000 Or &H4 Or &H800
If CliGetOpenFileName(o) <> 0 Then CliEscolherArquivo = Left$(o.lpstrFile, InStr(o.lpstrFile, vbNullChar) - 1)
End Function

Private Function CliLerPlanilha(ByVal sArquivo As String, ByRef vLinhas As Variant) As Boolean
Dim st As Object, b As Variant, bUtf8 As Boolean, sTexto As String, vCab As Variant, i As Integer
On Error GoTo Falha
Set st = CreateObject("ADODB.Stream")
st.Type = 1
st.Open
st.LoadFromFile sArquivo
If st.Size >= 3 Then
   b = st.Read(3)
   bUtf8 = (b(0) = &HEF And b(1) = &HBB And b(2) = &HBF)
End If
st.Position = 0
st.Type = 2
st.Charset = IIf(bUtf8, "utf-8", "windows-1252")
sTexto = st.ReadText
st.Close
If Left$(sTexto, 1) = ChrW$(&HFEFF) Then sTexto = Mid$(sTexto, 2)
sTexto = Replace(Replace(sTexto, vbCrLf, vbLf), vbCr, vbLf)
Do While Right$(sTexto, 1) = vbLf
   sTexto = Left$(sTexto, Len(sTexto) - 1)
Loop
vLinhas = Split(sTexto, vbLf)
If UBound(vLinhas) < 1 Then
   MsgBox "A planilha está vazia (precisa do cabeçalho e de pelo menos um cliente).", vbExclamation, TITULO
   Exit Function
End If
Set mCab = CreateObject("Scripting.Dictionary")
vCab = CliSepararCampos(vLinhas(0))
For i = 0 To UBound(vCab)
   If Not mCab.Exists(UCase$(Trim$(vCab(i)))) Then mCab.Add UCase$(Trim$(vCab(i))), i
Next
If mCab.Count < 2 Then
   MsgBox "Não reconheci as colunas da planilha. Ela precisa estar separada por ponto e vírgula (;), como a do Exportar.", vbExclamation, TITULO
   Exit Function
End If
CliLerPlanilha = True
Exit Function
Falha:
MsgBox "Não foi possível ler a planilha: " & Err.Description, vbExclamation, TITULO
End Function

Private Function CliSepararCampos(ByVal sLinha As String) As Variant
Dim col As New Collection, s As String, c As String, i As Long, bAspas As Boolean, v() As String, n As Long
For i = 1 To Len(sLinha)
   c = Mid$(sLinha, i, 1)
   If bAspas Then
      If c = """" Then
         If Mid$(sLinha, i + 1, 1) = """" Then
            s = s & """"
            i = i + 1
         Else
            bAspas = False
         End If
      Else
         s = s & c
      End If
   ElseIf c = """" Then
      bAspas = True
   ElseIf c = ";" Then
      col.Add s
      s = ""
   Else
      s = s & c
   End If
Next
col.Add s
ReDim v(col.Count - 1)
For n = 1 To col.Count
   s = Trim$(col(n))
   If Left$(s, 1) = "=" Then s = Trim$(Mid$(s, 2))
   v(n - 1) = s
Next
CliSepararCampos = v
End Function

Private Function CliCel(vCel As Variant, ByVal sCampo As String) As String
Dim i As Integer
sCampo = UCase$(sCampo)
If Not mCab.Exists(sCampo) Then Exit Function
i = mCab(sCampo)
If i <= UBound(vCel) Then CliCel = Trim$(vCel(i))
End Function

Private Function CliCsv(ByVal s As String) As String
If InStr(s, ";") > 0 Or InStr(s, """") > 0 Then CliCsv = """" & Replace(s, """", """""") & """" Else CliCsv = s
End Function

Private Sub CliRel(ByVal nCod As Long, ByVal sNome As String, ByVal sSit As String, ByVal sCampo As String, ByVal sAntes As String, ByVal sDepois As String)
mRel = mRel & nCod & ";" & CliCsv(sNome) & ";" & sSit & ";" & sCampo & ";" & CliCsv(sAntes) & ";" & CliCsv(sDepois) & vbCrLf
End Sub

Private Function CliArquivoRelatorio(ByVal sArquivo As String) As String
Static sRel As String, sDe As String
If sDe <> sArquivo Then
   sDe = sArquivo
   sRel = Left$(sArquivo, InStrRev(sArquivo, ".") - 1) & "_resultado_" & Format$(Now, "yyyymmdd_hhnnss") & ".csv"
End If
CliArquivoRelatorio = sRel
End Function

Private Sub CliSalvarRelatorio(ByVal sArquivo As String)
Dim n As Integer
On Error Resume Next
n = FreeFile
Open CliArquivoRelatorio(sArquivo) For Output As #n
Print #n, mRel;
Close #n
End Sub

Private Sub CliFim(ByVal sMsg As String, ByVal sArquivo As String)
If MsgBox(sMsg & vbCrLf & vbCrLf & "Relatório: " & CliArquivoRelatorio(sArquivo) & vbCrLf & vbCrLf & _
          "Abrir o relatório?", vbInformation + vbYesNo, TITULO) = vbYes Then
   CreateObject("WScript.Shell").Run """" & CliArquivoRelatorio(sArquivo) & """", 1, False
End If
End Sub

Private Function CliEscolherPasta() As String
Dim oPasta As Object
On Error GoTo SemDialogo
Set oPasta = CreateObject("Shell.Application").BrowseForFolder(0, "Escolha a pasta onde salvar a planilha de clientes:", &H41, 0)
If oPasta Is Nothing Then Exit Function
CliEscolherPasta = oPasta.Self.Path
Exit Function
SemDialogo:
CliEscolherPasta = CreateObject("WScript.Shell").SpecialFolders("Desktop")
End Function

Private Function CliPedirEmail() As String
Dim s As String
Do
   s = Trim$(InputBox("Informe o e-mail para enviar a planilha de clientes:", TITULO, s))
   If s = "" Then Exit Function
   If InStr(s, "@") > 1 And InStr(InStr(s, "@"), s, ".") > InStr(s, "@") + 1 And InStr(s, " ") = 0 Then
      CliPedirEmail = s
      Exit Function
   End If
   MsgBox "E-mail inválido. Verifique e digite novamente.", vbExclamation, TITULO
Loop
End Function

Private Function CliPedirCelular() As String
Dim s As String, d As String
Do
   s = Trim$(InputBox("Informe o celular (com DDD) para enviar a planilha de clientes pelo WhatsApp:", TITULO, s))
   If s = "" Then Exit Function
   d = CliDigitos(s)
   If Len(d) >= 10 And Len(d) <= 13 Then
      CliPedirCelular = d
      Exit Function
   End If
   MsgBox "Celular inválido. Informe o número com DDD, ex.: (89) 9 9999-8888.", vbExclamation, TITULO
Loop
End Function

Private Function CliEmpresa() As String
CliEmpresa = Trim$(CStr(SQLExecutaRetorno("SELECT TOP 1 FANTASIA FROM empresa", "FANTASIA", "")))
End Function

Private Function CliEnviarEmail(ByVal sPara As String, ByVal sAnexo As String, ByRef sMsg As String) As Boolean
Dim sistNFe As snfe.Util, pathAnexo() As String, emailCC() As String, sCorpo As String
On Error GoTo Falha
Set sistNFe = New snfe.Util
Call ConfiguraDLLNFeNFCe(55, "1", sistNFe, True)
ReDim emailCC(0)
emailCC(0) = sPara
ReDim pathAnexo(0)
pathAnexo(0) = sAnexo
sCorpo = "Segue em anexo a planilha de clientes (abre no Excel), gerada em " & Format$(Now, "dd/mm/yyyy hh:nn") & "." & _
         "<br><br>Atenciosamente, <br><br>" & Trim$(CStr(SQLExecutaRetorno("SELECT TOP 1 RAZAO FROM empresa", "RAZAO", "")))
CliEnviarEmail = sistNFe.EmailEnviar(sPara, "Planilha de clientes - " & CliEmpresa(), sCorpo, pathAnexo, emailCC)
If Not CliEnviarEmail Then sMsg = "Confira o e-mail de envio na Configuração da NF-e (servidor SMTP, usuário e senha)."
Set sistNFe = Nothing
Exit Function
Falha:
sMsg = Err.Description
Set sistNFe = Nothing
End Function
