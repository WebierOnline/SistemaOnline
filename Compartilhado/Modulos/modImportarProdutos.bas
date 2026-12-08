Attribute VB_Name = "modImportarProdutos"
Option Explicit
'Importação da planilha de produtos (.csv no formato do Exportar: ";" e colunas pelo nome do cabeçalho).
'Botão Importar do Produtos_Cadastro, só para o usuário 1 (programador).
'  Atualizar lista: pelo CODIGO, grava o que mudou no cadastro/tributos (ex.: planilha corrigida pelo contador).
'                   Não mexe em CODIGO, COD_BARRA, EAN, QUANT_ESTOQUE, CUSTO e VALOR_VV. Célula vazia = não altera.
'  Outro sistema:   cria os produtos com código novo, estoque inicial (CADASTRO) e preço (CUSTO e VALOR_VV).
'                   EAN/código de barras válido que já existe (ou repetido na planilha) pula a linha.
'Antes de gravar mostra o resumo; o resultado fica num relatório .csv ao lado da planilha.

Private Type ImpOFN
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
Private Declare Function ImpGetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As ImpOFN) As Long

Private Const TITULO As String = "Importar produtos"

'Campos que o "Atualizar lista" pode mudar (os demais da planilha são ignorados)
Private Const CAMPOS_ATUALIZAR As String = "DESCRICAO,UNID_MEDIDA,NCM,CFOP,ICMSCST,ICMSAliq,PISCST,PISAliq,COFINSCST,COFINSAliq," & _
                                          "IPICST,IPIAliq,CEST,IBSCBSCST,cClassTrib,ISCST,cClassTrib_IS,fator_conversao_IS," & _
                                          "tipo_calculo_is,cAtivSN,AnexoSN"

Private mCab As Object          'cabeçalho da planilha: NOME (maiúsculo) -> índice da coluna
Private mColTipo As Object      'colunas da tabela produtos: NOME (maiúsculo) -> "N" número / "I" inteiro / "T" texto
Private mColTam As Object       'tamanho máximo das colunas de texto
Private mColNome As Object      'NOME (maiúsculo) -> nome como está no banco
Private mRel As String          'linhas do relatório

Public Sub ImportarProdutos()
Dim nEscolha As Integer, sArquivo As String
Dim vLinhas As Variant

On Error GoTo Falha
If vCodFunc <> 1 Then
   MsgBox "A importação de produtos é só para o usuário programador.", vbInformation, TITULO
   Exit Sub
End If
nEscolha = frmExportarProdutos.PerguntarImportacao()
Unload frmExportarProdutos
If nEscolha = 0 Then Exit Sub

sArquivo = ImpEscolherArquivo()
If sArquivo = "" Then Exit Sub

Screen.MousePointer = vbHourglass
If Not ImpLerPlanilha(sArquivo, vLinhas) Then Screen.MousePointer = vbDefault: Exit Sub
ImpLerColunasProdutos
Screen.MousePointer = vbDefault

If nEscolha = 1 Then
   ImpAtualizarLista sArquivo, vLinhas
Else
   ImpOutroSistema sArquivo, vLinhas
End If
Exit Sub

Falha:
Screen.MousePointer = vbDefault
MsgBox "Falha na importação: " & Err.Description, vbExclamation, TITULO
End Sub

'=============================================================================
' ATUALIZAR LISTA (pelo CODIGO)
'=============================================================================
Private Sub ImpAtualizarLista(ByVal sArquivo As String, vLinhas As Variant)
Dim r As ADODB.Recordset
Dim vCampos As Variant, vCel As Variant
Dim i As Long, k As Integer, nCod As Long
Dim sCampo As String, sNovo As String, sAtual As String, sSet As String, sDescr As String
Dim colSQL As New Collection
Dim nProdutos As Long, nCampos As Long, nNaoAchou As Long, nInvalidos As Long, nIgual As Long
Dim bTrans As Boolean, vSQL As Variant

If Not mCab.Exists("CODIGO") Then
   MsgBox "A planilha não tem a coluna CODIGO.", vbExclamation, TITULO
   Exit Sub
End If
vCampos = Split(CAMPOS_ATUALIZAR, ",")
mRel = "CODIGO;DESCRICAO;SITUACAO;CAMPO;ANTES;DEPOIS" & vbCrLf

Screen.MousePointer = vbHourglass
For i = 1 To UBound(vLinhas)
   vCel = ImpSepararCampos(vLinhas(i))
   If ImpCel(vCel, "CODIGO") = "" Then GoTo Proxima
   nCod = Val(ImpCel(vCel, "CODIGO"))
   If nCod <= 0 Then GoTo Proxima

   Set r = dbData.OpenRecordset("SELECT * FROM produtos WHERE codigo = " & nCod)
   If r.EOF Then
      nNaoAchou = nNaoAchou + 1
      ImpRel nCod, ImpCel(vCel, "DESCRICAO"), "NAO ENCONTRADO", "", "", ""
      r.Close
      GoTo Proxima
   End If
   sDescr = "" & r("DESCRICAO")
   sSet = ""
   For k = 0 To UBound(vCampos)
      sCampo = UCase$(vCampos(k))
      If mCab.Exists(sCampo) And mColTipo.Exists(sCampo) Then
         sNovo = ImpCel(vCel, sCampo)
         If sNovo <> "" Then
            sAtual = ImpTextoBanco(r(mColNome(sCampo)))
            If Not ImpValorValido(sCampo, sNovo) Then
               nInvalidos = nInvalidos + 1
               ImpRel nCod, sDescr, "VALOR INVALIDO (nao alterado)", mColNome(sCampo), sAtual, sNovo
            ElseIf Not ImpIgual(sCampo, sAtual, sNovo) Then
               If sSet <> "" Then sSet = sSet & ", "
               sSet = sSet & mColNome(sCampo) & " = " & ImpLiteral(sCampo, sNovo)
               nCampos = nCampos + 1
               ImpRel nCod, sDescr, "ALTERADO", mColNome(sCampo), sAtual, ImpNormalizar(sCampo, sNovo)
            End If
         End If
      End If
   Next
   r.Close
   If sSet <> "" Then
      colSQL.Add "UPDATE produtos SET " & sSet & " WHERE codigo = " & nCod
      nProdutos = nProdutos + 1
   Else
      nIgual = nIgual + 1
   End If
Proxima:
Next
Set r = Nothing
Screen.MousePointer = vbDefault

ImpSalvarRelatorio sArquivo
If nProdutos = 0 Then
   MsgBox "Nenhuma alteração encontrada na planilha." & vbCrLf & vbCrLf & _
          "Produtos iguais: " & nIgual & vbCrLf & "Não encontrados: " & nNaoAchou & vbCrLf & "Valores inválidos: " & nInvalidos & _
          vbCrLf & vbCrLf & "Relatório: " & ImpArquivoRelatorio(sArquivo), vbInformation, TITULO
   Exit Sub
End If
If MsgBox("ATUALIZAR LISTA DE PRODUTOS" & vbCrLf & vbCrLf & _
          "Produtos com alteração: " & nProdutos & " (" & nCampos & " campo(s))" & vbCrLf & _
          "Produtos sem alteração: " & nIgual & vbCrLf & _
          "Códigos não encontrados: " & nNaoAchou & vbCrLf & _
          "Valores inválidos (ignorados): " & nInvalidos & vbCrLf & vbCrLf & _
          "Não mexe em código, código de barras, EAN, estoque, custo e preço de venda." & vbCrLf & _
          "Relatório para conferir: " & ImpArquivoRelatorio(sArquivo) & vbCrLf & vbCrLf & _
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
ImpFim nProdutos & " produto(s) atualizado(s).", sArquivo
Exit Sub

Falha:
Screen.MousePointer = vbDefault
If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
MsgBox "Falha ao gravar (nada foi alterado): " & Err.Description, vbExclamation, TITULO
End Sub

'=============================================================================
' IMPORTAR DE OUTRO SISTEMA (produtos novos)
'=============================================================================
Private Sub ImpOutroSistema(ByVal sArquivo As String, vLinhas As Variant)
Dim r As ADODB.Recordset
Dim vCel As Variant, i As Long
Dim dicCodigos As Object
Dim sDescr As String, sEAN As String, sBarra As String, sMotivo As String
Dim colLinhas As New Collection, vItem As Variant
Dim nNovos As Long, nPulados As Long
Dim nCod As Long, nCodQuant As Long, nCodPreco As Long
Dim dQtd As Double, dCusto As Double, dVenda As Double, dMargem As Double
Dim bTrans As Boolean, sHoje As String

If Not mCab.Exists("DESCRICAO") Then
   MsgBox "A planilha não tem a coluna DESCRICAO.", vbExclamation, TITULO
   Exit Sub
End If
mRel = "LINHA;DESCRICAO;SITUACAO;EAN;COD_BARRA;MOTIVO" & vbCrLf

'EAN e códigos de barras já cadastrados (só os códigos de verdade)
Screen.MousePointer = vbHourglass
Set dicCodigos = CreateObject("Scripting.Dictionary")
Set r = dbData.OpenRecordset("SELECT codigo, descricao, ISNULL(EAN, '') AS EAN, ISNULL(COD_BARRA, '') AS COD_BARRA FROM produtos")
Do While Not r.EOF
   ImpGuardarCodigo dicCodigos, "" & r("EAN"), r("codigo") & " - " & r("descricao")
   ImpGuardarCodigo dicCodigos, "" & r("COD_BARRA"), r("codigo") & " - " & r("descricao")
   r.MoveNext
Loop
r.Close
Set r = Nothing

For i = 1 To UBound(vLinhas)
   vCel = ImpSepararCampos(vLinhas(i))
   sDescr = UCase$(ImpCel(vCel, "DESCRICAO"))
   If sDescr = "" Then GoTo Proxima
   sEAN = ImpCel(vCel, "EAN")
   sBarra = ImpCel(vCel, "COD_BARRA")
   sMotivo = ""
   If ImpCodigoValido(sEAN) Then
      If dicCodigos.Exists(sEAN) Then sMotivo = "EAN " & sEAN & " ja existe em " & dicCodigos(sEAN)
   End If
   If sMotivo = "" And ImpCodigoValido(sBarra) Then
      If dicCodigos.Exists(sBarra) Then sMotivo = "Codigo de barras " & sBarra & " ja existe em " & dicCodigos(sBarra)
   End If
   If sMotivo <> "" Then
      nPulados = nPulados + 1
      mRel = mRel & (i + 1) & ";" & ImpCsv(sDescr) & ";PULADO;" & ImpCsv(sEAN) & ";" & ImpCsv(sBarra) & ";" & ImpCsv(sMotivo) & vbCrLf
      GoTo Proxima
   End If
   'reserva os códigos desta linha (repetido mais abaixo na planilha = pula)
   ImpGuardarCodigo dicCodigos, sEAN, "linha " & (i + 1) & " da planilha"
   ImpGuardarCodigo dicCodigos, sBarra, "linha " & (i + 1) & " da planilha"
   colLinhas.Add Array(i + 1, vCel)
   nNovos = nNovos + 1
   mRel = mRel & (i + 1) & ";" & ImpCsv(sDescr) & ";NOVO;" & ImpCsv(sEAN) & ";" & ImpCsv(sBarra) & ";" & vbCrLf
Proxima:
Next
Screen.MousePointer = vbDefault

ImpSalvarRelatorio sArquivo
If nNovos = 0 Then
   MsgBox "Nenhum produto novo para importar." & vbCrLf & vbCrLf & "Linhas puladas: " & nPulados & vbCrLf & vbCrLf & _
          "Relatório: " & ImpArquivoRelatorio(sArquivo), vbInformation, TITULO
   Exit Sub
End If
If MsgBox("IMPORTAR DE OUTRO SISTEMA" & vbCrLf & vbCrLf & _
          "Produtos novos: " & nNovos & vbCrLf & _
          "Linhas puladas (EAN/código de barras já existente ou repetido): " & nPulados & vbCrLf & vbCrLf & _
          "Os produtos entram com código novo, estoque da planilha e preço (custo e venda)." & vbCrLf & _
          "Relatório para conferir: " & ImpArquivoRelatorio(sArquivo) & vbCrLf & vbCrLf & _
          "Importar agora?", vbQuestion + vbYesNo + vbDefaultButton2, TITULO) = vbNo Then Exit Sub

On Error GoTo Falha
Screen.MousePointer = vbHourglass
dbData.Execute "BEGIN TRANSACTION"
bTrans = True
nCod = ImpMaximo("produtos")
nCodQuant = ImpMaximo("produtos_quant")
nCodPreco = ImpMaximo("produtos_precos")
sHoje = Format$(Date, "dd/mm/yyyy")
For Each vItem In colLinhas
   vCel = vItem(1)
   nCod = nCod + 1
   dbData.Execute ImpSqlNovoProduto(nCod, vCel)
   dQtd = ImpNumero(ImpCel(vCel, "QUANT_ESTOQUE"))
   If dQtd <> 0 Then
      nCodQuant = nCodQuant + 1
      dbData.Execute "INSERT INTO produtos_quant (Codigo, COD_PRODUTO, Data, COD_ENTRADA, FORMA, QUANT, TIPO, HORA, COD_USUARIO) VALUES (" & _
                     nCodQuant & ", " & nCod & ", CONVERT(DATETIME, '" & sHoje & "', 103), 0, 'CADASTRO', " & ImpNum(dQtd) & ", 'ADIÇÃO', '" & _
                     Format$(Now, "hh:nn:ss") & "', " & vCodFunc & ")"
   End If
   dCusto = ImpNumero(ImpCel(vCel, "CUSTO"))
   dVenda = ImpNumero(ImpCel(vCel, "VALOR_VV"))
   If dCusto <> 0 Or dVenda <> 0 Then
      dMargem = 0
      If dCusto > 0 Then dMargem = Round((dVenda / dCusto - 1) * 100, 2)
      nCodPreco = nCodPreco + 1
      dbData.Execute "INSERT INTO produtos_precos (Codigo, COD_PRODUTO, Data, COD_ENTRADA, FORMA, MARGEM_VV, VALOR_VV, MARGEM_VP, VALOR_VP, " & _
                     "MARGEM_AV, VALOR_AV, MARGEM_AP, VALOR_AP, CUSTO) VALUES (" & nCodPreco & ", " & nCod & ", CONVERT(DATETIME, '" & sHoje & "', 103), " & _
                     nCod & ", 'CADASTRO', " & ImpNum(dMargem) & ", " & ImpNum(dVenda) & ", " & ImpNum(dMargem) & ", " & ImpNum(dVenda) & ", " & _
                     ImpNum(dMargem) & ", " & ImpNum(dVenda) & ", " & ImpNum(dMargem) & ", " & ImpNum(dVenda) & ", " & ImpNum(dCusto) & ")"
   End If
Next
dbData.Execute "COMMIT TRANSACTION"
bTrans = False
Screen.MousePointer = vbDefault
ImpFim nNovos & " produto(s) importado(s).", sArquivo
Exit Sub

Falha:
Screen.MousePointer = vbDefault
If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
MsgBox "Falha ao importar (nenhum produto foi gravado): " & Err.Description, vbExclamation, TITULO
End Sub

'INSERT do produto novo: só colunas que existem neste banco; o que a planilha não traz vai com o padrão do cadastro
Private Function ImpSqlNovoProduto(ByVal nCod As Long, vCel As Variant) As String
Dim sCols As String, sVals As String, sBarra As String, sEAN As String, sUn As String
Dim vCampos As Variant, k As Integer, sCampo As String, sValor As String

sEAN = ImpCel(vCel, "EAN")
If sEAN = "" Then sEAN = "SEM GTIN"
sBarra = ImpCel(vCel, "COD_BARRA")
If sBarra = "" Or UCase$(sBarra) = "SEM GTIN" Then
   If ImpCodigoValido(sEAN) Then sBarra = sEAN Else sBarra = CStr(nCod)
End If
sUn = UCase$(ImpCel(vCel, "UNID_MEDIDA"))
If sUn = "" Then sUn = "UN"

ImpAdd sCols, sVals, "CODIGO", CStr(nCod)
ImpAdd sCols, sVals, "ATIVO", "1"
ImpAdd sCols, sVals, "DESTAQUE", "0"
ImpAdd sCols, sVals, "USOCONSUMO", "0"
ImpAdd sCols, sVals, "COMBUSTIVEL", "0"
ImpAdd sCols, sVals, "MATERIAPRIMA", "0"
ImpAdd sCols, sVals, "IMOBILIZADO", "0"
ImpAdd sCols, sVals, "FRACIONADO", "0"
ImpAdd sCols, sVals, "ALTERADO", "0"
ImpAdd sCols, sVals, "PEDIRPESO", "0"
ImpAdd sCols, sVals, "COD_BARRA", ImpLiteral("COD_BARRA", sBarra)
ImpAdd sCols, sVals, "EAN", ImpLiteral("EAN", sEAN)
ImpAdd sCols, sVals, "DESCRICAO", ImpLiteral("DESCRICAO", UCase$(ImpCel(vCel, "DESCRICAO")))
ImpAdd sCols, sVals, "UNID_MEDIDA", ImpLiteral("UNID_MEDIDA", sUn)
ImpAdd sCols, sVals, "QUANT_ESTOQUE", ImpNum(ImpNumero(ImpCel(vCel, "QUANT_ESTOQUE")))
ImpAdd sCols, sVals, "QUANT_MIN", "0"

'tributos e demais campos da planilha (os obrigatórios vazios ficam com o padrão do cadastro)
vCampos = Split("NCM,CFOP,ICMSCST,ICMSAliq,PISCST,PISAliq,COFINSCST,COFINSAliq,IPICST,IPIAliq,CEST,IBSCBSCST,cClassTrib,ISCST," & _
                "cClassTrib_IS,fator_conversao_IS,tipo_calculo_is,cAtivSN,AnexoSN", ",")
For k = 0 To UBound(vCampos)
   sCampo = UCase$(vCampos(k))
   sValor = ImpCel(vCel, sCampo)
   If sValor <> "" And Not ImpValorValido(sCampo, sValor) Then sValor = ""
   If sValor = "" Then
      Select Case sCampo
         Case "NCM", "ICMSCST", "CFOP": sValor = "0"
         Case "ICMSALIQ", "PISALIQ", "COFINSALIQ", "IPIALIQ": sValor = "0"
         Case "PISCST", "COFINSCST", "IPICST", "CEST": sValor = ""
         Case Else: sValor = vbNullChar   'opcional: não informa
      End Select
   End If
   If sValor <> vbNullChar Then ImpAdd sCols, sVals, sCampo, ImpLiteral(sCampo, sValor)
Next
ImpSqlNovoProduto = "INSERT INTO produtos (" & sCols & ") VALUES (" & sVals & ")"
End Function

'Acrescenta a coluna ao INSERT só se ela existe na tabela produtos deste banco
Private Sub ImpAdd(sCols As String, sVals As String, ByVal sCampo As String, ByVal sLiteral As String)
If Not mColTipo.Exists(UCase$(sCampo)) Then Exit Sub
If sCols <> "" Then sCols = sCols & ", ": sVals = sVals & ", "
sCols = sCols & mColNome(UCase$(sCampo))
sVals = sVals & sLiteral
End Sub

Private Function ImpMaximo(ByVal sTabela As String) As Long
Dim r As ADODB.Recordset
Set r = dbData.OpenRecordset("SELECT ISNULL(MAX(codigo), 0) AS m FROM " & sTabela & " WITH (UPDLOCK, HOLDLOCK)")
ImpMaximo = r("m")
r.Close
End Function

'=============================================================================
' PLANILHA
'=============================================================================
Private Function ImpEscolherArquivo() As String
Dim o As ImpOFN
o.lStructSize = Len(o)
o.hwndOwner = Screen.ActiveForm.hWnd
o.lpstrFilter = "Planilha CSV (*.csv)" & vbNullChar & "*.csv" & vbNullChar & "Todos os arquivos (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
o.lpstrFile = String$(512, vbNullChar)
o.nMaxFile = 512
o.lpstrInitialDir = CreateObject("WScript.Shell").SpecialFolders("Desktop")
o.lpstrTitle = "Escolha a planilha de produtos (.csv)"
o.flags = &H1000 Or &H4 Or &H800   'arquivo precisa existir, sem "somente leitura", caminho válido
If ImpGetOpenFileName(o) <> 0 Then ImpEscolherArquivo = Left$(o.lpstrFile, InStr(o.lpstrFile, vbNullChar) - 1)
End Function

'Lê o .csv (ANSI ou UTF-8 com BOM, como o Excel salva). vLinhas(0) = cabeçalho.
Private Function ImpLerPlanilha(ByVal sArquivo As String, ByRef vLinhas As Variant) As Boolean
Dim st As Object, b As Variant, bUtf8 As Boolean, sTexto As String
Dim vCab As Variant, i As Integer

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
sTexto = Replace(sTexto, vbCrLf, vbLf)
sTexto = Replace(sTexto, vbCr, vbLf)
Do While Right$(sTexto, 1) = vbLf
   sTexto = Left$(sTexto, Len(sTexto) - 1)
Loop
vLinhas = Split(sTexto, vbLf)
If UBound(vLinhas) < 1 Then
   MsgBox "A planilha está vazia (precisa do cabeçalho e de pelo menos um produto).", vbExclamation, TITULO
   Exit Function
End If

Set mCab = CreateObject("Scripting.Dictionary")
vCab = ImpSepararCampos(vLinhas(0))
For i = 0 To UBound(vCab)
   If Not mCab.Exists(UCase$(Trim$(vCab(i)))) Then mCab.Add UCase$(Trim$(vCab(i))), i
Next
If mCab.Count < 2 Then
   MsgBox "Não reconheci as colunas da planilha. Ela precisa estar separada por ponto e vírgula (;), como a do Exportar.", vbExclamation, TITULO
   Exit Function
End If
ImpLerPlanilha = True
Exit Function
Falha:
MsgBox "Não foi possível ler a planilha: " & Err.Description, vbExclamation, TITULO
End Function

'Separa uma linha do .csv (";" com aspas). Tira o ="..." que o Exportar usa para o Excel manter os zeros.
Private Function ImpSepararCampos(ByVal sLinha As String) As Variant
Dim col As New Collection, s As String, c As String, i As Long, bAspas As Boolean
Dim v() As String, n As Long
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
   If Left$(s, 1) = "=" Then s = Trim$(Mid$(s, 2))   '="0601" já sem as aspas
   v(n - 1) = s
Next
ImpSepararCampos = v
End Function

'Valor da coluna (pelo nome do cabeçalho) nesta linha; "" se a coluna não existe
Private Function ImpCel(vCel As Variant, ByVal sCampo As String) As String
Dim i As Integer
sCampo = UCase$(sCampo)
If Not mCab.Exists(sCampo) Then Exit Function
i = mCab(sCampo)
If i <= UBound(vCel) Then ImpCel = ImpZeros(sCampo, Trim$(vCel(i)))
End Function

'O Excel transforma em número o que o usuário digita (060 vira 60, 01 vira 1, 000001 vira 1):
'códigos de tamanho fixo voltam com os zeros à esquerda.
Private Function ImpZeros(ByVal sCampo As String, ByVal s As String) As String
Dim nTam As Integer
ImpZeros = s
If s = "" Or s Like "*[!0-9]*" Then Exit Function
Select Case sCampo
   Case "ICMSCST", "IBSCBSCST": nTam = 3         'ICMS: origem + CST (060) ou CSOSN (102)
   Case "PISCST", "COFINSCST", "IPICST", "ISCST", "CATIVSN": nTam = 2
   Case "CCLASSTRIB", "CCLASSTRIB_IS": nTam = 6
   Case "NCM": nTam = 8
   Case "CEST": nTam = 7
   Case Else: Exit Function
End Select
If Len(s) < nTam Then ImpZeros = String$(nTam - Len(s), "0") & s
End Function

Private Sub ImpLerColunasProdutos()
Dim r As ADODB.Recordset, sNome As String, sTipo As String
Set mColTipo = CreateObject("Scripting.Dictionary")
Set mColTam = CreateObject("Scripting.Dictionary")
Set mColNome = CreateObject("Scripting.Dictionary")
Set r = dbData.OpenRecordset("SELECT COLUMN_NAME, DATA_TYPE, ISNULL(CHARACTER_MAXIMUM_LENGTH, 0) AS TAM FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'produtos'")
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

'=============================================================================
' VALORES
'=============================================================================
'Número da planilha: aceita 1.234,56 / 1234,56 / 1234.56
Private Function ImpNumero(ByVal s As String) As Double
s = Replace(Trim$(s), " ", "")
If s = "" Then Exit Function
If InStr(s, ",") > 0 Then
   s = Replace(s, ".", "")
   s = Replace(s, ",", ".")
End If
ImpNumero = Val(s)
End Function

Private Function ImpEhNumero(ByVal s As String) As Boolean
s = Replace(Replace(Replace(Trim$(s), ".", ""), ",", ""), "-", "")
ImpEhNumero = (Len(s) > 0 And Not s Like "*[!0-9]*")
End Function

Private Function ImpNum(ByVal d As Double) As String
ImpNum = Trim$(Str$(d))
End Function

Private Function ImpValorValido(ByVal sCampo As String, ByVal s As String) As Boolean
Select Case mColTipo(sCampo)
   Case "N": ImpValorValido = ImpEhNumero(s)
   Case "I": ImpValorValido = ImpEhNumero(s) And InStr(s, ",") = 0 And InStr(s, ".") = 0
   Case Else: ImpValorValido = True
End Select
If ImpValorValido And sCampo = "CFOP" Then ImpValorValido = (Len(s) = 4)
If ImpValorValido And sCampo = "NCM" Then ImpValorValido = (Len(s) = 8 And Not s Like "*[!0-9]*")
End Function

'Como o valor fica gravado (texto cortado no tamanho da coluna; descrição e unidade em maiúsculo)
Private Function ImpNormalizar(ByVal sCampo As String, ByVal s As String) As String
Select Case mColTipo(sCampo)
   Case "N": ImpNormalizar = Replace(ImpNum(ImpNumero(s)), ".", ",")
   Case "I": ImpNormalizar = CStr(CLng(ImpNumero(s)))
   Case Else
      If sCampo = "DESCRICAO" Or sCampo = "UNID_MEDIDA" Then s = UCase$(s)
      If mColTam(sCampo) > 0 And Len(s) > mColTam(sCampo) Then s = Left$(s, mColTam(sCampo))
      ImpNormalizar = s
End Select
End Function

Private Function ImpLiteral(ByVal sCampo As String, ByVal s As String) As String
sCampo = UCase$(sCampo)
s = ImpNormalizar(sCampo, s)
Select Case mColTipo(sCampo)
   Case "N", "I": ImpLiteral = Replace(s, ",", ".")
   Case Else: ImpLiteral = "N'" & Replace(s, "'", "''") & "'"
End Select
End Function

Private Function ImpTextoBanco(ByVal f As ADODB.Field) As String
If IsNull(f.Value) Then Exit Function
ImpTextoBanco = Trim$(CStr(f.Value))
End Function

Private Function ImpIgual(ByVal sCampo As String, ByVal sAtual As String, ByVal sNovo As String) As Boolean
Select Case mColTipo(sCampo)
   Case "N", "I": ImpIgual = (sAtual <> "") And Abs(ImpNumero(Replace(sAtual, ".", ",")) - ImpNumero(sNovo)) < 0.000001
   Case Else: ImpIgual = (sAtual = ImpNormalizar(sCampo, sNovo))
End Select
End Function

'EAN/código de barras "de verdade": só números, 8, 12, 13 ou 14 dígitos e não só zeros ("SEM GTIN" e vazio não contam)
Private Function ImpCodigoValido(ByVal s As String) As Boolean
s = Trim$(s)
If s = "" Or s Like "*[!0-9]*" Then Exit Function
If Replace(s, "0", "") = "" Then Exit Function
Select Case Len(s)
   Case 8, 12, 13, 14: ImpCodigoValido = True
End Select
End Function

Private Sub ImpGuardarCodigo(dic As Object, ByVal s As String, ByVal sOnde As String)
s = Trim$(s)
If Not ImpCodigoValido(s) Then Exit Sub
If Not dic.Exists(s) Then dic.Add s, sOnde
End Sub

'=============================================================================
' RELATÓRIO
'=============================================================================
Private Function ImpCsv(ByVal s As String) As String
If InStr(s, ";") > 0 Or InStr(s, """") > 0 Then ImpCsv = """" & Replace(s, """", """""") & """" Else ImpCsv = s
End Function

Private Sub ImpRel(ByVal nCod As Long, ByVal sDescr As String, ByVal sSit As String, ByVal sCampo As String, ByVal sAntes As String, ByVal sDepois As String)
mRel = mRel & nCod & ";" & ImpCsv(sDescr) & ";" & sSit & ";" & sCampo & ";" & ImpCsv(sAntes) & ";" & ImpCsv(sDepois) & vbCrLf
End Sub

Private Function ImpArquivoRelatorio(ByVal sArquivo As String) As String
Static sRel As String, sDe As String
If sDe <> sArquivo Then
   sDe = sArquivo
   sRel = Left$(sArquivo, InStrRev(sArquivo, ".") - 1) & "_resultado_" & Format$(Now, "yyyymmdd_hhnnss") & ".csv"
End If
ImpArquivoRelatorio = sRel
End Function

Private Sub ImpSalvarRelatorio(ByVal sArquivo As String)
Dim n As Integer
On Error Resume Next
n = FreeFile
Open ImpArquivoRelatorio(sArquivo) For Output As #n
Print #n, mRel;
Close #n
End Sub

Private Sub ImpFim(ByVal sMsg As String, ByVal sArquivo As String)
If MsgBox(sMsg & vbCrLf & vbCrLf & "Relatório: " & ImpArquivoRelatorio(sArquivo) & vbCrLf & vbCrLf & _
          "Abrir o relatório?", vbInformation + vbYesNo, TITULO) = vbYes Then
   CreateObject("WScript.Shell").Run """" & ImpArquivoRelatorio(sArquivo) & """", 1, False
End If
End Sub
