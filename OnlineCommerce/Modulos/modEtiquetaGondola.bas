Attribute VB_Name = "modEtiquetaGondola"
Option Explicit
'Etiquetas de gôndola (Impressões > Etiquetas de Gôndola).
'A etiqueta é montada na linguagem da própria impressora (por enquanto ZPL, que a Elgin L42 Pro Full
'entende) e enviada direto à fila do Windows em modo RAW: o código de barras é desenhado pela impressora,
'sem driver gráfico, Crystal ou DLL. Os modelos (tamanho, dpi, linguagem, margens) ficam na tabela
'Etiquetas_Modelos; a impressora escolhida fica gravada por computador (SaveSetting).
'O desenho base é o da etiqueta 108 x 25 mm a 203 dpi (863 x 200 pontos); outros tamanhos são proporcionais.

Private Type DOCINFO
    pDocName As String
    pOutputFile As String
    pDatatype As String
End Type

Private Declare Function OpenPrinter Lib "winspool.drv" Alias "OpenPrinterA" (ByVal pPrinterName As String, phPrinter As Long, ByVal pDefault As Long) As Long
Private Declare Function ClosePrinter Lib "winspool.drv" (ByVal hPrinter As Long) As Long
Private Declare Function StartDocPrinter Lib "winspool.drv" Alias "StartDocPrinterA" (ByVal hPrinter As Long, ByVal Level As Long, pDocInfo As DOCINFO) As Long
Private Declare Function EndDocPrinter Lib "winspool.drv" (ByVal hPrinter As Long) As Long
Private Declare Function StartPagePrinter Lib "winspool.drv" (ByVal hPrinter As Long) As Long
Private Declare Function EndPagePrinter Lib "winspool.drv" (ByVal hPrinter As Long) As Long
Private Declare Function WritePrinter Lib "winspool.drv" (ByVal hPrinter As Long, pBuf As Any, ByVal cdBuf As Long, pcWritten As Long) As Long

Public Type EtqModelo
    Codigo As Long
    Descricao As String
    LarguraMM As Double
    AlturaMM As Double
    Linguagem As String
    Dpi As Long
    MargemEsqMM As Double
    MargemTopoMM As Double
End Type

Private Const ETQ_APP As String = "OnlineCommerce"
Private Const ETQ_SECAO As String = "EtiquetaGondola"

'---------------------------------------------------------------------------------------------
' Impressora e modelo gravados neste computador
'---------------------------------------------------------------------------------------------
Public Function EtqImpressoraSalva() As String
    EtqImpressoraSalva = GetSetting(ETQ_APP, ETQ_SECAO, "Impressora", "")
End Function

Public Sub EtqSalvarImpressora(ByVal sNome As String)
    SaveSetting ETQ_APP, ETQ_SECAO, "Impressora", sNome
End Sub

Public Function EtqModeloSalvo() As Long
    EtqModeloSalvo = Val(GetSetting(ETQ_APP, ETQ_SECAO, "Modelo", "0"))
End Function

Public Sub EtqSalvarModelo(ByVal nCodigo As Long)
    SaveSetting ETQ_APP, ETQ_SECAO, "Modelo", CStr(nCodigo)
End Sub

'Modelo embutido (108 x 25 mm, ZPL, 203 dpi): usado quando a tabela Etiquetas_Modelos ainda não existe
'(script 209 não rodou) ou está vazia. Código 0.
Public Sub EtqModeloPadrao(m As EtqModelo)
    m.Codigo = 0
    m.Descricao = "Gondola 108 x 25 mm (Elgin L42 Pro Full / ZPL)"
    m.LarguraMM = 108
    m.AlturaMM = 25
    m.Linguagem = "ZPL"
    m.Dpi = 203
    m.MargemEsqMM = 0
    m.MargemTopoMM = 0
End Sub

'True se a tabela Etiquetas_Modelos existe (consulta sem provocar a mensagem de erro do Database).
Public Function EtqTabelaModelosExiste() As Boolean
    Dim rT As ADODB.Recordset
    On Error GoTo Fim
    Set rT = dbData.OpenRecordset("SELECT CASE WHEN OBJECT_ID('dbo.Etiquetas_Modelos', 'U') IS NULL THEN 0 ELSE 1 END AS existe")
    If Not rT.EOF Then EtqTabelaModelosExiste = (rT("existe") = 1)
    rT.Close
    Set rT = Nothing
Fim:
End Function

'Cria a tabela Etiquetas_Modelos (igual ao script 209) com o modelo 108 x 25 quando ela ainda não existe.
'Usada pelo cadastro de modelos, que precisa da tabela para gravar. True se a tabela existe no fim.
Public Function EtqGarantirTabelaModelos() As Boolean
    If EtqTabelaModelosExiste() Then EtqGarantirTabelaModelos = True: Exit Function
    If Not dbData.Execute("CREATE TABLE dbo.Etiquetas_Modelos (" & _
            "codigo INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Etiquetas_Modelos PRIMARY KEY, " & _
            "descricao VARCHAR(60) NOT NULL, " & _
            "largura_mm DECIMAL(6,2) NOT NULL, " & _
            "altura_mm DECIMAL(6,2) NOT NULL, " & _
            "linguagem VARCHAR(10) NOT NULL CONSTRAINT DF_Etiquetas_Modelos_linguagem DEFAULT 'ZPL', " & _
            "dpi INT NOT NULL CONSTRAINT DF_Etiquetas_Modelos_dpi DEFAULT 203, " & _
            "margem_esq_mm DECIMAL(6,2) NOT NULL CONSTRAINT DF_Etiquetas_Modelos_mesq DEFAULT 0, " & _
            "margem_topo_mm DECIMAL(6,2) NOT NULL CONSTRAINT DF_Etiquetas_Modelos_mtopo DEFAULT 0, " & _
            "ativo BIT NOT NULL CONSTRAINT DF_Etiquetas_Modelos_ativo DEFAULT 1)") Then Exit Function
    dbData.Execute "INSERT INTO dbo.Etiquetas_Modelos (descricao, largura_mm, altura_mm, linguagem, dpi) " & _
                   "VALUES ('Gondola 108 x 25 mm (Elgin L42 Pro Full / ZPL)', 108, 25, 'ZPL', 203)"
    EtqGarantirTabelaModelos = EtqTabelaModelosExiste()
End Function

'---- Preço impresso na gôndola (script 212) ----
'Cada impressão grava o preço que saiu na etiqueta. Produto que já teve etiqueta e cujo preço de venda atual
'ficou diferente entra no aviso "preço diferente da etiqueta de gôndola"; ao imprimir de novo, sai da lista.
'Subconsulta do preço de venda atual do produto p (o mesmo que sai na etiqueta).
'Função, e não Const: no VB6 constante de módulo só pode ficar na seção de declarações, no início.
Private Function EtqVendaAtualSQL() As String
    EtqVendaAtualSQL = "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos " & _
        "WHERE Produtos_Precos.COD_PRODUTO = p.codigo ORDER BY Produtos_Precos.CODIGO DESC)"
End Function

'True se a tabela Etiquetas_Gondola_Precos existe (sem provocar a mensagem de erro do Database).
Public Function EtqTabelaPrecosExiste() As Boolean
    Dim rT As ADODB.Recordset
    On Error GoTo Fim
    Set rT = dbData.OpenRecordset("SELECT CASE WHEN OBJECT_ID('dbo.Etiquetas_Gondola_Precos', 'U') IS NULL THEN 0 ELSE 1 END AS existe")
    If Not rT.EOF Then EtqTabelaPrecosExiste = (rT("existe") = 1)
    rT.Close
    Set rT = Nothing
Fim:
End Function

'Cria a tabela Etiquetas_Gondola_Precos (igual ao script 212) quando ela ainda não existe. True se existe no fim.
Public Function EtqGarantirTabelaPrecos() As Boolean
    If EtqTabelaPrecosExiste() Then EtqGarantirTabelaPrecos = True: Exit Function
    If Not dbData.Execute("CREATE TABLE dbo.Etiquetas_Gondola_Precos (" & _
            "cod_produto INT NOT NULL CONSTRAINT PK_Etiquetas_Gondola_Precos PRIMARY KEY, " & _
            "preco DECIMAL(16,2) NOT NULL, " & _
            "impresso_em DATETIME NOT NULL CONSTRAINT DF_Etiquetas_Gondola_Precos_em DEFAULT GETDATE())") Then Exit Function
    EtqGarantirTabelaPrecos = EtqTabelaPrecosExiste()
End Function

'Preço no formato do SQL (ponto decimal), para montar o comando.
Public Function EtqPrecoSQL(ByVal c As Currency) As String
    EtqPrecoSQL = Replace(Format$(c, "0.00"), ",", ".")
End Function

'Grava o preço que saiu na etiqueta de cada produto impresso. sItens = "cod=preco|cod=preco|" (preço com ponto).
Public Sub EtqRegistrarPrecos(ByVal sItens As String)
    Dim a() As String, k As Long, p As Long, sCod As String, sPreco As String, sCmd As String
    If sItens = "" Then Exit Sub
    If Not EtqGarantirTabelaPrecos() Then Exit Sub
    a = Split(sItens, "|")
    For k = 0 To UBound(a)
        p = InStr(a(k), "=")
        If p > 1 Then
            sCod = Left$(a(k), p - 1)
            sPreco = Mid$(a(k), p + 1)
            sCmd = sCmd & "UPDATE dbo.Etiquetas_Gondola_Precos SET preco = " & sPreco & ", impresso_em = GETDATE() WHERE cod_produto = " & sCod & "; " & _
                   "IF @@ROWCOUNT = 0 INSERT INTO dbo.Etiquetas_Gondola_Precos (cod_produto, preco) VALUES (" & sCod & ", " & sPreco & "); "
            If Len(sCmd) > 30000 Then
                dbData.Execute sCmd
                sCmd = ""
            End If
        End If
    Next
    If sCmd <> "" Then dbData.Execute sCmd
End Sub

'Condição SQL (sobre produtos p e Etiquetas_Gondola_Precos g): produto ativo, com preço, diferente do impresso.
Public Function EtqCondicaoPrecoMudou() As String
    EtqCondicaoPrecoMudou = "p.ativo = 1 AND ISNULL(" & EtqVendaAtualSQL() & ", 0) > 0 AND ISNULL(" & EtqVendaAtualSQL() & ", 0) <> g.preco"
End Function

'Quantos produtos estão com o preço de venda diferente da etiqueta de gôndola (0 sem a tabela).
Public Function EtqContarPrecoMudou() As Long
    If Not EtqTabelaPrecosExiste() Then Exit Function
    EtqContarPrecoMudou = Val(CStr(SQLExecutaRetorno("SELECT COUNT(*) r FROM produtos p " & _
        "INNER JOIN dbo.Etiquetas_Gondola_Precos g ON g.cod_produto = p.codigo WHERE " & EtqCondicaoPrecoMudou(), "r", 0)))
End Function

'Lê um modelo da tabela Etiquetas_Modelos. Devolve False se não existir.
Public Function EtqCarregarModelo(ByVal nCodigo As Long, m As EtqModelo) As Boolean
    Dim rM As ADODB.Recordset
    On Error GoTo Erro
    If nCodigo = 0 Or Not EtqTabelaModelosExiste() Then
        EtqModeloPadrao m
        EtqCarregarModelo = True
        Exit Function
    End If
    Set rM = dbData.OpenRecordset("SELECT codigo, descricao, largura_mm, altura_mm, linguagem, dpi, margem_esq_mm, margem_topo_mm " & _
                                  "FROM Etiquetas_Modelos WHERE codigo = " & CLng(nCodigo))
    If Not rM.EOF Then
        m.Codigo = rM("codigo")
        m.Descricao = Trim$(rM("descricao") & "")
        m.LarguraMM = CDbl(rM("largura_mm"))
        m.AlturaMM = CDbl(rM("altura_mm"))
        m.Linguagem = UCase$(Trim$(rM("linguagem") & ""))
        m.Dpi = CLng(rM("dpi"))
        m.MargemEsqMM = CDbl(rM("margem_esq_mm"))
        m.MargemTopoMM = CDbl(rM("margem_topo_mm"))
        If m.Dpi <= 0 Then m.Dpi = 203
        EtqCarregarModelo = (m.LarguraMM > 0 And m.AlturaMM > 0)
    End If
    rM.Close
    Set rM = Nothing
    Exit Function
Erro:
    EtqCarregarModelo = False
End Function

'---------------------------------------------------------------------------------------------
' Envio RAW para a fila do Windows
'---------------------------------------------------------------------------------------------
Public Function EtqEnviarRaw(ByVal sImpressora As String, ByVal sDados As String, ByRef sErro As String) As Boolean
    Dim h As Long, di As DOCINFO, b() As Byte, nEscrito As Long, nTotal As Long

    sErro = ""
    If Len(sDados) = 0 Then sErro = "Nada para imprimir.": Exit Function
    If OpenPrinter(sImpressora, h, 0) = 0 Or h = 0 Then
        sErro = "Não foi possível abrir a impressora """ & sImpressora & """."
        Exit Function
    End If

    di.pDocName = "Etiquetas de gondola"
    di.pOutputFile = vbNullString
    di.pDatatype = "RAW"
    If StartDocPrinter(h, 1, di) = 0 Then
        sErro = "A impressora """ & sImpressora & """ recusou o trabalho de impressão."
        ClosePrinter h
        Exit Function
    End If

    StartPagePrinter h
    b = StrConv(sDados, vbFromUnicode)
    nTotal = UBound(b) + 1
    WritePrinter h, b(0), nTotal, nEscrito
    EndPagePrinter h
    EndDocPrinter h
    ClosePrinter h

    If nEscrito <> nTotal Then
        sErro = "Só parte das etiquetas foi enviada à impressora."
    Else
        EtqEnviarRaw = True
    End If
End Function

'Comando de calibração automática do sensor (mede o tamanho da etiqueta e o vão). "" = linguagem sem suporte.
Public Function EtqComandoCalibrar(ByVal sLinguagem As String) As String
    Select Case UCase$(Trim$(sLinguagem))
        Case "ZPL": EtqComandoCalibrar = "~JC" & vbCrLf
        Case Else: EtqComandoCalibrar = ""
    End Select
End Function

'---------------------------------------------------------------------------------------------
' Etiqueta de gôndola em ZPL: descrição em cima, R$ + preço grande + unidade, código de barras à direita
'---------------------------------------------------------------------------------------------
Public Function EtqGondolaZPL(m As EtqModelo, ByVal sDesc As String, ByVal cPreco As Currency, _
                              ByVal sUnid As String, ByVal sCodBarra As String, ByVal nQtd As Long) As String
    Dim kx As Double, ky As Double, W As Long, H As Long
    Dim s As String, sPreco As String, nLargPreco As Long, nFonteH As Long, nFonteW As Long
    Dim nCodX As Long, nLargCod As Long, nBy As Long, sTipo As String, sDadosCod As String

    If nQtd < 1 Then nQtd = 1
    W = EtqPontos(m.LarguraMM, m.Dpi)
    H = EtqPontos(m.AlturaMM, m.Dpi)
    kx = W / 863#
    ky = H / 200#

    s = "^XA^CI28^PW" & W & "^LL" & H & "^LH" & EtqPontos(m.MargemEsqMM, m.Dpi) & "," & EtqPontos(m.MargemTopoMM, m.Dpi)

    'Descrição: uma linha centralizada; fonte menor para descrições longas.
    sDesc = Trim$(Replace(Replace(sDesc, vbCr, " "), vbLf, " "))
    If Len(sDesc) <= 44 Then
        nFonteH = 38: nFonteW = 34
    ElseIf Len(sDesc) <= 52 Then
        nFonteH = 30: nFonteW = 26
    Else
        nFonteH = 28: nFonteW = 22
        If Len(sDesc) > 62 Then sDesc = Left$(sDesc, 62)
    End If
    s = s & "^FO" & X(10, kx) & "," & X(12, ky) & "^A0N," & X(nFonteH, ky) & "," & X(nFonteW, kx) & _
            "^FB" & X(843, kx) & ",1,0,C^FH^FD" & ZplTexto(sDesc) & "^FS"

    'Preço alinhado à direita (termina em 420); o R$ fica logo antes dele.
    sPreco = Format$(cPreco, "#,##0.00")
    nFonteH = 110: nFonteW = 86
    nLargPreco = LarguraPreco(sPreco, nFonteW)
    If nLargPreco > 350 Then   'preço muito grande: reduz a fonte para caber
        nFonteW = Int(nFonteW * 350 / nLargPreco)
        nFonteH = Int(nFonteH * 350 / nLargPreco)
        nLargPreco = LarguraPreco(sPreco, nFonteW)
    End If
    s = s & "^FO" & X(60, kx) & "," & X(62 + (110 - nFonteH), ky) & "^A0N," & X(nFonteH, ky) & "," & X(nFonteW, kx) & _
            "^FB" & X(360, kx) & ",1,0,R^FD" & sPreco & "^FS"
    s = s & "^FO" & X(EtqMax(10, 420 - nLargPreco - 50), kx) & "," & X(78, ky) & "^A0N," & X(42, ky) & "," & X(38, kx) & "^FDR$^FS"

    'Unidade de medida logo depois do preço.
    sUnid = UCase$(Trim$(sUnid))
    If Len(sUnid) > 4 Then sUnid = Left$(sUnid, 4)
    If sUnid <> "" Then
        s = s & "^FO" & X(428, kx) & "," & X(132, ky) & "^A0N," & X(30, ky) & "," & X(28, kx) & "^FH^FD" & ZplTexto(sUnid) & "^FS"
    End If

    'Código de barras (área de 505 a 853): EAN-13 / EAN-8 quando o código é válido, senão Code 128.
    sCodBarra = Trim$(sCodBarra)
    If sCodBarra <> "" Then
        nBy = 2
        If Len(sCodBarra) = 13 And SoDigitos(sCodBarra) And EanValido(sCodBarra) Then
            sTipo = "^BEN," & X(82, ky) & ",Y,N": sDadosCod = Left$(sCodBarra, 12): nLargCod = 95 * nBy
        ElseIf Len(sCodBarra) = 8 And SoDigitos(sCodBarra) And EanValido(sCodBarra) Then
            sTipo = "^B8N," & X(82, ky) & ",Y,N": sDadosCod = Left$(sCodBarra, 7): nLargCod = 67 * nBy
        Else
            sCodBarra = ZplCodigo(sCodBarra)
            If SoDigitos(sCodBarra) And Len(sCodBarra) Mod 2 = 0 Then
                sDadosCod = ">;" & sCodBarra           'Code 128 subconjunto C (só números, pares)
                nLargCod = (11 * (Len(sCodBarra) \ 2) + 35) * nBy
            ElseIf SoDigitos(sCodBarra) And Len(sCodBarra) > 2 Then
                'números em quantidade ímpar: pares no subconjunto C e o último dígito no B (>6)
                sDadosCod = ">;" & Left$(sCodBarra, Len(sCodBarra) - 1) & ">6" & Right$(sCodBarra, 1)
                nLargCod = (11 * (Len(sCodBarra) \ 2 + 2) + 35) * nBy
            Else
                sDadosCod = sCodBarra                  'Code 128 subconjunto B
                nLargCod = (11 * Len(sCodBarra) + 35) * nBy
            End If
            If nLargCod > 340 Then nBy = 1: nLargCod = nLargCod \ 2
            sTipo = "^BCN," & X(82, ky) & ",Y,N,N"
        End If
        nCodX = 505 + EtqMax(0, (348 - nLargCod) \ 2)
        s = s & "^FO" & X(nCodX, kx) & "," & X(62, ky) & "^BY" & nBy & sTipo & "^FD" & sDadosCod & "^FS"
    End If

    s = s & "^PQ" & nQtd & "^XZ" & vbCrLf
    EtqGondolaZPL = s
End Function

'---------------------------------------------------------------------------------------------
' Auxiliares
'---------------------------------------------------------------------------------------------
Private Function EtqPontos(ByVal mm As Double, ByVal Dpi As Long) As Long
    EtqPontos = CLng(mm * Dpi / 25.4)
End Function

Private Function X(ByVal v As Double, ByVal k As Double) As Long
    X = CLng(v * k)
    If X < 1 And v > 0 Then X = 1
End Function

Private Function EtqMax(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then EtqMax = a Else EtqMax = b
End Function

'Largura aproximada do preço na fonte 0 do ZPL (algarismo ~ 0,53 da largura da fonte; vírgula e ponto ~ 0,23).
Private Function LarguraPreco(ByVal sPreco As String, ByVal nFonteW As Long) As Long
    Dim i As Long, n As Double
    For i = 1 To Len(sPreco)
        If Mid$(sPreco, i, 1) Like "#" Then n = n + nFonteW * 0.53 Else n = n + nFonteW * 0.23
    Next
    LarguraPreco = CLng(n)
End Function

Private Function SoDigitos(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not (Mid$(s, i, 1) Like "#") Then Exit Function
    Next
    SoDigitos = True
End Function

'Dígito verificador do EAN-8/EAN-13 (pesos 1 e 3 a partir da direita, sem contar o dígito).
Private Function EanValido(ByVal s As String) As Boolean
    Dim i As Long, nSoma As Long, nPeso As Long
    nPeso = 3
    For i = Len(s) - 1 To 1 Step -1
        nSoma = nSoma + Val(Mid$(s, i, 1)) * nPeso
        nPeso = 4 - nPeso
    Next
    EanValido = ((10 - (nSoma Mod 10)) Mod 10 = Val(Right$(s, 1)))
End Function

'Texto para ^FH^FD: acentos em UTF-8 (^CI28) escritos em hexadecimal; ^ ~ _ também escapados.
Private Function ZplTexto(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c < 32 Then
            r = r & " "
        ElseIf c = 94 Or c = 95 Or c = 126 Then
            r = r & "_" & Hex$(c)
        ElseIf c < 128 Then
            r = r & Chr$(c)
        ElseIf c < &H800& Then
            r = r & "_" & Hex$(&HC0& Or (c \ &H40&)) & "_" & Hex$(&H80& Or (c And &H3F&))
        Else
            r = r & "_" & Hex$(&HE0& Or (c \ &H1000&)) & "_" & Hex$(&H80& Or ((c \ &H40&) And &H3F&)) & "_" & Hex$(&H80& Or (c And &H3F&))
        End If
    Next
    ZplTexto = r
End Function

'Código para o Code 128: só caracteres imprimíveis ASCII, sem ^ e ~ (comandos do ZPL).
Private Function ZplCodigo(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c >= 32 And c < 127 And c <> 94 And c <> 126 Then r = r & Chr$(c)
    Next
    ZplCodigo = r
End Function
