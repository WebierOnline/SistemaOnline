Attribute VB_Name = "NFe_DLL"
'usado no Projeto OnlineCommerce
'* Sistema...: Módulo NFe/NFCe
'* Empresa...: EkklesiaSoft Tecnologia em Sistemas
'* Módulo....: NFe_DLL
'* Função....: Módulo de funções da Nota Fiscal Eletrônica e Nota Fiscal Consumidor Eletrônica
'* CopyRight.: (C)2015 EkklesiaSoft Tecnologia em Sistemas
'* Criação...: EkklesiaSoft Tecnologia em Sistemas
'* Data......: 16/01/2014 07:49:46
'* * * * * * *

Option Explicit                                   'requer variáveis explicitamente declaradas
Public CertFalhaMotivo As Integer                 'ultimo CertificadoDiasRestantes que falhou: 0 = nao foi possivel ler, 1 = certificado nao encontrado nesta maquina, 2 = empresa sem certificado cadastrado
'--- leitura do certificado digital no repositorio do Windows (usuario atual > Pessoal), sem depender da DLL snfe (BuscaNroSerie nao e visivel para COM)
Private Type CertFT
    dwLow As Long
    dwHigh As Long
End Type
Private Type CertST
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type
Private Declare Function CertOpenSystemStore Lib "crypt32.dll" Alias "CertOpenSystemStoreA" (ByVal hProv As Long, ByVal szSubsystemProtocol As String) As Long
Private Declare Function CertOpenStore Lib "crypt32.dll" (ByVal lpszStoreProvider As Long, ByVal dwEncodingType As Long, ByVal hCryptProv As Long, ByVal dwFlags As Long, ByVal pvPara As String) As Long
Private Declare Function CertEnumCertificatesInStore Lib "crypt32.dll" (ByVal hCertStore As Long, ByVal pPrevCertContext As Long) As Long
Private Declare Function CertFreeCertificateContext Lib "crypt32.dll" (ByVal pCertContext As Long) As Long
Private Declare Function CertCloseStore Lib "crypt32.dll" (ByVal hCertStore As Long, ByVal dwFlags As Long) As Long
Private Declare Function CertFileTimeToLocalFileTime Lib "kernel32" Alias "FileTimeToLocalFileTime" (lpFileTime As CertFT, lpLocalFileTime As CertFT) As Long
Private Declare Function CertFileTimeToSystemTime Lib "kernel32" Alias "FileTimeToSystemTime" (lpFileTime As CertFT, lpSystemTime As CertST) As Long
Private Declare Sub CertCopyMem Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function RegCreateKey Lib "advapi32.dll" Alias "RegCreateKeyA" (ByVal hKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
Private Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, ByVal lpSubKey As String) As Long
Private Declare Function RegDeleteValue Lib "advapi32.dll" Alias "RegDeleteValueA" (ByVal hKey As Long, ByVal lpValueName As String) As Long
Private Declare Function RegOpenKey Lib "advapi32.dll" Alias "RegOpenKeyA" (ByVal hKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, lpData As Any, lpcbData As Long) As Long
Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, lpData As Any, ByVal cbData As Long) As Long
    
Public Const HKEY_CLASSES_ROOT = &H80000000
Public Const HKEY_CURRENT_USER = &H80000001
Public Const HKEY_LOCAL_MACHINE = &H80000002
Public Const HKEY_USERS = &H80000003
Public Const HKEY_PERFORMANCE_DATA = &H80000004

Private Const ERROR_SUCCESS = 0&
Private Const REG_SZ = 1
Private Const REG_DWORD = 4

Public NFeXML As String, NFeValidate As String, NFeChaveAcesso As String, NFeChaveAcessoAdicional As String, NFecNF As String, NFeMotivo As String, NFeResposta As String, NFeNumeroRecibo As String, NFeNumeroProtocolo As String, NFeDataHora As String, NFeDataHoraEnvio As String
Private mSNFalha As String      'erro do Simples Nacional (NT 2026.005) que impede a emissao
Public vsCertificado As String, msgResultado As String, nfeRetorno As String, iRetorno As Long, XMLOK As Boolean, cStat As Long, cStat2 As Long
Public cabMsg As String, DadosMsg As String, msgRetWS As String, Proxy As String, UsuarioProxy As String, SenhaProxy As String
Public xCaminhoXML As String, xCaminhoXMLAuxiliar As String, xCaminhoTXT As String, xCaminhoPDF As String, dirXML As String, vsSQL As String, retXML As String
Public vsNumeroNota As Variant, mensagemAlerta As String, mensagemErro As String   'tirei o UTC As String
Public retornoTipo() As String, retornoNSU() As String, retornodhEmi() As String, retornocSitConf() As String, retornochNFe() As String
Public retornoCNPJ() As String, retornocSitNFe() As String, retornodhRecbto() As String, retornodigVal() As String, retornoIE() As String
Public retornotpNF() As String, retornovNF() As String, retornoxNome() As String, retindCont As String, retultNSU As String, retCons As String
Dim nroRecibo As String, nroProtocolo As String
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Sub SleepComDoEvents(ByVal MilissegundosTotais As Long)
'espera o tempo pedido em pedacos de 200ms com DoEvents entre eles - Sleep puro (API) trava a tela inteira (fica 'Nao Respondendo' no Windows) durante a espera da SEFAZ
Dim vRestante As Long
vRestante = MilissegundosTotais
Do While vRestante > 0
   Sleep 200
   DoEvents
   vRestante = vRestante - 200
Loop
End Sub

Public Function FormExists(ByVal pstrFormName As String) As Form
Dim frmForm As Form
   For Each frmForm In Forms
      If frmForm.Name = pstrFormName Then
         Set FormExists = frmForm
         Set frmForm = Nothing
         Exit For
      End If
   Next frmForm
End Function
Private Sub VerificarCorrigirSnfeConfig()
'o snfe.config (gerenciado pela DLL snfe.Util, fica ao lado do EXE) fica
'vulneravel a corrupcao em pico de energia/desligamento incorreto - a
'escrita nao e atomica, e se o PC desliga no meio, o arquivo fica com o
'tamanho final mas recheado de bytes 0x00 a partir de onde a escrita
'parou. A DLL trava com "Erro: Carregando XML" ao tentar LER esse
'arquivo corrompido e nao chega a regravar ele sozinha - so volta a
'funcionar reinstalando em pasta nova (sem snfe.config pre-existente).
'Essa checagem substitui esse workaround manual: detecta corrupcao e
'renomeia o arquivo ruim (guarda copia pra diagnostico) ANTES de
'chamar a DLL, deixando ConfigurarDLL/CarregarConfiguracoes (que roda
'logo em seguida, com dados frescos do banco) recriar o arquivo do zero.
Dim caminhoConfig As String
Dim corrompido As Boolean
Dim nFile As Integer
Dim bytesConfig() As Byte
Dim i As Long

On Error GoTo SairVerificacao

caminhoConfig = App.Path & "\snfe.config"
If Dir$(caminhoConfig) = "" Then Exit Sub   'nada a verificar - DLL cria do zero

corrompido = False

'checagem rapida: bytes NUL embutidos (assinatura da corrupcao por
'queda de energia - escrita truncada, resto preenchido com zero)
nFile = FreeFile
Open caminhoConfig For Binary Access Read As #nFile
If LOF(nFile) > 0 Then
   ReDim bytesConfig(LOF(nFile) - 1)
   Get #nFile, , bytesConfig
   For i = LBound(bytesConfig) To UBound(bytesConfig)
      If bytesConfig(i) = 0 Then
         corrompido = True
         Exit For
      End If
   Next i
Else
   corrompido = True   'arquivo vazio tambem conta como invalido
End If
Close #nFile

'checagem completa: XML bem formado (cobre outros tipos de corrupcao,
'nao so a de byte zero)
If Not corrompido Then
   Dim oXMLConfig As New MSXML2.DOMDocument30
   oXMLConfig.async = False
   oXMLConfig.Load caminhoConfig
   If oXMLConfig.parseError.errorCode <> 0 Then corrompido = True
   Set oXMLConfig = Nothing
End If

If corrompido Then
   Name caminhoConfig As App.Path & "\snfe.config.corrompido_" & Format(Now, "yyyymmdd_hhmmss")
End If

Exit Sub

SairVerificacao:
'nao deixa um erro nessa checagem (ex: arquivo em uso) impedir a
'tentativa normal de configurar a DLL
If nFile <> 0 Then Close #nFile
End Sub

Public Function ConfiguraDLLNFeNFCe(Modelo As Integer, TipoEmissao As String, ByRef objNFeNFCe As snfe.Util, Optional ByVal Silencioso As Boolean = False) As Boolean
Dim ComandoSQL As String
Dim iRetornoLocal As Long   'NAO usar a global iRetorno aqui - essa funcao e chamada de todo lugar, sujar a global vaza resultado errado pro chamador
   
   On Error GoTo deuErro
   
   VerificarCorrigirSnfeConfig   'auto-recuperacao de snfe.config corrompido por queda de energia
   
   Set objNFeNFCe = New snfe.Util
   
   ComandoSQL = "SELECT CNPJ, Razao, Cidade, Estado, CodigoIBGE, CRT, AmbienteNF, DiretorioXML, CertificadoDigital, " & _
                "NFCeIDToken, NFCeCSC, LicencaDLL, Email, caminho, NFCeOffline, ContigenciaNFCe " & _
                "FROM Empresa"
   'MsgBox ComandoSQL
   If Modelo = 65 Then
      If SQLExecutaRetorno(ComandoSQL, "NFCeOffline", False) Then
         TipoEmissao = "9 - Contingência off-line da NFC-e"
      ElseIf SQLExecutaRetorno(ComandoSQL, "ContigenciaNFCe", False) Then
         'SEFAZ autorizou contingência (ativado manualmente pelo usuário) - Piauí usa SVRS como autorizador normal, contingencia vai pro SVC-AN
         TipoEmissao = "6 - Contingência SVC-AN"
      ElseIf Left(TipoEmissao, 1) = "9" Or Left(TipoEmissao, 1) = "6" Then
         TipoEmissao = "1 - Normal"
      End If
   End If
   
   dirXML = SQLExecutaRetorno(ComandoSQL, "DiretorioXML", App.Path)
   dirXML = IIf(Right(dirXML, 1) = "\", dirXML, dirXML & "\")
   iRetornoLocal = objNFeNFCe.ConfigurarDLL("", _
                                       SQLExecutaRetorno(ComandoSQL, "CertificadoDigital", ""), _
                                       "", _
                                       1, _
                                       dirXML & "nfe\", _
                                       dirXML & "nfe\schemas", _
                                       SQLExecutaRetorno(ComandoSQL, "Estado", "PI"), _
                                       Modelo, _
                                       "1", _
                                       "30000", _
                                       Left(SQLExecutaRetorno(ComandoSQL, "AmbienteNF", 2), 1), _
                                       Left(TipoEmissao, 1), _
                                       4, _
                                       SQLExecutaRetorno(ComandoSQL, "CNPJ", ""), _
                                       LPad(SQLExecutaRetorno(ComandoSQL, "NFCeIDToken", "1"), 6, "0"), _
                                       SQLExecutaRetorno(ComandoSQL, "NFCeCSC", ""), _
                                       CNPJSoftHouse, _
                                       "OnLine Info", False, _
                                       SQLExecutaRetorno(ComandoSQL, "LicencaDLL", ""))
                                       
                                          
   iRetornoLocal = objNFeNFCe.ConfigurarEmail("mail.ekklesiasoft.com.br", 587, 100000, True, "dev@ekklesiasoft.com.br", "Ekk29639780", True, SQLExecutaRetorno(ComandoSQL, "Email", "financeiroonlineinfo@gmail.com"), SQLExecutaRetorno(ComandoSQL, "Razao", "OnLine Info"))
   
   iRetornoLocal = objNFeNFCe.ConfigurarDANFe(SQLExecutaRetorno(ComandoSQL, "caminho", ""), True, False, True, False)
   
   objNFeNFCe.certificadoAvisaVencimento = False
   objNFeNFCe.certificadoDiasAviso = 10
   
   'coloco false para não exibir msg
   objNFeNFCe.exibirAvisos = False
   
   iRetornoLocal = objNFeNFCe.CarregarConfiguracoes
   
   ConfiguraDLLNFeNFCe = True
   
   Exit Function
                                       
deuErro:
   If Not Silencioso Then MsgBox Err.Description, vbCritical + vbOKOnly, "ERRO"   'Silencioso: modo automatico (/monitornfe), sem tela
   Err.Clear
End Function

Public Function FormatarMensagemRejeicao(ByVal Motivo As String, ByVal NumeroDocumento As Variant, ByVal EhNFCe As Boolean, Optional ByVal IdNota As Variant = 0) As String
Dim vTipoDoc As String
Dim sResultado As String
    If EhNFCe Then
       vTipoDoc = "NFCe (cupom fiscal)"
    Else
       vTipoDoc = "NFe"
    End If

    If InStr(Motivo, "Duplicidade de NF-e") > 0 Then
       sResultado = "Rejeição: Duplicidade de " & vTipoDoc & "." & vbNewLine & vbNewLine & _
          "Motivo: Já existe um " & vTipoDoc & " emitido anteriormente com o mesmo número que você está tentando emitir novamente agora. " & vTipoDoc & " Nº " & NumeroDocumento & "."
    Else
       sResultado = Motivo
    End If

    'se a SEFAZ citou um item especifico ([nItem:N] no texto da rejeicao), acrescenta a
    'descricao do produto - evita ter que contar item por item numa nota com muitos produtos.
    'nItem e a POSICAO do item no XML (1o, 2o...), nao o numero gravado na tabela: pega o N-esimo item em ordem
    '(a numeracao da tabela pode ter buracos e apontava o produto errado)
    Dim iPosNItem As Long, iPosFim As Long, sNumItem As String, lNumItem As Long, sDescProd As String
    iPosNItem = InStr(Motivo, "[nItem:")
    If iPosNItem > 0 And Val(IdNota) <> 0 Then
        iPosFim = InStr(iPosNItem, Motivo, "]")
        If iPosFim > iPosNItem Then
            sNumItem = Mid(Motivo, iPosNItem + 7, iPosFim - (iPosNItem + 7))
            If IsNumeric(sNumItem) Then
                lNumItem = CLng(sNumItem)
                If EhNFCe Then
                    sDescProd = SQLExecutaRetorno("SELECT TOP 1 DescricaoProduto FROM TbNFCe_Itens WHERE IdNFProd = " & Val(IdNota) & " AND IdNFProd_Item IN (SELECT TOP " & lNumItem & " IdNFProd_Item FROM TbNFCe_Itens WHERE IdNFProd = " & Val(IdNota) & " ORDER BY IdNFProd_Item) ORDER BY IdNFProd_Item DESC", "DescricaoProduto", "")
                Else
                    sDescProd = SQLExecutaRetorno("SELECT TOP 1 NomeProduto FROM NotaFiscalItens WHERE CodigoNota = " & Val(IdNota) & " AND ITEM IN (SELECT TOP " & lNumItem & " ITEM FROM NotaFiscalItens WHERE CodigoNota = " & Val(IdNota) & " ORDER BY ITEM) ORDER BY ITEM DESC", "NomeProduto", "")
                End If
                If sDescProd <> "" Then
                    sResultado = sResultado & vbNewLine & vbNewLine & "Produto do item " & lNumItem & ": " & sDescProd
                End If
            End If
        End If
    End If

    FormatarMensagemRejeicao = sResultado
End Function

'Config EXIBIR_TRIBUTOS (Configuracao_Geral > PDV): 1 = escreve o valor aproximado dos tributos (Lei 12.741) nos documentos;
'0 (padrao) ou linha ainda nao criada = nao escreve. O vTotTrib do XML e enviado de qualquer jeito.
Public Function ExibirTributosConfig() As Boolean
On Error Resume Next
ExibirTributosConfig = (CStr(sysConfig("EXIBIR_TRIBUTOS").Value) = "1")
If Err.Number <> 0 Then ExibirTributosConfig = False
End Function

'Config PIX_DINAMICO (Configuracao_Geral > PDV): 1 = o Pix da venda e dinamico (tPag 17); 0 (padrao) ou linha inexistente = estatico (tPag 20)
Public Function PixDinamicoNFCe() As Boolean
On Error Resume Next
PixDinamicoNFCe = (CStr(sysConfig("PIX_DINAMICO").Value) = "1")
If Err.Number <> 0 Then PixDinamicoNFCe = False
End Function

'Procura em UM repositorio aberto o certificado com o numero de serie informado (sSerie ja normalizado) e devolve o NotAfter (hora local).
'Layout 32 bits: CERT_CONTEXT.pCertInfo em +12; CERT_INFO.SerialNumber (cbData +4, pbData +8, bytes em ordem invertida) e NotAfter (FILETIME) em +40.
Private Function CertBuscaNaLoja(ByVal hStore As Long, ByVal sSerie As String, ByRef dVenc As Date) As Boolean
Dim pCtx As Long, pInfo As Long, pAux As Long, cb As Long, pb As Long, i As Long
Dim abSerie() As Byte, sHex As String
Dim ft As CertFT, ftLocal As CertFT, st As CertST
pCtx = CertEnumCertificatesInStore(hStore, 0)
Do While pCtx <> 0
    pAux = pCtx + 12
    CertCopyMem pInfo, ByVal pAux, 4
    If pInfo <> 0 Then
        pAux = pInfo + 4
        CertCopyMem cb, ByVal pAux, 4
        pAux = pInfo + 8
        CertCopyMem pb, ByVal pAux, 4
        If cb > 0 And cb <= 64 And pb <> 0 Then
            ReDim abSerie(0 To cb - 1)
            CertCopyMem abSerie(0), ByVal pb, cb
            sHex = ""
            For i = cb - 1 To 0 Step -1
                sHex = sHex & Right$("0" & Hex$(abSerie(i)), 2)
            Next
            Do While Left$(sHex, 1) = "0": sHex = Mid$(sHex, 2): Loop
            If sHex = sSerie Then
                pAux = pInfo + 40
                CertCopyMem ft, ByVal pAux, 8
                If CertFileTimeToLocalFileTime(ft, ftLocal) <> 0 Then
                    If CertFileTimeToSystemTime(ftLocal, st) <> 0 Then
                        dVenc = DateSerial(st.wYear, st.wMonth, st.wDay) + TimeSerial(st.wHour, st.wMinute, st.wSecond)
                        CertBuscaNaLoja = True
                    End If
                End If
                CertFreeCertificateContext pCtx
                Exit Function
            End If
        End If
    End If
    pCtx = CertEnumCertificatesInStore(hStore, pCtx)   'libera o contexto anterior sozinha
Loop
End Function

'Procura o certificado (numero de serie) no repositorio Pessoal do usuario atual e, se nao estiver la, no do computador local.
'Retorno: 1 = achou (dVenc preenchido), 0 = nao existe nesta maquina, -1 = nao foi possivel abrir nenhum repositorio.
Private Function CertBuscaPorSerie(ByVal sSerie As String, ByRef dVenc As Date) As Long
Dim hStore As Long, bAbriu As Boolean
CertBuscaPorSerie = 0
sSerie = UCase$(Replace(Replace(sSerie, " ", ""), "-", ""))
Do While Left$(sSerie, 1) = "0": sSerie = Mid$(sSerie, 2): Loop

hStore = CertOpenSystemStore(0, "MY")                      'usuario atual
If hStore <> 0 Then
    bAbriu = True
    If CertBuscaNaLoja(hStore, sSerie, dVenc) Then CertBuscaPorSerie = 1
    CertCloseStore hStore, 0
    If CertBuscaPorSerie = 1 Then Exit Function
End If

hStore = CertOpenStore(9, 0, 0, &H2C000, "MY")             'computador local (CERT_STORE_PROV_SYSTEM_A, LOCAL_MACHINE | READONLY | OPEN_EXISTING)
If hStore <> 0 Then
    bAbriu = True
    If CertBuscaNaLoja(hStore, sSerie, dVenc) Then CertBuscaPorSerie = 1
    CertCloseStore hStore, 0
End If
If Not bAbriu Then CertBuscaPorSerie = -1
End Function

'Validade do certificado digital INSTALADO NESTA MAQUINA (cada computador pode ter um certificado diferente - nao usa Empresa.VencimentoCert).
'Procura o certificado no repositorio do Windows desta maquina pelo numero de serie cadastrado na empresa (CertBuscaPorSerie) e le o NotAfter.
'(o campo Util.certificadoVencimento so e preenchido depois de uma operacao com a SEFAZ e CertDigital.BuscaNroSerie nao e visivel para COM)
'nDias = dias ate vencer (0 = vence hoje, negativo = vencido); dVenc = data/hora de validade. False = certificado nao encontrado nesta maquina / nao foi possivel ler.
'oDll (opcional) = objeto Util que acabou de operar com a SEFAZ: usa o certificadoVencimento dele; se nao vier preenchido, cai na busca local.
'O resultado da busca local fica guardado ate o dia mudar.
Public Function CertificadoDiasRestantes(ByRef nDias As Long, ByRef dVenc As Date, Optional ByVal oDll As Object = Nothing) As Boolean
Static dCacheDia As Date, dCacheVenc As Date
Dim sSerie As String, bOk As Boolean
CertFalhaMotivo = 0
If Not oDll Is Nothing Then
    On Error Resume Next
    dVenc = oDll.certificadoVencimento
    bOk = (Err.Number = 0 And CDbl(dVenc) > 0)
    Err.Clear
    On Error GoTo 0
End If
If Not bOk Then
    If dCacheDia = Date And dCacheVenc > Now Then
        dVenc = dCacheVenc
        bOk = True
    Else
        On Error Resume Next
        sSerie = Trim(CStr(SQLExecutaRetorno("SELECT TOP 1 CertificadoDigital FROM empresa", "CertificadoDigital", "")))
        If sSerie = "" Then
            CertFalhaMotivo = 2
        Else
            Select Case CertBuscaPorSerie(sSerie, dVenc)
                Case 1: bOk = (CDbl(dVenc) > 0)
                Case 0: CertFalhaMotivo = 1
            End Select
        End If
        Err.Clear
        On Error GoTo 0
        If bOk Then dCacheDia = Date: dCacheVenc = dVenc
    End If
End If
If bOk Then
    nDias = CLng(Int(dVenc) - Date)
    If nDias >= 0 And dVenc < Now Then nDias = -1   'vence hoje, mas o horario de validade ja passou
End If
CertificadoDiasRestantes = bOk
End Function

'Texto do aviso quando a ultima leitura falhou porque o certificado nao esta nesta maquina (ou a empresa nao tem certificado cadastrado); "" nos demais casos.
Public Function MsgCertificadoAusente() As String
MsgCertificadoAusente = ""
If CertFalhaMotivo = 1 Then
    MsgCertificadoAusente = "O certificado digital da empresa NÃO foi encontrado nesta máquina." & vbCr & vbCr & _
                            "Instale o certificado neste computador para poder emitir NFCe/NFe."
ElseIf CertFalhaMotivo = 2 Then
    MsgCertificadoAusente = "A empresa não tem certificado digital cadastrado." & vbCr & vbCr & _
                            "Selecione o certificado no cadastro da empresa para poder emitir NFCe/NFe."
End If
End Function

'Se o certificado digital venceu, devolve a mensagem explicando; "" se esta valido (ou se nao foi possivel ler a validade na DLL).
Public Function MsgCertificadoVencido(Optional ByVal oDll As Object = Nothing) As String
Dim nDias As Long, dVenc As Date
MsgCertificadoVencido = ""
If Not CertificadoDiasRestantes(nDias, dVenc, oDll) Then Exit Function
If nDias < 0 Then
    MsgCertificadoVencido = "O certificado digital VENCEU em " & Format(dVenc, "dd/mm/yyyy") & IIf(Int(dVenc) < Date, " (há " & CLng(Date - Int(dVenc)) & " dia(s))", "") & "." & vbCr & vbCr & _
                            "Renove o certificado com o contador e instale o novo arquivo. Enquanto isso a NFCe/NFe não pode ser transmitida."
End If
End Function

'Confere o certificado digital desta maquina antes de uma acao que depende dele (transmitir, cancelar, consultar, inutilizar).
'Mostra o aviso e devolve True quando a acao NAO deve continuar (certificado vencido, nao encontrado nesta maquina ou empresa sem certificado).
'Se nao foi possivel ler o repositorio do Windows, nao bloqueia (deixa a DLL tentar e responder).
Public Function CertificadoImpedeAcao(ByVal sAcao As String) As Boolean
Dim sMsg As String
sMsg = MsgCertificadoVencido()
If sMsg = "" Then sMsg = MsgCertificadoAusente()
If sMsg = "" Then Exit Function
MsgBox sMsg & vbCr & vbCr & "A operação (" & sAcao & ") não foi realizada.", vbCritical, "CERTIFICADO DIGITAL"
CertificadoImpedeAcao = True
End Function

'Informa o cAtivSN (I17d) do item quando o enquadramento do emitente exige (NT 2026.005).
Private Sub GerarCAtivSNItem(ByVal oNFe As snfe.Util, ByVal vCodProd As Variant, ByVal vCAtivItem As Variant)
    Dim sAnexoP As String, sAtivP As String
    If Not SN_NotaAtiva() Then Exit Sub
    If Not SN_ItemInformaCAtivSN() Then Exit Sub
    SN_DadosProduto vCodProd, sAnexoP, sAtivP
    'Chamada tardia (Object): o metodo so existe nas versoes novas da snfe.dll; com a DLL anterior o projeto compila e o cAtivSN simplesmente nao e informado
    Dim oLate As Object
    Set oLate = oNFe
    On Error Resume Next
    iRetorno = oLate.GerarItensAtividadeSimplesNacional(SN_CAtivDoItem(vCAtivItem, sAtivP), mensagemAlerta, mensagemErro)
    If Err.Number = 438 Then Err.Clear
    On Error GoTo 0
End Sub

Private Function NzD(ByVal v As Variant) As Double
    If IsNull(v) Then
        NzD = 0
    ElseIf IsEmpty(v) Then
        NzD = 0
    Else
        NzD = Val(CStr(v))
    End If
End Function

'Base do IBS/CBS do item na NF-e: a ja calculada (IBS_vBC) ou, na falta, produto - desconto + frete + seguro + outros
Private Function BaseItemNFe(ByRef NFeItens As ADODB.Recordset) As Double
    BaseItemNFe = CDbl(NzD(SN_Campo(NFeItens, "IBS_vBC", 0)))
    If BaseItemNFe <= 0 Then
        BaseItemNFe = CDbl(NFeItens!ValorTotalBruto) - NzD(NFeItens!ValorDesconto) + NzD(NFeItens!ValorFrete) + NzD(NFeItens!ValorSeguro) + NzD(NFeItens!ValorOutros)
    End If
    If BaseItemNFe < 0 Then BaseItemNFe = 0
End Function

'Idem para a NFC-e
Private Function BaseItemNFCe(ByRef NFeItens As ADODB.Recordset) As Double
    BaseItemNFCe = CDbl(NzD(SN_Campo(NFeItens, "IBS_vBC", 0)))
    If BaseItemNFCe <= 0 Then
        BaseItemNFCe = Round(NzD(NFeItens!QtdeMov) * NzD(NFeItens!ValorUnit), 2) - NzD(NFeItens!Desconto) + NzD(NFeItens!ValorFrete) + NzD(NFeItens!ValorSeguro) + NzD(NFeItens!ValorOutras)
    End If
    If BaseItemNFCe < 0 Then BaseItemNFCe = 0
End Function

'Gera o IBS/CBS e o IS de um item (NF-e e NFC-e usam a mesma rotina).
'Devolve os valores do item para o chamador somar nos totais da nota.
'Regras do Simples Nacional (NT 2026.005) entram aqui, uma unica vez.
Private Sub GerarIBSCBSItem(ByVal oNFe As snfe.Util, ByRef NFeItens As ADODB.Recordset, _
                             ByRef vBCCBSIBS As Double, ByRef vIBSUF As Double, ByRef vIBSMun As Double, _
                             ByRef vIBS As Double, ByRef vCBS As Double, ByRef vBCIS As Double, ByRef vIS As Double, _
                             ByVal vCodProd As Variant, ByVal dBaseSN As Double)
    Dim pIBSUF As Double, pIBSMun As Double, pCBS As Double
    Dim bSN As Boolean, bGIBS As Boolean, sCSTSN As String, sClsSN As String
    Dim sAnexoP As String, sAtivP As String
    Dim pIBSSN As Double, vIBSSN As Double, pCBSSN As Double, vCBSSN As Double
    Dim pIBSpRed As Double, pCBSpRed As Double
    Dim pAliqEfetUF As Double, pAliqEfetMun As Double, pAliqEfetCBS As Double
    Dim pIS As Double, dISqUnid As Double, dISvUnid As Double

    ' IBS/CBS: todos os regimes
    vBCCBSIBS = IIf(IsNull(NFeItens!IBS_vBC), 0, CDbl(NFeItens!IBS_vBC))
    pIBSUF = IIf(IsNull(NFeItens!IBS_UFpAliq), 0, CDbl(NFeItens!IBS_UFpAliq))
    vIBSUF = IIf(IsNull(NFeItens!IBS_vIBSUF), 0, CDbl(NFeItens!IBS_vIBSUF))
    pIBSMun = IIf(IsNull(NFeItens!IBS_MunpAliq), 0, CDbl(NFeItens!IBS_MunpAliq))
    vIBSMun = IIf(IsNull(NFeItens!IBS_vIBSMun), 0, CDbl(NFeItens!IBS_vIBSMun))
    vIBS = vIBSUF + vIBSMun
    pCBS = IIf(IsNull(NFeItens!CBS_pAliq), 0, CDbl(NFeItens!CBS_pAliq))
    vCBS = IIf(IsNull(NFeItens!CBS_vCBS), 0, CDbl(NFeItens!CBS_vCBS))
    pIBSpRed = IIf(IsNull(NFeItens!IBS_pRed), 0, CDbl(NFeItens!IBS_pRed))
    pCBSpRed = IIf(IsNull(NFeItens!CBS_pRed), 0, CDbl(NFeItens!CBS_pRed))
    pAliqEfetUF = pIBSUF * (1 - pIBSpRed / 100)
    pAliqEfetMun = pIBSMun * (1 - pIBSpRed / 100)
    pAliqEfetCBS = pCBS * (1 - pCBSpRed / 100)
    'Simples Nacional (NT 2026.005): decide o que vai no item (gIBSCBS e/ou gTribSN)
    bSN = SN_NotaAtiva()
    bGIBS = True
    If bSN Then bGIBS = SN_ItemInformaGIBSCBS()
    If bSN And bGIBS Then
        If SN_ItemCBSZerada() Then       'CRT 2 sem regime regular: gIBSCBS com CBS zerada
            pCBS = 0: pCBSpRed = 0: pAliqEfetCBS = 0: vCBS = 0
        End If
    End If
    If Not bGIBS Then                    'MEI e CRT 1 sem regime regular: nao envia gIBSCBS nem soma nos totais
        vBCCBSIBS = 0: vIBSUF = 0: vIBSMun = 0: vIBS = 0: vCBS = 0
    End If
    If vBCCBSIBS > 0 And bGIBS Then
        iRetorno = oNFe.GerarItensImpostoIBSCBS( _
                IIf(IsNull(NFeItens!IBSCBS_CST), "000", NFeItens!IBSCBS_CST), _
                IIf(IsNull(NFeItens!cClassTrib), "000001", NFeItens!cClassTrib), _
                vBCCBSIBS, _
                pIBSUF, 0, 0, 0, pIBSpRed, pAliqEfetUF, vIBSUF, _
                pIBSMun, 0, 0, 0, pIBSpRed, pAliqEfetMun, vIBSMun, vIBS, _
                pCBS, 0, 0, 0, pCBSpRed, pAliqEfetCBS, vCBS, _
                mensagemAlerta, mensagemErro)
    End If
    'gTribSN: aliquota efetiva do Simples (IBS e/ou CBS conforme o enquadramento)
    If bSN Then
        sCSTSN = IIf(IsNull(NFeItens!IBSCBS_CST), "000", NFeItens!IBSCBS_CST)
        sClsSN = IIf(IsNull(NFeItens!cClassTrib), "000001", NFeItens!cClassTrib)
        If SN_ItemInformaGTribSN(sCSTSN) Then
            SN_DadosProduto vCodProd, sAnexoP, sAtivP
            If SN_MontarItem(SN_AnexoDoItem(sAnexoP), dBaseSN, pIBSSN, vIBSSN, pCBSSN, vCBSSN) Then
                iRetorno = oNFe.GerarItensImpostoSimplesNacional(sCSTSN, sClsSN, SN_ItemInformaIBSNoTribSN(), _
                           pIBSSN, vIBSSN, pCBSSN, vCBSSN, mensagemAlerta, mensagemErro)
                SN_RegistraItemTrib
            Else
                mSNFalha = SN_UltimoErro()
                If Len(mSNFalha) = 0 Then mSNFalha = "Nao foi possivel calcular o IBS/CBS do Simples Nacional."
                Exit Sub
            End If
        End If
    End If
    ' IS (Imposto Seletivo)
    vBCIS = IIf(IsNull(NFeItens!IS_vBC), 0, CDbl(NFeItens!IS_vBC))
    pIS = IIf(IsNull(NFeItens!IS_pAliq), 0, CDbl(NFeItens!IS_pAliq))
    vIS = IIf(IsNull(NFeItens!IS_vIS), 0, CDbl(NFeItens!IS_vIS))
    dISqUnid = IIf(IsNull(NFeItens!IS_qUnid), 0, CDbl(NFeItens!IS_qUnid))
    dISvUnid = IIf(IsNull(NFeItens!IS_vUnid), 0, CDbl(NFeItens!IS_vUnid))
    If dISvUnid > 0 And dISqUnid = 0 And vIS > 0 Then dISqUnid = vIS / dISvUnid
    If vIS > 0 Then
        iRetorno = oNFe.GerarItensImpostoIS(IIf(IsNull(NFeItens!IS_CST), "99", NFeItens!IS_CST), IIf(IsNull(NFeItens!cClassTrib_IS), "", NFeItens!cClassTrib_IS), vBCIS, pIS, dISvUnid, IIf(IsNull(NFeItens!uTrib_IS), "", NFeItens!uTrib_IS), dISqUnid, vIS, mensagemAlerta, mensagemErro)
    End If
End Sub


Public Function TransmitirNFe(ByVal NumeroNota As Variant, ByVal SerieNF As Variant, Optional PodeEnviar As Boolean = False) As Boolean  'Função que monta o arquivo XML e faz o envio para a Receita
Dim txtNumerado As String, Retorno As String, vsNFe As String, dhEmi As String, dhProtocolo As String
Dim Parametros As New ADODB.Recordset, Destinatario As New ADODB.Recordset, Produtos As New ADODB.Recordset
Dim NFe As New ADODB.Recordset, NFeItens As New ADODB.Recordset, NFeParcelas As New ADODB.Recordset, NFeOBS As New ADODB.Recordset, NFeAutorizados As New ADODB.Recordset, NFeReferenciadas As New ADODB.Recordset
Dim NFeMedicamentos As New ADODB.Recordset, NFeArmamento As New ADODB.Recordset, NFeCombustivel As New ADODB.Recordset, NFeVeiculos As New ADODB.Recordset
Dim n As Integer, i As Long, destIE As String
Dim vBCCBSIBS As Double, pIBSUF As Double, vIBSUF As Double, pIBSMun As Double, vIBSMun As Double, vIBS As Double, pCBS As Double, vCBS As Double
Dim vBCIS As Double, pIS As Double, vIS As Double
Dim dISqUnid As Double, dISvUnid As Double
Dim pIBSpRed As Double, pCBSpRed As Double
Dim pAliqEfetUF As Double, pAliqEfetMun As Double, pAliqEfetCBS As Double
Dim TotvBCCBSIBS As Double, TotvIBSUF As Double, TotvIBSMun As Double, TotvIBS As Double, TotvCBS As Double
Dim TotvBCIS As Double, TotvIS As Double
Dim vsXML As String, XMLAuxiliar As String, XMLAuxiliarParcelas As String
Dim msgErro As String, qterro As Long, Prod_DetEspecifico As String
Dim vlTrib As Double, vCredICMSSN As Double
Dim CNPJContavil As String
Dim xCNPJ As String, xCPF As String
Dim yCNPJ As String, yCPF As String
Screen.MousePointer = vbHourglass

On Error GoTo DeuErro

 'instancia o componente
 Dim sistNFe As snfe.Util
 Set sistNFe = New snfe.Util
 
 vsSQL = "SELECT * FROM Empresa"
 RsOpen Parametros, vsSQL

 vsSQL = "SELECT * " & _
         "FROM NotaFiscal " & _
         "WHERE CodigoNota = " & NumeroNota
 RsOpen NFe, vsSQL

 vlTrib = 0
 NFeMotivo = ""

 If NFe.RecordCount > 0 Then
    NFe.MoveFirst
    iRetorno = ConfiguraDLLNFeNFCe(55, "1", sistNFe)
    sistNFe.exibirAvisos = False
    If Not Vazio(NFe!ChavedeAcesso) Then
       iRetorno = sistNFe.ConsultarProtocolo(NFe!ChavedeAcesso)
       NFeChaveAcesso = NFe!ChavedeAcesso
       cStat = sistNFe.retConsulta.cStat
       NFeMotivo = sistNFe.retConsulta.xMotivo
       NFeDataHora = ""
       NFeNumeroProtocolo = ""
       If cStat = 100 Or cStat = 101 Or cStat = 110 Then
          SleepComDoEvents 10000
          NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
          NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
          GoTo buscaNFe
       Else
          If Not Vazio(NFe!NumeroRecibo) Then
             iRetorno = sistNFe.ConsultarReciboDeEnvio(NFe!NumeroRecibo)
             cStat = sistNFe.retConsRec.cStat
             NFeMotivo = sistNFe.retConsRec.xMotivo
             If cStat = 104 Then
                cStat2 = sistNFe.retConsRec.protNFe.infProt.cStat
                'NFeMotivo = sistNFe.retConsRec.xMotivo
                If cStat2 = 100 Or cStat2 = 101 Or cStat = 110 Or cStat = 150 Then GoTo buscaNFe
             End If
          End If
       End If
    End If
    
    If NFe!TipoCliente = "FORNECEDOR" Then
        vsSQL = "SELECT * FROM fornecedor WHERE CODIGO = " & NFe!CodigoCorrentista  '##MUDEI AQUI##
    Else
        vsSQL = "SELECT * FROM cliente WHERE CODIGO = " & NFe!CodigoCorrentista  '##MUDEI AQUI##
    End If
    
    RsOpen Destinatario, vsSQL
    
    If Destinatario.RecordCount = 0 Then
       NFeMotivo = "CLIENTE/DESTINATÁRIO NÃO ENCONTRADO!"
       GoTo Caifora
    End If
    
    'EMITIENTE COM CPF
    If Len(Parametros!CNPJ) = 18 Then
      yCNPJ = Trim(Parametros!CNPJ)                                   ' CNPJ do destinatario sem máscara de formatação
      yCPF = ""
    Else
      yCPF = Trim(Parametros!CNPJ)                                   ' CPF do destinatario, uso exclusivo do Fisco
      yCNPJ = ""
    End If
    
    iRetorno = sistNFe.IncluirNF(mensagemAlerta, mensagemErro)
    
    '===================grupo de identificação do emitente (grupo B do Manual de integração - páginas 90)=======================
    'iRetorno = sistNFe.GerarEmitente(RemoveAcento(Parametros!Razao), RemoveAcento(Parametros!Fantasia), Parametros!CNPJ, "", Parametros!IE, "", "", "", Left(Parametros!CRT, 1), RemoveAcento(Parametros!Endereco), Parametros!Numero, "", Parametros!bairro, Parametros!CodigoIBGE, RemoveAcento(Parametros!Cidade), Parametros!Estado, Parametros!CEP, 1058, "BRASIL", Parametros!Telefone, mensagemAlerta, mensagemErro)
    iRetorno = sistNFe.GerarEmitente(RemoveAcento(Parametros!Razao), RemoveAcento(Parametros!Fantasia), yCNPJ, yCPF, Parametros!IE, "", "", "", Left(Parametros!CRT, 1), RemoveAcento(Parametros!Endereco), Parametros!Numero, "", Parametros!bairro, Parametros!CodigoIBGE, RemoveAcento(Parametros!Cidade), Parametros!Estado, Parametros!CEP, 1058, "BRASIL", Parametros!telefone, mensagemAlerta, mensagemErro)
    'Simples Nacional (NT 2026.005): enquadramento do emitente (tag C21a) e contexto da nota
    Dim nTpRegimeSN As Long
    mSNFalha = ""
    nTpRegimeSN = SN_IniciarNota(Parametros, NFe!DataEmissao)
    If Len(SN_UltimoErro()) > 0 Then NFeMotivo = SN_UltimoErro(): GoTo Caifora
    If nTpRegimeSN > 0 Then iRetorno = sistNFe.GerarEmitenteRegimeIBSCBS(nTpRegimeSN, mensagemAlerta, mensagemErro)

    '======= grupo de identificação da NF-e - grupo B do Manual de integração - páginas 86 a 89
    Dim dhContingencia As String, justContingencia As String
    If Left(NFe!FormatoEmissaoNFe, 1) <> "1" Then
       dhContingencia = NFe!ContingenciaDataHora                                        'v2.03 - dhCont  AAAA-MM-DDTHH:MM:SS
       justContingencia = NFe!ContingenciaJustificativa                                 'v2.03 - xJust Justificativa da entrada em contingência
    End If

    If Not Vazio(Destinatario!IE) Then destIE = Destinatario!IE
    If Vazio(destIE) Then NFe!IndicadorIEDestinatario = "9"
    Dim indFinal As Integer
    indFinal = 0
    If Len(Destinatario!CPF) = 18 And Len(destIE) = 0 Then   '18 é cnpj
        indFinal = 1
    ElseIf Len(Destinatario!CPF) = 14 And Len(destIE) = 0 Then   '14 é cpf
        indFinal = 1
    ElseIf Len(destIE) > 0 Then
        indFinal = 0
    End If                          'Indica operação com Consumidor final
    
    If NFe!ConsumidorFinal Then
       indFinal = 1
    Else
       indFinal = 0
    End If

    dhEmi = Format(NFe!DataEmissao, "yyyy/mm/dd")

    Dim lCMunFGIBS As Long
    lCMunFGIBS = 0
    If Val(NFe!IdentificadorDestino) = 2 Then
        lCMunFGIBS = IIf(IsNull(Destinatario!CodigoIBGE), 0, CLng(Val(Destinatario!CodigoIBGE)))
    End If

    iRetorno = sistNFe.GeraIdentificacao(NFe!cCodigoNota, NFe!NaturezaOperacao, 55, NFe!SerieNF, NFe!NumeroNota, Format(NFe!DataEmissao, "yyyy-mm-dd") & "T" & Format(Time, "hh:mm:ss") & UTC, Format(NFe!DataSaida, "yyyy-mm-dd") & "T" & Format(Time, "hh:mm:ss") & UTC, NFe!TipoDocumento, 0, NFe!IdentificadorDestino, Parametros!CodigoIBGE, 1, Left(NFe!FormatoEmissaoNFe, 1), Left(NFe!FinalidadeEmissaoNFe, 1), indFinal, 1, Left$("ONLINE COMMERCE - v." & CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision), 20), dhContingencia, justContingencia, 0, lCMunFGIBS, "", "", mensagemAlerta, mensagemErro)
   
    If NFe!ChavedeAcessoAdicional <> "" Then
       iRetorno = sistNFe.GerarNotasReferenciadas("NFe", NFe!ChavedeAcessoAdicional, 0, "", "", "", "", "", "", mensagemAlerta, mensagemErro)
    End If

    vsSQL = "SELECT * " & _
            "FROM NotaFiscalReferenciada " & _
            "WHERE CodigoNota = " & NumeroNota
    RsOpen NFeReferenciadas, vsSQL
    
    If NFeReferenciadas.RecordCount > 0 Then
       If NFeReferenciadas!ProdutorRural Then          'NFe Referenciada -> NF de Produtor referenciada
          iRetorno = sistNFe.GerarNotasReferenciadas("NFP", NFeReferenciadas!NumeroNF, NFeReferenciadas!SerieNFRef, NFeReferenciadas!ModeloNF, NFeReferenciadas!CodigoUF, NFeReferenciadas!AnoMesEmissaoNFe, "", NFeReferenciadas!CNPJ_CPF, NFeReferenciadas!InscricaoEstadual, mensagemAlerta, mensagemErro)
       ElseIf NFeReferenciadas!ModeloNF = "55" Or NFeReferenciadas!ModeloNF = "65" Then   'NFe Referenciada -> NFe Complementar, Devolução, Retorno
          iRetorno = sistNFe.GerarNotasReferenciadas("NFe", NFeReferenciadas!ChavedeAcesso, 0, "", "", "", "", "", "", mensagemAlerta, mensagemErro)
       ElseIf NFeReferenciadas!ModeloNF = "57" Then    'NFe Referenciada -> CTe
          iRetorno = sistNFe.GerarNotasReferenciadas("CTe", NFeReferenciadas!ChaveCTe, 0, "", "", "", "", "", "", mensagemAlerta, mensagemErro)
       ElseIf NFeReferenciadas!CupomFiscal Then        'NFe Referenciada -> ECF
          iRetorno = sistNFe.GerarNotasReferenciadas("ECF", NFeReferenciadas!nCOO, NFeReferenciadas!nECF, "", "", "", "", "", "", mensagemAlerta, mensagemErro)
       End If
    End If
   
    '================grupo de identificação do destinatario (grupo E do Manual de integração - páginas 92)=======================
    Dim xRazaoSocial As String, xTelefone As String
    'CLIENTE COM CPF
    If Len(Destinatario!CPF) = 18 Then
      xCNPJ = Trim(Destinatario!CPF)                                   ' CNPJ do destinatario sem máscara de formatação
      xCPF = ""
    Else
      xCPF = Trim(Destinatario!CPF)                                   ' CPF do destinatario, uso exclusivo do Fisco
      xCNPJ = ""
    End If

    If NFe!TipoCliente = "FORNECEDOR" Then
        xRazaoSocial = RemoveAcento(Trim(Left(Destinatario!Razao, 60)))           ' Razão social do destinatario, evitar caracteres acentuados e &
        xTelefone = Trim(Retira(ValidateNull(Destinatario!telefone), "()-. ", UM_A_UM))     ' número do telefone sem máscara
    Else
        xRazaoSocial = RemoveAcento(Trim(Left(Destinatario!nome, 60)))           ' Razão social do destinatario, evitar caracteres acentuados e &
        xTelefone = Trim(Retira(ValidateNull(Destinatario!Telefone1), "()-. ", UM_A_UM))   ' número do telefone sem máscara
    End If
      
If Parametros!AmbienteNF = 2 Then
    xCNPJ = "99999999000191"
    xCPF = ""    'dest aceita CNPJ ou CPF, nunca os dois
    xRazaoSocial = "NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL"
    destIE = "55931575"
    Destinatario!CodigoIBGE = 2927408
    Destinatario!Cidade = "SALVADOR"
    Destinatario!Estado = "BA"
    NFe!IndicadorIEDestinatario = "1"
End If
    
    iRetorno = sistNFe.GerarDestinatario(4, xRazaoSocial, xCNPJ, xCPF, "", destIE, NFe!InscricaoMunicipal, Left$(NFe!IndicadorIEDestinatario, 1), "", RemoveAcento(Destinatario!Endereco), IIf(ValidateNull(Destinatario!SN) = True, "S/N", Destinatario!Numero), RemoveAcento(ValidateNull(Destinatario!Ponto_de_referencia)), RemoveAcento(Destinatario!bairro), Destinatario!CodigoIBGE, RemoveAcento(Destinatario!Cidade), Destinatario!Estado, Retira(Destinatario!CEP, ".- ", UM_A_UM), 1058, "BRASIL", xTelefone, ValidateNull(Destinatario!Correio_eletronico), mensagemAlerta, mensagemErro)
    
    'Grupo de identificação do Local de RETIRADA
    'Informar apenas quando for diferente do endereço do remetente.
    'dest(29) a dest(36)
    'dest(29) = CNPJ ou CPF
    'dest(30) = xLgr
    'dest(31) = nro
    'dest(32) = xCpl
    'dest(33) = xBairro
    'dest(34) = cMun
    'dest(35) = xMun
    'dest(36) = UF
        
    'Grupo de identificação do Local de ENTREGA
    'Informar apenas quando for diferente do endereço do remetente.
    'dest(37) a dest(44)
    'dest(37) = CNPJ ou CPF
    'dest(38) = xLgr
    'dest(39) = nro
    'dest(40) = xCpl
    'dest(41) = xBairro
    'dest(42) = cMun
    'dest(43) = xMun
    'dest(44) = UF
    
    
'    If IsNull(Parametros!CNPJcontabil) = False Then
'        vsSQL = "SELECT * FROM NotaFiscalAutorizados WHERE CodigoNota = " & NumeroNota
'        RsOpen NFeAutorizados, vsSQL
       
'        If NFeAutorizados.BOF Then
'            CNPJContavil = ValidateNull(Parametros!CNPJcontabil)
'            CNPJContavil = Replace(CNPJContavil, ".", "")
'            CNPJContavil = Replace(CNPJContavil, "/", "")
'            CNPJContavil = Replace(CNPJContavil, "-", "")
             
'            vsSQL = "INSERT INTO NotaFiscalAutorizados  (CodigoNota, CNPJCPF) Values " & _
'                   "(" & NumeroNota & ", '" & CNPJContavil & "')"
'            vgDb.Execute vsSQL
'        End If
    
'        For i = 1 To NFeAutorizados.RecordCount
'           xCNPJ = ""
'           xCPF = ""
'           'If Len(NFeAutorizados!CNPJCPF) = 14 Then
'              xCNPJ = NFeAutorizados!CNPJCPF
'           'Else
'              'xCPF = NFeAutorizados!CNPJCPF
'           'End If
'
'           iRetorno = sistNFe.GerarAutorizadosXML(xCNPJ, xCPF, mensagemAlerta, mensagemErro)
'        Next
'    End If
        
    vsSQL = "SELECT NotaFiscalItens.* " & _
            "FROM NotaFiscalItens " & _
            "WHERE CodigoNota = " & NumeroNota & " " & _
            "ORDER BY Item"

    RsOpen NFeItens, vsSQL
    
    n = NFeItens.RecordCount

    TotvBCCBSIBS = 0
    TotvIBSUF = 0
    TotvIBSMun = 0
    TotvIBS = 0
    TotvCBS = 0
    TotvBCIS = 0
    TotvIS = 0

    For i = 1 To n
        vsSQL = "SELECT * FROM produtos WHERE CODIGO = " & NFeItens!CodigoProduto
        RsOpen Produtos, vsSQL
        
        If Produtos.RecordCount = 0 Then
           NFeMotivo = "CADASTRO DO PRODUTO NÃO ENCONTRADO!" & vbNewLine & vbNewLine & "PRODUTO: " & NFeItens!NomeProduto
           GoTo Caifora
        End If
        
        '================grupo de detalhe do produto (grupo I01 do Manual de integração - páginas 95)=======================
        Dim infAdiProd As String
        'o valor aproximado dos tributos por item nao e mais escrito aqui: so soma para o vTotTrib; o total aparece em informacoes complementares (NFe_Completa.chkTributos)
        If NFeItens!ValorTributos > 0 Then vlTrib = vlTrib + NFeItens!ValorTributos
        infAdiProd = RemoveAcento(Trim(Left(NFeItens!InformacoesAdicionaisProduto, 500)))     ' informações adicionais do produto
        
        If NFeItens!TipoProduto = "Combustível" Then infAdiProd = "ICMS monofasico sobre combustiveis cobrado anteriormente conforme Convenio ICMS 199/2022. " + infAdiProd
        
        infAdiProd = Trim(infAdiProd)
        
        ' Cod_Pedido / Item_pedido podem vir NULL em notas antigas. IIf no VB6 avalia os
        ' dois lados sempre, entao CLng(NULL)/CStr(NULL) dava "Uso invalido de Null" (erro 94).
        Dim lItemPed As Long, sPedido As String
        If IsNull(NFeItens!Cod_Pedido) Or NFeItens!Cod_Pedido = 0 Then
            lItemPed = 0
            sPedido = ""
        Else
            sPedido = CStr(NFeItens!Cod_Pedido)
            If IsNull(NFeItens!Item_pedido) Then
                lItemPed = 0
            Else
                lItemPed = CLng(NFeItens!Item_pedido)
            End If
        End If
        
        iRetorno = sistNFe.GerarItens(i, NFeItens!CodigoProduto, RemoveAcento(NFeItens!NomeProduto), Produtos!NCM, "", "", IIf(Vazio(Produtos!EAN), "SEM GTIN", Produtos!EAN), IIf(Vazio(Produtos!EAN), "SEM GTIN", Produtos!EAN), _
                                      NFeItens!CFOP, NFeItens!QuantidadeComercial, NFeItens!ValorUnitarioComercializacao, NFeItens!UnidadeComercial, NFeItens!QuantidadeComercial, NFeItens!ValorUnitarioComercializacao, NFeItens!UnidadeComercial, Round(NFeItens!QuantidadeComercial * NFeItens!ValorUnitarioComercializacao, 2), NFeItens!ValorFrete, NFeItens!ValorDesconto, _
                                      NFeItens!ValorOutros, NFeItens!ValorSeguro, "", "", lItemPed, sPedido, "", "", "", "", 1, infAdiProd, 0, "", 0, Round(NFeItens!QuantidadeComercial * NFeItens!ValorUnitarioComercializacao, 2), mensagemAlerta, mensagemErro)

        GerarCAtivSNItem sistNFe, NFeItens!CodigoProduto, SN_Campo(NFeItens, "cAtivSN", "")

'ESSE PONTO DO DEPOSITO DE GÁS

        Select Case NFeItens!TipoProduto     'Veículo|Medicamento|Armamento|Combustível
          Case "Armamento"
'            vsSQL = "SELECT * " & _
'                    "FROM NotaFiscalItensArmamento " & _
'                    "WHERE (NumeroNota = " & NumeroNota & " AND SerieNF = " & SerieNF & ") AND (CodigoProduto = '" & NFeItens!CodigoProduto & "') "
'            RsOpen NFeArmamento, vsSQL
'            If NFeArmamento.RecordCount > 0 Then
'              Do While Not NFeArmamento.EOF
'                'Prod_DetEspecifico = Prod_DetEspecifico + objNFeUtil.arma(NFeArmamento!tpArma, NFeArmamento!nSerie, NFeArmamento!nCano, NFeArmamento!ArmDescricao)
'                NFeArmamento.MoveNext
'              Loop
'            End If
'
'
          Case "Combustível"
                vsSQL = "SELECT Cod_Produto, CODIF, cProdANP, descricaoANP, pGLP, pGNi, pGNn, pMixGN, ValorPartida " & _
                        "FROM Produtos_Gas " & _
                        "WHERE Cod_Produto = " & NFeItens!CodigoProduto
                RsOpen NFeCombustivel, vsSQL
                        
                If NFeCombustivel.RecordCount > 0 Then
                   iRetorno = sistNFe.GerarCombustivel(NFeCombustivel!CODIF, NFeCombustivel!cProdANP, NFeCombustivel!descricaoANP, NFeCombustivel!pGLP, NFeCombustivel!pGNi, NFeCombustivel!pGNn, NFeCombustivel!pMixGN, 0, Parametros!Estado, NFeCombustivel!ValorPartida, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, mensagemAlerta, mensagemErro)
                End If
'
'
          Case "Medicamento"
'            vsSQL = "SELECT * " & _
'                    "FROM NotaFiscalItensMedicamento " & _
'                    "WHERE (NumeroNota = " & NumeroNota & " AND SerieNF = " & SerieNF & ") AND (CodigoProduto = '" & NFeItens!CodigoProduto & "') "
'            RsOpen NFeMedicamentos, vsSQL
'            If NFeMedicamentos.RecordCount > 0 Then
'              Do While Not NFeMedicamentos.EOF
'                PROD(i, 71) = IIf(Vazio(NFeMedicamentos!nLote), "0", NFeMedicamentos!nLote)
'                PROD(i, 72) = Format(NFeMedicamentos!QuantidadeLote, "#0.000")
'                PROD(i, 73) = IIf(IsNull(NFeMedicamentos!DataFabricacao), Format(DateAdd("yyyy", -1, Date), "mm/dd/yyyy"), Format(NFeMedicamentos!DataFabricacao, "yyyy-mm-dd"))
'                PROD(i, 74) = IIf(IsNull(NFeMedicamentos!DataValidade), Format(DateAdd("m", 6, NFeMedicamentos!DataValidade), "mm/dd/yyyy"), Format(NFeMedicamentos!DataValidade, "yyyy-mm-dd"))
'                PROD(i, 75) = Format(NFeMedicamentos!PMC, "#0.00")
'                NFeMedicamentos.MoveNext
'              Loop
'            End If
          Case "Veículo"
'            vsSQL = "SELECT * " & _
'                    "FROM NotaFiscalItensVeiculos " & _
'                    "WHERE (NumeroNota = " & NumeroNota & " AND SerieNF = " & SerieNF & ") AND (CodigoProduto = '" & NFeItens!CodigoProduto & "') "
'            RsOpen NFeVeiculos, vsSQL
'            If NFeVeiculos.RecordCount > 0 Then
'              Do While Not NFeVeiculos.EOF
'                'Prod_Renavam = LPad(Retira(NFeVeiculos!RENAVAM, ".", UM_A_UM), 9, "0")
'                'Prod_DetEspecifico = Prod_DetEspecifico + objNFeUtil.veicProd(Left(NFeVeiculos!TipoOperacao, 1), NFeVeiculos!Chassi, NFeVeiculos!Cor, NFeVeiculos!DescricaoCor, NFeVeiculos!PotenciaMotor, NFeVeiculos!CM3, NFeVeiculos!VeicPesoLiquido, NFeVeiculos!VeicPesoBruto, NFeVeiculos!VeicSerie, NFeVeiculos!VeicTipoCombustivel, NFeVeiculos!VeicNumeroMotor, NFeVeiculos!CMKG, NFeVeiculos!DistanciaentreEixos, Prod_Renavam, NFeVeiculos!AnoMod, NFeVeiculos!AnoFab, NFeVeiculos!tpPintura, NFeVeiculos!tpVeiculo, NFeVeiculos!espVeiculo, NFeVeiculos!VIN, NFeVeiculos!condVeiculo, NFeVeiculos!cModelo)
'                'Prod_DetEspecifico = Prod_DetEspecifico + objNFeUtil.veicProd2G(Left(NFeVeiculos!TipoOperacao, 1), NFeVeiculos!Chassi, NFeVeiculos!Cor, NFeVeiculos!DescricaoCor, NFeVeiculos!PotenciaMotor, NFeVeiculos!CM3, NFeVeiculos!VeicPesoLiquido, NFeVeiculos!VeicPesoBruto, NFeVeiculos!VeicSerie, NFeVeiculos!VeicTipoCombustivel, NFeVeiculos!VeicNumeroMotor, NFeVeiculos!CMKG, NFeVeiculos!DistanciaentreEixos, NFeVeiculos!AnoMod, NFeVeiculos!AnoFab, NFeVeiculos!tpPintura, NFeVeiculos!tpVeiculo, NFeVeiculos!espVeiculo, NFeVeiculos!VIN, NFeVeiculos!condVeiculo, NFeVeiculos!cModelo, Left(NFeVeiculos!cCorDENATRAN, 1), NFeVeiculos!veicLotacao, Left(NFeVeiculos!veictpRestricao, 1))
'                NFeVeiculos.MoveNext
'              Loop
'              PROD(i, 79) = Prod_DetEspecifico
'            End If
        End Select

        'Valor aproximado total de tributos federais, estaduais e municipais
        'If NFeItens!ValorTributos > 0 Then prod(i, 81) = Substitui(Format(NFeItens!ValorTributos, "#0.00"), ",", ".", UM_A_UM)
        
'FIM DO PONTO DO DEPOSITO DE GAS
        
        '=========dados do ICMS (grupo N01 do Manual de integração - páginas 100)=====================
        Dim sCSOSNCheck As String
        sCSOSNCheck = Right(Format(NFeItens!CST, "@"), 3)
        Dim dblPCredSN As Double
        dblPCredSN = 0
        vCredICMSSN = 0
        If Left(Parametros!CRT, 1) < 3 And (sCSOSNCheck = "101" Or sCSOSNCheck = "201") Then
            dblPCredSN = CDbl(Parametros!pCreditoICMSSimplesNacional)
            vCredICMSSN = IIf(IsNull(NFeItens!vCredICMSSN), 0, CDbl(NFeItens!vCredICMSSN))
            If vCredICMSSN = 0 And dblPCredSN > 0 Then ' fallback para notas antigas
                vCredICMSSN = Round(NFeItens!ValorTotalBruto * (dblPCredSN / 100), 2)
            End If
        End If
        Dim ICMSCST As String
        If Left(Parametros!CRT, 1) < 3 Then
           ICMSCST = NFeItens!CST
           If Len(NFeItens!CST) > 3 Then ICMSCST = Mid$(NFeItens!CST, 2)
        Else
           ICMSCST = NFeItens!CST
           If Len(NFeItens!CST) > 2 Then ICMSCST = Mid$(NFeItens!CST, 2)
           'If Len(NFeItens!CST) > 2 Then icmsCST = NFeItens!CST
        End If
        
        If NFeItens!TipoProduto <> "Combustível" Then
            'acrescentei um zero antes da mensagemAlerta: NFeItens!vBC, 0, 0, mensagemAlerta,
           iRetorno = sistNFe.GerarItensImpostoEstadual(NFeItens!ValorTributos, "0", ICMSCST, IIf(Vazio(NFeItens!modBC), 3, Left$(NFeItens!modBC, 1)), NFeItens!vBC, NFeItens!pICMS, NFeItens!vICMS, NFeItens!pRedBC, 0, 0, 0, _
                                                        IIf(Not Vazio(NFeItens!modBCST), Left(NFeItens!modBCST, 1), 5), NFeItens!pMVAST, NFeItens!pRedBCST, NFeItens!vBCST, NFeItens!pICMSST, NFeItens!vICMSST, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, dblPCredSN, vCredICMSSN, 0, NFeItens!vBC, 0, 0, mensagemAlerta, mensagemErro)
        
                      ' IBS/CBS e IS do item (rotina unica: GerarIBSCBSItem)
                      GerarIBSCBSItem sistNFe, NFeItens, vBCCBSIBS, vIBSUF, vIBSMun, vIBS, vCBS, vBCIS, vIS, NFeItens!CodigoProduto, BaseItemNFe(NFeItens)
                      If Len(mSNFalha) > 0 Then NFeMotivo = mSNFalha: GoTo Caifora
        Else
           iRetorno = sistNFe.GerarItensImpostoEstadualMonofasico(NFeItens!ValorTributos, "0", "61", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, mensagemAlerta, mensagemErro)
           
           'iRetorno = sistNFe.GerarItensObservacao("CST61", "ICMS monofásico sobre combustíveis cobrado anteriormente conforme Convênio ICMS 199/2022;", "", "", mensagemAlerta, mensagemErro)
           
                      ' IBS/CBS e IS do item (rotina unica: GerarIBSCBSItem)
                      GerarIBSCBSItem sistNFe, NFeItens, vBCCBSIBS, vIBSUF, vIBSMun, vIBS, vCBS, vBCIS, vIS, NFeItens!CodigoProduto, BaseItemNFe(NFeItens)
                      If Len(mSNFalha) > 0 Then NFeMotivo = mSNFalha: GoTo Caifora
        End If
        
        TotvBCCBSIBS = TotvBCCBSIBS + vBCCBSIBS
        TotvIBSUF = TotvIBSUF + vIBSUF
        TotvIBSMun = TotvIBSMun + vIBSMun
        TotvIBS = TotvIBS + vIBS
        TotvCBS = TotvCBS + vCBS
        TotvBCIS = TotvBCIS + vBCIS
        TotvIS = TotvIS + vIS
        
        iRetorno = sistNFe.GerarItensImpostoFederal(IIf(Vazio(NFeItens!COFINSCST) Or IsNull(NFeItens!COFINSCST), "99", NFeItens!COFINSCST), NFeItens!COFINSvBC, NFeItens!COFINSpCOFINS, NFeItens!COFINSvCOFINS, 0, 0, _
                                                    IIf(Vazio(NFeItens!PISCST) Or IsNull(NFeItens!PISCST), "99", NFeItens!PISCST), NFeItens!PISvBC, NFeItens!PISpPIS, NFeItens!PISvPIS, 0, 0, _
                                                    IIf(Vazio(NFeItens!IPICST), "50", NFeItens!IPICST), NFeItens!IPIvBC, NFeItens!IPIpIPI, NFeItens!IPIvIPI, 0, 0, 999, "", "", "", 0, mensagemAlerta, mensagemErro)

        '   gera grupo do II - Importação
        If (NFeItens!IIvBC > 0) Then
           iRetorno = sistNFe.GerarItensImpostoII(NFeItens!IIvBC, NFeItens!IIvDespAdu, NFeItens!IIvII, NFeItens!IIvIOF, mensagemAlerta, mensagemErro)
        End If

        If NFe!IdentificadorDestino = 2 Then
            'DIFAL (ICMSUFDest): so Regime Normal (CRT=3). Simples Nacional/MEI nao recolhem o
            'diferencial de partilha em venda interestadual a consumidor final (STF ADI 5464).
            If NFe!ConsumidorFinal = True And Val(Parametros!CRT) = 3 Then
                iRetorno = sistNFe.GerarItensImpostoUFDest(NFeItens!pICMSInter, NFeItens!pICMSInterPart, NFeItens!pICMSUFDest, NFeItens!pFCPUFDest, NFeItens!vBCFCPUFDest, NFeItens!vBCUFDest, NFeItens!vFCPUFDest, NFeItens!vICMSUFDest, NFeItens!vICMSUFRemet, mensagemAlerta, mensagemErro)
            End If
        End If
        
        iRetorno = sistNFe.GerarItensIncluir(mensagemAlerta, mensagemErro)
        
        NFeItens.MoveNext
    Next

    'atualização de total
    iRetorno = sistNFe.GerarTotalProdutos(NFe!BaseICMS, NFe!ValorICMS, NFe!BaseICMSST, NFe!ValorICMSST, NFe!ValorCOFINS, NFe!ValorPIS, NFe!ValorIPI, NFe!ValorDesconto, NFe!ValorSeguro, NFe!ValorFrete, NFe!ValorOutrasDespesas, 0, 0, 0, NFe!vFCPUFDest, 0, NFe!vICMSUFDest, NFe!vICMSUFRemet, _
                                          NFe!ValorImportacao, 0, NFe!ValorProdutos, NFe!ValorNota, vlTrib, 0, 0, 0, 0, 0, 0, 0, "", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, mensagemAlerta, mensagemErro)

    If TotvBCCBSIBS > 0 Or SN_TotalGTribSN() Then
       iRetorno = sistNFe.GerarTotalIBSCBS(TotvIS, TotvBCCBSIBS, 0, 0, TotvIBSUF, 0, 0, TotvIBSMun, TotvIBS, 0, 0, 0, 0, TotvCBS, 0, 0, 0, 0, 0, 0, 0, 0, NFe!ValorNota, mensagemAlerta, mensagemErro)
    End If
'    If TotvIS > 0 Then
'       iRetorno = sistNFe.GerarTotalIS(TotvBCIS, TotvIS, mensagemAlerta, mensagemErro)
'    End If
    
    '============dados do transportador
    xCNPJ = ""
    xCPF = ""
    If Not Vazio(NFe!TranspCNPJ_CPF) Then
        If Len(Retira(NFe!TranspCNPJ_CPF, ".-/", UM_A_UM)) = 14 Then
          xCNPJ = Trim(NFe!TranspCNPJ_CPF)                                         ' CNPJ da Transportadora sem mascara
        Else
          xCPF = Trim(NFe!TranspCNPJ_CPF)                                          ' CPF da Transportadora sem mascara
        End If
    End If
    iRetorno = sistNFe.GerarTransporte(IIf(Vazio(NFe!modFrete), 9, Left(NFe!modFrete, 1)), NFe!VolumeQuantidade, NFe!VolumeEspecie, NFe!VolumeMarca, NFe!VolumeNumeracao, NFe!VolumePesoBruto, NFe!VolumePesoLiquido, _
                                       xCNPJ, xCPF, NFe!TranspInscricaoEstadual, RemoveAcento(Trim(NFe!TranspNome)), RemoveAcento(Trim(NFe!TranspEndereco)), RemoveAcento(Trim(NFe!TranspMunicipio)), NFe!TranspUF, _
                                       NFe!TranspPlaca, NFe!TranspRNTC, NFe!TranspPlacaUF, mensagemAlerta, mensagemErro)
    'parcelas e pagamentos
    If Left(NFe!FinalidadeEmissaoNFe, 1) = 4 Then  'devolução
        iRetorno = sistNFe.GerarPagamentos(0, 90, 0, 0, 0, 0, "", "", "", "", "", "", "", "", mensagemAlerta, mensagemErro)
    ElseIf Left(NFe!FinalidadeEmissaoNFe, 1) = 3 Then       'nota de ajuste
        iRetorno = sistNFe.GerarPagamentos(0, 90, 0, 0, 0, 0, "", "", "", "", "", "", "", "", mensagemAlerta, mensagemErro)
    Else
        vsSQL = "SELECT * " & _
                "FROM NotaFiscalParcelas " & _
                "WHERE CodigoNota = " & NumeroNota
        RsOpen NFeParcelas, vsSQL
    
        'iRetorno = sistNFe.GerarCobranca(NFe!NumeroNota, 0, NFe!ValorNota, NFe!ValorNota, mensagemAlerta, mensagemErro)
        iRetorno = sistNFe.GerarCobranca(NFe!NumeroNota, NFe!ValorDesconto, NFe!ValorProdutos, NFe!ValorProdutos - NFe!ValorDesconto, mensagemAlerta, mensagemErro)
        
        If NFeParcelas.RecordCount > 0 Then     'se tem duplicatas à prazo
           For i = 0 To NFeParcelas.RecordCount - 1
               iRetorno = sistNFe.GerarCobrancaDuplicatas(LPad(i + 1, 3, "0"), NFeParcelas!Vencimento, NFeParcelas!ValorDocumento, mensagemAlerta, mensagemErro)
               iRetorno = sistNFe.GerarPagamentos(1, 15, NFeParcelas!ValorDocumento, 0, 0, 0, "", "", "", "", "", "", "", "", mensagemAlerta, mensagemErro)
               NFeParcelas.MoveNext
           Next
        Else
           'iRetorno = sistNFe.GerarCobrancaDuplicatas("001", NFe!DataEmissao, NFe!ValorNota, mensagemAlerta, mensagemErro)
           Select Case Left(NFe!IndicadorFormaPagamento, 1)
               Case 1
                  'iRetorno = sistNFe.GerarPagamentos(1, 5, NFe!ValorNota, 0, 0, 0, "", "", "", "", "", "", "", "", mensagemAlerta, mensagemErro)
                    Select Case Left(NFe!FormaPagamento, 2)
                       Case "01"
                           iRetorno = sistNFe.GerarPagamentos(1, 1, NFe!ValorNota, 0, 0, 0, "", "", "Dinheiro", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "02"
                           iRetorno = sistNFe.GerarPagamentos(1, 2, NFe!ValorNota, 0, 0, 0, "", "", "Cheque", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "03"
                           iRetorno = sistNFe.GerarPagamentos(1, 3, NFe!ValorNota, 0, 0, 0, "", "", "Cartão de Crédito", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "04"
                           iRetorno = sistNFe.GerarPagamentos(1, 4, NFe!ValorNota, 0, 0, 0, "", "", "Cartão de Débito", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "05"
                           iRetorno = sistNFe.GerarPagamentos(1, 5, NFe!ValorNota, 0, 0, 0, "", "", "Crédito Loja", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "10"
                           iRetorno = sistNFe.GerarPagamentos(1, 10, NFe!ValorNota, 0, 0, 0, "", "", "Vale Alimentação", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "11"
                           iRetorno = sistNFe.GerarPagamentos(1, 11, NFe!ValorNota, 0, 0, 0, "", "", "Vale Refeição", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "12"
                           iRetorno = sistNFe.GerarPagamentos(1, 12, NFe!ValorNota, 0, 0, 0, "", "", "Vale Presente", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "13"
                           iRetorno = sistNFe.GerarPagamentos(1, 13, NFe!ValorNota, 0, 0, 0, "", "", "Vale Combustível", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "14"
                           iRetorno = sistNFe.GerarPagamentos(1, 14, NFe!ValorNota, 0, 0, 0, "", "", "Duplicata Mercantil", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "15"
                           iRetorno = sistNFe.GerarPagamentos(1, 15, NFe!ValorNota, 0, 0, 0, "", "", "Boleto Bancário", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "16"
                           iRetorno = sistNFe.GerarPagamentos(1, 16, NFe!ValorNota, 0, 0, 0, "", "", "Depósito Bancário", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "18"
                           iRetorno = sistNFe.GerarPagamentos(1, 18, NFe!ValorNota, 0, 0, 0, "", "", "Transferência bancária", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "19"
                           iRetorno = sistNFe.GerarPagamentos(1, 19, NFe!ValorNota, 0, 0, 0, "", "", "Programa de fidelidade", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "20"
                           iRetorno = sistNFe.GerarPagamentos(1, 20, NFe!ValorNota, 0, 0, 0, "", "", "Pix - Estático", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "17"
                           iRetorno = sistNFe.GerarPagamentos(1, 17, NFe!ValorNota, 0, 0, 0, "", "", "Pix - Dinâmico", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "21"
                           iRetorno = sistNFe.GerarPagamentos(1, 21, NFe!ValorNota, 0, 0, 0, "", "", "Crédito em Loja", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "22"
                           iRetorno = sistNFe.GerarPagamentos(1, 22, NFe!ValorNota, 0, 0, 0, "", "", "Pagamento Eletrônico não Informado", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "23"
                           iRetorno = sistNFe.GerarPagamentos(1, 23, NFe!ValorNota, 0, 0, 0, "", "", "Pix - Automático", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "24"
                           iRetorno = sistNFe.GerarPagamentos(1, 24, NFe!ValorNota, 0, 0, 0, "", "", "TEF - Book Transfer", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "91"
                           iRetorno = sistNFe.GerarPagamentos(1, 91, NFe!ValorNota, 0, 0, 0, "", "", "Pagamento Posterior", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "99"
                           iRetorno = sistNFe.GerarPagamentos(2, 99, NFe!ValorNota, 0, 0, 0, "", "", "Outros", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case Else
                           iRetorno = sistNFe.GerarPagamentos(2, 90, NFe!ValorNota, 0, 0, 0, "", "", "Sem pagamento", "", "", "", "", "", mensagemAlerta, mensagemErro)
                    End Select
               Case 2
                  iRetorno = sistNFe.GerarPagamentos(2, 99, NFe!ValorNota, 0, 0, 0, "", "", "OUTROS", "", "", "", "", "", mensagemAlerta, mensagemErro)
               Case Else
                  'desativei essa linha para gerar as parcelas à vista com varias formas de pagamento
                  'iRetorno = sistNFe.GerarPagamentos(0, 1, NFe!ValorNota, 0, 0, 0, "", "", "", "", "", "", "", "", mensagemAlerta, mensagemErro)
                    Select Case Left(NFe!FormaPagamento, 2)
                       Case "01"
                           iRetorno = sistNFe.GerarPagamentos(0, 1, NFe!ValorNota, 0, 0, 0, "", "", "Dinheiro", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "02"
                           iRetorno = sistNFe.GerarPagamentos(0, 2, NFe!ValorNota, 0, 0, 0, "", "", "Cheque", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "03"
                           iRetorno = sistNFe.GerarPagamentos(0, 3, NFe!ValorNota, 0, 0, 0, "", "", "Cartão de Crédito", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "04"
                           iRetorno = sistNFe.GerarPagamentos(0, 4, NFe!ValorNota, 0, 0, 0, "", "", "Cartão de Débito", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "05"
                           iRetorno = sistNFe.GerarPagamentos(0, 5, NFe!ValorNota, 0, 0, 0, "", "", "Crédito Loja", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "10"
                           iRetorno = sistNFe.GerarPagamentos(0, 10, NFe!ValorNota, 0, 0, 0, "", "", "Vale Alimentação", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "11"
                           iRetorno = sistNFe.GerarPagamentos(0, 11, NFe!ValorNota, 0, 0, 0, "", "", "Vale Refeição", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "12"
                           iRetorno = sistNFe.GerarPagamentos(0, 12, NFe!ValorNota, 0, 0, 0, "", "", "Vale Presente", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "13"
                           iRetorno = sistNFe.GerarPagamentos(0, 13, NFe!ValorNota, 0, 0, 0, "", "", "Vale Combustível", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "14"
                           iRetorno = sistNFe.GerarPagamentos(0, 14, NFe!ValorNota, 0, 0, 0, "", "", "Duplicata Mercantil", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "15"
                           iRetorno = sistNFe.GerarPagamentos(0, 15, NFe!ValorNota, 0, 0, 0, "", "", "Boleto Bancário", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "16"
                           iRetorno = sistNFe.GerarPagamentos(0, 16, NFe!ValorNota, 0, 0, 0, "", "", "Depósito Bancário", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "18"
                           iRetorno = sistNFe.GerarPagamentos(0, 18, NFe!ValorNota, 0, 0, 0, "", "", "Transferência bancária", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "19"
                           iRetorno = sistNFe.GerarPagamentos(0, 19, NFe!ValorNota, 0, 0, 0, "", "", "Programa de fidelidade", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "20"
                           iRetorno = sistNFe.GerarPagamentos(0, 20, NFe!ValorNota, 0, 0, 0, "", "", "Pix - Estático", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "17"
                           iRetorno = sistNFe.GerarPagamentos(0, 17, NFe!ValorNota, 0, 0, 0, "", "", "Pix - Dinâmico", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "21"
                           iRetorno = sistNFe.GerarPagamentos(0, 21, NFe!ValorNota, 0, 0, 0, "", "", "Crédito em Loja", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "22"
                           iRetorno = sistNFe.GerarPagamentos(0, 22, NFe!ValorNota, 0, 0, 0, "", "", "Pagamento Eletrônico não Informado", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "23"
                           iRetorno = sistNFe.GerarPagamentos(0, 23, NFe!ValorNota, 0, 0, 0, "", "", "Pix - Automático", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "24"
                           iRetorno = sistNFe.GerarPagamentos(0, 24, NFe!ValorNota, 0, 0, 0, "", "", "TEF - Book Transfer", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "91"
                           iRetorno = sistNFe.GerarPagamentos(0, 91, NFe!ValorNota, 0, 0, 0, "", "", "Pagamento Posterior", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case "99"
                           iRetorno = sistNFe.GerarPagamentos(2, 99, NFe!ValorNota, 0, 0, 0, "", "", "Outros", "", "", "", "", "", mensagemAlerta, mensagemErro)
                       Case Else
                           iRetorno = sistNFe.GerarPagamentos(2, 90, NFe!ValorNota, 0, 0, 0, "", "", "Sem pagamento", "", "", "", "", "", mensagemAlerta, mensagemErro)
                    End Select
           End Select
           




        End If
    End If
    '============= informações adcionais

    vsSQL = "SELECT ObservacoesNFe.Observacao " & _
            "FROM NotaFiscalObservacoes INNER JOIN ObservacoesNFe ON NotaFiscalObservacoes.CodigoObservacao = ObservacoesNFe.CodigoObservacao " & _
            "WHERE CodigoNota = " & NumeroNota

    RsOpen NFeOBS, vsSQL

    If NFeOBS.RecordCount > 0 Then
    Dim OBSNFe As String
    OBSNFe = ""
      Do While Not NFeOBS.EOF
        OBSNFe = OBSNFe + NFeOBS!OBSERVACAO + " // "
        NFeOBS.MoveNext
      Loop
    End If

    iRetorno = sistNFe.GerarInformacoesAdicionais(RemoveAcento(Trim(NFe!InformacoesComplementares)) & IIf(Vazio(OBSNFe), "", " // " & RemoveAcento(Trim(OBSNFe))), RemoveAcento(Trim(NFe!InformacoesAdicionais)), mensagemAlerta, mensagemErro)
    
End If

dirXML = Parametros!DiretorioXML
dirXML = IIf(Right(dirXML, 1) = "\", dirXML, dirXML & "\")

'gera a chave da nfe
Dim id_chave As String, numero_nfe_gerado As String
'pega o endereço do arquivo a ser gerado
If Not Existe(dirXML) Then MkDir dirXML
'If iRetorno = -1 Then GoTo NaoEnviou
iRetorno = sistNFe.GerarXML(numero_nfe_gerado, xCaminhoXML, True, xCaminhoXMLAuxiliar, mensagemAlerta, mensagemErro)
id_chave = numero_nfe_gerado
numero_nfe_gerado = Replace(numero_nfe_gerado, "NFe", "")
NFeChaveAcesso = numero_nfe_gerado

If Not Vazio(NFeChaveAcesso) Then
   vsSQL = "UPDATE NotaFiscal SET " & _
           "ChavedeAcesso = '" & NFeChaveAcesso & "' " & _
           "WHERE CodigoNota = " & NumeroNota
   vgDb.Execute vsSQL
End If

If Not PodeEnviar Then GoTo NaoPodeEnviar

iRetorno = sistNFe.EnviarNFe(NFe!NumeroNota, 1, False)

cStat = sistNFe.retEnvio.cStat
NFeMotivo = sistNFe.retEnvio.xMotivo

If cStat = 104 Then
   cStat = sistNFe.retEnvio.protNFe.infProt.cStat
   NFeMotivo = sistNFe.retEnvio.protNFe.infProt.xMotivo
End If

If InStr(NFeMotivo, "Erro") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0 Or InStr(NFeMotivo, "Rejeição") > 0 Then
   MsgBox "*** Aparentemente Ocorreram Erros na Recepção do Lote (nfeAutorizacao)***" & vbLf & NFeMotivo, vbExclamation, "PROCESSO INTERROMPIDO - NfeAutorizacao"
   GoTo Caifora
End If

If cStat = 103 Then NFeNumeroRecibo = sistNFe.retEnvio.infRec.nRec
NFeDataHora = sistNFe.retEnvio.dhRecbto

If cStat <> 103 Then
   If cStat = 104 Or cStat = 100 And Vazio(NFeNumeroRecibo) Then GoTo buscaNFe
   GoTo NaoEnviou
End If

vsSQL = "UPDATE NotaFiscal SET " & _
        "NumeroRecibo = " & NFeNumeroRecibo & " " & _
        "WHERE CodigoNota = " & NumeroNota
vgDb.Execute vsSQL

DoEvents

consultaNFe:
    On Error Resume Next
    iRetorno = sistNFe.ConsultarReciboDeEnvio(NFeNumeroRecibo)
   
    cStat = sistNFe.retConsRec.cStat
    NFeMotivo = sistNFe.retConsRec.xMotivo
    
    If InStr(NFeMotivo, "Erro") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0 Or InStr(NFeMotivo, "Rejeição") > 0 Then
       MsgBox NFeMotivo, vbExclamation, "Retorno Autorização"
       GoTo Caifora
    End If

    ' Testa erro 217-Rejeição: NF-e não consta na base de dados da SEFAZ <dhRecbto xmlns="http://www.portalfiscal.inf.br/nfe">2015-03-29T09:56:36-03:00
    If cStat = 217 Then
            SleepComDoEvents 3000 ' Aguarda mais 3 segundos
            On Error Resume Next
            iRetorno = sistNFe.ConsultarReciboDeEnvio(NFeNumeroRecibo) 'refaz a consulta
            cStat = sistNFe.retConsRec.cStat
            NFeMotivo = sistNFe.retConsRec.xMotivo
            If cStat = 104 Then
               cStat2 = sistNFe.retConsRec.protNFe.infProt.cStat
               NFeMotivo = sistNFe.retConsRec.protNFe.infProt.xMotivo
            End If
            If InStr(NFeMotivo, "Erro") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0 Or InStr(NFeMotivo, "Rejeição") > 0 Then
               MsgBox "*** Aparentemente Ocorreram Erros na Consulta do Lote (nfeRetAutorizacao)***" & vbLf & NFeMotivo, vbExclamation, "PROCESSO INTERROMPIDO - NfeRetAutorizacao"
               GoTo Caifora
            End If
    End If

    If cStat = 105 Or cStat = 217 Then
       i = i + 1
       If i > 5 And cStat = 105 Then
          msgResultado = "A Nota Fiscal ficou em PROCESSAMENTO." & vbNewLine & "Efetue a consulta do Recibo daqui 5 minutos novamente."
          MsgBox msgResultado, vbInformation + vbOKOnly, "Transmitir NFe"
          vsSQL = "UPDATE NotaFiscal SET EmProcessamento = 1 WHERE CodigoNota = " & NumeroNota
          vgDb.Execute vsSQL
          GoTo PodeSair
       End If
       SleepComDoEvents 10000
       GoTo buscaNFe
    End If
    NFeNumeroProtocolo = sistNFe.retConsRec.protNFe.infProt.nProt
    NFeDataHora = sistNFe.retConsRec.protNFe.infProt.ProxyDhRecbto
    cStat2 = sistNFe.retConsRec.protNFe.infProt.cStat
    nfeRetorno = sistNFe.retConsRec.protNFe.infProt.xMotivo
    NFeValidate = sistNFe.retConsRec.protNFe.infProt.chNFe
    DoEvents
    
    If cStat2 <> 100 And cStat2 <> 101 And cStat2 <> 110 And cStat2 <> 150 Then
       NFeMotivo = ""
       MsgBox Str$(cStat2) & " - " & nfeRetorno, vbExclamation, "Retorno Consulta Recibo"
       If cStat2 = 206 Then
          vsSQL = "UPDATE NotaFiscal SET Inutilizada = 1 WHERE CodigoNota = " & NumeroNota
          vgDb.Execute vsSQL
          GoTo PodeSair
       End If
       GoTo Caifora
    End If

buscaNFe:
   'Consulta Nfe
   iRetorno = sistNFe.ConsultarProtocolo(NFeChaveAcesso)
   
   cStat = sistNFe.retConsulta.cStat
   NFeMotivo = sistNFe.retConsulta.xMotivo
   
   If cStat = 217 Then
      SleepComDoEvents 3000 ' aguarda mais 3 segundos
      iRetorno = sistNFe.ConsultarProtocolo(NFeChaveAcesso)
      cStat = sistNFe.retConsulta.cStat
      NFeMotivo = sistNFe.retConsulta.xMotivo
         
      If InStr(NFeMotivo, "Erro") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0 Or InStr(NFeMotivo, "Rejeição") > 0 Then
         MsgBox "*** Aparentemente Ocorreram Erros na Consulta do Lote ***" & vbLf & NFeMotivo, vbExclamation, "PROCESSO INTERROMPIDO - NfeConsulta"
         GoTo Caifora
      End If
   End If

   If Not iRetorno Then
      NFeNumeroProtocolo = ""
      GoTo Caifora
   End If
    
   NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
   NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
   
   DoEvents

   If InStr(NFeMotivo, "Erro") > 0 Or (InStr(NFeMotivo, "Rejeição") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0) Then GoTo Caifora
  
   If cStat = 204 Or cStat = 539 Then
      NFeChaveAcesso = Mid(nfeRetorno, InStr(nfeRetorno, "chNFe:") + 6, 44)
      nroRecibo = Mid(nfeRetorno, InStr(nfeRetorno, "nRec:") + 5)
      nroRecibo = Left(nroRecibo, Len(nroRecibo) - 1)
      NFeNumeroRecibo = Left(NFeNumeroRecibo, 15 - Len(nroRecibo)) + nroRecibo
      If Vazio(NFeChaveAcesso) Or Len(NFeNumeroRecibo) < 15 Then
         NFeMotivo = nfeRetorno
         GoTo Caifora
      End If
      vsSQL = "UPDATE NotaFiscal SET " & _
              "ChavedeAcesso = '" & NFeChaveAcesso & "', " & _
              "NumeroRecibo = " & NFeNumeroRecibo & " " & _
              "WHERE CodigoNota = " & NumeroNota
      vgDb.Execute vsSQL
      GoTo buscaNFe
   ElseIf cStat <> 100 And cStat <> 301 Then
      NFeMotivo = Str$(cStat) + " - " + NFeMotivo
      GoTo NaoEnviou
   ElseIf cStat = 105 And cStat = 217 Then
      GoTo consultaNFe
   ElseIf cStat = 100 Then
      nfeRetorno = "Nota Fiscal Eletronica Autorizado o Uso."
      msgResultado = "Chave NF-e.: " + NFeChaveAcesso & vbCrLf
      msgResultado = msgResultado + "Protocolo.: " + NFeNumeroProtocolo & vbCrLf
      'msgResultado = msgResultado + "Recibo.: " + NFeNumeroRecibo & vbCrLf
      msgResultado = msgResultado + "Data e Hora.: " + NFeDataHora & vbCrLf
      msgResultado = msgResultado + "Resposta da Fazenda.: " + Str$(cStat) & " - " & NFeMotivo
        
      MsgBox msgResultado, vbInformation + vbOKOnly
       
      DoEvents
        
      iRetorno = sistNFe.ConsultarProtocolo(NFeChaveAcesso)
             
      vsSQL = "UPDATE NotaFiscal SET " & _
              "ChavedeAcesso = '" & NFeChaveAcesso & "', " & _
              "NumeroProtocolo = " & NFeNumeroProtocolo & ", " & _
              "DataHoraProcotolo = '" & NFeDataHora & "' " & _
              "WHERE CodigoNota = " & NumeroNota
      vgDb.Execute vsSQL
      
      If SQLExecutaRetorno("SELECT ISNULL(COUNT(NumeroProtocolo), 0) r FROM NotaFiscalRecibos WHERE CodigoNota = " & NumeroNota & " AND NumeroProtocolo = " & NFeNumeroProtocolo, "r", 0) = 0 Then
         vsSQL = "INSERT INTO NotaFiscalRecibos (CodigoNota, NumeroProtocolo, DataHora) Values " & _
                 "(" & NumeroNota & ", " & NFeNumeroProtocolo & ", '" & NFeDataHora & "')"
         vgDb.Execute vsSQL
      End If
    End If

    'Gera PDF DANFE
    'NFeDataHora = NFe!DataEmissao
    dhProtocolo = Format(Left(NFeDataHora, 10), "yyyy/mm/dd")
    xCaminhoPDF = dirXML & "\nfe\arquivos\PDF\NFe" & NFeChaveAcesso & ".pdf"
    xCaminhoXML = dirXML & "\nfe\arquivos\procNFe\" & Format(CDate(dhProtocolo), "yyyymm") & "\" & NFeChaveAcesso & "-procNFe.xml"            'Aqui Gera o DANFE
    If Existe(xCaminhoXML) Then Call sistNFe.DANFeImprimir(xCaminhoXML, False, "", True, xCaminhoPDF, 4, False, False, "", True, False, False, False, True) 'gera pdf

NaoPodeEnviar:
    Set sistNFe = Nothing
    Set Parametros = Nothing
    Set Destinatario = Nothing
    Set Produtos = Nothing
    Set NFe = Nothing
    Set NFeItens = Nothing
    Set NFeParcelas = Nothing
    Set NFeOBS = Nothing
    Set NFeArmamento = Nothing
    Set NFeCombustivel = Nothing
    Set NFeMedicamentos = Nothing
    Set NFeVeiculos = Nothing
    
    Screen.MousePointer = vbDefault
    TransmitirNFe = True
    'NFe_Completa.picAguarde.Visible = False    'desativei para funcionando pdv
    Exit Function

PodeSair:
    Set sistNFe = Nothing
    Set Parametros = Nothing
    Set Destinatario = Nothing
    Set Produtos = Nothing
    Set NFe = Nothing
    Set NFeItens = Nothing
    Set NFeParcelas = Nothing
    Set NFeOBS = Nothing
    Set NFeArmamento = Nothing
    Set NFeCombustivel = Nothing
    Set NFeMedicamentos = Nothing
    Set NFeVeiculos = Nothing
    
    Screen.MousePointer = vbDefault
    TransmitirNFe = True
    'NFe_Completa.picAguarde.Visible = False    'desativei para funcionando pdv
    Exit Function
Resume
NaoEnviou:
    Set sistNFe = Nothing
    Set Parametros = Nothing
    Set Destinatario = Nothing
    Set Produtos = Nothing
    Set NFe = Nothing
    Set NFeItens = Nothing
    Set NFeParcelas = Nothing
    Set NFeOBS = Nothing
    Set NFeArmamento = Nothing
    Set NFeCombustivel = Nothing
    Set NFeMedicamentos = Nothing
    Set NFeVeiculos = Nothing
    
    If PodeEnviar Then MsgBox NFeMotivo, vbCritical + vbOKOnly
    Screen.MousePointer = vbDefault
    TransmitirNFe = False
    'NFe_Completa.picAguarde.Visible = False    'desativei por causa do pdv
    Exit Function
    
    Resume
    
Caifora:
    If Not Vazio(NFeMotivo) Then MsgBox FormatarMensagemRejeicao(NFeMotivo, NFe!NumeroNota, False, NFe!CodigoNota), vbCritical + vbOKOnly
    
    Set sistNFe = Nothing
    Set Parametros = Nothing
    Set Destinatario = Nothing
    Set Produtos = Nothing
    Set NFe = Nothing
    Set NFeItens = Nothing
    Set NFeParcelas = Nothing
    Set NFeOBS = Nothing
    Set NFeArmamento = Nothing
    Set NFeCombustivel = Nothing
    Set NFeMedicamentos = Nothing
    Set NFeVeiculos = Nothing
    
    Screen.MousePointer = vbDefault
    TransmitirNFe = False
    'NFe_Completa.picAguarde.Visible = False    'desativei por causa do pdv
    Exit Function
    
    Resume
    
DeuErro:
    Dim vErrDescTransmitirNFe As String
    vErrDescTransmitirNFe = Err.Description
    NFeMotivo = vErrDescTransmitirNFe

    MsgBox vErrDescTransmitirNFe, vbCritical

    Set sistNFe = Nothing
    Set Parametros = Nothing
    Set Destinatario = Nothing
    Set Produtos = Nothing
    Set NFe = Nothing
    Set NFeItens = Nothing
    Set NFeParcelas = Nothing
    Set NFeOBS = Nothing
    Set NFeArmamento = Nothing
    Set NFeCombustivel = Nothing
    Set NFeMedicamentos = Nothing
    Set NFeVeiculos = Nothing

    Err.Clear
    Screen.MousePointer = vbDefault
    TransmitirNFe = False
    Exit Function
End Function

'Aplica as aliquotas da reforma tributaria VIGENTES HOJE (CBS em Empresa.CBSpAliq; IBS UF/Municipio em Cidade), copiando-as das
'tabelas de vigencia CBS_Aliquota, IBS_Estado e IBS_Municipio (procedure dbo.AplicarAliquotasReforma, script 168).
'E barata (so grava se algo mudou) e deve ser chamada antes de calcular IBS/CBS de uma nota: assim a virada de ano
'(ex.: IBS 0,05% + 0,05% e CBS nova em 01/01/2027) acontece sozinha, sem o cliente alterar nada.
'Se a procedure ainda nao existe no banco (script nao aplicado), ignora o erro e segue com os valores atuais.
Public Sub AplicarAliquotasReforma(Optional ByRef cnAlvo As ADODB.Connection = Nothing)
On Error Resume Next
If cnAlvo Is Nothing Then
   vgDb.Execute "EXEC dbo.AplicarAliquotasReforma"
Else
   cnAlvo.Execute "EXEC dbo.AplicarAliquotasReforma"
End If
Err.Clear
End Sub

'---------------------------------------------------------------------------
' Atualizacao das aliquotas CBS/IBS pela nuvem
'---------------------------------------------------------------------------
'O desenvolvedor mantem as regras na aba "ALIQUOTAS CBS/IBS" do Sistema_Financeiro, que gera um arquivo texto
'(pasta "ALIQUOTAS" do Shared Drive "IBPT") com TODAS as regras e uma VERSAO (AAAAMMDDHHMMSS). Formato:
'   VERSAO;20261110153000
'   TIPO;ESCOPO;ALIQUOTA;INICIO;FIM;OBSERVACAO       (aliquota com ponto, datas AAAAMMDD, FIM vazio = sem fim)
'   TIPO   = CBS | IBS_UF | IBS_MUN
'   ESCOPO = TODOS | UF (ex.: SP) | codigo IBGE do municipio (7 digitos, so IBS_MUN)
'Chamada na abertura do OnlineCommerce e do PDV (nao a cada venda). Confere a nuvem no maximo 1 vez por dia
'(empresa.AliquotasReformaChecagem) e so aplica se a VERSAO for maior que empresa.AliquotasReformaVersao.
'Regras mais especificas (UF, municipio) sao aplicadas depois das gerais (TODOS) e, no mesmo inicio, as substituem.
'Retorna "" quando nao ha nada a informar; senao um texto com o resultado (usado pelo menu manual).
'Marca a checagem do dia mesmo quando a nuvem falha (sem arquivo, arquivo invalido, erro): uma tentativa por dia
'para a loja toda (a data fica no banco). O botao de atualizar manualmente (bForcar) continua tentando quando quiser.
Private Sub AliqNuvem_ChecagemFeita(ByVal sHoje As String)
On Error Resume Next
vgDb.Execute "UPDATE Empresa SET AliquotasReformaChecagem='" & sHoje & "'"
End Sub

Private Sub AliqNuvem_Log(ByVal sMsg As String)
Dim nLog As Integer

On Error Resume Next
nLog = FreeFile
Open App.path & "\AliquotasReforma_log.txt" For Append As #nLog
Print #nLog, Format(Now, "dd/mm/yyyy hh:nn:ss") & " - " & sMsg
Close #nLog
End Sub

'Credencial do Google Drive (conta de servico): procura em Path\NFE e, se nao achar, em Path. Se nao existir
'em nenhum dos dois, devolve o de Path\NFE (o padrao) para a mensagem de erro de quem chama.
Private Function CaminhoCredencialGoogle() As String
Dim sNFE As String, sRaiz As String
sNFE = App.path & "\NFE\backupclientes-488021-067a35f7c315.json"
sRaiz = App.path & "\backupclientes-488021-067a35f7c315.json"
If Dir$(sNFE) = "" And Dir$(sRaiz) <> "" Then CaminhoCredencialGoogle = sRaiz Else CaminhoCredencialGoogle = sNFE
End Function

Private Function AliqNuvem_Baixar(ByVal sPastaDestino As String) As String
Dim uploader As Object

AliqNuvem_Baixar = ""
On Error GoTo deuErro
If Dir$(CaminhoCredencialGoogle()) = "" Then
   mensagemErro = "credencial do Google Drive nao encontrada nesta maquina"
   Exit Function
End If
Set uploader = CreateObject("GoogleDriveUploader.Uploader")
If uploader Is Nothing Then Exit Function
uploader.UseInternalDialog = False
uploader.ApplicationName = "OnlineInfo"
uploader.CredentialsPath = CaminhoCredencialGoogle()
uploader.AuthMode = "ServiceAccount"
uploader.SharedDriveId = "0AI0VAvFMSupDUk9PVA"   'Shared Drive "IBPT"
uploader.TokenPath = App.path & "\tokens"
AliqNuvem_Baixar = uploader.DownloadLatestFileByPath("ALIQUOTAS", sPastaDestino)
Exit Function
deuErro:
mensagemErro = Err.Description
Err.Clear
End Function

Private Function AliqNuvem_DataOk(ByVal s As String) As Boolean
Dim a As Long, m As Long, d As Long

If Not (s Like "########") Then Exit Function
a = Val(Left$(s, 4)): m = Val(Mid$(s, 5, 2)): d = Val(Right$(s, 2))
If a < 2000 Or m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function
AliqNuvem_DataOk = (Day(DateSerial(a, m, d)) = d)
End Function

Private Function AliqNuvem_SQL(ByVal sTipo As String, ByVal sEsc As String, ByVal sAliq As String, ByVal sIni As String, ByVal sFim As String, ByVal sObs As String) As String
Dim sI As String, sF As String, sFiltro As String

sI = "CONVERT(date,'" & sIni & "',112)"
If sFim = "" Then sF = "NULL" Else sF = "CONVERT(date,'" & sFim & "',112)"
sObs = Replace(sObs, "'", "''")

Select Case sTipo
Case "CBS"
   AliqNuvem_SQL = "IF EXISTS (SELECT 1 FROM CBS_Aliquota WHERE dIniVig=" & sI & ") " & _
      "UPDATE CBS_Aliquota SET CBSpAliq=" & sAliq & ",dFimVig=" & sF & ",Obs='" & sObs & "' WHERE dIniVig=" & sI & " " & _
      "ELSE INSERT INTO CBS_Aliquota (CBSpAliq,dIniVig,dFimVig,Obs) VALUES (" & sAliq & "," & sI & "," & sF & ",'" & sObs & "')"
Case "IBS_UF"
   If sEsc <> "TODOS" Then sFiltro = " AND UF='" & sEsc & "'"
   AliqNuvem_SQL = "MERGE IBS_Estado AS T USING (SELECT DISTINCT IdEstado, UF FROM Cidade WHERE IdEstado IS NOT NULL" & sFiltro & ") AS S " & _
      "ON T.IdEstado=S.IdEstado AND T.dIniVig=" & sI & " " & _
      "WHEN MATCHED THEN UPDATE SET T.UF=S.UF,T.IBSUFpAliq=" & sAliq & ",T.dFimVig=" & sF & " " & _
      "WHEN NOT MATCHED THEN INSERT (IdEstado,UF,IBSUFpAliq,dIniVig,dFimVig) VALUES (S.IdEstado,S.UF," & sAliq & "," & sI & "," & sF & ");"
Case "IBS_MUN"
   If Len(sEsc) = 2 Then
      sFiltro = " WHERE UF='" & sEsc & "'"
   ElseIf sEsc <> "TODOS" Then
      sFiltro = " WHERE CAST(CodigoMunicipio AS NVARCHAR(7))='" & sEsc & "'"
   End If
   AliqNuvem_SQL = "MERGE IBS_Municipio AS T USING (SELECT DISTINCT CAST(CodigoMunicipio AS NVARCHAR(7)) AS Cod FROM Cidade" & sFiltro & ") AS S " & _
      "ON T.CodigoMunicipio=S.Cod AND T.dIniVig=" & sI & " " & _
      "WHEN MATCHED THEN UPDATE SET T.IBSMunpAliq=" & sAliq & ",T.dFimVig=" & sF & " " & _
      "WHEN NOT MATCHED THEN INSERT (CodigoMunicipio,IBSMunpAliq,dIniVig,dFimVig) VALUES (S.Cod," & sAliq & "," & sI & "," & sF & ");"
End Select
End Function

Public Function AtualizarAliquotasDaNuvem(Optional ByVal bForcar As Boolean = False) As String
Dim sHoje As String, sVersaoAplicada As String, sChecagem As String
Dim sPasta As String, sArq As String, sCaminho As String
Dim nArq As Integer, sLinha As String, aCampos() As String
Dim sVersao As String
Dim aTipo() As String, aEsc() As String, aAliq() As String, aIni() As String, aFim() As String, aObs() As String
Dim n As Long, i As Long, nivel As Long, nLinha As Long, nAplic As Long
Dim sTipo As String, sEsc As String, sAliq As String, sIni As String, sFim As String
Dim bTrans As Boolean, bAbriu As Boolean
Dim sErro As String, sSQL As String
Dim rs As ADODB.Recordset

On Error GoTo deuErro
sHoje = Format(Date, "yyyymmdd")

'--- uma checagem por dia (a menos que seja o disparo manual)
Set rs = vgDb.Execute("SELECT TOP 1 ISNULL(AliquotasReformaVersao,'') AS V, ISNULL(AliquotasReformaChecagem,'') AS C FROM Empresa")
If rs.EOF Then Exit Function
sVersaoAplicada = rs("V") & "": sChecagem = rs("C") & ""
rs.Close
If Not bForcar And sChecagem = sHoje Then Exit Function

'--- baixa o arquivo mais recente da nuvem
sPasta = App.path & "\Aliquotas_Auto"
On Error Resume Next
MkDir sPasta
On Error GoTo deuErro
mensagemErro = ""
sArq = Trim$(AliqNuvem_Baixar(sPasta))
If sArq = "" Then
   AliqNuvem_Log "Nao foi possivel baixar o arquivo de aliquotas: " & mensagemErro
   AliqNuvem_ChecagemFeita sHoje   'falhou: tenta de novo so amanha (o login nao fica esperando o Google de novo)
   AtualizarAliquotasDaNuvem = IIf(bForcar, "Nao foi possivel baixar o arquivo da nuvem." & vbCrLf & mensagemErro, "")
   Exit Function
End If
sCaminho = sPasta & "\" & sArq

'--- le e valida o arquivo inteiro antes de gravar qualquer coisa
nArq = FreeFile
Open sCaminho For Input As #nArq
bAbriu = True
Do While Not EOF(nArq)
   Line Input #nArq, sLinha
   sLinha = Trim$(sLinha)
   nLinha = nLinha + 1
   If sLinha <> "" Then
      aCampos = Split(sLinha, ";")
      If UCase$(aCampos(0)) = "VERSAO" Then
         If UBound(aCampos) >= 1 Then sVersao = Trim$(aCampos(1))
      Else
         If UBound(aCampos) < 4 Then sErro = "linha " & nLinha & " incompleta": Exit Do
         sTipo = UCase$(Trim$(aCampos(0))): sEsc = UCase$(Trim$(aCampos(1))): sAliq = Trim$(aCampos(2))
         sIni = Trim$(aCampos(3)): sFim = Trim$(aCampos(4))
         If sTipo <> "CBS" And sTipo <> "IBS_UF" And sTipo <> "IBS_MUN" Then sErro = "linha " & nLinha & ": tipo invalido": Exit Do
         If Not (sEsc = "TODOS" Or sEsc Like "[A-Z][A-Z]" Or sEsc Like "#######") Then sErro = "linha " & nLinha & ": escopo invalido": Exit Do
         If sTipo = "CBS" And sEsc <> "TODOS" Then sErro = "linha " & nLinha & ": CBS so aceita escopo TODOS": Exit Do
         If sTipo = "IBS_UF" And sEsc Like "#######" Then sErro = "linha " & nLinha & ": IBS_UF nao aceita municipio": Exit Do
         If sAliq = "" Or sAliq Like "*[!0-9.]*" Or Len(sAliq) - Len(Replace(sAliq, ".", "")) > 1 Then sErro = "linha " & nLinha & ": aliquota invalida": Exit Do
         If Val(sAliq) < 0 Or Val(sAliq) > 100 Then sErro = "linha " & nLinha & ": aliquota fora de 0 a 100": Exit Do
         If Not AliqNuvem_DataOk(sIni) Then sErro = "linha " & nLinha & ": inicio invalido": Exit Do
         If sFim <> "" Then
            If Not AliqNuvem_DataOk(sFim) Then sErro = "linha " & nLinha & ": fim invalido": Exit Do
            If sFim < sIni Then sErro = "linha " & nLinha & ": fim anterior ao inicio": Exit Do
         End If
         ReDim Preserve aTipo(n): ReDim Preserve aEsc(n): ReDim Preserve aAliq(n)
         ReDim Preserve aIni(n): ReDim Preserve aFim(n): ReDim Preserve aObs(n)
         aTipo(n) = sTipo: aEsc(n) = sEsc: aAliq(n) = sAliq: aIni(n) = sIni: aFim(n) = sFim
         If UBound(aCampos) >= 5 Then aObs(n) = Left$(Trim$(aCampos(5)), 200)
         n = n + 1
      End If
   End If
Loop
Close #nArq
bAbriu = False

If sErro = "" Then
   If Not (sVersao Like "##############") Then sErro = "cabecalho VERSAO ausente ou invalido"
   If sErro = "" And n = 0 Then sErro = "arquivo sem regras"
End If
If sErro <> "" Then
   AliqNuvem_Log "Arquivo " & sArq & " ignorado: " & sErro
   AliqNuvem_ChecagemFeita sHoje
   AtualizarAliquotasDaNuvem = IIf(bForcar, "O arquivo da nuvem e invalido (" & sErro & "). Nada foi alterado.", "")
   GoTo limpa
End If

'--- ja esta na versao mais nova: so registra a checagem do dia
If sVersao <= sVersaoAplicada Then
   vgDb.Execute "UPDATE Empresa SET AliquotasReformaChecagem='" & sHoje & "'"
   AtualizarAliquotasDaNuvem = IIf(bForcar, "As aliquotas ja estao atualizadas (versao " & sVersaoAplicada & ").", "")
   GoTo limpa
End If

'--- aplica: gerais (TODOS) primeiro, depois UF, depois municipio especifico
vgDb.BeginTrans
bTrans = True
For nivel = 0 To 2
   For i = 0 To n - 1
      If aEsc(i) = "TODOS" Then
         If nivel = 0 Then sSQL = AliqNuvem_SQL(aTipo(i), aEsc(i), aAliq(i), aIni(i), aFim(i), aObs(i)) Else sSQL = ""
      ElseIf Len(aEsc(i)) = 2 Then
         If nivel = 1 Then sSQL = AliqNuvem_SQL(aTipo(i), aEsc(i), aAliq(i), aIni(i), aFim(i), aObs(i)) Else sSQL = ""
      Else
         If nivel = 2 Then sSQL = AliqNuvem_SQL(aTipo(i), aEsc(i), aAliq(i), aIni(i), aFim(i), aObs(i)) Else sSQL = ""
      End If
      If sSQL <> "" Then
         vgDb.Execute sSQL
         nAplic = nAplic + 1
      End If
   Next
Next
vgDb.Execute "UPDATE Empresa SET AliquotasReformaVersao='" & sVersao & "',AliquotasReformaChecagem='" & sHoje & "'"
vgDb.CommitTrans
bTrans = False

AplicarAliquotasReforma            'ja copia as vigentes de hoje para Empresa/Cidade
AliqNuvem_Log "Versao " & sVersao & " aplicada (" & nAplic & " regra(s)) - arquivo " & sArq
AtualizarAliquotasDaNuvem = "Aliquotas CBS/IBS atualizadas para a versao " & sVersao & " (" & nAplic & " regra(s))."

limpa:
On Error Resume Next
Kill sCaminho
Exit Function

deuErro:
sErro = Err.Description
Err.Clear
On Error Resume Next
If bAbriu Then Close #nArq
If bTrans Then vgDb.RollbackTrans
AliqNuvem_Log "ERRO: " & sErro
AliqNuvem_ChecagemFeita sHoje
AtualizarAliquotasDaNuvem = IIf(bForcar, "Erro ao atualizar as aliquotas: " & sErro, "")
End Function

Public Sub PreencherReformaTributariaNFCe(ByVal IdNFProd As Long, Optional ByRef cnAlvo As ADODB.Connection = Nothing)
'Calcula e grava IBS/CBS/IS em TbNFCe_Itens para uma NFCe ja inserida via NFCeIncluir.
'Mesma logica de NFe_Completa.frm (Mostrar_Aliquotas_Produto + Load_Data_Itens), adaptada pra ler de TbNFCe_Itens/produtos
'em vez do grid, e gravar via UPDATE em lote em vez de escrever no grid.
'cnAlvo permite passar a conexao do chamador (ex: dbData.ActiveConnection do PDV) quando a chamada precisa
'rodar dentro de uma transacao ja aberta nessa conexao - sem isso, o vgDb (conexao propria do modNFe.bas)
'tentaria ler linhas ainda nao commitadas por outra conexao e travaria ate estourar timeout.
On Error GoTo ErrHandlerPreencherReforma

Dim cn As ADODB.Connection
If cnAlvo Is Nothing Then
   Set cn = vgDb
Else
   Set cn = cnAlvo
End If

AplicarAliquotasReforma cn            'aliquotas vigentes na data de hoje (CBS/IBS por vigencia)

Dim sSQLReforma As String
sSQLReforma = "SELECT i.IdNFProd_Item, i.QtdeMov, i.ValorUnit, i.Desconto, i.Valor_Frete, i.ValorOutras, " & _
              "p.IBSCBSCST, p.cClassTrib, p.ISCST, p.cClassTrib_IS, p.fator_conversao_IS, " & _
              "e.CBSpAliq, c.IBSUFpAliq, c.IBSMunpAliq, " & _
              "ibs.pRedIBS, ibs.pRedCBS, " & _
              "iss.tipo_calculo_is, iss.ISpAliq, iss.ISvUnid, iss.uTrib_IS " & _
              "FROM TbNFCe_Itens i " & _
              "INNER JOIN produtos p ON p.codigo = i.IDProduto " & _
              "CROSS JOIN empresa e " & _
              "LEFT JOIN Cidade c ON c.CodigoMunicipio = e.CodigoIBGE " & _
              "OUTER APPLY (SELECT TOP 1 pRedIBS, pRedCBS FROM TbIBSCBSClassTrib " & _
              "             WHERE cClassTrib = p.cClassTrib " & _
              "             ORDER BY CASE WHEN GETDATE() BETWEEN dIniVig AND dFimVig THEN 0 ELSE 1 END ASC, dFimVig DESC) ibs " & _
              "OUTER APPLY (SELECT TOP 1 tipo_calculo_is, ISpAliq, ISvUnid, uTrib_IS FROM tbISClassTrib " & _
              "             WHERE cClassTrib_IS = p.cClassTrib_IS " & _
              "             ORDER BY CASE WHEN GETDATE() BETWEEN dIniVig AND dFimVig THEN 0 ELSE 1 END ASC, dFimVig DESC) iss " & _
              "WHERE i.IdNFProd = " & IdNFProd & " " & _
              "ORDER BY i.IdNFProd_Item"

Dim rsReforma As ADODB.Recordset
Set rsReforma = New ADODB.Recordset
rsReforma.CursorLocation = adUseClient
rsReforma.Open sSQLReforma, cn, adOpenStatic, adLockReadOnly

Dim accBC As Double, accUF As Double, accMun As Double
accBC = 0: accUF = 0: accMun = 0

Dim sUpdateBatch As String
sUpdateBatch = ""

Do While Not rsReforma.EOF
    Dim dQtde As Double, dValorUnit As Double, dDesconto As Double, dFrete As Double, dOutras As Double
    dQtde = CDbl(ValidateNull(rsReforma!QtdeMov))
    dValorUnit = CDbl(ValidateNull(rsReforma!ValorUnit))
    dDesconto = CDbl(ValidateNull(rsReforma!Desconto))
    dFrete = CDbl(ValidateNull(rsReforma!Valor_Frete))
    dOutras = CDbl(ValidateNull(rsReforma!ValorOutras))

    Dim curBC As Currency
    curBC = CCur(Format((dQtde * dValorUnit) - dDesconto + dFrete + dOutras, "0.00"))

    Dim sIBSCBS_CST As String, sClassTrib As String
    sIBSCBS_CST = Trim(CStr(ValidateNull(rsReforma!IBSCBSCST)))
    sClassTrib = Trim(CStr(ValidateNull(rsReforma!cClassTrib)))

    Dim dIBSUFRate As Double, dIBSMunRate As Double, dCBSpAliq As Double
    dIBSUFRate = CDbl(ValidateNull(rsReforma!IBSUFpAliq))
    dIBSMunRate = CDbl(ValidateNull(rsReforma!IBSMunpAliq))
    dCBSpAliq = CDbl(ValidateNull(rsReforma!CBSpAliq))

    Dim dPRedIBS As Double, dPRedCBS As Double
    dPRedIBS = CDbl(ValidateNull(rsReforma!pRedIBS))
    dPRedCBS = CDbl(ValidateNull(rsReforma!pRedCBS))

    Dim curVIBSUF As Currency, curVIBSMun As Currency
    If dPRedIBS > 0 Then
        Dim dUFRateRed As Double, dMunRateRed As Double
        dUFRateRed = dIBSUFRate * (1 - dPRedIBS / 100)
        dMunRateRed = dIBSMunRate * (1 - dPRedIBS / 100)
        curVIBSUF = CCur(Format(curBC * dUFRateRed / 100, "0.00"))
        curVIBSMun = CCur(Format(curBC * dMunRateRed / 100, "0.00"))
    Else
        'acumulador anti-arredondamento (mesma logica de NFe_Completa.frm:6567-6570) - so quando nao ha reducao
        Dim dNewTotalBC As Double
        dNewTotalBC = accBC + CDbl(curBC)
        curVIBSUF = CCur(CDbl(Format(dNewTotalBC * dIBSUFRate / 100, "0.00")) - accUF)
        curVIBSMun = CCur(CDbl(Format(dNewTotalBC * dIBSMunRate / 100, "0.00")) - accMun)
    End If

    Dim curVCBS As Currency
    curVCBS = CCur(Format(curBC * dCBSpAliq / 100 * (1 - dPRedCBS / 100), "0.00"))

    accBC = accBC + CDbl(curBC)
    accUF = accUF + CDbl(curVIBSUF)
    accMun = accMun + CDbl(curVIBSMun)

    'IS (Imposto Seletivo)
    Dim sClassTribIS As String, sISCST As String
    sClassTribIS = Trim(CStr(ValidateNull(rsReforma!cClassTrib_IS)))
    sISCST = Trim(CStr(ValidateNull(rsReforma!ISCST)))

    Dim iTipoIS As Integer
    iTipoIS = CInt(ValidateNull(rsReforma!tipo_calculo_is))

    Dim dFatorConvIS As Double
    dFatorConvIS = CDbl(ValidateNull(rsReforma!fator_conversao_IS))
    If dFatorConvIS = 0 Then dFatorConvIS = 1

    Dim dQtdeIS As Double
    dQtdeIS = dQtde
    If dQtdeIS = 0 Then dQtdeIS = 1

    Dim curISqUnid As Currency
    curISqUnid = CCur(Format(dQtdeIS * dFatorConvIS, "0.0000"))

    Dim curISvUnid As Currency
    curISvUnid = CCur(ValidateNull(rsReforma!ISvUnid))
    If iTipoIS = 0 Or iTipoIS = 1 Then curISvUnid = 0

    Dim curISvBC As Currency
    If iTipoIS = 1 Or iTipoIS = 3 Then
        curISvBC = curBC
    Else
        curISvBC = 0
    End If

    Dim dISpAliq As Double
    dISpAliq = CDbl(ValidateNull(rsReforma!ISpAliq))

    Dim curISvIS As Currency
    Select Case iTipoIS
        Case 1
            curISvIS = CCur(Format(curISvBC * dISpAliq / 100, "0.00"))
        Case 2
            curISvIS = CCur(Format(curISqUnid * curISvUnid, "0.00"))
        Case 3
            curISvIS = CCur(Format(curISvBC * dISpAliq / 100 + curISqUnid * curISvUnid, "0.00"))
        Case Else
            curISvIS = 0
    End Select

    Dim sUTribIS As String
    sUTribIS = Trim(CStr(ValidateNull(rsReforma!uTrib_IS)))

    sUpdateBatch = sUpdateBatch & _
        "UPDATE TbNFCe_Itens SET " & _
        "cClassTrib = '" & Replace(sClassTrib, "'", "''") & "', " & _
        "IBSCBS_CST = '" & Replace(sIBSCBS_CST, "'", "''") & "', " & _
        "IBS_vBC = " & Replace(CStr(curBC), ",", ".") & ", " & _
        "IBS_UFpAliq = " & Replace(CStr(dIBSUFRate), ",", ".") & ", " & _
        "IBS_MunpAliq = " & Replace(CStr(dIBSMunRate), ",", ".") & ", " & _
        "IBS_pRed = " & Replace(CStr(dPRedIBS), ",", ".") & ", " & _
        "IBS_vIBSUF = " & Replace(CStr(curVIBSUF), ",", ".") & ", " & _
        "IBS_vIBSMun = " & Replace(CStr(curVIBSMun), ",", ".") & ", " & _
        "IBS_vIBS = " & Replace(CStr(curVIBSUF + curVIBSMun), ",", ".") & ", " & _
        "CBS_vBC = " & Replace(CStr(curBC), ",", ".") & ", " & _
        "CBS_pAliq = " & Replace(CStr(dCBSpAliq), ",", ".") & ", " & _
        "CBS_pRed = " & Replace(CStr(dPRedCBS), ",", ".") & ", " & _
        "CBS_vCBS = " & Replace(CStr(curVCBS), ",", ".") & ", " & _
        "cClassTrib_IS = '" & Replace(sClassTribIS, "'", "''") & "', " & _
        "IS_CST = '" & Replace(sISCST, "'", "''") & "', " & _
        "IS_tipo_calculo = " & iTipoIS & ", " & _
        "IS_vBC = " & Replace(CStr(curISvBC), ",", ".") & ", " & _
        "IS_pAliq = " & Replace(CStr(dISpAliq), ",", ".") & ", " & _
        "IS_qUnid = " & Replace(CStr(curISqUnid), ",", ".") & ", " & _
        "IS_vUnid = " & Replace(CStr(curISvUnid), ",", ".") & ", " & _
        "IS_vIS = " & Replace(CStr(curISvIS), ",", ".") & ", " & _
        "uTrib_IS = '" & Replace(sUTribIS, "'", "''") & "' " & _
        "WHERE IdNFProd = " & IdNFProd & " AND IdNFProd_Item = " & CLng(ValidateNull(rsReforma!IdNFProd_Item)) & ";" & vbCrLf

    rsReforma.MoveNext
Loop

If rsReforma.State <> 0 Then rsReforma.Close
Set rsReforma = Nothing

If Len(sUpdateBatch) > 0 Then cn.Execute sUpdateBatch

Exit Sub

ErrHandlerPreencherReforma:
   'nunca deixa um erro aqui abortar a venda/transmissao - reforma fica zerada nesse item, resto do fluxo segue normal
   If Not rsReforma Is Nothing Then
      If rsReforma.State <> 0 Then rsReforma.Close
      Set rsReforma = Nothing
   End If
End Sub

Public Function TransmitirNFCe(ByVal NumeroNota As Variant, ByVal SerieNF As Variant, Optional PodeEnviar As Boolean = False, Optional ModeloNF As String = "65", Optional Silencioso As Boolean = False) As Boolean  'Função que monta o arquivo XML e faz o envio para a Receita
 Dim txtNumerado As String, Retorno As String, vsNFe As String, empUF As String, sql As String
 Dim Parametros As New ADODB.Recordset
 Dim NFe As New ADODB.Recordset, NFeItens As New ADODB.Recordset, NFeParcelas As New ADODB.Recordset
 Dim NFeMedicamentos As New ADODB.Recordset, NFeArmamento As New ADODB.Recordset, NFeCombustivel As New ADODB.Recordset, NFeVeiculos As New ADODB.Recordset
 Dim NFeDeclaracaoImposto As New ADODB.Recordset, NFeAdicao As New ADODB.Recordset
          
 Dim n As Integer, i As Integer
 Dim vsXML As String, XMLAuxiliar As String, XMLAuxiliarParcelas As String
 Dim msgErro As String, qterro As Long, IdToken As String, Token As String
 Dim pDesconto As Double, pFrete As Double, pOutras As Double, pTributos As Double
 Dim vlPIS As Double, vlCOFINS As Double, vlTrib As Double, vlNF As Double
 Dim NFCeContingenciaOFF As Boolean
 Dim vBCCBSIBS As Double, pIBSUF As Double, vIBSUF As Double, pIBSMun As Double, vIBSMun As Double, vIBS As Double, pCBS As Double, vCBS As Double
 Dim vBCIS As Double, pIS As Double, vIS As Double
 Dim dISqUnid As Double, dISvUnid As Double
 Dim pIBSpRed As Double, pCBSpRed As Double
 Dim pAliqEfetUF As Double, pAliqEfetMun As Double, pAliqEfetCBS As Double
 Dim TotvBCCBSIBS As Double, TotvIBSUF As Double, TotvIBSMun As Double, TotvIBS As Double, TotvCBS As Double
 Dim TotvBCIS As Double, TotvIS As Double
 
 'On Error GoTo TransmitirNFCe_Error
 
 On Error GoTo deuErro

 Dim sistNFCe As snfe.Util
 Set sistNFCe = New snfe.Util

 vlPIS = 0
 vlCOFINS = 0
 vlTrib = 0
 pFrete = 0
 pDesconto = 0
 pOutras = 0
 pTributos = 0
' vsSQL = "SELECT *, 0 AS COFINSAliquota, 0 AS PISAliquota FROM Empresa"
 vsSQL = "SELECT * FROM Empresa"
 RsOpen Parametros, vsSQL

 empUF = Parametros!Estado
 NFCeContingenciaOFF = Parametros!NFCeOffline

 If ModeloNF = "65" Then
    IdToken = LPad(Parametros!NFCeIDToken, 6, "0")
    Token = Parametros!NfceCsc
 End If

 Screen.MousePointer = vbHourglass

 vsSQL = "SELECT TbNFCe.*, Cidade.CodigoMunicipio CodigoIBGE " & _
         "FROM TbNFCe INNER JOIN Cidade ON TbNFCe.Municipio = Cidade.Nome AND TbNFCe.UF = Cidade.UF " & _
         "WHERE IdNFProd = " & NumeroNota
 RsOpen NFe, vsSQL
 'Set NFe = vgDb.OpenRecordset(vsSQL)

 If Not NFCeContingenciaOFF And PodeEnviar And Left(NFe!NFeTipoEmissao, 1) = 9 Then
    NFeChaveAcesso = NFe!NFCeChaveAcesso
    dirXML = Parametros!DiretorioXML
    dirXML = IIf(Right(dirXML, 1) = "\", dirXML, dirXML & "\")
    'pega o endereço do arquivo a ser gerado
    If Not Existe(dirXML) Then MkDir dirXML
    
    xCaminhoXML = dirXML & "\nfe\arquivos\assinado\NFe" & NFeChaveAcesso & "-assinado.xml"
    xCaminhoPDF = dirXML & "\nfe\arquivos\PDF\NFe" & NFeChaveAcesso & ".pdf"
    iRetorno = ConfiguraDLLNFeNFCe(65, "1", sistNFCe)
    DoEvents
    iRetorno = sistNFCe.CarregarXML(xCaminhoXML, True)
    
    GoTo SoEnviar
 End If

 If NFe.RecordCount > 0 Then
    NFe.MoveFirst
    iRetorno = ConfiguraDLLNFeNFCe(65, "1", sistNFCe)
    sistNFCe.exibirAvisos = False
    '===================grupo de identificação do emitente (grupo B do Manual de integração - páginas 90)=======================
    iRetorno = sistNFCe.IncluirNF(mensagemAlerta, mensagemErro)
    
    '===================grupo de identificação do emitente (grupo B do Manual de integração - páginas 90)=======================
    iRetorno = sistNFCe.GerarEmitente(RemoveAcento(Parametros!Razao), RemoveAcento(Parametros!Fantasia), Parametros!CNPJ, "", Parametros!IE, "", "", "", Left(Parametros!CRT, 1), RemoveAcento(Parametros!Endereco), Parametros!Numero, "", Parametros!bairro, Parametros!CodigoIBGE, RemoveAcento(Parametros!Cidade), Parametros!Estado, Parametros!CEP, 1058, "BRASIL", Parametros!Celular, mensagemAlerta, mensagemErro)
    'Simples Nacional (NT 2026.005): enquadramento do emitente (tag C21a) e contexto da nota
    Dim nTpRegimeSN As Long
    mSNFalha = ""
    nTpRegimeSN = SN_IniciarNota(Parametros, NFe!DataEmissao)
    If Len(SN_UltimoErro()) > 0 Then NFeMotivo = SN_UltimoErro(): GoTo Caifora
    If nTpRegimeSN > 0 Then iRetorno = sistNFCe.GerarEmitenteRegimeIBSCBS(nTpRegimeSN, mensagemAlerta, mensagemErro)

    '======= grupo de identificação da NF-e - grupo B do Manual de integração - páginas 86 a 89
    Dim dhContingencia As String, justContingencia As String
    If Left(NFe!NFeTipoEmissao, 1) <> "1" Then
       dhContingencia = NFe!NFCeDataHoraContingencia & UTC 'v2.03 - dhCont  AAAA-MM-DDTHH:MM:SS
       justContingencia = NFe!NFCeJustificativaContingencia                                 'v2.03 - xJust Justificativa da entrada em contingência
    End If
    
    Dim indFinal As Integer
    indFinal = 0
    If Len(NFe!CPF_CNPJ) = 18 And Len(NFe!InscEst) = 0 Then   '18 é cnpj
        indFinal = 1
    ElseIf Len(NFe!CPF_CNPJ) = 14 And Len(NFe!InscEst) = 0 Then   '14 é cpf
        indFinal = 1
    ElseIf Len(NFe!InscEst) > 0 Then
        indFinal = 0
    End If                          'Indica operação com Consumidor final
    
    If NFe!NFeConsumidorFinal Then
       indFinal = 1
    Else
       indFinal = 0
    End If

    Dim dhEmiSaiEnt As String
    If Not IsNull(NFe!DataSaidaEntrada) Then dhEmiSaiEnt = Format(NFe!DataSaidaEntrada, "yyyy-mm-dd") & "T" & Format(Time, "hh:mm:ss") & UTC
    iRetorno = sistNFCe.GeraIdentificacao(NFe!NFeCodigoNota, NFe!NaturezaOperacao, 65, CLng(NFe!SerieNF), NFe!NumeNota, Format(NFe!DataEmissao, "yyyy-mm-dd") & "T" & Format(Time, "hh:mm:ss") & UTC, dhEmiSaiEnt, 1, 0, Left(NFe!NFeIdentificadorDestino, 1), Parametros!CodigoIBGE, 4, Left(NFe!NFeTipoEmissao, 1), 1, indFinal, Left(NFe!NFeIndicadorPresencaComprador, 1), Left$("ONLINE COMMERCE - v." & CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision), 20), dhContingencia, justContingencia, 0, 0, "", "", mensagemAlerta, mensagemErro)
    
    '================grupo de identificação do destinatario (grupo E do Manual de integração - páginas 92)=======================
    Dim xRazaoSocial As String, xCNPJ As String, xCPF As String, xTelefone As String
    'CLIENTE COM CPF
    If Len(NFe!CPF_CNPJ) = 18 Then
      xCNPJ = Trim(NFe!CPF_CNPJ)                                   ' CNPJ do destinatario sem máscara de formatação
      xCPF = ""
    Else
      xCPF = Trim(NFe!CPF_CNPJ)                                    ' CPF do destinatario, uso exclusivo do Fisco 'aqui
      xCNPJ = ""
    End If
    xRazaoSocial = RemoveAcento(NFe!NomeRazSocial)
    
    If Left(Parametros!AmbienteNF, 1) = 2 Then
       indFinal = "1"
       xRazaoSocial = "NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL"
       NFe!InscEst = ""
       NFe!NFeIndicadorIEDestinatario = "9"
    End If
    
    If Len(NFe!CPF_CNPJ) > 0 Then
       iRetorno = sistNFCe.GerarDestinatario(4, xRazaoSocial, xCNPJ, xCPF, "", Retira(NFe!InscEst, ".,-/", UM_A_UM), "", Left$(NFe!NFeIndicadorIEDestinatario, 1), "", RemoveAcento(NFe!Endereco), NFe!Num, "", RemoveAcento(NFe!bairro), NFe!CodigoIBGE, RemoveAcento(NFe!Municipio), NFe!UF, Retira(NFe!CEP, ".- ", UM_A_UM), 1058, "BRASIL", NFe!Fone, "", mensagemAlerta, mensagemErro)
    End If
    
    'desabilitei pq o campo tipo_produto tá dando erro na consulta
    vsSQL = "SELECT TbNFCe_Itens.IdNFProd, TbNFCe_Itens.IdNFProd_Item, TbNFCe_Itens.CodProduto, TbNFCe_Itens.IdProduto, TbNFCe_Itens.DescricaoProduto, TbNFCe_Itens.ValorOutras, TbNFCe_Itens.Valor_Seguro As ValorSeguro, TbNFCe_Itens.TipoProduto, " & _
            "TbNFCe_Itens.CodBarras, TbNFCe_Itens.UN, TbNFCe_Itens.CFOP, TbNFCe_Itens.QtdeMov, TbNFCe_Itens.ValorUnit, TbNFCe_Itens.Desconto, TbNFCe_Itens.Aliq_Icms AS Aliquota, " & _
            "TbNFCe_Itens.Bc_Icms, TbNFCe_Itens.Bc_AliquotaReducao, TbNFCe_Itens.Vlr_Icms, TbNFCe_Itens.Aliq_IPI As AliqIPI, TbNFCe_Itens.Vlr_IPI As ValorIPI, TbNFCe_Itens.Valor_Frete As ValorFrete, " & _
            "TbNFCe_Itens.ICMSCST, TbNFCe_Itens.PISCST, TbNFCe_Itens.COFINSCST, TbNFCe_Itens.IPICST, TbNFCe_Itens.Codncm As NCM, TbNFCe_Itens.ProdInfAdicional, TbNFCe_Itens.ValorTributos, " & _
            "TbNFCe_Itens.BCSTRet, TbNFCe_Itens.ICMSSTRet, TbNFCe_Itens.BCImpostoImportacao, TbNFCe_Itens.DespesasAduaneiras, TbNFCe_Itens.ValorImpostoImportacao, TbNFCe_Itens.ValorIOF, TbNFCe_Itens.Aliq_PIS, TbNFCe_Itens.Aliq_COFINS, TbNFCe_Itens.vlr_COFINS, TbNFCe_Itens.vlr_PIS, " & _
            "TbNFCe_Itens.cClassTrib, TbNFCe_Itens.IBSCBS_CST, TbNFCe_Itens.IBS_vBC, TbNFCe_Itens.IBS_UFpAliq, TbNFCe_Itens.IBS_MunpAliq, TbNFCe_Itens.IBS_pRed, TbNFCe_Itens.IBS_vIBSUF, TbNFCe_Itens.IBS_vIBSMun, TbNFCe_Itens.IBS_vIBS, " & _
            "TbNFCe_Itens.CBS_vBC, TbNFCe_Itens.CBS_pAliq, TbNFCe_Itens.CBS_pRed, TbNFCe_Itens.CBS_vCBS, " & _
            "TbNFCe_Itens.cClassTrib_IS, TbNFCe_Itens.IS_CST, TbNFCe_Itens.IS_vBC, TbNFCe_Itens.IS_pAliq, TbNFCe_Itens.IS_qUnid, TbNFCe_Itens.IS_vUnid, TbNFCe_Itens.IS_vIS, TbNFCe_Itens.uTrib_IS " & _
            "FROM TbNFCe_Itens " & _
            "WHERE TbNFCe_Itens.IdNFProd = " & NumeroNota & " " & _
            "ORDER BY TbNFCe_Itens.IdNFProd_Item"
        
        'desabilitei para ver sobre o campo que estava dando erro... sql abaixo tá funcionando para emissão todas menos gás
        'vsSQL = "SELECT TbNFCe_Itens.IdNFProd, TbNFCe_Itens.IdNFProd_Item, TbNFCe_Itens.CodProduto, TbNFCe_Itens.IdProduto, TbNFCe_Itens.DescricaoProduto, TbNFCe_Itens.ValorOutras, " & _
            "TbNFCe_Itens.CodBarras, TbNFCe_Itens.UN, TbNFCe_Itens.CFOP, TbNFCe_Itens.QtdeMov, TbNFCe_Itens.ValorUnit, TbNFCe_Itens.Desconto, TbNFCe_Itens.Aliq_Icms AS Aliquota, " & _
            "TbNFCe_Itens.Bc_Icms, TbNFCe_Itens.Bc_AliquotaReducao, TbNFCe_Itens.Vlr_Icms, TbNFCe_Itens.Aliq_IPI As AliqIPI, TbNFCe_Itens.Vlr_IPI As ValorIPI, TbNFCe_Itens.Valor_Frete As ValorFrete, " & _
            "TbNFCe_Itens.ICMSCST, TbNFCe_Itens.PISCST, TbNFCe_Itens.COFINSCST, TbNFCe_Itens.IPICST, TbNFCe_Itens.Codncm As NCM, TbNFCe_Itens.ProdInfAdicional, TbNFCe_Itens.ValorTributos, " & _
            "TbNFCe_Itens.BCSTRet, TbNFCe_Itens.ICMSSTRet, TbNFCe_Itens.BCImpostoImportacao, TbNFCe_Itens.DespesasAduaneiras, TbNFCe_Itens.ValorImpostoImportacao, TbNFCe_Itens.ValorIOF, TbNFCe_Itens.Aliq_PIS, TbNFCe_Itens.Aliq_COFINS, TbNFCe_Itens.vlr_COFINS, TbNFCe_Itens.vlr_PIS " & _
            "FROM TbNFCe_Itens " & _
            "WHERE TbNFCe_Itens.IdNFProd = " & NumeroNota & " " & _
            "ORDER BY TbNFCe_Itens.IdNFProd_Item"
            'Debug.Print vsSQL

    RsOpen NFeItens, vsSQL
    'Set NFeItens = vgDb.OpenRecordset(vsSQL)
    'Debug.Print vsSQL

    'parte do gás que estava desabilitada por erro
    Dim vGasCounter As Integer
    vGasCounter = 0
    If NFeItens!TipoProduto = "Combustível" Then    'coloquei pq Lider tava dando erro ao localizar isso, sem precisar
        vsSQL = "SELECT Cod_Produto, CODIF, cProdANP, descricaoANP, pGLP, pGNi, pGNn, pMixGN, ValorPartida " & _
                "FROM Produtos_Gas " & _
                "WHERE Cod_Produto = " & NFeItens!IDProduto
                'Debug.Print vsSQL
        ''vsSQL = "SELECT Cod_Produto, CODIF, cProdANP, descricaoANP, pGLP, pGNi, pGNn, pMixGN, ValorPartida " & _
                "FROM Produtos_Gas " & _
                "WHERE Cod_Produto = " & NFeItens!CodigoProduto   'desabiLITEI NO DIA DO GAS DA GLECIA
        RsOpen NFeCombustivel, vsSQL
        vGasCounter = 1
    End If
    
    
    n = NFeItens.RecordCount

    If NFe!Valor_NF_Prod > 0 Then
       pFrete = Format((NFe!Valor_Frete / NFe!Valor_NF_Prod) * 100, "######0.000000")
       pOutras = Format((NFe!OutrasDespesasAces / NFe!Valor_NF_Prod) * 100, "######0.000000")
    End If

    TotvBCCBSIBS = 0
    TotvIBSUF = 0
    TotvIBSMun = 0
    TotvIBS = 0
    TotvCBS = 0
    TotvBCIS = 0
    TotvIS = 0

    For i = 1 To NFeItens.RecordCount
        '================grupo de detalhe do produto (grupo I01 do Manual de integração - páginas 95)=======================
        Dim infAdProd As String, pAliqSN As Double, vCredSN As Double, vlCredICMSSN As Double
        If NFeItens!ValorTributos > 0 And ExibirTributosConfig() Then
           infAdProd = RemoveAcento(Trim(Left(NFeItens!ProdInfAdicional, 400))) & " - Valor Aproximado dos Tributos R$ " & Substitui(Format(NFeItens!ValorTributos, "#0.00"), ",", ".", UM_A_UM)        ' informações adicionais do produto
        Else
           infAdProd = RemoveAcento(Trim(Left(NFeItens!ProdInfAdicional, 500)))     ' informações adicionais do produto
        End If
        If NFeItens!ValorTributos > 0 Then vlTrib = vlTrib + NFeItens!ValorTributos
        
        'desativei pq nao encontrei o campo TipoProduto na tabela de NFCeItens
        'If NFeCombustivel.RecordCount > 0 Then infAdProd = "ICMS monofásico sobre combustíveis cobrado anteriormente conforme Convênio ICMS 199/2022. " + infAdProd
       
        infAdProd = Trim(infAdProd)
       
        iRetorno = sistNFCe.GerarItens(i, Trim$(NFeItens!IDProduto), RemoveAcento(NFeItens!DescricaoProduto), NFeItens!NCM, "", "", NFeItens!CodBarras, NFeItens!CodBarras, _
                                       NFeItens!CFOP, NFeItens!QtdeMov, NFeItens!ValorUnit, NFeItens!UN, NFeItens!QtdeMov, NFeItens!ValorUnit, NFeItens!UN, ValorItemNFCe(NFeItens!QtdeMov, NFeItens!ValorUnit), NFeItens!ValorFrete, NFeItens!Desconto, NFeItens!ValorOutras, IIf(IsNull(NFeItens!ValorSeguro), 0, NFeItens!ValorSeguro), "", "", 0, "", "", "", "", "", IIf(NFeItens!CFOP = 1603, 0, 1), infAdProd, 0, "", 0, ValorItemNFCe(NFeItens!QtdeMov, NFeItens!ValorUnit), mensagemAlerta, mensagemErro)
        
        GerarCAtivSNItem sistNFCe, NFeItens!IDProduto, SN_Campo(NFeItens, "cAtivSN", "")

        '=========dados do ICMS (grupo N01 do Manual de integração - páginas 100)=====================
        'Parametros!
        If Left(Parametros!CRT, 1) = 1 Then
           If (Right(NFeItens!ICMSCST, 3) = "101" Or Right(NFeItens!ICMSCST, 3) = "201") Then
              'pAliqSN = Format(NFeItens!pCreditoICMSSimplesNacional, "#0.00")      ' <pCredSN> Simples Nacional "DESATIVEI para teste no parametro"
              pAliqSN = Format(Parametros!pCreditoICMSSimplesNacional, "#0.00")      ' <pCredSN>          Simples Nacional
              vCredSN = Format(((NFeItens!QtdeMov * NFeItens!ValorUnit) * (Parametros!pCreditoICMSSimplesNacional / 100)), "#0.00") ' <vCredICMSSN>      Simples Nacional
              vlCredICMSSN = vlCredICMSSN + Round(((NFeItens!QtdeMov * NFeItens!ValorUnit) * (Parametros!pCreditoICMSSimplesNacional / 100)), 2)
           Else
              pAliqSN = "0.00"                                          ' <pCredSN>          Simples Nacional
              vCredSN = "0.00"                                          ' <vCredICMSSN>      Simples Nacional
           End If
        End If
        
        'Origem da mercadoria: no Simples (CRT 1) o ICMSCST de 3 digitos e so o CSOSN, sem a origem na frente;
        'sem isso o 1o digito do CSOSN ia como origem (102 saia como estrangeira e 900 dava origem 9, invalida)
        Dim sOrigICMS As String
        sOrigICMS = Left(NFeItens!ICMSCST & "", 1)
        If Left(Parametros!CRT, 1) = 1 And Len(Trim$(NFeItens!ICMSCST & "")) = 3 Then sOrigICMS = "0"
        
        'desativei esse IF pq nao encontrei o campo TipoProduto na tabela de NFCeItens
        If vGasCounter = 1 Then
            If NFeCombustivel.RecordCount = 0 Then
               iRetorno = sistNFCe.GerarItensImpostoEstadual(NFeItens!ValorTributos, sOrigICMS, Right(NFeItens!ICMSCST, IIf(Left(Parametros!CRT, 1) = 1, 3, 2)), 3, NFeItens!Bc_Icms, NFeItens!Aliquota, NFeItens!Vlr_Icms, NFeItens!Bc_AliquotaReducao, _
                                                             0, 0, 0, 5, 0, 0, NFeItens!BCSTRet, 0, NFeItens!ICMSSTRet, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, _
                                                             pAliqSN, vCredSN, 0, 0, 0, 0, mensagemAlerta, mensagemErro)
            Else
               iRetorno = sistNFCe.GerarCombustivel(NFeCombustivel!CODIF, NFeCombustivel!cProdANP, NFeCombustivel!descricaoANP, NFeCombustivel!pGLP, NFeCombustivel!pGNi, NFeCombustivel!pGNn, NFeCombustivel!pMixGN, 0, Parametros!Estado, NFeCombustivel!ValorPartida, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, mensagemAlerta, mensagemErro)
               
               iRetorno = sistNFCe.GerarItensImpostoEstadualMonofasico(NFeItens!ValorTributos, "0", "61", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, mensagemAlerta, mensagemErro)
               ''iRetorno = sistNFCe.GerarItensObservacao("CST61", "ICMS monofásico sobre combustíveis cobrado anteriormente conforme Convênio ICMS 199/2022;", "", "", mensagemAlerta, mensagemErro)
               infAdProd = "ICMS monofásico sobre combustíveis cobrado anteriormente conforme Convênio ICMS 199/2022. " + infAdProd
            End If
        Else
            iRetorno = sistNFCe.GerarItensImpostoEstadual(NFeItens!ValorTributos, sOrigICMS, Right(NFeItens!ICMSCST, IIf(Left(Parametros!CRT, 1) = 1, 3, 2)), 3, NFeItens!Bc_Icms, NFeItens!Aliquota, NFeItens!Vlr_Icms, NFeItens!Bc_AliquotaReducao, _
                                                             0, 0, 0, 5, 0, 0, NFeItens!BCSTRet, 0, NFeItens!ICMSSTRet, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, _
                                                             pAliqSN, vCredSN, 0, 0, 0, 0, mensagemAlerta, mensagemErro)
        End If

        ' IBS/CBS e IS do item (rotina unica: GerarIBSCBSItem)
        GerarIBSCBSItem sistNFCe, NFeItens, vBCCBSIBS, vIBSUF, vIBSMun, vIBS, vCBS, vBCIS, vIS, NFeItens!IDProduto, BaseItemNFCe(NFeItens)
        If Len(mSNFalha) > 0 Then NFeMotivo = mSNFalha: GoTo Caifora

        TotvBCCBSIBS = TotvBCCBSIBS + vBCCBSIBS
        TotvIBSUF = TotvIBSUF + vIBSUF
        TotvIBSMun = TotvIBSMun + vIBSMun
        TotvIBS = TotvIBS + vIBS
        TotvCBS = TotvCBS + vCBS
        TotvBCIS = TotvBCIS + vBCIS
        TotvIS = TotvIS + vIS

        'pis e cofins - Impostos federais
        Dim COFINSCST As String, PISCST As String
        
        COFINSCST = IIf(Vazio(NFeItens!COFINSCST) Or IsNull(NFeItens!COFINSCST), "07", NFeItens!COFINSCST)
        Select Case COFINSCST
           Case "04", "06", "07", "08", "09"
              vlCOFINS = vlCOFINS
           Case Else
              vlCOFINS = vlCOFINS + (NFeItens!QtdeMov * NFeItens!ValorUnit) * (NFeItens!Aliq_COFINS / 100)
            ' vlCOFINS = vlCOFINS + Round((NFeItens!QtdeMov * NFeItens!ValorUnit) * (Parametros!COFINSAliquota / 100), 2)
        End Select
        
        PISCST = IIf(Vazio(NFeItens!PISCST) Or IsNull(NFeItens!PISCST), "07", NFeItens!PISCST)
        Select Case PISCST
           Case "04", "06", "07", "08", "09"
              vlPIS = vlPIS
           Case Else
              vlPIS = vlPIS + (NFeItens!QtdeMov * NFeItens!ValorUnit) * (NFeItens!Aliq_PIS / 100)
             'vlPIS = vlPIS + Round((NFeItens!QtdeMov * NFeItens!ValorUnit) * (Parametros!PISAliquota / 100), 2)
        End Select
                                                    'pisCST As String, pisvBC As Double, pPIS As Double, vPIS As Double

        iRetorno = sistNFCe.GerarItensImpostoFederal(COFINSCST, (NFeItens!QtdeMov * NFeItens!ValorUnit), NFeItens!Aliq_COFINS, NFeItens!vlr_COFINS, 0, 0, _
                                                     PISCST, (NFeItens!QtdeMov * NFeItens!ValorUnit), NFeItens!Aliq_PIS, NFeItens!vlr_PIS, 0, 0, _
                                                     NFeItens!IPICST, (NFeItens!QtdeMov * NFeItens!ValorUnit), NFeItens!AliqIPI, NFeItens!ValorIPI, 0, 0, "999", "", "", "", 0, mensagemAlerta, mensagemErro)
        'iRetorno = sistNFCe.GerarItensImpostoFederal(cofinsCST, (NFeItens!QtdeMov * NFeItens!ValorUnit), Parametros!COFINSAliquota, Round((NFeItens!QtdeMov * NFeItens!ValorUnit) * (Parametros!COFINSAliquota / 100), 2), 0, 0, _
                                                     pisCST, (NFeItens!QtdeMov * NFeItens!ValorUnit), Parametros!PISAliquota, Round((NFeItens!QtdeMov * NFeItens!ValorUnit) * (Parametros!PISAliquota / 100), 2), 0, 0, _
                                                     NFeItens!IPICST, (NFeItens!QtdeMov * NFeItens!ValorUnit), NFeItens!AliqIPI, NFeItens!ValorIPI, 0, 0, "999", "", "", "", 0, mensagemAlerta, mensagemErro)

        iRetorno = sistNFCe.GerarItensIncluir(mensagemAlerta, mensagemErro)
        
        NFeItens.MoveNext
    Next
    
    ' atualização de total
     'vsSQL = "SELECT ISNULL(SUM(Bc_Icms), 0) AS vValorBC, ISNULL(SUM(Vlr_Icms), 0) AS vValorTotalICMS FROM TbNFCe_Itens WHERE (Aliq_Icms <> '0.00') and IdNFProd = " & NumeroNota
    'RsOpen Totais, vsSQL
    
    vlNF = (NFe!Valor_NF_Prod - NFe!DescontoPromocional) + (NFe!Valor_Frete + NFe!Valor_Seguro + NFe!Valor_IPI + NFe!OutrasDespesasAces + NFe!ValorImpostoImportacao + NFe!Valor_ICMS_Subst)
    iRetorno = sistNFCe.GerarTotalProdutos(NFe!BaseCalc_ICMS, NFe!Valor_ICMS, NFe!BaseCalc_ICSM_Subst, NFe!Valor_ICMS_Subst, vlCOFINS, vlPIS, NFe!Valor_IPI, NFe!DescontoPromocional, NFe!Valor_Seguro, NFe!Valor_Frete, NFe!OutrasDespesasAces, 0, 0, 0, 0, 0, 0, 0, NFe!ValorImpostoImportacao, 0, NFe!Valor_NF_Prod, vlNF, vlTrib, _
                                           0, 0, 0, 0, 0, 0, 0, "", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, mensagemAlerta, mensagemErro)

    If TotvBCCBSIBS > 0 Or SN_TotalGTribSN() Then
       iRetorno = sistNFCe.GerarTotalIBSCBS(TotvIS, TotvBCCBSIBS, 0, 0, TotvIBSUF, 0, 0, TotvIBSMun, TotvIBS, 0, 0, 0, 0, TotvCBS, 0, 0, 0, 0, 0, 0, 0, 0, vlNF, mensagemAlerta, mensagemErro)
    End If
    
    'grava os totais de IBS/CBS/IS no cabecalho da NFCe (relatorio/apuracao - o XML ja foi montado acima via GerarTotalIBSCBS, isso so persiste o mesmo total no banco)
    vsSQL = "UPDATE TbNFCe SET " & _
            "vBCCBS = " & Replace(CStr(TotvBCCBSIBS), ",", ".") & ", " & _
            "vBCIBS = " & Replace(CStr(TotvBCCBSIBS), ",", ".") & ", " & _
            "vIBSUF = " & Replace(CStr(TotvIBSUF), ",", ".") & ", " & _
            "vIBSMun = " & Replace(CStr(TotvIBSMun), ",", ".") & ", " & _
            "vIBS = " & Replace(CStr(TotvIBS), ",", ".") & ", " & _
            "vCBS = " & Replace(CStr(TotvCBS), ",", ".") & ", " & _
            "vBCIS = " & Replace(CStr(TotvBCIS), ",", ".") & ", " & _
            "vIS = " & Replace(CStr(TotvIS), ",", ".") & ", " & _
            "vPIS = " & Replace(CStr(vlPIS), ",", ".") & ", " & _
            "vCOFINS = " & Replace(CStr(vlCOFINS), ",", ".") & " " & _
            "WHERE IdNFProd = " & NumeroNota
    vgDb.Execute vsSQL

    'Dim vBCICMS As Currency
    'Dim vVLRICMS As Currency
    'vBCICMS = Totais!vValorBC
    'vVLRICMS = Totais!vValorTotalICMS
    
    'vsSQL = "UPDATE TbNFCe SET " & _
         "BaseCalc_ICMS = " & Replace(CDbl(vBCICMS), ",", ".") & ", " & _
         "Valor_ICMS = " & Replace(CDbl(vVLRICMS), ",", ".") & " " & _
         "WHERE IdNFProd = " & NumeroNota
    'vgDb.Execute vsSQL
    
    '============dados do transportador
    If Len(Retira(NFe!CPF_CNPJ_Transp, ".-/", UM_A_UM)) > 11 Then
      xCNPJ = Trim(NFe!CPF_CNPJ_Transp)                                         ' CNPJ da Transportadora sem mascara
      xCPF = ""
    Else
      xCPF = Trim(NFe!CPF_CNPJ_Transp)                                          ' CPF da Transportadora sem mascara
      xCNPJ = ""
    End If
    
    iRetorno = sistNFCe.GerarTransporte(IIf(Vazio(NFe!Frete_Por_Conta), 0, Left(NFe!Frete_Por_Conta, 1)), NFe!Qtde_Trasnp, RemoveAcento(NFe!Especie_Transp), RemoveAcento(NFe!Marca_Trasnp), NFe!Num_Transp, NFe!PesoBruto_Transp, NFe!PesoLiq_Transp, _
                                        xCNPJ, xCPF, Retira(NFe!InscEst_Trasnp, ".,-/", UM_A_UM), RemoveAcento(NFe!NomeTrasnportador), RemoveAcento(Trim(NFe!Endereco_Transp)), RemoveAcento(Trim(NFe!Cidade_Transp)), NFe!UF_Mot_Transp, _
                                        Retira(Trim(NFe!Placa_Veiculo), "-", UM_A_UM), "", NFe!UF_Trasnportador, mensagemAlerta, mensagemErro)
    'parcelas
    vsSQL = "SELECT COUNT(IDParcela) as qt FROM TbNFCe_Faturas WHERE IdNFProd = " & NumeroNota & " GROUP BY IDParcela, TipoPgto, IdBandeira"

    Dim iInd As Integer, iTPag As Integer, sXPag As String
    Dim idparc As Integer, vTotalRecebido As Double, vTotalNF As Double, vTotalDinheiro As Double, vTotalOutras As Double, vTroco As Double
    idparc = 0
    If SQLExecutaRetorno(vsSQL, "qt", 0) >= 0 Then
       'iRetorno = sistNFCe.GerarCobranca(NFe!NumeNota, 0, vlNF, vlNF, mensagemAlerta, mensagemErro)
       vsSQL = "SELECT IDParcela, SUM(Valor) AS Valor, TipoPgto, IdBandeira " & _
               "FROM TbNFCe_Faturas " & _
               "WHERE idNFProd = " & NumeroNota & " " & _
               "GROUP BY IDParcela, TipoPgto, IdBandeira"
               
        'Debug.Print vsSQL
       'vTotalRecebido = SQLExecutaRetorno("SELECT recebido r FROM pedidos WHERE cod_pedido = " & NFe!Num_OS_VD_Origem, "r", 0)
       'vTotalDinheiro = SQLExecutaRetorno("SELECT SUM(Valor) r FROM TbNFCe_Faturas WHERE IdNFProd = " & NumeroNota & " AND TipoPgto = 'DH'", "r", 0)
       vTroco = SQLExecutaRetorno("SELECT troco r FROM pedidos WHERE cod_pedido = " & NFe!Num_OS_VD_Origem, "r", 0)
       RsOpen NFeParcelas, vsSQL
       'Set NFeParcelas = vgDb.OpenRecordset(vsSQL)
       vTotalNF = vlNF
       Do While Not NFeParcelas.EOF
          'tPag (tabela oficial): 01 Dinheiro|02 Cheque|03 Cartão de Crédito|04 Cartão de Débito|05 Cartão da Loja|10 Vale Alimentação|11 Vale Refeição|12 Vale Presente|13 Vale Combustível|
          '14 Duplicata|15 Boleto|16 Depósito|17 Pix Dinâmico|18 Transferência/Carteira digital|19 Fidelidade/Cashback|20 Pix Estático|21 Crédito em Loja|22 Pgto eletrônico não informado|23 Pix Automático|24 TEF Book Transfer|90 Sem pagamento|91 Pagamento Posterior|99 Outros
          iInd = 0: iTPag = 99: sXPag = ""
          Select Case NFeParcelas!TipoPgto
                 Case "DH": iTPag = 1
                 Case "CH": iInd = 1: iTPag = 2
                 Case "CC": iTPag = 3
                 Case "CD": iTPag = 4
                 Case "VA": iTPag = 10
                 Case "VR": iTPag = 11
                 Case "VP": iTPag = 12
                 Case "VC": iTPag = 13
                 Case "BL": iInd = 1: iTPag = 15
                 Case "DP": iTPag = 16
                 Case "PX": If PixDinamicoNFCe() Then iTPag = 17 Else iTPag = 20
                 Case "TR": iTPag = 18
                 Case "FD": iTPag = 19
                 Case "PM": iInd = 1: iTPag = 21
                 Case "PN": iTPag = 22
                 Case "PA": iTPag = 23
                 Case "TB": iTPag = 24
                 Case "SP": iTPag = 90
                 Case "PP": iInd = 1: iTPag = 91
                 Case "FI": iInd = 1: iTPag = 99: sXPag = "Financeira"
                 Case Else: iTPag = 99: sXPag = "Outros"
          End Select
          If iTPag = 3 Or iTPag = 4 Then
             iRetorno = sistNFCe.GerarPagamentos(iInd, iTPag, NFeParcelas!Valor, 0, NFeParcelas!IdBandeira, 2, "", Retira(Parametros!CNPJ, ".-/ ", UM_A_UM), "", "", "", "", "", "", mensagemAlerta, mensagemErro)                    'pag <tPag>
          ElseIf iTPag = 90 Then
             iRetorno = sistNFCe.GerarPagamentos(iInd, iTPag, 0, 0, 0, 0, "", "", "Sem pagamento", "", "", "", "", "", mensagemAlerta, mensagemErro)                    'pag <tPag>
          Else
             iRetorno = sistNFCe.GerarPagamentos(iInd, iTPag, NFeParcelas!Valor, 0, 0, 0, "", "", sXPag, "", "", "", "", "", mensagemAlerta, mensagemErro)                    'pag <tPag>
          End If
          idparc = idparc + 1
          NFeParcelas.MoveNext
       Loop
       If NFeParcelas.RecordCount = 0 Then
          iRetorno = sistNFCe.GerarPagamentos(0, 1, vlNF, 0, 0, 0, "", "", "", "", "", "", "", "", mensagemAlerta, mensagemErro)                    'pag <tPag>
       End If
    Else
       iRetorno = sistNFCe.GerarPagamentos(0, 1, vlNF, 0, 0, 0, "", "", "", "", "", "", "", "", mensagemAlerta, mensagemErro)                    'pag <tPag>
    End If

    '============= informações adcionais
    Dim obsAdic As String, obsCpl As String
    obsAdic = ""   'RemoveAcento(Trim(NFe!InformacoesAdicionais))
    obsCpl = RemoveAcento(Trim(NFe!Linha1))
    obsCpl = obsCpl & IIf(Not Vazio(NFe!Linha2), " " & RemoveAcento(Trim(NFe!Linha2)), "")
    obsCpl = obsCpl & IIf(Not Vazio(NFe!Linha3), " " & RemoveAcento(Trim(NFe!Linha3)), "")
    obsCpl = obsCpl & IIf(Not Vazio(NFe!Linha4), " " & RemoveAcento(Trim(NFe!Linha4)), "")
    obsCpl = obsCpl & IIf(Not Vazio(NFe!Linha5), " " & RemoveAcento(Trim(NFe!Linha5)), "")
    If vlTrib > 0 And vlNF > 0 And ExibirTributosConfig() Then
       vlNF = (NFe!Valor_NF_Prod - NFe!DescontoPromocional) + (NFe!Valor_Frete + NFe!Valor_Seguro + NFe!Valor_IPI + NFe!OutrasDespesasAces + NFe!ValorImpostoImportacao)
       pTributos = Format((vlTrib / vlNF) * 100, "#0.00")
       obsCpl = obsCpl & " - Valor Aproximado dos Tributos R$ " & FormatoDecimal(Format(vlTrib, "#0.00")) & " (" & FormatoDecimal(pTributos) & "%) (Conforme Lei Fed. 12.741/2012) Fonte: IBPT"
    End If
    iRetorno = sistNFCe.GerarInformacoesAdicionais(obsCpl, obsAdic, mensagemAlerta, mensagemErro)
Else
   MsgBox "Ocorreu um erro ao gerar a NFCe, verifique novamente os dados da NFCe!", vbCritical + vbOKOnly, "ERRO"
   GoTo Caifora
End If

'gera a chave da nfe
Dim id_chave As String
Dim numero_nfe_gerado As String
iRetorno = sistNFCe.GerarXML(numero_nfe_gerado, xCaminhoXML, False, xCaminhoXMLAuxiliar, mensagemAlerta, mensagemErro)
id_chave = numero_nfe_gerado
numero_nfe_gerado = Replace(numero_nfe_gerado, "NFe", "")
NFeChaveAcesso = numero_nfe_gerado

If Not Vazio(NFeChaveAcesso) Then
   vsSQL = "UPDATE TbNFCe SET " & _
           "NFCeChaveAcesso = '" & NFeChaveAcesso & "' " & _
           "WHERE IdNFProd = " & NumeroNota
   vgDb.Execute vsSQL
End If

If NFCeContingenciaOFF And Not PodeEnviar Then GoTo NaoEnviou
If Not PodeEnviar Then GoTo NaoEnviou

NFeResposta = ""

SoEnviar:

iRetorno = sistNFCe.EnviarNFe(NFe!NumeNota, 1, False)

' o codigo original lia retEnvio.protNFe.infProt direto, sem checar nada antes - se o envio falha
' (sem conexao) OU se a SEFAZ responde sem protNFe (rejeicao imediata, formato inesperado), isso
' estourava "Referencia de objeto nao definida" escondendo o motivo real. Confere a existencia dos
' objetos aninhados (retEnvio e retEnvio.protNFe) antes de ler qualquer coisa, com iRetorno=True ou False.
Dim bTemProtNFeEnvio As Boolean
bTemProtNFeEnvio = False
On Error Resume Next
bTemProtNFeEnvio = Not (sistNFCe.retEnvio Is Nothing) And Not (sistNFCe.retEnvio.protNFe Is Nothing)
On Error GoTo deuErro

If Not iRetorno Or Not bTemProtNFeEnvio Then
   NFeResposta = "Falha ao enviar a NFCe para a SEFAZ (sem retorno de protocolo)."
   If bTemProtNFeEnvio Then
      On Error Resume Next
      NFeResposta = sistNFCe.retEnvio.protNFe.infProt.xMotivo
      On Error GoTo deuErro
   End If
   MsgBox "*** Aparentemente Ocorreram Erros na Recepção do Lote (nfeAutorizacao)***" & vbLf & NFeResposta, vbExclamation, "PROCESSO INTERROMPIDO - NfeAutorizacao"
   GoTo Caifora
End If

NFeNumeroRecibo = ""
NFeResposta = sistNFCe.retEnvio.protNFe.infProt.xMotivo
cStat = sistNFCe.retEnvio.protNFe.infProt.cStat
NFeMotivo = sistNFCe.retEnvio.protNFe.infProt.xMotivo
If cStat = 103 Then NFeNumeroRecibo = sistNFCe.retEnvio.infRec.nRec  'Parse(NFeResposta, "#")
If InStr(NFeMotivo, "Erro") > 0 Or (InStr(NFeMotivo, "Rejeição") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0) Then GoTo Caifora

If cStat <> 103 Then
   If cStat = 104 Or cStat = 100 And Vazio(NFeNumeroRecibo) Then GoTo buscaNFe
   GoTo NaoEnviou
End If

vsSQL = "UPDATE TbNFCe SET " & _
        "NFCeRecibo = " & NFeNumeroRecibo & " " & _
        "WHERE IdNFProd = " & NumeroNota
vgDb.Execute vsSQL

DoEvents

consultaNFe:
   On Error Resume Next
   iRetorno = sistNFCe.ConsultarReciboDeEnvio(NFeNumeroRecibo)
   'On Error GoTo TransmitirNFCe_Error
   
   cStat = sistNFCe.retConsRec.cStat
   NFeMotivo = sistNFCe.retConsRec.xMotivo
   
   If InStr(NFeMotivo, "Erro") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0 Or InStr(NFeMotivo, "Rejeição") > 0 Then
      MsgBox NFeMotivo, vbExclamation, "Retorno Autorização"
      GoTo Caifora
   End If

   If cStat = 217 Then
      SleepComDoEvents 3000 ' Aguarda mais 3 segundos
      On Error Resume Next
      iRetorno = sistNFCe.ConsultarReciboDeEnvio(NFeNumeroRecibo)
      On Error GoTo TransmitirNFCe_Error
      
      cStat = sistNFCe.retConsRec.cStat
      NFeMotivo = sistNFCe.retConsRec.xMotivo
      
      If InStr(NFeMotivo, "Erro") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0 Or InStr(NFeMotivo, "Rejeição") > 0 Then
         MsgBox "*** Aparentemente Ocorreram Erros na Consulta do Lote (nfeRetAutorizacao)***" & vbLf & NFeMotivo, vbExclamation, "PROCESSO INTERROMPIDO - NfeRetAutorizacao"
         GoTo Caifora
      End If
   
   End If
   
   If cStat <> 105 Then
      cStat2 = sistNFCe.retConsRec.protNFe.infProt.cStat
      NFeValidate = sistNFCe.retConsRec.protNFe.infProt.xMotivo
   End If
 
   If InStr(NFeValidate, "Erro") > 0 Or InStr(NFeValidate, "Rejeicao") > 0 Or InStr(NFeValidate, "Rejeição") > 0 Then
      MsgBox "*** Aparentemente Ocorreram Erros na Consulta do Lote (nfeRetAutorizacao)***" & vbLf & CStr(cStat2) & " - " & NFeValidate, vbExclamation, "PROCESSO INTERROMPIDO - NfeRetAutorizacao"
      NFeMotivo = CStr(cStat2) & " - " & NFeValidate
      GoTo Caifora
   End If

buscaNFe:

   'Consulta Nfe
   If Not IsNumeric(NFeChaveAcesso) Then GoTo Caifora
   
   iRetorno = sistNFCe.ConsultarProtocolo(NFeChaveAcesso)

   cStat = sistNFCe.retConsulta.cStat
   NFeMotivo = sistNFCe.retConsulta.xMotivo
   
   If cStat = 217 Then
      SleepComDoEvents 3000 ' aguarda mais 3 segundos
      iRetorno = sistNFCe.ConsultarProtocolo(NFeChaveAcesso)
      
      cStat = sistNFCe.retConsulta.cStat
      NFeMotivo = sistNFCe.retConsulta.xMotivo

      If InStr(NFeMotivo, "Erro") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0 Or InStr(NFeMotivo, "Rejeição") > 0 Then
         MsgBox "*** Aparentemente Ocorreram Erros na Consulta do Lote ***" & vbLf & NFeMotivo, vbExclamation, "PROCESSO INTERROMPIDO - NfeConsulta"
         GoTo Caifora
      End If
   End If

   If Not iRetorno Then
      NFeNumeroProtocolo = ""
      GoTo Caifora
   End If

   cStat = sistNFCe.retConsulta.cStat
   NFeMotivo = sistNFCe.retConsulta.xMotivo
   If cStat = 104 Or InStr(NFeMotivo, "Autorizado") > 0 Then
      NFeDataHora = sistNFCe.retConsulta.protNFe.infProt.ProxyDhRecbto
      NFeNumeroProtocolo = sistNFCe.retConsulta.protNFe.infProt.nProt
      cStat2 = sistNFCe.retConsulta.protNFe.infProt.cStat
   Else
      NFeDataHora = ""
      NFeNumeroProtocolo = ""
      cStat2 = 0
   End If
   
    If InStr(NFeMotivo, "Erro") > 0 Or (InStr(NFeMotivo, "Rejeição") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0) Then GoTo Caifora

    If cStat2 = 204 Or cStat2 = 539 Then
       NFeChaveAcesso = Mid(nfeRetorno, InStr(nfeRetorno, "chNFe:") + 6, 44)
       nroRecibo = Mid(nfeRetorno, InStr(nfeRetorno, "nRec:") + 5)
       nroRecibo = Left(nroRecibo, Len(nroRecibo) - 1)
       NFeNumeroRecibo = Left(NFeNumeroRecibo, 15 - Len(nroRecibo)) + nroRecibo
       If Vazio(NFeChaveAcesso) Or Len(NFeNumeroRecibo) < 15 Then
          NFeMotivo = nfeRetorno
          GoTo Caifora
       End If
       If NFeNumeroRecibo <> "" Then
          vsSQL = "UPDATE TbNFCe SET " & _
                  "NFCeChaveAcesso = '" & NFeChaveAcesso & "' " & _
                  "NFCeRecibo = " & NFeNumeroRecibo & " " & _
                  "WHERE IdNFProd = " & NumeroNota
          vgDb.Execute vsSQL
       End If
       GoTo buscaNFe
    ElseIf cStat2 = 105 Or cStat2 = 217 Then
        GoTo consultaNFe
    ElseIf cStat2 = 100 Then
        nfeRetorno = "Nota Fiscal de Consumidor Eletronica Autorizado o Uso."
        NFeDataHora = Format(Now, "dd/mm/yyyy h:mm:ss")
        msgResultado = "Chave NF-e.: " + NFeChaveAcesso & vbCrLf
        msgResultado = msgResultado + "Protocolo.: " + NFeNumeroProtocolo & vbCrLf
        If NFeNumeroRecibo <> "" Then msgResultado = msgResultado + "Recibo.: " + NFeNumeroRecibo & vbCrLf
        msgResultado = msgResultado + "Data e Hora.: " + NFeDataHora & vbCrLf
        msgResultado = msgResultado + "Resposta da Fazenda.: " + Str$(cStat2) + " - " & nfeRetorno

        ' mensagem de emissao  MsgBox msgResultado, vbInformation + vbOKOnly

        On Error Resume Next
        NFeResposta = sistNFCe.ConsultarProtocolo(NFeChaveAcesso)

        vsSQL = "UPDATE TbNFCe SET " & _
                "NFCeEnviada = 1, " & _
                "NFCeChaveAcesso = '" & NFeChaveAcesso & "', " & _
                "NFCeProtocolo = " & NFeNumeroProtocolo & ", " & _
                "NFCeProtocoloDataHora = '" & NFeDataHora & "' " & _
                "WHERE IdNFProd = " & NumeroNota
        vgDb.Execute vsSQL
    Else
        'qualquer status nao tratado explicitamente (ex: 301 - Denegado) cai aqui, nunca mais passa direto como se fosse sucesso
        NFeMotivo = nroRecibo + " - " + nfeRetorno
        GoTo NaoEnviou
    End If

    'xCaminhoXML = dirXML & "\arquivos\procNFe\" & NFeChaveAcesso & "-procNFe.xml"
    
    Dim xmlPathPDF As String
    Dim anoEmes As String
    Dim Arquivo As String
    xCaminhoXML = dirXML & "\nfe\arquivos\procNFe\" & Format(NFe!DataEmissao, "yyyymm") & "\" & NFeChaveAcesso & "-procNFe.xml"
    xCaminhoPDF = dirXML & "\nfe\arquivos\PDF\NFe" & NFeChaveAcesso & ".pdf"
    If Not Existe(xCaminhoXML) Then xCaminhoXML = dirXML & "\nfe\arquivos\procNFe\" & NFeChaveAcesso & "-procNFe.xml"             '  Aqui Gera o DANFE

PodeSair:
Set sistNFCe = Nothing
Screen.MousePointer = vbDefault
TransmitirNFCe = True
Exit Function

Resume

NaoEnviou:
Set sistNFCe = Nothing

If Not NFCeContingenciaOFF And PodeEnviar And Not Silencioso Then MsgBox NFeMotivo, vbCritical + vbOKOnly
If NFCeContingenciaOFF And Not PodeEnviar Then
   TransmitirNFCe = True
   xCaminhoXML = xCaminhoXMLAuxiliar
   xCaminhoPDF = dirXML & "\nfe\arquivos\PDF\NFe" & NFeChaveAcesso & ".pdf"
End If
Screen.MousePointer = vbDefault
Exit Function
Resume

Caifora:
    If Not Vazio(NFeMotivo) And Not Silencioso Then MsgBox FormatarMensagemRejeicao(NFeMotivo, NFe!NumeNota, True, NFe!IdNFProd), vbCritical + vbOKOnly
    
    Set sistNFCe = Nothing
    
    Screen.MousePointer = vbDefault
    TransmitirNFCe = False
    
    On Error GoTo 0
    Exit Function

Resume

deuErro:
'    If sistNFCe.certificadoVencimento <= Date Then
'
'    Else
'       'MsgBox Err.Description, vbCritical + vbOKOnly
'    End If

    Dim vErrDescTransmitir As String, sCertVenc As String
    vErrDescTransmitir = Err.Description
    On Error Resume Next
    NFeMotivo = sistNFCe.xMotivo
    On Error GoTo 0
    If Vazio(NFeMotivo) Then NFeMotivo = vErrDescTransmitir
    'certificado vencido e a causa mais comum de "HTTP 403: Forbidden" / falha de comunicacao: avisa o motivo real
    sCertVenc = MsgCertificadoVencido(sistNFCe)
    If sCertVenc <> "" Then NFeMotivo = sCertVenc & vbCr & vbCr & "Detalhe: " & NFeMotivo
    If Not Silencioso Then
    If sCertVenc <> "" Then
       MsgBox NFeMotivo, vbCritical + vbOKOnly, "CERTIFICADO DIGITAL VENCIDO"
    ElseIf InStr(1, sistNFCe.xMotivo, "Erros na validação") > 0 Then
       MsgBox TrataErroValidacao(sistNFCe.xMotivo, NFe!IdNFProd), vbExclamation + vbOKOnly, "ERRO VALIDAÇÃO XML"
    ElseIf Not Vazio(sistNFCe.xMotivo) Then
       MsgBox sistNFCe.xMotivo, vbExclamation + vbOKOnly, "ERRO"
    ElseIf Not Vazio(vErrDescTransmitir) Then
       'antes saia sem mensagem nenhuma quando a DLL nao preenchia xMotivo
       MsgBox "Falha ao transmitir a NFCe:" & vbCrLf & vErrDescTransmitir, vbExclamation + vbOKOnly, "ERRO"
    End If
    End If
    
    Set sistNFCe = Nothing
    
    Screen.MousePointer = vbDefault
    TransmitirNFCe = False
    
    Err.Clear
    Exit Function
   

TransmitirNFCe_Error:    'reativei dia 06/03/26 para ver
    'Screen.MousePointer = vbDefault
    'MsgBox "ERRO AO TRANSMITIR A NFCe." & vbNewLine & "Confira os produtos e tente transferir novamente!", vbCritical, "Falha"
    'MsgBox "Falha (" & Err.Description & ")" & vbNewLine & "Em TransmitirNFCe no Módulo NFe_DLL", vbCritical, "Falha"
    'MsgBox CStr(sistNFCe.cStat) & " - " & sistNFCe.xMotivo, vbCritical, "Falha"
    'Set sistNFCe = Nothing
    'Err.Clear
End Function

Public Sub TransmitirTodasNFCePendentes()
'chamado pelo TimerInternet (PDV.frm) quando a internet volta - envia em lote e silencioso, sem MsgBox de resumo
Dim rPend As New ADODB.Recordset
Dim vSQLPend As String
Dim vContingenciaAtiva As Boolean

vSQLPend = "SELECT TOP 1 ContigenciaNFCe FROM Empresa ORDER BY fantasia"
RsOpen rPend, vSQLPend
vContingenciaAtiva = False
If Not rPend.EOF Then vContingenciaAtiva = rPend!ContigenciaNFCe
If rPend.State <> 0 Then rPend.Close
If vContingenciaAtiva Then Exit Sub   'admin bloqueou o envio manualmente, nao tenta

vSQLPend = "SELECT IdNFProd FROM TbNFCe WHERE NFCeEnviada = 0 AND NFCeCancelada = 0 AND Inutilizada = 0 ORDER BY IdNFProd"
RsOpen rPend, vSQLPend

Do While Not rPend.EOF
    TransmitirNFCe rPend!IdNFProd, "1", True, "65", True
    rPend.MoveNext
Loop

If rPend.State <> 0 Then rPend.Close
End Sub

Public Function CancelaNFe(ChaveAcesso As Variant, Protocolo As Variant, Justificativa As Variant, GravaProtocolo As Boolean) As Boolean  'Função para envio do cancelamento da NFe
Dim IdLote As Long, dhEvento As String, CNPJ As String
Dim sistNFe As snfe.Util
   
   Screen.MousePointer = vbHourglass
   Set sistNFe = New snfe.Util
   
   iRetorno = ConfiguraDLLNFeNFCe(55, "1", sistNFe)

   IdLote = Int(Rnd(918274 * 999) * 1000)
   dhEvento = Format$(Date, "yyyy-mm-dd") & "T" & Format(Now, "hh:mm:ss") & UTC
   CNPJ = SQLExecutaRetorno("SELECT CNPJ FROM Empresa", "CNPJ", "")
   
   iRetorno = sistNFe.CancelarNFe(CNPJ, IdLote, 1, ChaveAcesso, Protocolo, Justificativa, xCaminhoXML)
 
   If Not iRetorno Then GoTo Caifora
   
   cStat = sistNFe.retEnvEvento.cStat        'Parse(NFeResposta, "#")
   NFeMotivo = sistNFe.retEnvEvento.xMotivo  'Parse(NFeResposta, "#")
   If cStat = 128 Then
      cStat2 = sistNFe.retEnvEvento.retEvento.infEvento.cStat              'Parse(NFeResposta, "#")
      NFeValidate = sistNFe.retEnvEvento.retEvento.infEvento.xMotivo       'Parse(NFeResposta, "#")
      NFeNumeroProtocolo = sistNFe.retEnvEvento.retEvento.infEvento.nProt  'Parse(NFeResposta, "#")
      NFeDataHora = sistNFe.retEnvEvento.retEvento.infEvento.dhRegEvento   'Parse(NFeResposta, "#")
   Else
      cStat2 = 0
      NFeValidate = ""
      NFeNumeroProtocolo = ""
      NFeDataHora = ""
   End If
   
   If cStat2 = 135 Or cStat2 = 155 Then
      GoTo continua
   Else
      If cStat2 > 0 Then
         MsgBox Str$(cStat2) & " - " & NFeValidate, vbInformation, "Cancelar NFe"
      Else
         MsgBox Str$(cStat) & " - " & NFeMotivo, vbInformation, "Cancelar NFe"
      End If
      GoTo Caifora
   End If
   
continua:
   msgResultado = "Protocolo.: " + NFeNumeroProtocolo & vbCrLf
   msgResultado = msgResultado + "Data/Hora: " & NFeDataHora & vbCrLf
   msgResultado = msgResultado + "Resposta da Fazenda.: " + Str(cStat2) & " - " & NFeValidate
   
   MsgBox msgResultado, vbInformation + vbOKOnly, "Cancelar NFe"

   If GravaProtocolo Then
      vsSQL = "INSERT INTO NotaFiscalRecibos (CodigoNota, NumeroProtocolo, DataHora) Values " & _
              "(" & vsNumeroNota & ", " & NFeNumeroProtocolo & ", '" & NFeDataHora & "')"
      vgDb.Execute vsSQL, True
   End If

   Screen.MousePointer = vbDefault
   CancelaNFe = True
   Exit Function

Caifora:
   Set sistNFe = Nothing
   Screen.MousePointer = vbDefault
   CancelaNFe = False
End Function

Public Function CancelaNFCe(ChaveAcesso As Variant, Protocolo As Variant, Justificativa As Variant, GravaProtocolo As Boolean, Optional Silencioso As Boolean = False) As Boolean  'Função para envio do cancelamento da NFe
Dim IdLote As Long, dhEvento As String, CNPJ As String
Dim sistNFCe As snfe.Util
   
   Screen.MousePointer = vbHourglass
   
   Set sistNFCe = New snfe.Util
   
   iRetorno = ConfiguraDLLNFeNFCe(65, "1", sistNFCe)

   If Vazio(UTC) Then UTC = "-03:00"
   IdLote = Int(Rnd(918274 * 999) * 1000)
   dhEvento = Format$(Date, "yyyy-mm-dd") & "T" & Format(Now, "hh:mm:ss") & UTC
   CNPJ = SQLExecutaRetorno("SELECT CNPJ FROM Empresa", "CNPJ", "")
   
   iRetorno = sistNFCe.CancelarNFe(CNPJ, IdLote, 1, ChaveAcesso, Protocolo, Justificativa, xCaminhoXML)
 
   If Not iRetorno Then GoTo Caifora
   
   cStat = sistNFCe.retEnvEvento.cStat        'Parse(NFeResposta, "#")
   NFeMotivo = sistNFCe.retEnvEvento.xMotivo  'Parse(NFeResposta, "#")
   If cStat = 128 Then
      cStat2 = sistNFCe.retEnvEvento.retEvento.infEvento.cStat              'Parse(NFeResposta, "#")
      NFeValidate = sistNFCe.retEnvEvento.retEvento.infEvento.xMotivo       'Parse(NFeResposta, "#")
      NFeNumeroProtocolo = sistNFCe.retEnvEvento.retEvento.infEvento.nProt  'Parse(NFeResposta, "#")
      NFeDataHora = sistNFCe.retEnvEvento.retEvento.infEvento.dhRegEvento   'Parse(NFeResposta, "#")
   Else
      cStat2 = 0
      NFeValidate = ""
      NFeNumeroProtocolo = ""
      NFeDataHora = ""
   End If
   
   If cStat2 = 135 Or cStat2 = 155 Then
      GoTo continua
   Else
      MsgBox CStr(cStat2) & " - " & NFeValidate, vbInformation
     GoTo Caifora
   End If
   
continua:
   msgResultado = "Protocolo.: " + NFeNumeroProtocolo & vbCrLf
   msgResultado = msgResultado + "Data/Hora: " & NFeDataHora & vbCrLf
   msgResultado = msgResultado + "Resposta da Fazenda.: " + Str(cStat2) & " - " & NFeValidate
   
   'msgResultado = NFeResposta
   
   If Not Silencioso Then MsgBox msgResultado, vbInformation + vbOKOnly

   Screen.MousePointer = vbDefault
   CancelaNFCe = True
   Exit Function

Caifora:
   Set sistNFCe = Nothing
   Screen.MousePointer = vbDefault
   CancelaNFCe = False
End Function

Public Sub ConsultaRecibo(Recibo As Variant, ChaveAcesso As String, Optional FormatoEmissao As String, Optional MostraMsg As Boolean = True)
Dim i As Integer
Dim sistNFe As snfe.Util
Set sistNFe = New snfe.Util

  Screen.MousePointer = vbHourglass
   
  iRetorno = ConfiguraDLLNFeNFCe(55, FormatoEmissao, sistNFe)
  
  i = 0
  
buscaNFe:
  iRetorno = sistNFe.ConsultarReciboDeEnvio(Recibo)
   
  If Not iRetorno Then
     NFeValidate = "ERRO"
     NFeNumeroProtocolo = ""
     GoTo Caifora
  End If
   
  cStat = sistNFe.retConsRec.cStat
  NFeMotivo = sistNFe.retConsRec.xMotivo
  
  If cStat = 105 Or cStat = 217 Then
     i = i + 1
     If i > 5 And cStat = 105 Then
        msgResultado = "A Nota Fiscal ficou em PROCESSAMENTO." & vbNewLine & "Efetue a consulta do Recibo daqui 5 minutos novamente."
        NFeValidate = "NFe/NFCe PROCESSAMENTO"
        GoTo Caifora
     End If
     SleepComDoEvents 10000
     GoTo buscaNFe
  ElseIf cStat = 106 Then
     msgResultado = Str$(cStat) + " - " + NFeMotivo
     NFeChaveAcesso = ChaveAcesso
     NFeValidate = "NFe/NFCe NÃO LOCALIZADA"
     iRetorno = sistNFe.ConsultarProtocolo(ChaveAcesso)
    
     If Not iRetorno Then
        NFeValidate = "ERRO"
        NFeNumeroProtocolo = ""
        GoTo Caifora
     End If
     cStat = sistNFe.retConsulta.cStat
     NFeMotivo = sistNFe.retConsulta.xMotivo
     If cStat = 613 Then
        NFeChaveAcesso = Mid(NFeMotivo, InStr(NFeMotivo, "Numerico da NF-e [") + 18, 44)
        iRetorno = sistNFe.ConsultarProtocolo(NFeChaveAcesso)
        cStat = sistNFe.retConsulta.cStat
        NFeMotivo = sistNFe.retConsulta.xMotivo
        
        If cStat = 100 Or cStat = 101 Or cStat = 110 Or cStat = 150 Then
           NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
           NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
           ChaveAcesso = sistNFe.retConsulta.protNFe.infProt.chNFe
           NFeChaveAcesso = ChaveAcesso
           GoTo continuaConsulta
        Else
           GoTo Caifora
        End If
     ElseIf cStat = 100 Or cStat = 101 Or cStat = 110 Or cStat = 150 Then
           nroRecibo = sistNFe.retConsulta.cStat
           NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
           NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
           ChaveAcesso = sistNFe.retConsulta.protNFe.infProt.chNFe
           NFeChaveAcesso = ChaveAcesso
           GoTo continuaConsulta
     Else
        GoTo Caifora
     End If
  ElseIf cStat = 239 Then
     msgResultado = Str$(cStat) + " - " + NFeMotivo
     NFeChaveAcesso = ChaveAcesso
     NFeValidate = "NFe/NFCe COM PROBLEMAS"
     GoTo Caifora
  ElseIf cStat = 215 Then
     msgResultado = Str$(cStat) + " - " + NFeMotivo
     NFeChaveAcesso = ChaveAcesso
     NFeValidate = "NFe/NFCe COM PROBLEMAS"
     GoTo Caifora
  End If
  
  NFeNumeroProtocolo = sistNFe.retConsRec.protNFe.infProt.nProt
  NFeDataHora = sistNFe.retConsRec.protNFe.infProt.ProxyDhRecbto
  nroRecibo = sistNFe.retConsRec.protNFe.infProt.cStat
  nfeRetorno = sistNFe.retConsRec.protNFe.infProt.xMotivo
  NFeValidate = sistNFe.retConsRec.protNFe.infProt.chNFe
  
  If ChaveAcesso = "" Then
     ChaveAcesso = NFeValidate
     NFeChaveAcesso = ChaveAcesso
  End If
  If InStr(NFeMotivo, "Erro") > 0 Or (InStr(NFeMotivo, "Rejeição") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0) Then iRetorno = 1

  If nroRecibo = 204 Or nroRecibo = 539 Then
     ChaveAcesso = Mid(nfeRetorno, InStr(nfeRetorno, "chNFe:") + 6, 44)
     nroRecibo = Mid(nfeRetorno, InStr(nfeRetorno, "nRec:") + 5)
     nroRecibo = Left(nroRecibo, Len(nroRecibo) - 1)
     Recibo = Left(Recibo, 15 - Len(nroRecibo)) + nroRecibo
     vsSQL = "UPDATE NotaFiscal SET " & _
             "ChavedeAcesso = '" & ChaveAcesso & "', " & _
             "NumeroRecibo = " & Recibo & " " & _
             "WHERE CodigoNota = " & vsNumeroNota
     vgDb.Execute vsSQL
     GoTo buscaNFe
  ElseIf nroRecibo = 206 Then
     NFeValidate = "NFe INUTILIZADA"
     ChaveAcesso = sistNFe.retConsulta.protNFe.infProt.chNFe
     msgResultado = "Chave NF-e.: " + ChaveAcesso & vbCrLf
     msgResultado = msgResultado + "Recibo.: " + Recibo & vbCrLf
     msgResultado = msgResultado + "Data e Hora.: " + NFeDataHora & vbCrLf
     msgResultado = msgResultado + "Resposta da Fazenda.: " + Str(nroRecibo) + " - " & nfeRetorno
     vsSQL = "UPDATE NotaFiscal SET " & _
             "ChavedeAcesso = '" & ChaveAcesso & "', " & _
             "Enviada = 1, " & _
             "Inutilizada = 1, " & _
             "DataHoraProcotolo = '" & NFeDataHora & "' " & _
             "WHERE CodigoNota = " & vsNumeroNota
     vgDb.Execute vsSQL
     GoTo Caifora
  ElseIf nroRecibo <> 100 And nroRecibo <> 301 Then
     msgResultado = nroRecibo + " - " + nfeRetorno
     NFeValidate = "ERRO"
     GoTo Caifora
  ElseIf nroRecibo = 105 Then
     GoTo buscaNFe
  End If

  iRetorno = sistNFe.ConsultarProtocolo(ChaveAcesso)
  
  If Not iRetorno Then
     NFeValidate = "ERRO"
     NFeNumeroProtocolo = ""
     GoTo Caifora
  End If

  cStat = sistNFe.retConsulta.cStat
  NFeMotivo = sistNFe.retConsulta.xMotivo
  If cStat = 100 Or cStat = 101 Or cStat = 110 Or cStat = 150 Then
     NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
     NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
  Else
     NFeDataHora = ""
     NFeNumeroProtocolo = ""
  End If

continuaConsulta:
  msgResultado = "Chave NF-e.: " + ChaveAcesso & vbCrLf
  msgResultado = msgResultado + "Protocolo.: " + NFeNumeroProtocolo & vbCrLf
  msgResultado = msgResultado + "Recibo.: " + Recibo & vbCrLf
  msgResultado = msgResultado + "Data e Hora.: " + NFeDataHora & vbCrLf
  msgResultado = msgResultado + "Resposta da Fazenda.: " + Str(cStat) + " - " & NFeMotivo
  
  If nroRecibo = 100 Then
     NFeValidate = "NFe AUTORIZADA"
     NFeChaveAcesso = ChaveAcesso
     vsSQL = "UPDATE NotaFiscal SET " & _
             "ChavedeAcesso = '" & ChaveAcesso & "', " & _
             "Enviada = 1, " & _
             "NumeroProtocolo = " & NFeNumeroProtocolo & ", " & _
             "DataHoraProcotolo = '" & NFeDataHora & "' " & _
             "WHERE CodigoNota = " & vsNumeroNota
     vgDb.Execute vsSQL
  ElseIf nroRecibo = 101 Then
     NFeValidate = "NFe CANCELADA"
     NFeChaveAcesso = ChaveAcesso
  ElseIf nroRecibo = 110 Then
     NFeValidate = "NFe DENEGADA"
     NFeChaveAcesso = ChaveAcesso
     vsSQL = "UPDATE NotaFiscal SET " & _
             "Denegada = 1, " & _
             "NumeroProtocolo = " & NFeNumeroProtocolo & ", " & _
             "DataHoraProcotolo = '" & NFeDataHora & "' " & _
             "WHERE CodigoNota = " & vsNumeroNota
     vgDb.Execute vsSQL
  Else
     msgResultado = NFeMotivo
     NFeChaveAcesso = "0"
  End If
   
Caifora:
  MsgBox msgResultado, vbInformation + vbOKOnly, NFeValidate
  Set sistNFe = Nothing
  Screen.MousePointer = vbDefault
End Sub

Public Sub ConsultaReciboNFCe(Recibo As Variant, ChaveAcesso As String, Optional FormatoEmissao As String, Optional MostraMsg As Boolean = True)
Dim i As Integer
Dim sistNFe As snfe.Util
Set sistNFe = New snfe.Util

  Screen.MousePointer = vbHourglass
   
  iRetorno = ConfiguraDLLNFeNFCe(65, FormatoEmissao, sistNFe)
  
  i = 0
  dirXML = SQLExecutaRetorno("SELECT DiretorioXML from empresa", "DiretorioXML", "")
  If Vazio(dirXML) Then Exit Sub
  dirXML = IIf(Right(dirXML, 1) = "\", dirXML, dirXML & "\")
  
buscaNFe:
  iRetorno = sistNFe.ConsultarReciboDeEnvio(Recibo)
   
  If Not iRetorno Then
     NFeValidate = "ERRO"
     NFeNumeroProtocolo = ""
     GoTo Caifora
  End If
   
  cStat = sistNFe.retConsRec.cStat
  NFeMotivo = sistNFe.retConsRec.xMotivo
  
  If cStat = 105 Or cStat = 217 Then
     i = i + 1
     If i > 5 And cStat = 105 Then
        msgResultado = "A Nota Fiscal ficou em PROCESSAMENTO." & vbNewLine & "Efetue a consulta do Recibo daqui 5 minutos novamente."
        NFeValidate = "NFe/NFCe PROCESSAMENTO"
        GoTo Caifora
     End If
     SleepComDoEvents 10000
     GoTo buscaNFe
  ElseIf cStat = 106 Then
     msgResultado = Str$(cStat) + " - " + NFeMotivo
     NFeChaveAcesso = ChaveAcesso
     NFeValidate = "NFe/NFCe NÃO LOCALIZADA"
     iRetorno = sistNFe.ConsultarProtocolo(ChaveAcesso)
    
     If Not iRetorno Then
        NFeValidate = "ERRO"
        NFeNumeroProtocolo = ""
        GoTo Caifora
     End If
     cStat = sistNFe.retConsulta.cStat
     NFeMotivo = sistNFe.retConsulta.xMotivo
     If cStat = 613 Then
        NFeChaveAcesso = Mid(NFeMotivo, InStr(NFeMotivo, "Numerico da NF-e [") + 18, 44)
        iRetorno = sistNFe.ConsultarProtocolo(NFeChaveAcesso)
        cStat = sistNFe.retConsulta.cStat
        NFeMotivo = sistNFe.retConsulta.xMotivo
        
        If cStat = 100 Or cStat = 101 Or cStat = 110 Or cStat = 150 Then
           NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
           NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
           ChaveAcesso = sistNFe.retConsulta.protNFe.infProt.chNFe
           GoTo continuaConsulta
        Else
           GoTo Caifora
        End If
     Else
        GoTo Caifora
     End If
  ElseIf cStat = 239 Then
     msgResultado = Str$(cStat) + " - " + NFeMotivo
     NFeChaveAcesso = ChaveAcesso
     NFeValidate = "NFe/NFCe COM PROBLEMAS"
     GoTo Caifora
  End If
  NFeNumeroProtocolo = sistNFe.retConsRec.protNFe.infProt.nProt
  NFeDataHora = sistNFe.retConsRec.protNFe.infProt.ProxyDhRecbto
  nroRecibo = sistNFe.retConsRec.protNFe.infProt.cStat
  nfeRetorno = sistNFe.retConsRec.protNFe.infProt.xMotivo
  NFeValidate = sistNFe.retConsRec.protNFe.infProt.chNFe
  
  If ChaveAcesso = "" Then ChaveAcesso = NFeValidate

  If InStr(NFeMotivo, "Erro") > 0 Or (InStr(NFeMotivo, "Rejeição") > 0 Or InStr(NFeMotivo, "Rejeicao") > 0) Then iRetorno = 1

  If nroRecibo = 204 Or nroRecibo = 539 Then
     ChaveAcesso = Mid(nfeRetorno, InStr(nfeRetorno, "chNFe:") + 6, 44)
     nroRecibo = Mid(nfeRetorno, InStr(nfeRetorno, "nRec:") + 5)
     nroRecibo = Left(nroRecibo, Len(nroRecibo) - 1)
     Recibo = Left(Recibo, 15 - Len(nroRecibo)) + nroRecibo
     vsSQL = "UPDATE NotaFiscal SET " & _
             "ChavedeAcesso = '" & ChaveAcesso & "', " & _
             "NumeroRecibo = " & Recibo & " " & _
             "WHERE CodigoNota = " & vsNumeroNota
     vgDb.Execute vsSQL
     GoTo buscaNFe
  ElseIf nroRecibo <> 100 And nroRecibo <> 301 Then
     msgResultado = nroRecibo + " - " + nfeRetorno
     NFeValidate = "ERRO"
     GoTo Caifora
  ElseIf nroRecibo = 105 Then
     GoTo buscaNFe
  End If

  iRetorno = sistNFe.ConsultarProtocolo(ChaveAcesso)
  
  If Not iRetorno Then
     NFeValidate = "ERRO"
     NFeNumeroProtocolo = ""
     GoTo Caifora
  End If

  cStat = sistNFe.retConsulta.cStat
  NFeMotivo = sistNFe.retConsulta.xMotivo
  If cStat = 100 Or cStat = 101 Or cStat = 110 Or cStat = 150 Then
     NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
     NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
  Else
     NFeDataHora = ""
     NFeNumeroProtocolo = ""
  End If

continuaConsulta:
  msgResultado = "Chave NF-e.: " + ChaveAcesso & vbCrLf
  msgResultado = msgResultado + "Protocolo.: " + NFeNumeroProtocolo & vbCrLf
  msgResultado = msgResultado + "Recibo.: " + Recibo & vbCrLf
  msgResultado = msgResultado + "Data e Hora.: " + NFeDataHora & vbCrLf
  msgResultado = msgResultado + "Resposta da Fazenda.: " + Str$(cStat) + " - " & NFeMotivo
  If nroRecibo = 100 Then
     NFeValidate = "NFe AUTORIZADA"
     NFeChaveAcesso = ChaveAcesso
     vsSQL = "UPDATE NotaFiscal SET " & _
             "ChavedeAcesso = '" & ChaveAcesso & "', " & _
             "Enviada = 1, " & _
             "NumeroProtocolo = " & NFeNumeroProtocolo & ", " & _
             "DataHoraProcotolo = '" & NFeDataHora & "' " & _
             "WHERE CodigoNota = " & vsNumeroNota
     vgDb.Execute vsSQL
  ElseIf nroRecibo = 101 Then
     NFeValidate = "NFe CANCELADA"
     NFeChaveAcesso = ChaveAcesso
  ElseIf nroRecibo = 110 Then
     NFeValidate = "NFe DENEGADA"
     NFeChaveAcesso = ChaveAcesso
     vsSQL = "UPDATE NotaFiscal SET " & _
             "Denegada = 1, " & _
             "NumeroProtocolo = " & NFeNumeroProtocolo & ", " & _
             "DataHoraProcotolo = '" & NFeDataHora & "' " & _
             "WHERE CodigoNota = " & vsNumeroNota
     vgDb.Execute vsSQL
  Else
     msgResultado = NFeMotivo
     NFeChaveAcesso = "0"
  End If
   
Caifora:
  MsgBox msgResultado, vbInformation + vbOKOnly, NFeValidate
  Set sistNFe = Nothing
  Screen.MousePointer = vbDefault
End Sub

Public Sub consultaNFe(ChaveAcesso As Variant, Optional NaoMostraMSG As Boolean) 'Sub que faz a consulta da NFe na Receita adaptada para nfe 3.1 ass 668

   On Error GoTo deuErro

   Screen.MousePointer = vbHourglass

   Dim sistNFe As snfe.Util
   Set sistNFe = New snfe.Util
   
   iRetorno = ConfiguraDLLNFeNFCe(55, "1", sistNFe)

   iRetorno = sistNFe.ConsultarProtocolo(ChaveAcesso)
   
   cStat = sistNFe.retConsulta.cStat
   NFeMotivo = sistNFe.retConsulta.xMotivo
   If cStat = 100 Or cStat = 101 Or cStat = 110 Or cStat = 150 Then
      NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
      NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
   Else
      NFeDataHora = ""
      NFeNumeroProtocolo = ""
   End If

   NFeChaveAcesso = ChaveAcesso
   msgResultado = "Chave NF-e.: " & ChaveAcesso & vbCrLf
   msgResultado = msgResultado + "Protocolo.: " & NFeNumeroProtocolo & vbCrLf
   msgResultado = msgResultado + "Data e Hora.: " & NFeDataHora & vbCrLf
   msgResultado = msgResultado + "Resposta da Fazenda.: " + Str$(cStat) & " - " & NFeMotivo
   
   If cStat = 100 Then
      NFeValidate = "NFe AUTORIZADA"
   ElseIf cStat = 101 Then
      NFeValidate = "NFe CANCELADA"
   ElseIf cStat = 110 Then
      NFeValidate = "NFe DENEGADA"
   Else
      msgResultado = NFeMotivo
   End If

   If Not NaoMostraMSG Then MsgBox msgResultado, vbInformation + vbOKOnly, NFeValidate

   GoTo Caifora
   
deuErro:
   MsgBox Err.Description, vbCritical + vbOKOnly, "ERRO"
   Err.Clear
   cStat = 0
   NFeNumeroProtocolo = ""
   NFeDataHora = ""
   NFeMotivo = ""
   msgResultado = ""
   NFeValidate = ""

Caifora:
   Set sistNFe = Nothing
   Screen.MousePointer = vbDefault
End Sub

Public Sub consultaNFCe(ChaveAcesso As Variant, Optional NaoMostraMSG As Boolean) 'Sub que faz a consulta da NFe na Receita adaptada para nfe 3.1 ass 668

   On Error GoTo deuErro

   Screen.MousePointer = vbHourglass

   Dim sistNFe As snfe.Util
   Set sistNFe = New snfe.Util
   
    'Dim vCHAVE As String
    'vCHAVE = r!NFCeChaveAcesso
    If ChaveAcesso = Empty Then GoTo Caifora
   
   iRetorno = ConfiguraDLLNFeNFCe(65, "1", sistNFe)

   iRetorno = sistNFe.ConsultarProtocolo(ChaveAcesso)
   
   cStat = sistNFe.retConsulta.cStat
   NFeMotivo = sistNFe.retConsulta.xMotivo
   
   Dim vStatusMotivo As Boolean
   vStatusMotivo = InStr(12, NFeMotivo, "indisponivel")
   
   If cStat = 100 Or cStat = 101 Or cStat = 110 Or cStat = 150 Then
      If vStatusMotivo = False Then
        NFeDataHora = sistNFe.retConsulta.protNFe.infProt.ProxyDhRecbto
        NFeNumeroProtocolo = sistNFe.retConsulta.protNFe.infProt.nProt
      Else
        NFeDataHora = ""
        NFeNumeroProtocolo = "0"
      End If
   Else
      NFeDataHora = ""
      NFeNumeroProtocolo = ""
   End If
   
   msgResultado = "Chave NF-e.: " & ChaveAcesso & vbCrLf
   msgResultado = msgResultado + "Protocolo.: " & NFeNumeroProtocolo & vbCrLf
   msgResultado = msgResultado + "Data e Hora.: " & NFeDataHora & vbCrLf
   msgResultado = msgResultado + "Resposta da Fazenda.: " + Str$(cStat) & " - " & NFeMotivo
   
   If cStat = 100 Then
      NFeValidate = "NFe AUTORIZADA"
   ElseIf cStat = 101 Then
      NFeValidate = "NFe CANCELADA"
   ElseIf cStat = 110 Then
      NFeValidate = "NFe DENEGADA"
   Else
      msgResultado = NFeMotivo
   End If

   If Not NaoMostraMSG Then MsgBox msgResultado, vbInformation + vbOKOnly, NFeValidate

   GoTo Caifora
   
deuErro:
   MsgBox Err.Description, vbCritical + vbOKOnly, "ERRO"
   Err.Clear
   cStat = 0
   NFeNumeroProtocolo = ""
   NFeDataHora = ""
   NFeMotivo = ""
   msgResultado = ""
   NFeValidate = ""

Caifora:
   Set sistNFe = Nothing
   Screen.MousePointer = vbDefault
End Sub

Public Sub ConsultaStatus(Optional ModeloNF As Integer = 55, Optional Silencioso As Boolean = False)  'Sub que consulta o Status do Serviço da Receita
Dim sistNFe As snfe.Util
Dim iRetornoLocal As Long   'NAO usar a global iRetorno aqui - SugerirContingenciaSeSefazCaida chama essa Sub logo apos TransmitirNFCe falhar, e sobrescrever a global fazia o chamador ler sucesso errado
   
   On Error GoTo deuErro
   
   Set sistNFe = New snfe.Util

   Screen.MousePointer = vbHourglass
   
   iRetornoLocal = ConfiguraDLLNFeNFCe(ModeloNF, "1", sistNFe)

   sistNFe.exibirAvisos = False

   'NFe
   If ModeloNF = 55 Then
      iRetornoLocal = sistNFe.ConsultarStatusServico
      NFeResposta = CStr(sistNFe.retStatusWS.cStat) + " - " + sistNFe.retStatusWS.xMotivo
    End If
   'NFCe
   If ModeloNF = 65 Then
      iRetornoLocal = sistNFe.ConsultarStatusServico
      NFeResposta = CStr(sistNFe.retStatusWS.cStat) + " - " + sistNFe.retStatusWS.xMotivo
   End If

   If Not Silencioso Then MsgBox "CONSULTA DE STATUS DO WS" & vbNewLine & vbNewLine & NFeResposta, vbInformation + vbOKOnly

   Set sistNFe = Nothing

   Screen.MousePointer = vbDefault
   
   Exit Sub
   
deuErro:   'estava desabilitado, habilitei no dia que fui testar o açougue uniao
   If Not Silencioso Then MsgBox Err.Description, vbCritical
   Err.Clear
   Set sistNFe = Nothing

   Screen.MousePointer = vbDefault
End Sub

Public Function TransmitirCCe(ChaveAcesso As Variant, DATA As Variant, nProtocolo As Variant, SeqCorrecao As Variant, textoCorrecao As Variant) As Boolean  'Função para envio da carta de correção da NFe
Dim IdLote As Long, dhEvento As String, CNPJ As String
Dim dirXML As String
Dim sistNFe As snfe.Util
Set sistNFe = New snfe.Util

  Screen.MousePointer = vbHourglass
  
  IdLote = Int(Rnd(918274 * 999) * 1000)
  dhEvento = Format$(Date, "yyyy-mm-dd") & "T" & Format(Now, "hh:mm:ss") & UTC
  CNPJ = SQLExecutaRetorno("SELECT CNPJ FROM Empresa", "CNPJ", "")
  
  iRetorno = ConfiguraDLLNFeNFCe(55, "1", sistNFe)
  
  iRetorno = sistNFe.CartaCorrecao(CNPJ, IdLote, SeqCorrecao, ChaveAcesso, textoCorrecao, xCaminhoXML)
     
  If Not iRetorno Then
     NFeNumeroProtocolo = ""
     GoTo Caifora
  End If
   
   cStat = sistNFe.retEnvEvento.cStat
   NFeMotivo = sistNFe.retEnvEvento.xMotivo
   If cStat = 128 Then
     cStat2 = sistNFe.retEnvEvento.retEvento.infEvento.cStat
     NFeValidate = sistNFe.retEnvEvento.retEvento.infEvento.xMotivo
     NFeNumeroProtocolo = sistNFe.retEnvEvento.retEvento.infEvento.nProt
     NFeDataHora = sistNFe.retEnvEvento.retEvento.infEvento.dhRegEvento
   Else
     cStat2 = 0
     NFeValidate = ""
     NFeNumeroProtocolo = ""
     NFeDataHora = ""
   End If
   
   If cStat2 = 135 Or cStat2 = 155 Then
      GoTo continua
   Else
      MsgBox CStr(cStat2) & " - " & NFeValidate, vbInformation
      GoTo Caifora
   End If
   
continua:
   msgResultado = "Protocolo.: " + NFeNumeroProtocolo & vbCrLf
   msgResultado = msgResultado + "Data/Hora: " & NFeDataHora & vbCrLf
   msgResultado = msgResultado + "Resposta da Fazenda.: " + Str(cStat) & " - " & NFeMotivo
   
   MsgBox msgResultado, vbInformation + vbOKOnly, "ENVIO CCe"
  
   Screen.MousePointer = vbDefault
   Set sistNFe = Nothing
   TransmitirCCe = True
   Exit Function

Caifora:
   Set sistNFe = Nothing
 
   Screen.MousePointer = vbDefault
   TransmitirCCe = False
End Function

'Fornecedor!CNPJCPF, ChaveAcesso, DataHora, TipoEvento, Justificativa
Public Function TransmitirManDest(CNPJ As Variant, ChaveAcesso As Variant, DATA As Variant, TipoEvento As Variant, Justificativa As Variant, Optional SemMSG As Boolean = False) As Boolean  'Função para envio da carta de correção da NFe
Dim IdLote As Long, dhEvento As String
Dim dirXML As String
Dim sistNFe As snfe.Util
Set sistNFe = New snfe.Util

  Screen.MousePointer = vbHourglass
  
  IdLote = Int(Rnd(918274 * 999) * 1000)
  dhEvento = Format$(Date, "yyyy-mm-dd") & "T" & Format(Now, "hh:mm:ss") & UTC
  
  iRetorno = ConfiguraDLLNFeNFCe(55, "1", sistNFe)
  
  iRetorno = sistNFe.ManifestacaoDestinatario(TipoEvento, IdLote, CNPJ, ChaveAcesso, dhEvento, Justificativa, 1, NFeResposta, xCaminhoXML)
  
   cStat = sistNFe.retEnvEvento.cStat
   NFeMotivo = sistNFe.retEnvEvento.xMotivo
   If cStat = 128 Then
      cStat2 = sistNFe.retEnvEvento.retEvento.infEvento.cStat
      NFeValidate = sistNFe.retEnvEvento.retEvento.infEvento.xMotivo
      NFeNumeroProtocolo = sistNFe.retEnvEvento.retEvento.infEvento.nProt
      NFeDataHora = sistNFe.retEnvEvento.retEvento.infEvento.dhRegEvento
   Else
     cStat2 = cStat           'lote rejeitado: o motivo vem no retorno do lote
     NFeValidate = NFeMotivo
     NFeNumeroProtocolo = ""
     NFeDataHora = ""
   End If
  
  '135/136 = evento registrado; 573 = o mesmo evento já estava registrado na SEFAZ
  If cStat = 135 Or cStat2 = 135 Or cStat2 = 136 Or cStat2 = 573 Then
     GoTo continua
  Else
     If Not SemMSG Then MsgBox Str(cStat2) & " - " & NFeValidate & vbNewLine & "CHAVE: " & ChaveAcesso, vbInformation, "ERRO"
     GoTo Caifora
  End If
         
continua:
  msgResultado = "Protocolo.: " + NFeNumeroProtocolo & vbCrLf
  msgResultado = msgResultado + "Data/Hora: " & NFeDataHora & vbCrLf
  msgResultado = msgResultado + "Resposta da Fazenda.: " + Str(cStat2) & " - " & NFeValidate
    
  If Not SemMSG Then MsgBox msgResultado, vbInformation + vbOKOnly, "Envio Manifestação do Destinatário"
  
  Screen.MousePointer = vbDefault
  Set sistNFe = Nothing
  TransmitirManDest = True
  Exit Function

Caifora:
  Set sistNFe = Nothing
 
  Screen.MousePointer = vbDefault
  TransmitirManDest = False
End Function

Public Function TransmitirConsultaNFDestinada(ultNSU As Variant) As Boolean
Dim iCont As Integer, qtRegistro As Long, i As Long
Dim sistNFe As snfe.Util
Set sistNFe = New snfe.Util
Dim OBJDocumento As New MSXML2.DOMDocument30
Dim xChaveNF As String, xCNPJ As String, xNomeFornecedor As String, xDataEmissao As String, xValorNF As String, xSituacaoNF As String

  Screen.MousePointer = vbHourglass
  
  On Error GoTo deuErro
  
  iRetorno = ConfiguraDLLNFeNFCe(55, "1", sistNFe)
  
  iCont = 0
  nfeRetorno = ""
  
ConsultaNovamente:
  iRetorno = sistNFe.DistribuicaoDFe(LPad(ultNSU, 15, "0"), cStat, qtRegistro, retXML, msgRetWS)
  
  If Not iRetorno Then GoTo Caifora
  cStat = sistNFe.retDistDFeInt.cStat
  NFeMotivo = sistNFe.retDistDFeInt.xMotivo
  NFeDataHora = sistNFe.retDistDFeInt.dhResp
  retindCont = 0   'sistNFe.retDistDFeInt.maxNSU
  retultNSU = sistNFe.retDistDFeInt.ultNSU
  
  If cStat = 215 Then
     MsgBox NFeMotivo, vbInformation, "Consulta NF Destinada"
     GoTo Caifora
  ElseIf cStat = 656 Then
     MsgBox CLng(cStat) & " - " & NFeMotivo, vbExclamation, "Consulta NF Destinada"
     GoTo Caifora
  ElseIf cStat = 137 And iCont = 0 Then
     retindCont = 1
     If ultNSU = sistNFe.retDistDFeInt.maxNSU Then
        MsgBox CLng(cStat) & " - " & NFeMotivo, vbExclamation, "Consulta NF Destinada"
        GoTo Caifora
     End If
     ultNSU = sistNFe.retDistDFeInt.maxNSU
     iCont = 1
     GoTo ConsultaNovamente
  End If
  
  cStat2 = qtRegistro
  retornoTipo = sistNFe.retornoTipo
  retornoNSU = sistNFe.retornoNSU
  retornodhEmi = sistNFe.retornodhEmi
  retornocSitConf = sistNFe.retornocSitConf
  retornochNFe = sistNFe.retornochNFe
  retornoCNPJ = sistNFe.retornoCNPJ
  retornocSitNFe = sistNFe.retornocSitNFe
  retornodhRecbto = sistNFe.retornodhRecbto
  retornodigVal = sistNFe.retornodigVal
  retornoIE = sistNFe.retornoIE
  retornotpNF = sistNFe.retornotpNF
  retornovNF = sistNFe.retornovNF
  retornoxNome = sistNFe.retornoxNome

  'MsgBox NFeMotivo, vbInformation + vbOKOnly, "Consulta NF Destinada"
   
  If Vazio(msgRetWS) Then GoTo Caifora
  
  Screen.MousePointer = vbDefault
  Set sistNFe = Nothing
  Set OBJDocumento = Nothing
  TransmitirConsultaNFDestinada = True
  Exit Function

Caifora:
  Set sistNFe = Nothing
 
  Screen.MousePointer = vbDefault
  TransmitirConsultaNFDestinada = False
  Exit Function
  
deuErro:
  MsgBox Err.Description, vbInformation + vbOKOnly, "ERRO"
  Err.Clear
  Set sistNFe = Nothing
  Screen.MousePointer = vbDefault
  TransmitirConsultaNFDestinada = False
  
End Function



'Retorna fórmula direta campo CHAVEDEACESSO, tabela NOTAFISCAL
Public Sub GeraChavedeAcesso(NumeroNota As Variant, SerieNF As Variant, DataEmissao As Variant)
Dim sistNFe As snfe.Util
    Set sistNFe = New snfe.Util

    NFecNF = sistNFe.GetHashCode  'Deve retornar um número

    Set sistNFe = Nothing
End Sub

'Gera o CodigoNota para ser usado na Chave de Acesso
Public Function GeraCodigoNota() As Double
Dim sistNFe As snfe.Util
    Set sistNFe = New snfe.Util

    GeraCodigoNota = sistNFe.GetHashCode  'Deve retornar um número

    Set sistNFe = Nothing
End Function

'Converte a string para codificação UTF-8
'Este processo evita problemas de leitura via browser e principalmente no visualizador da RFB
Private Function UTF8_Encode(ByVal sStr As String)
    Dim l As Long, lChar As Integer, sUtf8 As String
    For l = 1 To Len(sStr)
        lChar = AscW(Mid(sStr, l, 1))
        If lChar < 128 Then
            sUtf8 = sUtf8 + Mid(sStr, l, 1)
        ElseIf ((lChar > 127) And (lChar < 2048)) Then
            sUtf8 = sUtf8 + Chr(((lChar \ 64) Or 192))
            sUtf8 = sUtf8 + Chr(((lChar And 63) Or 128))
        Else
            sUtf8 = sUtf8 + Chr(((lChar \ 144) Or 234))
            sUtf8 = sUtf8 + Chr((((lChar \ 64) And 63) Or 128))
            sUtf8 = sUtf8 + Chr(((lChar And 63) Or 128))
        End If
    Next l
    UTF8_Encode = sUtf8
End Function

Public Function TrataErroValidacao(ByVal mensagemErro As String, Optional ByVal IdNota As Variant = 0) As String
'Extrai cada "elemento 'http://.../nfe:CAMPO' e invalido - O valor 'VALOR' ..." da mensagem
'tecnica (formato XSD .NET) e monta um resumo curto por campo, ao inves do dump tecnico
'inteiro. Se nao conseguir reconhecer nenhum campo, cai no fallback com a mensagem crua.
Dim MsgFinal As String
Dim sLista As String
Dim iPos As Long, iPosNfe As Long, iPosFimCampo As Long, iPosVal As Long, iPosFimVal As Long
Dim sCampo As String, sValor As String, sLinha As String
Dim nAchados As Integer
Dim sJaListado As String

nAchados = 0
sLista = ""
iPos = 1
Do
    iPosNfe = InStr(iPos, mensagemErro, "nfe:")
    If iPosNfe = 0 Then Exit Do
    iPosFimCampo = InStr(iPosNfe, mensagemErro, "'")
    If iPosFimCampo = 0 Then Exit Do
    sCampo = Mid(mensagemErro, iPosNfe + 4, iPosFimCampo - (iPosNfe + 4))

    iPosVal = InStr(iPosFimCampo, mensagemErro, "O valor '")
    sValor = ""
    If iPosVal > 0 Then
        iPosVal = iPosVal + 9
        iPosFimVal = InStr(iPosVal, mensagemErro, "'")
        If iPosFimVal > 0 Then sValor = Mid(mensagemErro, iPosVal, iPosFimVal - iPosVal)
    End If

    sLinha = MontarDicaCampoInvalido(sCampo, sValor, IdNota)
    If InStr(sLista, sLinha) = 0 Then
        sLista = sLista & sLinha & vbCrLf
        nAchados = nAchados + 1
    End If

    iPos = iPosFimCampo + 1
Loop

If nAchados = 0 Then
    TrataErroValidacao = "Erro na validação da NF-e." & vbCrLf & _
                          "Detalhes técnicos: " & mensagemErro
Else
    MsgFinal = "Erro na validação da NF-e - verifique o(s) campo(s) abaixo:" & vbCrLf & vbCrLf & sLista
    TrataErroValidacao = MsgFinal
End If

End Function

Private Function MontarDicaCampoInvalido(ByVal sCampo As String, ByVal sValor As String, Optional ByVal IdNota As Variant = 0) As String
Dim sDica As String
Dim sColuna As String
Select Case sCampo
    Case "CFOP"
        sDica = "· CFOP inválido (valor informado: " & sValor & "). Verifique se o CFOP está correto e permitido para esta operação."
        sColuna = "CFOP"
    Case "cEAN", "cEANTrib"
        sDica = "· EAN inválido (valor informado: " & sValor & "). Deve ter 8, 12, 13 ou 14 dígitos válidos, ou usar 'SEM GTIN' se o produto não tiver código de barras."
        sColuna = "CodBarras"
    Case "NCM"
        sDica = "· NCM inválido (valor informado: " & sValor & "). Deve ter 8 dígitos."
        sColuna = "CodNcm"
    Case "CEST"
        sDica = "· CEST inválido (valor informado: " & sValor & ")."
    Case "CST", "CSOSN", "orig"
        sDica = "· CST/CSOSN do ICMS inválido (valor informado: " & sValor & ")."
    Case Else
        sDica = "· Campo '" & sCampo & "' inválido (valor informado: " & sValor & ")."
End Select

If sColuna <> "" And Val(IdNota) <> 0 And sValor <> "" Then
    Dim sProdutos As String
    sProdutos = BuscarProdutosPorValorInvalido(Val(IdNota), sColuna, sValor)
    If sProdutos <> "" Then sDica = sDica & vbCrLf & "  Produto(s): " & sProdutos
End If

MontarDicaCampoInvalido = sDica
End Function

Private Function BuscarProdutosPorValorInvalido(ByVal vIdNFProd As Long, ByVal sColuna As String, ByVal sValor As String) As String
'Localiza qual(is) item(ns) da NFCe tem o valor invalido citado no erro de validacao,
'pra mostrar a descricao do produto junto com a mensagem (evita ter que caca-lo manualmente)
Dim rBusca As ADODB.Recordset
Dim sResultado As String
Dim sSQLBusca As String
sSQLBusca = "SELECT DescricaoProduto FROM TbNFCe_Itens WHERE IdNFProd = " & vIdNFProd & " AND " & sColuna & " = '" & Replace(sValor, "'", "''") & "'"
On Error Resume Next
RsOpen rBusca, sSQLBusca
If Not rBusca Is Nothing Then
    If rBusca.State <> 0 Then
        Do While Not rBusca.EOF
            sResultado = sResultado & IIf(sResultado = "", "", "; ") & rBusca!DescricaoProduto
            rBusca.MoveNext
        Loop
        rBusca.Close
    End If
End If
On Error GoTo 0
BuscarProdutosPorValorInvalido = sResultado
End Function

Public Sub SaveKey(hKey As Long, strPath As String)
Dim r
    Dim keyhand&
    r = RegCreateKey(hKey, strPath, keyhand&)
    r = RegCloseKey(keyhand&)
End Sub

Public Function GetString(hKey As Long, strPath As String, strValue As String)
Dim keyhand As Long
Dim DataType As Long
Dim lResult As Long
Dim strBuf As String
Dim lDataBufSize As Long
Dim intZeroPos As Integer
Dim r
Dim lValueType
    r = RegOpenKey(hKey, strPath, keyhand)
    lResult = RegQueryValueEx(keyhand, strValue, 0&, lValueType, ByVal 0&, lDataBufSize)
    If lValueType = REG_SZ Then
        strBuf = String(lDataBufSize, " ")
        lResult = RegQueryValueEx(keyhand, strValue, 0&, 0&, ByVal strBuf, lDataBufSize)
        If lResult = ERROR_SUCCESS Then
            intZeroPos = InStr(strBuf, Chr$(0))
            If intZeroPos > 0 Then
                GetString = Left$(strBuf, intZeroPos - 1)
            Else
                GetString = strBuf
            End If
        End If
    End If
    If GetString = "" Then
    GetString = ""
    End If
End Function

Public Function SaveString(hKey As Long, strPath As String, strValue As String, strData As String)
Dim keyhand As Long
Dim r As Long
    r = RegCreateKey(hKey, strPath, keyhand)
    r = RegSetValueEx(keyhand, strValue, 0, REG_SZ, ByVal strData, Len(strData))
    r = RegCloseKey(keyhand)
    If r = 0 Then
    SaveString = ""
    Else
    SaveString = ""
    End If
End Function

Function GetDWord(ByVal hKey As Long, ByVal strPath As String, ByVal strValueName As String) As Long
Dim lResult As Long
Dim lValueType As Long
Dim LBuf As Long
Dim lDataBufSize As Long
Dim r As Long
Dim keyhand As Long
    r = RegOpenKey(hKey, strPath, keyhand)
    lDataBufSize = 4
    lResult = RegQueryValueEx(keyhand, strValueName, 0&, lValueType, LBuf, lDataBufSize)
    If lResult = ERROR_SUCCESS Then
        If lValueType = REG_DWORD Then
            GetDWord = LBuf
        End If
    End If
    r = RegCloseKey(keyhand)
    If GetDWord = "" Then
    GetDWord = ""
    End If
End Function

Function SaveDword(ByVal hKey As Long, ByVal strPath As String, ByVal strValueName As String, ByVal lData As Long)
Dim lResult As Long
Dim keyhand As Long
Dim r As Long
    r = RegCreateKey(hKey, strPath, keyhand)
    lResult = RegSetValueEx(keyhand, strValueName, 0&, REG_DWORD, lData, 4)
    r = RegCloseKey(keyhand)
    If r = 0 Then
    SaveDword = ""
    Else
    SaveDword = ""
    End If
End Function

Public Function DownloadXML(chaveNFe As String) As Boolean
Dim Parametros As ADODB.Recordset
'instancia o componente
Dim sistNFe As snfe.Util
Set sistNFe = New snfe.Util

    vsSQL = "SELECT * FROM Empresa"
    RsOpen Parametros, vsSQL
    
    dirXML = Parametros!DiretorioXML
    
    iRetorno = ConfiguraDLLNFeNFCe(55, "1", sistNFe)
    
    iRetorno = sistNFe.DownloadXML(chaveNFe, dirXML, NFeResposta, xCaminhoXML)
       
    If Not iRetorno Then GoTo Caifora
   
    DownloadXML = True
    
    Set sistNFe = Nothing
    
    Exit Function
Caifora:
    DownloadXML = False
    xCaminhoXML = ""
    Set sistNFe = Nothing
End Function

'Valor do item arredondado como o PDV/SQL (meio centavo sobe).
'O Round do VB6 arredonda meio centavo para o par (24,465 -> 24,46) e o total difere da soma dos itens.
Private Function ValorItemNFCe(ByVal Qtde As Variant, ByVal Unit As Variant) As Variant
    ValorItemNFCe = Int(CDec(Qtde) * CDec(Unit) * 100 + CDec(1) / 2) / 100
End Function
