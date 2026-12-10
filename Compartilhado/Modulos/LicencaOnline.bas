Attribute VB_Name = "LicencaOnline"
'=============================================================================
' LICENÇA ONLINE - mesmo servidor e mesmas regras do Online Food.
'
' O servidor de licenças emite uma licença assinada (ECDSA P-256). Aqui ela só
' é conferida com a chave pública e guardada em od.Licenca: sem internet, vale
' a última licença guardada. Pagamento pelo Pix ("Pagar agora") libera sozinho.
' Códigos de liberação offline (8 letras) são gerados no painel de licenças.
'
' Usa somente o que já existe no Windows (nada para instalar ou registrar):
'   - MSXML2.ServerXMLHTTP / MSXML2.DOMDocument por CreateObject (sem referência)
'   - bcrypt.dll (SHA-256, HMAC, ECDSA, números aleatórios) - Windows 7 ou mais novo
'
' Usado pelo OnlineCommerce, PDV e Ordem de Serviço (mesma licença para todos).
'=============================================================================
Option Explicit

Private Const URL_PADRAO As String = "https://licencas.onlinecommerce.com.br"
Private Const DIAS_AVISO As Long = 3
'Primeira instalação sem conseguir falar com o servidor: não bloqueia por estes dias.
Private Const DIAS_INSTALACAO As Long = 3
Private Const MAX_ERROS_CODIGO As Long = 5
Private Const SUPORTE As String = "(89) 9 9427-5280"
Public Const LIC_TITULO_RECURSO As String = "Recurso adicional"   'título do aviso de recurso fora do plano

'Chave pública do servidor de licenças (X e Y da curva P-256, em hexadecimal).
Private Const CHAVE_PUBLICA_XY As String = "0B4DB14F451429ACA533D32E7F39A874F838A810AB270A94E6950A494219F0AB" & _
                                           "AB8B7E4A8E18669310C2231454CEDE4FE3D5C3B501ED5D47701EAE09B4C10D5A"
Private Const ALFABETO_CODIGO As String = "0123456789ABCDEFGHJKMNPQRSTVWXYZ"

Public Enum LicEstado
   licLiberada = 0
   licAviso = 1
   licBloqueada = 2
   licSemLicenca = 3
   licCnpjDiferente = 4
End Enum

Private Type LicDados
   Cnpj As String
   Cliente As String
   Plano As String
   Vencimento As Date
   DataBloqueio As Date
   ChaveOffline As String
   Abertas As String          'ex.: "09/2026, 10/2026"
   Parcelas As String         'uma linha "• **Competência:** ..." por mensalidade (tela de bloqueio)
   ValorAberto As Currency
   Itens As String            'projetos + recursos do plano e adicionais, ex.: "|COMMERCE|PDV|WHATSAPP|" ("" = licença sem lista)
End Type

'Resultado da última avaliação (usado pela tela Licenca_Bloqueio e pela barra de status).
Public LicEstadoAtual As LicEstado
Public LicBloqueiaEm As Date
Public LicDiasParaBloqueio As Long
Public LicUltimaMensagem As String
'Segundos que a chamada atual ao servidor já está esperando (a tela mostra enquanto aguarda).
Public LicSegundosEspera As Long
'Detalhe da última falha de comunicação (mostrado junto da mensagem de erro, para o suporte).
Public LicErroHttp As String

Private mDados As LicDados
Private mTemDados As Boolean
Private mEmInstalacao As Boolean
Private mTabelasOk As Boolean
'Login (VerificarLicencaOnline): espera menor e, se o servidor de licenças não respondeu na sincronização, a checagem de
'atualização não tenta de novo (com a VPS fora do ar o login esperava ~1 minuto: 2 chamadas x 30 s + repetição).
Private mLimiteEspera As Long          '0 = 30 s (telas do Pix etc.)
Private mServidorSemResposta As Boolean
Private mErrosCodigo As Long
Private mErrosAte As Date
Private mZapForaDoPlano As Boolean   'última chamada do WhatsApp voltou 403 (recurso fora do plano)

Private Declare Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" (ByRef phAlgorithm As Long, ByVal pszAlgId As Long, ByVal pszImplementation As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptCreateHash Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByRef phHash As Long, ByVal pbHashObject As Long, ByVal cbHashObject As Long, ByVal pbSecret As Long, ByVal cbSecret As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptHashData Lib "bcrypt.dll" (ByVal hHash As Long, ByVal pbInput As Long, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptFinishHash Lib "bcrypt.dll" (ByVal hHash As Long, ByVal pbOutput As Long, ByVal cbOutput As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptDestroyHash Lib "bcrypt.dll" (ByVal hHash As Long) As Long
Private Declare Function BCryptImportKeyPair Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByVal hImportKey As Long, ByVal pszBlobType As Long, ByRef phKey As Long, ByVal pbInput As Long, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptVerifySignature Lib "bcrypt.dll" (ByVal hKey As Long, ByVal pPaddingInfo As Long, ByVal pbHash As Long, ByVal cbHash As Long, ByVal pbSignature As Long, ByVal cbSignature As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptDestroyKey Lib "bcrypt.dll" (ByVal hKey As Long) As Long
Private Declare Function BCryptGenRandom Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByVal pbBuffer As Long, ByVal cbBuffer As Long, ByVal dwFlags As Long) As Long
Private Declare Sub LicSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
Private Declare Function LicMultiByteToWideChar Lib "kernel32" Alias "MultiByteToWideChar" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long

'Atualização automática: abrir o Atualizador.exe pedindo administrador e informar o processo que ele deve esperar fechar.
Private Declare Function AtuShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, _
   ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Private Declare Function AtuGetCurrentProcessId Lib "kernel32" Alias "GetCurrentProcessId" () As Long

'=============================================================================
' ENTRADA PRINCIPAL - chamar no login. True = pode continuar; False = fechar o sistema.
'=============================================================================
Public Function VerificarLicencaOnline(Optional ByVal CodUsuario As Long = 0) As Boolean
   On Error GoTo Falha
   Dim msg As String

   VerificarLicencaOnline = True
   mServidorSemResposta = False
   mLimiteEspera = 10           'no login o servidor responde em menos de 1 s; 10 s já é folga
   If Not LicGarantirTabelas() Then mLimiteEspera = 0: Exit Function

   LicSincronizar msg
   mLimiteEspera = 0            'telas de aviso/bloqueio/Pix: espera normal
   Select Case LicAvaliar()
      Case licLiberada
         'Dia do vencimento: pergunta se quer pagar já (só nesse dia).
         LicAvisarVenceHoje CodUsuario
      Case licAviso
         LicMostrarTela True, CodUsuario
      Case Else
         VerificarLicencaOnline = LicMostrarTela(False, CodUsuario)
   End Select

   'Atualização automática (só com a licença liberada). True = o atualizador foi aberto (ou a obrigatória foi
   'recusada): o sistema fecha.
   If VerificarLicencaOnline Then
      mLimiteEspera = 10
      If AtuVerificarAtualizacao(False) Then VerificarLicencaOnline = False
   End If
   mLimiteEspera = 0
   Exit Function

Falha:
   mLimiteEspera = 0
   'Erro inesperado aqui nunca trava o cliente.
   Debug.Print "VerificarLicencaOnline: " & Err.Number & " " & Err.Description
   VerificarLicencaOnline = True
End Function

'Mensalidade vencendo hoje (e ainda em aberto): pergunta uma vez se quer pagar agora pelo Pix.
'SIM abre o QR Code; NÃO segue o login e não pergunta mais neste dia (vale para todos os computadores).
'Os avisos de bloqueio dos dias seguintes continuam iguais.
Private Sub LicAvisarVenceHoje(ByVal CodUsuario As Long)
   On Error GoTo Falha
   Dim hoje As String

   If Not mTemDados Then Exit Sub
   If Len(mDados.Abertas) = 0 Then Exit Sub
   If DateValue(mDados.Vencimento) <> Date Then Exit Sub
   hoje = Format$(Date, "yyyymmdd")
   If LicConfig("LicencaAvisoVencimentoNao") = hoje Then Exit Sub

   If MsgBox("A sua mensalidade " & mDados.Abertas & " (R$ " & Format$(mDados.ValorAberto, "#,##0.00") & ") vence HOJE." & vbCrLf & vbCrLf & _
             "Deseja pagar agora pelo Pix?" & vbCrLf & vbCrLf & _
             "SIM: abre o QR Code para pagar." & vbCrLf & _
             "NÃO: continua usando o sistema normalmente.", _
             vbQuestion + vbYesNo, "Licença do sistema - vence hoje") = vbYes Then
      LicPagarMensalidade CodUsuario, True
   Else
      LicGravarConfig "LicencaAvisoVencimentoNao", hoje
   End If
   Exit Sub
Falha:
   'Aviso não pode atrapalhar o login.
   Debug.Print "LicAvisarVenceHoje: " & Err.Number & " " & Err.Description
End Sub

Private Function LicMostrarTela(ByVal ModoAviso As Boolean, ByVal CodUsuario As Long) As Boolean
   Load Licenca_Bloqueio
   Licenca_Bloqueio.Preparar ModoAviso, CodUsuario
   Licenca_Bloqueio.Show vbModal
   LicMostrarTela = Licenca_Bloqueio.pDesbloqueado
   Unload Licenca_Bloqueio
End Function

'Botão "Licença" do PDV: pagar pelo Pix a mensalidade que ainda vai vencer, antes do bloqueio.
'GerarPix = já abre com o QR Code na tela (aviso do dia do vencimento).
Public Sub LicPagarMensalidade(Optional ByVal CodUsuario As Long = 0, Optional ByVal GerarPix As Boolean = False)
   On Error GoTo Falha
   If Not LicGarantirTabelas() Then Exit Sub
   LicAvaliar
   Load Licenca_Bloqueio
   Licenca_Bloqueio.PrepararPagamento CodUsuario, GerarPix
   Licenca_Bloqueio.Show vbModal
   Unload Licenca_Bloqueio
   Exit Sub
Falha:
   MsgBox "Não foi possível abrir o pagamento da mensalidade: " & Err.Description, vbExclamation, "Licença do sistema"
End Sub

'Mensagem da tela no modo "pagar mensalidade" (sem aviso nem bloqueio). **texto** = negrito (Licenca_Bloqueio.DesenharMensagem).
Public Function LicMensagemPagamento() As String
   Dim s As String
   s = "Antecipe o pagamento do seu plano via Pix a qualquer momento." & vbCrLf & vbCrLf
   If LicBloqueiaEm > 0 Then s = s & "• **Licença atual válida até:** " & Format$(LicBloqueiaEm, "dd/mm/yyyy") & vbCrLf
   'Já vencidas (ainda antes do bloqueio): uma linha por mensalidade.
   If mTemDados And Len(mDados.Parcelas) > 0 Then s = s & mDados.Parcelas & vbCrLf
   If LicBloqueiaEm > 0 Or (mTemDados And Len(mDados.Parcelas) > 0) Then s = s & vbCrLf
   s = s & "**Como pagar:**" & vbCrLf & _
       "1. Clique no botão **PAGAR AGORA (PIX)** abaixo para gerar o QR Code com o valor atualizado." & vbCrLf & vbCrLf & _
       "2. Assim que o pagamento for confirmado, sua licença será renovada automaticamente."
   LicMensagemPagamento = s
End Function

'Texto para a barra de status da tela principal.
Public Function LicTextoStatus() As String
   If LicBloqueiaEm > 0 Then LicTextoStatus = "SUA LICENÇA VENCE EM: " & Format$(LicBloqueiaEm, "dd/mm/yyyy")
End Function

'Mensagem da tela de aviso/bloqueio conforme a última avaliação.
Public Function LicMensagemTela() As String
   Dim s As String
   Select Case LicEstadoAtual
      Case licAviso
         s = "Sua licença será bloqueada em " & LicDiasParaBloqueio & IIf(LicDiasParaBloqueio = 1, " dia", " dias") & _
             " (" & Format$(LicBloqueiaEm, "dd/mm/yyyy") & ")."
         s = s & LicTextoAbertas() & vbCrLf & vbCrLf & _
             "Pague agora pelo Pix (botão PAGAR AGORA): a liberação é automática."
      Case licBloqueada
         '**texto** sai em negrito; linha vazia = espaço entre parágrafos (Licenca_Bloqueio.DesenharMensagem).
         If mTemDados And Len(mDados.Parcelas) > 0 Then
            s = "O sistema foi temporariamente bloqueado devido ao seguinte débito em aberto:" & vbCrLf & vbCrLf & mDados.Parcelas
         Else
            s = "O sistema foi temporariamente bloqueado."
         End If
         s = s & vbCrLf & vbCrLf & _
             "**Para regularizar via Pix:**" & vbCrLf & _
             "Utilize o botão **PAGAR AGORA (PIX)**. O sistema será desbloqueado automaticamente após a confirmação do pagamento." & vbCrLf & vbCrLf & _
             "**Outras formas de pagamento:**" & vbCrLf & _
             "Caso tenha efetuado o pagamento por outro meio, informe o setor financeiro para receber seu código de ativação: **" & SUPORTE & "**."
      Case licCnpjDiferente
         s = "A licença guardada é de outro CNPJ. Confira o CNPJ no cadastro da empresa e clique em VERIFICAR NOVAMENTE." & vbCrLf & _
             "Suporte: " & SUPORTE & "."
      Case licSemLicenca
         s = "Este computador ainda não tem a licença do sistema." & vbCrLf & _
             "Conecte à internet e clique em VERIFICAR NOVAMENTE. Suporte: " & SUPORTE & "."
   End Select
   If Len(LicUltimaMensagem) > 0 And LicEstadoAtual <> licLiberada Then s = s & vbCrLf & vbCrLf & "(" & LicUltimaMensagem & ")"
   LicMensagemTela = s
End Function

Private Function LicTextoAbertas() As String
   If mTemDados And Len(mDados.Abertas) > 0 Then
      LicTextoAbertas = vbCrLf & "Em aberto: " & mDados.Abertas & " - R$ " & Format$(mDados.ValorAberto, "#,##0.00") & "."
   End If
End Function

'=============================================================================
' AVALIAÇÃO (sem rede) - mesmas regras do AvaliadorLicenca do Online Food
'=============================================================================
Public Function LicAvaliar() As LicEstado
   Dim r As ADODB.Recordset
   Dim agora As Date, hoje As Date, bloqueiaEm As Date
   Dim token As String, liberadoAte As Variant, criadoEm As Variant
   Dim estado As LicEstado, relogioAtrasado As Boolean

   LicBloqueiaEm = 0
   LicDiasParaBloqueio = 0
   mEmInstalacao = False

   Set r = dbData.OpenRecordset("SELECT Token, UltimaDataVista, LiberadoAte, AtualizadoEm FROM od.Licenca WHERE Id = 1;")
   agora = Now
   If Not r.EOF Then
      token = "" & r("Token")
      liberadoAte = r("LiberadoAte")
      criadoEm = r("AtualizadoEm")
      'Relógio atrasado não "volta no tempo": usa a maior data/hora já vista.
      If Not IsNull(r("UltimaDataVista")) Then
         If r("UltimaDataVista") > agora Then
            agora = r("UltimaDataVista")
            relogioAtrasado = True
         End If
      End If
   Else
      liberadoAte = Null
      criadoEm = Null
   End If
   r.Close
   Set r = Nothing
   If Not relogioAtrasado Then
      dbData.Execute "UPDATE od.Licenca SET UltimaDataVista = '" & LicSqlData(agora) & "' WHERE Id = 1;"
   End If

   hoje = DateValue(agora)
   mTemDados = LicLerToken(token, mDados)

   If Not mTemDados Then
      estado = licSemLicenca
      'Acabou de instalar e ainda não conseguiu falar com o servidor: alguns dias de tolerância.
      If estado = licSemLicenca And Len(token) = 0 And Not IsNull(criadoEm) Then
         If agora < DateAdd("d", DIAS_INSTALACAO, criadoEm) Then
            estado = licLiberada
            mEmInstalacao = True
         End If
      End If
   ElseIf mDados.Cnpj <> LicCnpjEmpresa() Then
      estado = licCnpjDiferente
   Else
      bloqueiaEm = mDados.DataBloqueio
      If Not IsNull(liberadoAte) Then
         If liberadoAte > bloqueiaEm Then bloqueiaEm = liberadoAte
      End If
      LicBloqueiaEm = bloqueiaEm
      If agora >= bloqueiaEm Then
         'Bloqueio fixo na data, inclusive em sábado, domingo e feriado (o Pix libera na hora).
         estado = licBloqueada
      Else
         LicDiasParaBloqueio = DateValue(bloqueiaEm) - hoje
         If LicDiasParaBloqueio >= 1 And LicDiasParaBloqueio <= DIAS_AVISO Then
            estado = licAviso
         Else
            estado = licLiberada
         End If
      End If
   End If

   LicEstadoAtual = estado
   LicAvaliar = estado
End Function

'=============================================================================
' SERVIDOR DE LICENÇAS
'=============================================================================
'Busca a licença atual no servidor e guarda. Na primeira vez, envia o pré-cadastro da empresa.
Public Function LicSincronizar(ByRef Msg As String) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, st As Long, resp As String

   Msg = ""
   If Not LicConexao(cnpj, chave, base, Msg) Then GoTo Fim

   If Not LicHttp("GET", base & "/token", "", chave, st, resp) Then
      Msg = LicSemConexao(): GoTo Fim
   End If
   If st = 401 Then
      'Chave ainda desconhecida no servidor: envia o pré-cadastro e tenta de novo.
      If Not LicEnviarPreCadastro(base, chave, Msg) Then GoTo Fim
      If Not LicHttp("GET", base & "/token", "", chave, st, resp) Then
         Msg = LicSemConexao(): GoTo Fim
      End If
   End If
   If st = 202 Or st = 401 Then
      Msg = "Instalação aguardando liberação do suporte.": GoTo Fim
   End If
   If st <> 200 Then
      Msg = "O servidor de licenças não respondeu (" & st & ").": GoTo Fim
   End If

   LicSincronizar = LicInstalarToken(resp, Msg)
   If LicSincronizar Then dbData.Execute "UPDATE od.Licenca SET UltimaVerificacao = GETDATE() WHERE Id = 1;"
Fim:
   LicUltimaMensagem = IIf(LicSincronizar, "", Msg)
   Exit Function
Falha:
   Msg = "Falha ao consultar a licença: " & Err.Description
   Resume Fim
End Function

' Regime tributário da empresa para o painel de licenças: MEI, SIMPLES, PRESUMIDO, REAL ou ARBITRADO ("" = não cadastrado).
' CRT 4 = MEI; 1/2 = Simples Nacional; 3 = Regime Normal, detalhado pelo RegimeTributario (3 Presumido, 4 Real, 5 Arbitrado).
Private Function LicRegimeEmpresa() As String
   Dim r As ADODB.Recordset
   On Error GoTo Falha
   Set r = dbData.OpenRecordset("SELECT TOP 1 CRT, RegimeTributario FROM empresa;")
   If Not r.EOF Then
      Select Case Val("" & r("CRT"))
         Case 4: LicRegimeEmpresa = "MEI"
         Case 1, 2: LicRegimeEmpresa = "SIMPLES"
         Case 3
            Select Case Val("" & r("RegimeTributario"))
               Case 4: LicRegimeEmpresa = "REAL"
               Case 5: LicRegimeEmpresa = "ARBITRADO"
               Case Else: LicRegimeEmpresa = "PRESUMIDO"
            End Select
      End Select
   End If
   r.Close
   Set r = Nothing
   Exit Function
Falha:
   LicRegimeEmpresa = ""
End Function

Private Function LicEnviarPreCadastro(ByVal Base As String, ByVal Chave As String, ByRef Msg As String) As Boolean
   Dim r As ADODB.Recordset, corpo As String, st As Long, resp As String

   Set r = dbData.OpenRecordset("SELECT TOP 1 FANTASIA, RAZAO, CELULAR, EMAIL, CIDADE, ESTADO FROM empresa;")
   If r.EOF Then
      Msg = "Cadastre a empresa antes de liberar o sistema."
      Exit Function
   End If
   corpo = "{""fantasia"":" & LicJsonStr("" & r("FANTASIA")) & _
           ",""razao"":" & LicJsonStr("" & r("RAZAO")) & _
           ",""celular"":" & LicJsonStr("" & r("CELULAR")) & _
           ",""email"":" & LicJsonStr("" & r("EMAIL")) & _
           ",""cidade"":" & LicJsonStr("" & r("CIDADE")) & _
           ",""estado"":" & LicJsonStr("" & r("ESTADO"))
   r.Close
   Set r = Nothing
   corpo = corpo & ",""regime"":" & LicJsonStr(LicRegimeEmpresa()) & "}"

   If Not LicHttp("POST", Base & "/instalacao", corpo, Chave, st, resp) Then
      Msg = LicSemConexao()
   ElseIf st = 200 Or st = 202 Then
      LicEnviarPreCadastro = True
   ElseIf st = 400 Then
      Msg = LicJsonTexto(resp, "mensagem")
      If Len(Msg) = 0 Then Msg = "Dados da empresa recusados pelo servidor de licenças."
   ElseIf st = 429 Then
      Msg = "Muitas tentativas. Tente novamente mais tarde."
   Else
      Msg = "O servidor de licenças não respondeu (" & st & ")."
   End If
End Function

'"Pagar agora": pede o Pix das mensalidades em aberto. ArquivoImagem = BMP do QR Code numa pasta temporária.
Public Function LicCriarPix(ByRef TxId As String, ByRef CopiaECola As String, ByRef ArquivoImagem As String, _
                            ByRef Descricao As String, ByRef Msg As String) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, st As Long, resp As String
   Dim img As String, p As Long, bytes() As Byte, f As Integer, comp As String

   If Not LicConexao(cnpj, chave, base, Msg) Then Exit Function
   If Not LicHttp("POST", base & "/pix?formato=bmp", "", chave, st, resp) Then
      Msg = LicSemConexao() & " Use um código de liberação."
      Exit Function
   End If
   If st = 404 Then
      Msg = "Não há mensalidade em aberto. Clique em VERIFICAR NOVAMENTE."
      Exit Function
   ElseIf st = 401 Then
      Msg = "Esta instalação ainda aguarda a liberação do suporte: " & SUPORTE & "."
      Exit Function
   ElseIf st = 429 Then
      Msg = "Muitas tentativas. Aguarde alguns minutos e tente de novo."
      Exit Function
   ElseIf st <> 200 Then
      Msg = "Não foi possível gerar o Pix agora. Tente novamente em instantes."
      Exit Function
   End If

   TxId = LicJsonTexto(resp, "txId")
   CopiaECola = LicJsonTexto(resp, "copiaECola")
   'Mês/ano que está sendo pago, ex.: "Mensalidade 10/2026 - R$ 90,00" ou "Mensalidades 08 e 09/2026 - R$ 180,00".
   comp = LicJsonTexto(resp, "competencia")
   Descricao = IIf(InStr(comp, ",") > 0 Or InStr(comp, " e ") > 0, "Mensalidades ", "Mensalidade ") & comp & _
               "  -  R$ " & Format$(Val(LicJsonValor(resp, "valor")), "#,##0.00")
   If Val(LicJsonValor(resp, "encargos")) > 0 Then
      Descricao = Descricao & "  (inclui multa e juros: R$ " & Format$(Val(LicJsonValor(resp, "encargos")), "#,##0.00") & ")"
   End If

   ArquivoImagem = ""
   img = LicJsonTexto(resp, "imagem")
   p = InStr(img, "base64,")
   If p > 0 Then
      If LicBase64(Mid$(img, p + 7), bytes) Then
         ArquivoImagem = Environ$("TEMP") & "\licenca_pix.bmp"
         On Error Resume Next
         Kill ArquivoImagem
         On Error GoTo Falha
         f = FreeFile
         Open ArquivoImagem For Binary Access Write As #f
         Put #f, , bytes
         Close #f
      End If
   End If
   LicCriarPix = (Len(TxId) > 0)
   If Not LicCriarPix Then Msg = "Resposta inválida do servidor de licenças."
   Exit Function
Falha:
   Msg = "Falha ao gerar o Pix: " & Err.Description
End Function

'Consulta se o Pix foi pago; se sim, guarda a licença nova. True = pago e licença atualizada.
Public Function LicVerificarPix(ByVal TxId As String) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, st As Long, resp As String, msg As String

   If Not LicConexao(cnpj, chave, base, msg) Then Exit Function
   If Not LicHttp("GET", base & "/pix/" & TxId, "", chave, st, resp) Then Exit Function
   If st <> 200 Or LicJsonValor(resp, "pago") <> "true" Then Exit Function
   If LicInstalarToken(LicJsonTexto(resp, "token"), msg) Then
      dbData.Execute "UPDATE od.Licenca SET UltimaVerificacao = GETDATE() WHERE Id = 1;"
      LicUltimaMensagem = ""
      LicVerificarPix = True
   End If
   Exit Function
Falha:
   LicVerificarPix = False
End Function

Private Function LicConexao(ByRef Cnpj As String, ByRef Chave As String, ByRef Base As String, ByRef Msg As String) As Boolean
   Dim url As String

   Cnpj = LicCnpjEmpresa()
   If Len(Cnpj) <> 11 And Len(Cnpj) <> 14 Then
      Msg = "Cadastre a empresa com um CNPJ/CPF válido."
      Exit Function
   End If
   url = LicConfig("LicencaServidorUrl")
   If Len(url) = 0 Then url = URL_PADRAO
   If Right$(url, 1) = "/" Then url = Left$(url, Len(url) - 1)

   Chave = LicConfig("LicencaChaveCliente")
   If Len(Chave) = 0 Then
      Chave = LicNovaChave()
      If Len(Chave) = 0 Then
         Msg = "Não foi possível gerar a chave desta instalação."
         Exit Function
      End If
      LicGravarConfig "LicencaChaveCliente", Chave
   End If

   Base = url & "/api/licencas/" & Cnpj
   LicConexao = True
End Function

Private Function LicSemConexao() As String
   LicSemConexao = "Sem conexão com o servidor de licenças" & IIf(Len(LicErroHttp) > 0, " (" & LicErroHttp & ")", "") & "."
End Function

'Tenta sem travar a tela; se essa forma falhar (não por demora do servidor), repete do jeito simples.
Private Function LicHttp(ByVal Metodo As String, ByVal Url As String, ByVal Corpo As String, ByVal Chave As String, _
                         ByRef Status As Long, ByRef Resposta As String) As Boolean
   Dim porTempo As Boolean

   LicErroHttp = ""
   LicHttp = LicHttpEnviar(Metodo, Url, Corpo, Chave, True, Status, Resposta, porTempo)
   If Not LicHttp And Not porTempo Then
      LicHttp = LicHttpEnviar(Metodo, Url, Corpo, Chave, False, Status, Resposta, porTempo)
   End If
   mServidorSemResposta = Not LicHttp
End Function

Private Function LicHttpEnviar(ByVal Metodo As String, ByVal Url As String, ByVal Corpo As String, ByVal Chave As String, _
                               ByVal Assincrono As Boolean, ByRef Status As Long, ByRef Resposta As String, _
                               ByRef PorTempo As Boolean) As Boolean
   On Error GoTo Falha
   Dim x As Object, inicio As Single, decorrido As Single, etapa As String

   PorTempo = False
   etapa = "criar"
   Set x = LicCriarHttp()
   If x Is Nothing Then LicErroHttp = "MSXML2.ServerXMLHTTP indisponível": Exit Function
   If mLimiteEspera > 30 Then
      x.setTimeouts 3000, 4000, mLimiteEspera * 1000&, mLimiteEspera * 1000&   'envio com arquivo grande (ZapOnlineEnviar)
   Else
      x.setTimeouts 3000, 4000, 8000, 15000
   End If
   etapa = "abrir"
   'Assíncrono: enquanto espera, a tela continua respondendo (não parece travada).
   x.Open Metodo, Url, Assincrono
   x.setRequestHeader "X-Chave-Cliente", Chave
   etapa = "enviar"
   If Len(Corpo) > 0 Then
      x.setRequestHeader "Content-Type", "application/json"
      x.send Corpo
   Else
      x.send ""
   End If
   If Assincrono Then
      etapa = "aguardar"
      inicio = Timer
      Do Until x.readyState = 4
         DoEvents
         LicSleep 30
         decorrido = Timer - inicio
         If decorrido < 0 Then decorrido = decorrido + 86400   'passou da meia-noite
         LicSegundosEspera = Int(decorrido)
         If decorrido > IIf(mLimiteEspera > 0, mLimiteEspera, 30) Then
            x.abort
            PorTempo = True
            LicErroHttp = "o servidor não respondeu em " & IIf(mLimiteEspera > 0, mLimiteEspera, 30) & " segundos"
            LicSegundosEspera = 0
            Exit Function
         End If
      Loop
   End If
   etapa = "ler"
   LicSegundosEspera = 0
   Status = x.Status
   Resposta = x.responseText
   LicHttpEnviar = True
   Exit Function
Falha:
   LicErroHttp = IIf(Assincrono, "assíncrono", "simples") & "/" & etapa & ": " & Err.Number & " " & Err.Description
   'sem conexão com o servidor (não conecta, tempo esgotado, nome não resolvido): repetir do jeito simples só esperaria de novo
   Select Case Err.Number
      Case &H80072EFD, &H80072EE2, &H80072EE7, &H80072EFE: PorTempo = True
   End Select
   Debug.Print "LicHttp " & LicErroHttp
   LicSegundosEspera = 0
   LicHttpEnviar = False
End Function

Private Function LicCriarHttp() As Object
   On Error Resume Next
   Set LicCriarHttp = CreateObject("MSXML2.ServerXMLHTTP.6.0")
   If LicCriarHttp Is Nothing Then Set LicCriarHttp = CreateObject("MSXML2.ServerXMLHTTP")
End Function

'Confere a licença e grava em od.Licenca (só se a assinatura confere e o CNPJ é desta empresa).
Private Function LicInstalarToken(ByVal Token As String, ByRef Msg As String) As Boolean
   Dim d As LicDados

   Token = Trim$(Token)
   If Not LicLerToken(Token, d) Then
      Msg = "Licença inválida recebida do servidor."
      Exit Function
   End If
   If d.Cnpj <> LicCnpjEmpresa() Then
      Msg = "A licença recebida é de outro CNPJ."
      Exit Function
   End If
   dbData.Execute "UPDATE od.Licenca SET Token = '" & Replace(Token, "'", "") & "', AtualizadoEm = GETDATE() WHERE Id = 1;"
   Msg = "Licença atualizada. Próximo bloqueio: " & Format$(d.DataBloqueio, "dd/mm/yyyy") & "."
   LicInstalarToken = True
End Function

'=============================================================================
' CÓDIGO DE LIBERAÇÃO OFFLINE (gerado no painel de licenças)
'=============================================================================
Public Function LicAplicarCodigo(ByVal Codigo As String, ByVal CodUsuario As Long, ByRef Msg As String) As Boolean
   Dim r As ADODB.Recordset, d As LicDados, cnpj As String, normalizado As String
   Dim tipo As Long, dataCodigo As Date, agora As Date, hoje As Date, novoLimite As Date
   Dim temporarioUsadoPara As Variant

   Set r = dbData.OpenRecordset("SELECT Token, UltimaDataVista, TemporarioUsadoPara FROM od.Licenca WHERE Id = 1;")
   If r.EOF Then Msg = "Nenhuma licença instalada.": Exit Function
   agora = Now
   If Not IsNull(r("UltimaDataVista")) Then
      If r("UltimaDataVista") > agora Then agora = r("UltimaDataVista")
   End If
   temporarioUsadoPara = r("TemporarioUsadoPara")
   If Not LicLerToken("" & r("Token"), d) Then
      Msg = "Nenhuma licença instalada. Conecte à internet e clique em VERIFICAR NOVAMENTE."
      Exit Function
   End If
   r.Close
   hoje = DateValue(agora)

   If mErrosCodigo >= MAX_ERROS_CODIGO And Now < mErrosAte Then
      Msg = "Muitos códigos inválidos. Aguarde alguns minutos."
      Exit Function
   End If

   cnpj = LicCnpjEmpresa()
   normalizado = LicNormalizarCodigo(Codigo)
   If Not LicLerCodigo(normalizado, cnpj, d.ChaveOffline, tipo, dataCodigo) Then
      If Now >= mErrosAte Then mErrosCodigo = 0
      mErrosCodigo = mErrosCodigo + 1
      mErrosAte = DateAdd("n", 5, Now)
      Msg = "Código inválido."
      Exit Function
   End If
   mErrosCodigo = 0

   Set r = dbData.OpenRecordset("SELECT Codigo FROM od.LicencaCodigosUsados WHERE Codigo = '" & normalizado & "';")
   If Not r.EOF Then Msg = "Este código já foi usado.": Exit Function
   r.Close
   Set r = Nothing

   If tipo = 2 Then
      'Temporário: 24h a partir de agora, um por mensalidade.
      If dataCodigo > hoje Or dataCodigo < hoje - 2 Then
         Msg = "Código temporário vencido. Peça um novo.": Exit Function
      End If
      If Not IsNull(temporarioUsadoPara) Then
         If DateValue(temporarioUsadoPara) = d.DataBloqueio Then
            Msg = "O código temporário desta mensalidade já foi usado.": Exit Function
         End If
      End If
      novoLimite = DateAdd("h", 24, agora)
      dbData.Execute "UPDATE od.Licenca SET TemporarioUsadoPara = '" & Format$(d.DataBloqueio, "yyyymmdd") & "' WHERE Id = 1;"
      Msg = "Liberado até " & Format$(novoLimite, "dd/mm hh:nn") & "."
   Else
      'Pago: liberado até a data do código.
      novoLimite = dataCodigo
      If novoLimite <= agora Then Msg = "Código de liberação vencido.": Exit Function
      Msg = "Liberado. Próximo bloqueio: " & Format$(dataCodigo, "dd/mm/yyyy") & "."
   End If

   dbData.Execute "UPDATE od.Licenca SET LiberadoAte = '" & LicSqlData(novoLimite) & "' " & _
                  "WHERE Id = 1 AND (LiberadoAte IS NULL OR LiberadoAte < '" & LicSqlData(novoLimite) & "');"
   dbData.Execute "INSERT INTO od.LicencaCodigosUsados (Codigo, Tipo, UsadoEm, CodUsuario) VALUES ('" & _
                  normalizado & "', " & tipo & ", GETDATE(), " & IIf(CodUsuario > 0, CStr(CodUsuario), "NULL") & ");"
   LicAplicarCodigo = True
End Function

Private Function LicNormalizarCodigo(ByVal Codigo As String) As String
   Dim i As Long, ch As String, s As String
   Codigo = UCase$(Codigo)
   For i = 1 To Len(Codigo)
      ch = Mid$(Codigo, i, 1)
      If ch Like "[A-Z0-9]" Then
         If ch = "O" Then ch = "0"
         If ch = "I" Or ch = "L" Then ch = "1"
         s = s & ch
      End If
   Next
   LicNormalizarCodigo = s
End Function

'8 caracteres = 40 bits: tipo (2) + dias desde 01/01/2024 (14) + HMAC-SHA256 truncado (24).
'Contas em Double (exato até 2^53) porque o VB6 não tem inteiro de 64 bits.
Private Function LicLerCodigo(ByVal Normalizado As String, ByVal Cnpj As String, ByVal ChaveOffline As String, _
                              ByRef Tipo As Long, ByRef DataCodigo As Date) As Boolean
   Dim v As Double, resto As Double, mac As Double, i As Long, idx As Long, dias As Long
   Dim chave() As Byte, mensagem() As Byte, h() As Byte

   If Len(Normalizado) <> 8 Then Exit Function
   For i = 1 To 8
      idx = InStr(ALFABETO_CODIGO, Mid$(Normalizado, i, 1)) - 1
      If idx < 0 Then Exit Function
      v = v * 32# + idx
   Next
   Tipo = Int(v / 274877906944#)              '2^38
   resto = v - Tipo * 274877906944#
   dias = Int(resto / 16777216#)              '2^24
   mac = resto - dias * 16777216#
   If Tipo <> 1 And Tipo <> 2 Then Exit Function

   If Not LicBase64(ChaveOffline, chave) Then Exit Function
   mensagem = StrConv("OD-LIB|" & Cnpj & "|" & Tipo & "|" & dias, vbFromUnicode)
   If Not LicCalcularHash(mensagem, chave, True, h) Then Exit Function
   If mac <> CDbl(h(0)) * 65536# + CDbl(h(1)) * 256# + CDbl(h(2)) Then Exit Function

   DataCodigo = DateSerial(2024, 1, 1) + dias
   LicLerCodigo = True
End Function

'=============================================================================
' LICENÇA ASSINADA: base64url(json) + "." + base64url(assinatura ECDSA P-256/SHA-256)
'=============================================================================
Private Function LicLerToken(ByVal Token As String, ByRef D As LicDados) As Boolean
   On Error GoTo Falha
   Dim p As Long, corpo() As Byte, assinatura() As Byte, json As String

   Token = Trim$(Token)
   p = InStr(Token, ".")
   If p < 2 Then Exit Function
   If InStr(p + 1, Token, ".") > 0 Then Exit Function
   If Not LicBase64Url(Left$(Token, p - 1), corpo) Then Exit Function
   If Not LicBase64Url(Mid$(Token, p + 1), assinatura) Then Exit Function
   If Not LicVerificarAssinatura(corpo, assinatura) Then Exit Function

   json = LicUtf8(corpo)
   D.Cnpj = LicSoDigitos(LicJsonTexto(json, "cnpj"))
   D.Cliente = LicJsonTexto(json, "cliente")
   D.Plano = LicJsonTexto(json, "plano")
   D.Vencimento = LicJsonData(json, "vencimento")
   D.DataBloqueio = LicJsonData(json, "dataBloqueio")
   D.ChaveOffline = LicJsonTexto(json, "chaveOffline")
   D.Itens = LicJsonLista(json, "projetos") & LicJsonLista(json, "recursos")
   If Len(D.Itens) > 0 Then D.Itens = "|" & Replace(D.Itens, "||", "|")
   LicLerAbertas json, D
   LicLerToken = (Len(D.Cnpj) > 0 And Len(D.ChaveOffline) > 0 And D.DataBloqueio > 0)
   Exit Function
Falha:
   LicLerToken = False
End Function

'"emAberto":[{"competencia":"2026-09-01","valor":10.0}, ...]
Private Sub LicLerAbertas(ByVal Json As String, ByRef D As LicDados)
   Dim ini As Long, fim As Long, lista As String, p As Long, item As String, prox As Long, comp As Date
   Dim valor As Currency, venc As Date

   D.Abertas = ""
   D.ValorAberto = 0
   D.Parcelas = ""
   ini = InStr(Json, """emAberto"":[")
   If ini = 0 Then Exit Sub
   ini = ini + Len("""emAberto"":[")
   fim = InStr(ini, Json, "]")
   If fim = 0 Then Exit Sub
   lista = Mid$(Json, ini, fim - ini)

   p = InStr(lista, "{")
   Do While p > 0
      prox = InStr(p + 1, lista, "}")
      If prox = 0 Then Exit Do
      item = Mid$(lista, p, prox - p + 1)
      comp = LicJsonData(item, "competencia")
      If comp > 0 Then
         valor = CCur(Val(LicJsonValor(item, "valor")))
         'Licença antiga (sem vencimento por mensalidade): a primeira é a do vencimento da licença.
         venc = LicJsonData(item, "vencimento")
         If venc = 0 And Len(D.Abertas) = 0 Then venc = D.Vencimento
         D.Parcelas = D.Parcelas & IIf(Len(D.Parcelas) > 0, vbCrLf, "") & _
                      "• **Competência:** " & Format$(comp, "mm/yyyy") & " — **Valor:** R$ " & Format$(valor, "#,##0.00") & _
                      IIf(venc > 0, " — **Vencimento:** " & Format$(venc, "dd/mm/yy"), "")
         D.Abertas = D.Abertas & IIf(Len(D.Abertas) > 0, ", ", "") & Format$(comp, "mm/yyyy")
         D.ValorAberto = D.ValorAberto + valor
      End If
      p = InStr(prox + 1, lista, "{")
   Loop
End Sub

Private Function LicVerificarAssinatura(Corpo() As Byte, Assinatura() As Byte) As Boolean
   On Error GoTo Falha
   Dim hAlg As Long, hKey As Long, alg As String, tipoBlob As String
   Dim blob() As Byte, hash() As Byte, nada() As Byte

   If LicTamanho(Assinatura) <> 64 Then Exit Function
   If Not LicCalcularHash(Corpo, nada, False, hash) Then Exit Function
   blob = LicBlobChavePublica()

   alg = "ECDSA_P256"
   tipoBlob = "ECCPUBLICBLOB"
   If BCryptOpenAlgorithmProvider(hAlg, StrPtr(alg), 0, 0) <> 0 Then Exit Function
   If BCryptImportKeyPair(hAlg, 0, StrPtr(tipoBlob), hKey, VarPtr(blob(0)), UBound(blob) + 1, 0) = 0 Then
      LicVerificarAssinatura = (BCryptVerifySignature(hKey, 0, VarPtr(hash(0)), 32, VarPtr(Assinatura(0)), 64, 0) = 0)
      BCryptDestroyKey hKey
   End If
   BCryptCloseAlgorithmProvider hAlg, 0
   Exit Function
Falha:
   LicVerificarAssinatura = False
End Function

'BCRYPT_ECCKEY_BLOB: "ECS1" (chave pública P-256) + tamanho 32 + X + Y.
Private Function LicBlobChavePublica() As Byte()
   Dim b(71) As Byte, i As Long
   b(0) = &H45: b(1) = &H43: b(2) = &H53: b(3) = &H31
   b(4) = 32
   For i = 0 To 63
      b(8 + i) = CByte("&H" & Mid$(CHAVE_PUBLICA_XY, i * 2 + 1, 2))
   Next
   LicBlobChavePublica = b
End Function

'SHA-256 (ComChave = False) ou HMAC-SHA256 (ComChave = True).
Private Function LicCalcularHash(Dados() As Byte, Chave() As Byte, ByVal ComChave As Boolean, Saida() As Byte) As Boolean
   Dim hAlg As Long, hHash As Long, alg As String, n As Long, pChave As Long, nChave As Long

   alg = "SHA256"
   If BCryptOpenAlgorithmProvider(hAlg, StrPtr(alg), 0, IIf(ComChave, 8&, 0&)) <> 0 Then Exit Function
   If ComChave Then
      nChave = LicTamanho(Chave)
      If nChave > 0 Then pChave = VarPtr(Chave(0))
   End If
   If BCryptCreateHash(hAlg, hHash, 0, 0, pChave, nChave, 0) = 0 Then
      n = LicTamanho(Dados)
      If n > 0 Then BCryptHashData hHash, VarPtr(Dados(0)), n, 0
      ReDim Saida(31)
      LicCalcularHash = (BCryptFinishHash(hHash, VarPtr(Saida(0)), 32, 0) = 0)
      BCryptDestroyHash hHash
   End If
   BCryptCloseAlgorithmProvider hAlg, 0
End Function

'Chave desta instalação: 16 bytes aleatórios em hexadecimal (32 caracteres).
Private Function LicNovaChave() As String
   On Error GoTo Falha
   Dim b(15) As Byte, i As Long, s As String
   If BCryptGenRandom(0, VarPtr(b(0)), 16, 2) <> 0 Then Exit Function   '2 = gerador do sistema
   For i = 0 To 15
      s = s & LCase$(Right$("0" & Hex$(b(i)), 2))
   Next
   LicNovaChave = s
   Exit Function
Falha:
   LicNovaChave = ""
End Function

'=============================================================================
' BANCO
'=============================================================================
'Cria as tabelas da licença se ainda não existem (mesmas do Online Food; script 117 faz o mesmo).
Private Function LicGarantirTabelas() As Boolean
   On Error GoTo Falha
   Dim r As ADODB.Recordset, existe As Boolean

   If mTabelasOk Then LicGarantirTabelas = True: Exit Function
   Set r = dbData.OpenRecordset("SELECT CASE WHEN OBJECT_ID('od.Licenca') IS NOT NULL AND OBJECT_ID('od.LicencaCodigosUsados') IS NOT NULL " & _
                                "AND OBJECT_ID('od.Configuracoes') IS NOT NULL THEN 1 ELSE 0 END AS Existe;")
   existe = (r("Existe") = 1)
   r.Close
   Set r = Nothing

   If Not existe Then
      dbData.Execute "IF SCHEMA_ID('od') IS NULL EXEC('CREATE SCHEMA od');"
      dbData.Execute "IF OBJECT_ID('od.Configuracoes') IS NULL CREATE TABLE od.Configuracoes (" & _
                     "Chave varchar(50) NOT NULL CONSTRAINT PK_Configuracoes PRIMARY KEY, Valor nvarchar(200) NULL);"
      dbData.Execute "IF OBJECT_ID('od.Licenca') IS NULL CREATE TABLE od.Licenca (" & _
                     "Id tinyint NOT NULL CONSTRAINT PK_Licenca PRIMARY KEY CONSTRAINT CK_Licenca_Unica CHECK (Id = 1), " & _
                     "Token varchar(max) NULL, " & _
                     "AtualizadoEm datetime NOT NULL CONSTRAINT DF_Licenca_Atualizado DEFAULT (GETDATE()), " & _
                     "UltimaVerificacao datetime NULL, UltimaDataVista datetime NULL, LiberadoAte datetime NULL, " & _
                     "TemporarioUsadoPara date NULL);"
      dbData.Execute "IF OBJECT_ID('od.LicencaCodigosUsados') IS NULL CREATE TABLE od.LicencaCodigosUsados (" & _
                     "Codigo char(8) NOT NULL CONSTRAINT PK_LicencaCodigosUsados PRIMARY KEY, Tipo tinyint NOT NULL, " & _
                     "UsadoEm datetime NOT NULL CONSTRAINT DF_LicCod_UsadoEm DEFAULT (GETDATE()), CodUsuario int NULL);"
   End If
   dbData.Execute "IF NOT EXISTS (SELECT 1 FROM od.Licenca WHERE Id = 1) INSERT INTO od.Licenca (Id) VALUES (1);"

   mTabelasOk = True
   LicGarantirTabelas = True
   Exit Function
Falha:
   Debug.Print "LicGarantirTabelas: " & Err.Number & " " & Err.Description
   LicGarantirTabelas = False
End Function

'Usado ao zerar a base para um cliente novo: a licença e a chave desta instalação não vão junto.
Public Sub LicZerar()
   dbData.Execute "IF OBJECT_ID('od.Licenca') IS NOT NULL UPDATE od.Licenca SET Token = NULL, AtualizadoEm = GETDATE(), " & _
                  "UltimaVerificacao = NULL, UltimaDataVista = NULL, LiberadoAte = NULL, TemporarioUsadoPara = NULL;"
   dbData.Execute "IF OBJECT_ID('od.LicencaCodigosUsados') IS NOT NULL DELETE FROM od.LicencaCodigosUsados;"
   dbData.Execute "IF OBJECT_ID('od.Configuracoes') IS NOT NULL DELETE FROM od.Configuracoes WHERE Chave = 'LicencaChaveCliente';"
End Sub

Private Function LicCnpjEmpresa() As String
   Dim r As ADODB.Recordset
   Set r = dbData.OpenRecordset("SELECT TOP 1 CNPJ FROM empresa;")
   If Not r.EOF Then LicCnpjEmpresa = LicSoDigitos("" & r("CNPJ"))
   r.Close
   Set r = Nothing
End Function

Private Function LicConfig(ByVal Chave As String) As String
   Dim r As ADODB.Recordset
   Set r = dbData.OpenRecordset("SELECT Valor FROM od.Configuracoes WHERE Chave = '" & Chave & "';")
   If Not r.EOF Then LicConfig = Trim$("" & r("Valor"))
   r.Close
   Set r = Nothing
End Function

Private Sub LicGravarConfig(ByVal Chave As String, ByVal Valor As String)
   Valor = Replace(Valor, "'", "''")
   dbData.Execute "IF EXISTS (SELECT 1 FROM od.Configuracoes WHERE Chave = '" & Chave & "') " & _
                  "UPDATE od.Configuracoes SET Valor = N'" & Valor & "' WHERE Chave = '" & Chave & "' " & _
                  "ELSE INSERT INTO od.Configuracoes (Chave, Valor) VALUES ('" & Chave & "', N'" & Valor & "');"
End Sub

'Data/hora no formato que o SQL Server entende em qualquer idioma.
Private Function LicSqlData(ByVal D As Date) As String
   LicSqlData = Format$(D, "yyyymmdd hh:nn:ss")
End Function

'=============================================================================
' AUXILIARES: JSON simples, base64, UTF-8
'=============================================================================
'Valor de um campo de texto do JSON ("nome":"valor"), com os escapes resolvidos.
Private Function LicJsonTexto(ByVal Json As String, ByVal Nome As String) As String
   Dim p As Long, i As Long, ch As String, s As String

   p = InStr(Json, """" & Nome & """:")
   If p = 0 Then Exit Function
   p = p + Len(Nome) + 3
   Do While Mid$(Json, p, 1) = " "
      p = p + 1
   Loop
   If Mid$(Json, p, 1) <> """" Then Exit Function

   'Rápido: acha o fim do texto e, sem escapes (ou só "+" e "/" escapados, como na imagem do QR Code),
   'resolve com Replace. Montar letra por letra num texto grande leva dezenas de segundos no VB6.
   Dim fim As Long, n As Long, bruto As String
   fim = p
   Do
      fim = InStr(fim + 1, Json, """")
      If fim = 0 Then Exit Function
      n = 0
      Do While Mid$(Json, fim - n - 1, 1) = "\"
         n = n + 1
      Loop
   Loop While n Mod 2 = 1
   bruto = Mid$(Json, p + 1, fim - p - 1)
   bruto = Replace(Replace(Replace(bruto, "+", "+"), "+", "+"), "\/", "/")
   If InStr(bruto, "\") = 0 Then
      LicJsonTexto = bruto
      Exit Function
   End If
   Json = """" & bruto & """"
   p = 1

   i = p + 1
   Do While i <= Len(Json)
      ch = Mid$(Json, i, 1)
      If ch = """" Then Exit Do
      If ch = "\" Then
         i = i + 1
         ch = Mid$(Json, i, 1)
         Select Case ch
            Case "n": ch = vbLf
            Case "r": ch = vbCr
            Case "t": ch = vbTab
            Case "b": ch = Chr$(8)
            Case "f": ch = Chr$(12)
            Case "u"
               ch = ChrW$(CLng("&H" & Mid$(Json, i + 1, 4)))
               i = i + 4
         End Select
      End If
      s = s & ch
      i = i + 1
   Loop
   LicJsonTexto = s
End Function

'Valor de um campo não texto do JSON (número, true/false/null), como texto.
Private Function LicJsonValor(ByVal Json As String, ByVal Nome As String) As String
   Dim p As Long, i As Long, ch As String

   p = InStr(Json, """" & Nome & """:")
   If p = 0 Then Exit Function
   p = p + Len(Nome) + 3
   For i = p To Len(Json)
      ch = Mid$(Json, i, 1)
      If ch = "," Or ch = "}" Or ch = "]" Then Exit For
   Next
   LicJsonValor = Trim$(Mid$(Json, p, i - p))
End Function

'"nome":["A","B"] -> "A|B|" (só códigos simples: letras, números e _). "" se não tiver a lista ou ela estiver vazia.
Private Function LicJsonLista(ByVal Json As String, ByVal Nome As String) As String
   Dim p As Long, fim As Long, s As String

   p = InStr(Json, """" & Nome & """:")
   If p = 0 Then Exit Function
   p = p + Len(Nome) + 3
   Do While Mid$(Json, p, 1) = " "
      p = p + 1
   Loop
   If Mid$(Json, p, 1) <> "[" Then Exit Function    'null ou outro tipo
   fim = InStr(p + 1, Json, "]")
   If fim = 0 Then Exit Function
   s = Replace(Replace(Mid$(Json, p + 1, fim - p - 1), """", ""), " ", "")
   If Len(s) = 0 Then Exit Function
   LicJsonLista = UCase$(Replace(s, ",", "|")) & "|"
End Function

'"aaaa-mm-dd" (ou "aaaa-mm-ddThh:mm:ss") -> Date. 0 se vazio/inválido.
Private Function LicJsonData(ByVal Json As String, ByVal Nome As String) As Date
   Dim s As String
   s = LicJsonTexto(Json, Nome)
   If Len(s) < 10 Then Exit Function
   If Not IsNumeric(Left$(s, 4)) Then Exit Function
   LicJsonData = DateSerial(Val(Left$(s, 4)), Val(Mid$(s, 6, 2)), Val(Mid$(s, 9, 2)))
End Function

'Texto -> string JSON. Acentos vão como \uXXXX (independe da codificação da conexão).
Private Function LicJsonStr(ByVal Texto As String) As String
   Dim i As Long, ch As String, c As Long, s As String
   Texto = Trim$(Texto)
   For i = 1 To Len(Texto)
      ch = Mid$(Texto, i, 1)
      c = AscW(ch) And &HFFFF&
      Select Case True
         Case ch = """": s = s & "\"""
         Case ch = "\": s = s & "\\"
         Case c < 32 Or c > 126: s = s & "\u" & Right$("000" & Hex$(c), 4)
         Case Else: s = s & ch
      End Select
   Next
   LicJsonStr = """" & s & """"
End Function

Private Function LicBase64Url(ByVal Texto As String, ByRef Saida() As Byte) As Boolean
   Texto = Replace(Replace(Texto, "-", "+"), "_", "/")
   Select Case Len(Texto) Mod 4
      Case 2: Texto = Texto & "=="
      Case 3: Texto = Texto & "="
      Case 1: Exit Function
   End Select
   LicBase64Url = LicBase64(Texto, Saida)
End Function

Private Function LicBase64(ByVal Texto As String, ByRef Saida() As Byte) As Boolean
   On Error GoTo Falha
   Dim doc As Object, el As Object
   Set doc = CreateObject("MSXML2.DOMDocument")
   Set el = doc.createElement("b64")
   el.DataType = "bin.base64"
   el.Text = Texto
   Saida = el.nodeTypedValue
   LicBase64 = (LicTamanho(Saida) > 0)
   Exit Function
Falha:
   LicBase64 = False
End Function

Private Function LicUtf8(B() As Byte) As String
   Dim n As Long, s As String
   n = LicTamanho(B)
   If n = 0 Then Exit Function
   s = String$(n, vbNullChar)
   n = LicMultiByteToWideChar(65001, 0, VarPtr(B(0)), LicTamanho(B), StrPtr(s), n)
   LicUtf8 = Left$(s, n)
End Function

Private Function LicTamanho(B() As Byte) As Long
   On Error GoTo Vazio
   LicTamanho = UBound(B) - LBound(B) + 1
   Exit Function
Vazio:
   LicTamanho = 0
End Function

Private Function LicSoDigitos(ByVal Texto As String) As String
   Dim i As Long, ch As String, s As String
   For i = 1 To Len(Texto)
      ch = Mid$(Texto, i, 1)
      If ch Like "#" Then s = s & ch
   Next
   LicSoDigitos = s
End Function

'=============================================================================
' Pix dinâmico na venda (PDV): o servidor cria a cobrança na conta Efí DO RESTAURANTE
' (configurada no painel) e confere o pagamento. Mesma venda e mesmo valor = mesmo Pix.
'=============================================================================

'Cria (ou reaproveita) o Pix da venda. Pago = True se esta venda já tinha um Pix pago (ex.: PDV fechou no meio).
Public Function LicPixVendaCriar(ByVal Valor As Currency, ByVal Pedido As String, ByVal Caixa As String, _
                                 ByRef TxId As String, ByRef CopiaECola As String, ByRef ArquivoImagem As String, _
                                 ByRef Pago As Boolean, ByRef Msg As String) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, st As Long, resp As String, corpo As String

   Pago = False
   ArquivoImagem = ""
   If Not LicConexao(cnpj, chave, base, Msg) Then Exit Function
   corpo = "{""valor"":" & Replace(Format$(Valor, "0.00"), ",", ".") & ",""pedido"":" & LicJsonStr(Pedido) & _
           ",""caixa"":" & LicJsonStr(Caixa) & "}"
   If Not LicHttp("POST", base & "/venda/pix?formato=bmp", corpo, chave, st, resp) Then
      Msg = "Sem conexão com o servidor do Pix" & IIf(Len(LicErroHttp) > 0, " (" & LicErroHttp & ")", "") & ". Use o Pix estático."
      Exit Function
   End If
   If st = 401 Then
      Msg = "Esta instalação não está liberada no servidor. Use o Pix estático."
      Exit Function
   ElseIf st = 429 Then
      Msg = "Muitas tentativas. Aguarde um minuto e tente de novo."
      Exit Function
   ElseIf st <> 200 Then
      Msg = LicJsonTexto(resp, "mensagem")
      If Len(Msg) = 0 Then Msg = "Não foi possível gerar o Pix agora (" & st & "). Use o Pix estático."
      Exit Function
   End If

   TxId = LicJsonTexto(resp, "txId")
   CopiaECola = LicJsonTexto(resp, "copiaECola")
   Pago = (LicJsonValor(resp, "pago") = "true")
   If Not Pago Then ArquivoImagem = LicSalvarBmp(LicJsonTexto(resp, "imagem"), "pix_venda.bmp")
   LicPixVendaCriar = (Len(TxId) > 0)
   If Not LicPixVendaCriar Then Msg = "Resposta inválida do servidor do Pix."
   Exit Function
Falha:
   Msg = "Falha ao gerar o Pix: " & Err.Description
End Function

'1 = pago; 0 = ainda não; -1 = sem resposta (continua tentando).
Public Function LicPixVendaSituacao(ByVal TxId As String) As Long
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, st As Long, resp As String, msg As String

   LicPixVendaSituacao = -1
   If Not LicConexao(cnpj, chave, base, msg) Then Exit Function
   If Not LicHttp("GET", base & "/venda/pix/" & TxId, "", chave, st, resp) Then Exit Function
   If st <> 200 Then Exit Function
   LicPixVendaSituacao = IIf(LicJsonValor(resp, "pago") = "true", 1, 0)
   Exit Function
Falha:
   LicPixVendaSituacao = -1
End Function

'Cancela o Pix: o QR Code deixa de valer no banco.
'1 = o cliente já pagou (finalize a venda); 0 = cancelado; -1 = sem resposta.
Public Function LicPixVendaCancelar(ByVal TxId As String) As Long
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, st As Long, resp As String, msg As String

   LicPixVendaCancelar = -1
   If Not LicConexao(cnpj, chave, base, msg) Then Exit Function
   If Not LicHttp("POST", base & "/venda/pix/" & TxId & "/cancelar", "", chave, st, resp) Then Exit Function
   If st <> 200 Then Exit Function
   LicPixVendaCancelar = IIf(LicJsonValor(resp, "pago") = "true", 1, 0)
   Exit Function
Falha:
   LicPixVendaCancelar = -1
End Function

'Grava "data:image/bmp;base64,..." num arquivo da pasta temporária. Devolve o caminho ou "".
Private Function LicSalvarBmp(ByVal Imagem As String, ByVal Nome As String) As String
   On Error GoTo Falha
   Dim p As Long, bytes() As Byte, f As Integer, arquivo As String

   p = InStr(Imagem, "base64,")
   If p = 0 Then Exit Function
   If Not LicBase64(Mid$(Imagem, p + 7), bytes) Then Exit Function
   arquivo = Environ$("TEMP") & "\" & Nome
   On Error Resume Next
   Kill arquivo
   On Error GoTo Falha
   f = FreeFile
   Open arquivo For Binary Access Write As #f
   Put #f, , bytes
   Close #f
   LicSalvarBmp = arquivo
   Exit Function
Falha:
   LicSalvarBmp = ""
End Function

'=============================================================================
' ATUALIZAÇÃO AUTOMÁTICA - chamada no login (fim de VerificarLicencaOnline) e pelo menu Sistema > Verificar atualização.
'
' Pergunta ao servidor de licenças (POST /atualizacao) se há versão nova para esta empresa. A resposta vem
' assinada como a licença (mesma chave pública): data do servidor, versão, motivo, estágio e o pacote.
'   - Servidor (SQL Server neste PC): atualiza primeiro, com backup e scripts no banco; grava VERSAO_SISTEMA e
'     VERSAO_MINIMA_EXE em configuracao.
'   - Terminal: atualiza só os arquivos; abaixo da VERSAO_MINIMA_EXE do banco é obrigatório.
' Estágios (pela data do servidor, não do PC): opcional (Sim/Depois, no máximo 1 vez por dia neste PC),
' insistente (a cada entrada, com os dias que faltam), obrigatória (só OK).
' Quem instala é o Atualizador.exe (pede administrador, fecha o sistema, volta tudo se falhar e reabre).
' "Versão do sistema" = versao_sistema.txt na pasta (gravado pelo atualizador); cada exe tem o seu número próprio.
' Falha de comunicação nunca impede o uso.
'=============================================================================

'True = o sistema deve fechar (o atualizador foi aberto, ou a atualização obrigatória não pôde ser feita).
Public Function AtuVerificarAtualizacao(ByVal Manual As Boolean) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, st As Long, resp As String, msg As String
   Dim servidor As Boolean, instalada As String, banco As String, minima As String, corpo As String
   Dim json As String, versao As String, motivo As String, estagio As String, dias As Long, hoje As String
   Dim texto As String, obrigatoria As Boolean

   AtuMostrarResultado
   If Not LicGarantirTabelas() Then Exit Function
   If Not LicConexao(cnpj, chave, base, msg) Then
      If Manual Then MsgBox msg, vbInformation, "Atualização do sistema"
      Exit Function
   End If

   servidor = EhServidorLocal()
   instalada = AtuVersaoInstalada()
   banco = AtuConfiguracao("VERSAO_SISTEMA")
   minima = AtuConfiguracao("VERSAO_MINIMA_EXE")
   corpo = "{""maquina"":" & LicJsonStr(Environ$("COMPUTERNAME")) & _
           ",""sistema"":" & LicJsonStr(AtuSistema()) & _
           ",""servidor"":" & IIf(servidor, "true", "false") & _
           ",""versaoExe"":" & LicJsonStr(instalada) & _
           ",""versaoPrograma"":" & LicJsonStr(App.Major & "." & App.Minor & "." & App.Revision) & _
           ",""versaoNfe"":" & LicJsonStr(AtuVersaoNfe()) & _
           ",""versaoBanco"":" & LicJsonStr(banco) & _
           ",""windows"":" & LicJsonStr(AtuWindows()) & _
           ",""regime"":" & LicJsonStr(LicRegimeEmpresa()) & "}"

   If mServidorSemResposta And Not Manual Then
      st = 0   'a sincronização do login já não teve resposta: não espera de novo
   ElseIf Not LicHttp("POST", base & "/atualizacao", corpo, chave, st, resp) Then
      st = 0
   End If
   If st <> 200 Then
      'Sem resposta: o terminal atrasado em relação ao banco só é avisado (não dá para baixar agora).
      If Not servidor And AtuMenor(instalada, minima) Then
         MsgBox "O servidor do sistema já está na versão " & minima & " e este computador precisa ser atualizado." & vbCrLf & vbCrLf & _
                "Não foi possível falar com o servidor de atualizações agora" & IIf(st = 0, " (sem internet?)", " (" & st & ")") & "." & vbCrLf & _
                "O sistema vai abrir, mas atualize assim que a internet voltar.", vbExclamation, "Atualização do sistema"
      ElseIf Manual Then
         MsgBox IIf(st = 0, LicSemConexao(), "O servidor de atualizações não respondeu (" & st & ")."), vbInformation, "Atualização do sistema"
      End If
      Exit Function
   End If

   If Not AtuLerResposta(resp, cnpj, json) Then
      If Manual Then MsgBox "Resposta inválida do servidor de atualizações.", vbExclamation, "Atualização do sistema"
      Exit Function
   End If
   If LicJsonValor(json, "atualizacao") = "null" Then
      If Manual Then MsgBox "O sistema já está atualizado" & IIf(Len(instalada) > 0, " (versão " & instalada & ")", "") & ".", vbInformation, "Atualização do sistema"
      Exit Function
   End If

   versao = LicJsonTexto(json, "versao")
   motivo = LicJsonTexto(json, "motivo")
   estagio = LicJsonTexto(json, "estagio")
   dias = Val(LicJsonValor(json, "diasRestantes"))
   hoje = LicJsonTexto(json, "hoje")
   obrigatoria = (estagio = "obrigatoria")

   texto = "Existe uma nova versão do sistema: " & versao & "." & IIf(Len(motivo) > 0, vbCrLf & vbCrLf & motivo, "")
   If obrigatoria Then
      'A atualização desta versão já falhou hoje neste PC: não insiste de novo (o sistema reabriria em ciclo).
      'No menu manual (Sistema > Verificar atualização) o usuário ou o suporte pode tentar de novo.
      If AtuFalhouHoje(versao) And Manual Then
         If MsgBox(texto & vbCrLf & vbCrLf & "A atualização obrigatória não foi concluída hoje neste computador." & vbCrLf & vbCrLf & _
                   "Tentar de novo agora? O sistema fecha, atualiza e abre de novo sozinho.", vbQuestion + vbYesNo, "Atualização do sistema") = vbNo Then Exit Function
      ElseIf AtuFalhouHoje(versao) Then
         MsgBox texto & vbCrLf & vbCrLf & "A atualização obrigatória não foi concluída hoje neste computador." & vbCrLf & _
                "O sistema vai abrir na versão atual. Chame o suporte: " & SUPORTE & ".", vbExclamation, "Atualização do sistema"
         Exit Function
      Else
         MsgBox texto & vbCrLf & vbCrLf & "ATUALIZAÇÃO OBRIGATÓRIA." & vbCrLf & _
                "Clique em OK: o sistema fecha, atualiza e abre de novo sozinho.", vbExclamation, "Atualização do sistema"
      End If
   ElseIf estagio = "insistente" Then
      If MsgBox(texto & vbCrLf & vbCrLf & "Faltam " & dias & " dia(s) para a atualização ficar obrigatória." & vbCrLf & vbCrLf & _
                "Atualizar agora? O sistema fecha, atualiza e abre de novo sozinho.", vbQuestion + vbYesNo, "Atualização do sistema") = vbNo Then Exit Function
   Else
      'Opcional: no máximo uma vez por dia neste computador (menu manual sempre pergunta).
      If Not Manual Then
         If LicConfig(AtuChave("AtuPerguntou")) = hoje Then Exit Function
         LicGravarConfig AtuChave("AtuPerguntou"), hoje
      End If
      If MsgBox(texto & vbCrLf & vbCrLf & "Atualizar agora? O sistema fecha, atualiza e abre de novo sozinho." & vbCrLf & _
                "(Se escolher Não, o aviso volta amanhã.)", vbQuestion + vbYesNo, "Atualização do sistema") = vbNo Then Exit Function
   End If

   AtuVerificarAtualizacao = AtuAbrirAtualizador(resp, cnpj, chave, servidor, obrigatoria)
   Exit Function
Falha:
   Debug.Print "AtuVerificarAtualizacao: " & Err.Number & " " & Err.Description
   If Manual Then MsgBox "Falha ao verificar a atualização: " & Err.Description, vbExclamation, "Atualização do sistema"
   AtuVerificarAtualizacao = False
End Function

'Grava o pedido (com a senha do banco no servidor; o atualizador apaga assim que lê) e abre o Atualizador.exe
'pedindo administrador. True = aberto (o sistema fecha). Na obrigatória, recusar também fecha.
Private Function AtuAbrirAtualizador(ByVal Token As String, ByVal Cnpj As String, ByVal Chave As String, _
                                     ByVal Servidor As Boolean, ByVal Obrigatoria As Boolean) As Boolean
   On Error GoTo Falha
   Dim exe As String, pasta As String, arq As String, n As Integer, r As Long

   exe = AtuPasta() & "\Atualizador.exe"
   If Len(Dir$(exe)) = 0 Then
      MsgBox "Atualizador.exe não encontrado na pasta do sistema (" & AtuPasta() & ")." & vbCrLf & "Chame o suporte: " & SUPORTE & ".", vbExclamation, "Atualização do sistema"
      Exit Function
   End If
   If Servidor And Len(gConexaoBD) = 0 Then
      MsgBox "Não foi possível obter a conexão do banco para a atualização. Chame o suporte: " & SUPORTE & ".", vbExclamation, "Atualização do sistema"
      Exit Function
   End If
   If Not AtuOutrosFechados(Obrigatoria) Then
      'Obrigatória e o usuário desistiu: fecha (não pode seguir na versão antiga).
      If Obrigatoria Then MsgBox "A atualização é obrigatória: o sistema será fechado. Feche os outros programas do sistema e abra de novo.", vbExclamation, "Atualização do sistema"
      AtuAbrirAtualizador = Obrigatoria
      Exit Function
   End If

   pasta = AtuPasta() & "\Atualizacao"
   If Len(Dir$(pasta, vbDirectory)) = 0 Then MkDir pasta
   arq = pasta & "\pedido.txt"
   n = FreeFile
   Open arq For Output As #n
   Print #n, "modo=" & IIf(Servidor, "servidor", "terminal")
   Print #n, "pasta=" & AtuPasta()
   Print #n, "token=" & Trim$(Token)
   Print #n, "cnpj=" & Cnpj
   Print #n, "chave=" & Chave
   If Servidor Then Print #n, "conexao=" & gConexaoBD
   Print #n, "reabrir=" & App.EXEName & ".exe"
   Print #n, "pid=" & AtuGetCurrentProcessId()
   Close #n

   'Primeiro tenta a tarefa já autorizada (não pede a permissão do UAC); se não existe/falha, cai no runas.
   If AtuExecutarPelaTarefa() Then
      AtuAbrirAtualizador = True
      Exit Function
   End If

   r = AtuShellExecute(0, "runas", exe, """" & arq & """", AtuPasta(), 1)
   If r <= 32 Then
      On Error Resume Next
      Kill arq
      On Error GoTo Falha
      MsgBox "O atualizador não foi aberto" & IIf(r = 5, " (a permissão de administrador foi negada)", " (erro " & r & ")") & "." & vbCrLf & _
             IIf(Obrigatoria, "A atualização é obrigatória: o sistema será fechado. Abra de novo e confirme a permissão do Windows.", _
                              "O sistema continua na versão atual."), vbExclamation, "Atualização do sistema"
      AtuAbrirAtualizador = Obrigatoria
      Exit Function
   End If
   AtuAbrirAtualizador = True
   Exit Function
Falha:
   MsgBox "Falha ao abrir o atualizador: " & Err.Description, vbExclamation, "Atualização do sistema"
   AtuAbrirAtualizador = False
End Function

'A mesma tarefa que o Atualizador registra (sem horário, roda já como administrador).
Private Const ATU_TAREFA As String = "OnlineSistema_Atualizador"

'Dispara a tarefa do Atualizador (criada por ele numa atualização anterior, rodando como admin): roda o Atualizador
'já elevado, SEM o aviso do UAC. True = a tarefa existe e o Atualizador começou; False = sem tarefa/erro (usa o runas).
Private Function AtuExecutarPelaTarefa() As Boolean
   On Error GoTo Falha
   Dim sh As Object, i As Long
   Set sh = CreateObject("WScript.Shell")
   If sh.Run("schtasks /Query /TN """ & ATU_TAREFA & """", 0, True) <> 0 Then Exit Function   'nao registrada
   If sh.Run("schtasks /Run /TN """ & ATU_TAREFA & """", 0, True) <> 0 Then Exit Function
   'A tarefa e assincrona: confirma que o Atualizador subiu; senao deixa o runas assumir.
   For i = 1 To 20
      If AtuProcessoRodando("atualizador.exe") Then AtuExecutarPelaTarefa = True: Exit Function
      LicSleep 250
   Next
   Exit Function
Falha:
End Function

'Algum processo com esse nome rodando a partir da pasta do sistema.
Private Function AtuProcessoRodando(ByVal NomeMinusculo As String) As Boolean
   On Error GoTo Falha
   Dim wmi As Object, ps As Object, p As Object, raiz As String
   raiz = LCase$(AtuPasta() & "\")
   Set wmi = GetObject("winmgmts:\\.\root\cimv2")
   Set ps = wmi.ExecQuery("SELECT Name, ExecutablePath FROM Win32_Process WHERE Name = '" & NomeMinusculo & "'")
   For Each p In ps
      If Left$(LCase$("" & p.ExecutablePath), Len(raiz)) = raiz Then AtuProcessoRodando = True: Exit Function
   Next
   Exit Function
Falha:
   AtuProcessoRodando = True   'sem WMI: assume que subiu (nao cai no runas, que pediria a permissao de novo)
End Function

'Os outros programas do sistema abertos neste PC (PDV, OS...) precisam fechar antes: o atualizador troca os exes
'e não pode derrubar uma venda no meio. True = nenhum aberto.
Private Function AtuOutrosFechados(ByVal Obrigatoria As Boolean) As Boolean
   Dim lista As String
   Do
      lista = AtuOutrosAbertos()
      If Len(lista) = 0 Then AtuOutrosFechados = True: Exit Function
      If MsgBox("Para atualizar, feche antes neste computador:" & vbCrLf & lista & vbCrLf & vbCrLf & _
                "Depois clique em Repetir." & IIf(Obrigatoria, "", " (Cancelar = atualizar outra hora.)"), _
                vbExclamation + vbRetryCancel, "Atualização do sistema") = vbCancel Then Exit Function
   Loop
End Function

'Só os programas que o usuário consegue fechar. As cópias automáticas (tarefas agendadas: /monitornfe, /buscarnfse,
'/cobrancazap, /resumofiscal, /enviarxml, /enviarsped) rodam sem janela: o atualizador fecha sozinho.
Private Function AtuOutrosAbertos() As String
   On Error GoTo Falha
   Dim wmi As Object, ps As Object, p As Object, raiz As String, eu As Long, caminho As String
   Dim nomes As Collection, qtd As Collection, nome As String, i As Long, n As Long
   raiz = LCase$(AtuPasta() & "\")
   eu = AtuGetCurrentProcessId()
   Set nomes = New Collection
   Set qtd = New Collection
   Set wmi = GetObject("winmgmts:\\.\root\cimv2")
   Set ps = wmi.ExecQuery("SELECT ProcessId, Name, ExecutablePath, CommandLine FROM Win32_Process")
   For Each p In ps
      caminho = LCase$("" & p.ExecutablePath)
      If p.ProcessId <> eu And Left$(caminho, Len(raiz)) = raiz Then
         nome = "" & p.Name
         If LCase$(nome) <> "atualizador.exe" And Not AtuModoAutomatico("" & p.CommandLine) Then
            On Error Resume Next
            n = qtd(LCase$(nome))
            If Err.Number <> 0 Then
               Err.Clear
               nomes.Add nome
               qtd.Add 1, LCase$(nome)
            Else
               qtd.Remove LCase$(nome)
               qtd.Add n + 1, LCase$(nome)
            End If
            On Error GoTo Falha
         End If
      End If
   Next
   For i = 1 To nomes.Count
      n = qtd(LCase$(nomes(i)))
      AtuOutrosAbertos = AtuOutrosAbertos & "  - " & nomes(i) & IIf(n > 1, " (" & n & " janelas)", "") & vbCrLf
   Next
   Exit Function
Falha:
   AtuOutrosAbertos = ""   'sem WMI: o atualizador fecha o que restar
End Function

'Cópia aberta por tarefa agendada (sem janela), pelo parâmetro da linha de comando.
Private Function AtuModoAutomatico(ByVal Linha As String) As Boolean
   Dim m As Variant
   Linha = LCase$(Linha)
   For Each m In Array("/monitornfe", "/buscarnfse", "/cobrancazap", "/resumofiscal", "/enviarxml", "/enviarsped")
      If InStr(1, Linha, m) > 0 Then AtuModoAutomatico = True: Exit Function
   Next
End Function
'Resultado da última atualização deste PC (Atualizador_resultado.txt): mostra uma vez e apaga.
Private Sub AtuMostrarResultado()
   On Error GoTo Falha
   Dim arq As String, n As Integer, linha As String, primeira As String, versao As String

   arq = AtuPasta() & "\Atualizador_resultado.txt"
   If Len(Dir$(arq)) = 0 Then Exit Sub
   n = FreeFile
   Open arq For Input As #n
   Do While Not EOF(n)
      Line Input #n, linha
      If Len(primeira) = 0 Then primeira = linha
      If Left$(linha, 7) = "versao=" Then versao = Mid$(linha, 8)
   Loop
   Close #n
   Kill arq

   If primeira = "OK" Then
      MsgBox "Sistema atualizado para a versão " & versao & ".", vbInformation, "Atualização do sistema"
   ElseIf Left$(primeira, 4) = "ERRO" Then
      LicGravarConfig AtuChave("AtuFalhou"), versao & "|" & Format$(Date, "yyyymmdd")
      If Left$(primeira, 8) <> "ERRO 20:" Then
         MsgBox "A atualização para a versão " & versao & " não foi concluída:" & vbCrLf & vbCrLf & Mid$(primeira, InStr(primeira, ":") + 1) & vbCrLf & vbCrLf & _
                "O sistema continua na versão anterior. O detalhe fica no arquivo Atualizador_*.log da pasta do sistema.", vbExclamation, "Atualização do sistema"
      End If
   End If
   Exit Sub
Falha:
   Close
End Sub

Private Function AtuFalhouHoje(ByVal Versao As String) As Boolean
   AtuFalhouHoje = (LicConfig(AtuChave("AtuFalhou")) = Versao & "|" & Format$(Date, "yyyymmdd"))
End Function

'Chave por computador em od.Configuracoes (varchar 50).
Private Function AtuChave(ByVal Prefixo As String) As String
   AtuChave = Left$(Prefixo & "_" & UCase$(Environ$("COMPUTERNAME")), 50)
End Function

'Confere a assinatura (mesma chave da licença) e se a resposta é desta empresa. Json = corpo conferido.
Private Function AtuLerResposta(ByVal Token As String, ByVal Cnpj As String, ByRef Json As String) As Boolean
   On Error GoTo Falha
   Dim p As Long, corpo() As Byte, assinatura() As Byte

   Token = Trim$(Token)
   p = InStr(Token, ".")
   If p < 2 Then Exit Function
   If InStr(p + 1, Token, ".") > 0 Then Exit Function
   If Not LicBase64Url(Left$(Token, p - 1), corpo) Then Exit Function
   If Not LicBase64Url(Mid$(Token, p + 1), assinatura) Then Exit Function
   If Not LicVerificarAssinatura(corpo, assinatura) Then Exit Function
   Json = LicUtf8(corpo)
   AtuLerResposta = (LicSoDigitos(LicJsonTexto(Json, "cnpj")) = Cnpj)
   Exit Function
Falha:
   AtuLerResposta = False
End Function

Private Function AtuPasta() As String
   AtuPasta = App.Path
   If Right$(AtuPasta, 1) = "\" Then AtuPasta = Left$(AtuPasta, Len(AtuPasta) - 1)
End Function

'COMMERCE, PDV ou OS (para o painel separar as máquinas).
Private Function AtuSistema() As String
   Select Case LCase$(App.EXEName)
      Case "onlinecommerce": AtuSistema = "COMMERCE"
      Case "pdv", "onlinepdv": AtuSistema = "PDV"
      Case Else
         If InStr(LCase$(App.EXEName), "ordem") > 0 Then AtuSistema = "OS" Else AtuSistema = UCase$(Left$(App.EXEName, 20))
   End Select
End Function

'Versão do sistema instalada neste PC pelo atualizador (vazio = nunca atualizou por ele).
Private Function AtuVersaoInstalada() As String
   On Error GoTo Falha
   Dim arq As String, n As Integer, linha As String
   arq = AtuPasta() & "\versao_sistema.txt"
   If Len(Dir$(arq)) = 0 Then Exit Function
   n = FreeFile
   Open arq For Input As #n
   If Not EOF(n) Then Line Input #n, linha
   Close #n
   AtuVersaoInstalada = Trim$(linha)
   Exit Function
Falha:
   Close
End Function

Private Function AtuVersaoArquivo(ByVal Arquivo As String) As String
   On Error Resume Next
   If Len(Dir$(Arquivo)) = 0 Then Exit Function
   AtuVersaoArquivo = CreateObject("Scripting.FileSystemObject").GetFileVersion(Arquivo)
End Function

'Componente da NF-e: nos clientes o snfe.dll fica na própria pasta do sistema; NFE\ só em instalações antigas.
Private Function AtuVersaoNfe() As String
   AtuVersaoNfe = AtuVersaoArquivo(AtuPasta() & "\snfe.dll")
   If Len(AtuVersaoNfe) = 0 Then AtuVersaoNfe = AtuVersaoArquivo(AtuPasta() & "\NFE\snfe.dll")
End Function

Private Function AtuWindows() As String
   On Error Resume Next
   Dim sh As Object, nome As String, build As String
   Set sh = CreateObject("WScript.Shell")
   nome = sh.RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProductName")
   build = sh.RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\CurrentBuild")
   If Val(build) >= 22000 Then nome = Replace(nome, "Windows 10", "Windows 11")
   AtuWindows = Trim$(nome & IIf(Len(build) > 0, " (build " & build & ")", ""))
End Function

Private Function AtuConfiguracao(ByVal Nome As String) As String
   On Error Resume Next
   Dim r As ADODB.Recordset
   Set r = dbData.OpenRecordset("SELECT config_valor FROM configuracao WHERE config_nome = '" & Nome & "';")
   If Not r.EOF Then AtuConfiguracao = Trim$("" & r("config_valor"))
   r.Close
   Set r = Nothing
End Function

'A < B comparando por partes ("3.10.0" > "3.9.5"). Vazio é mais antigo que tudo; B vazio = nunca.
Private Function AtuMenor(ByVal A As String, ByVal B As String) As Boolean
   Dim pa() As String, pb() As String, i As Long, na As Long, nb As Long
   If Len(Trim$(B)) = 0 Then Exit Function
   If Len(Trim$(A)) = 0 Then AtuMenor = True: Exit Function
   pa = Split(Trim$(A), ".")
   pb = Split(Trim$(B), ".")
   For i = 0 To 3
      na = 0: nb = 0
      If i <= UBound(pa) Then na = Val(pa(i))
      If i <= UBound(pb) Then nb = Val(pb(i))
      If na <> nb Then AtuMenor = (na < nb): Exit Function
   Next
End Function

'=============================================================================
' WHATSAPP - pelo servidor de licenças (Evolution API na VPS), uma conexão por CNPJ.
' O Online Commerce conecta o celular da empresa pelo QR code (frmWhatsAppConfig); depois OnlineCommerce e
' Ordem de Serviço enviam texto, PDF ou imagem por esse celular. A chave da Evolution fica só no servidor.
' Situação: "conectado", "conectando", "desconectado"; "" = sem resposta (Msg diz o motivo).
'=============================================================================

'=============================================================================
' PLANO: projetos e recursos liberados (plano + adicionais do cliente no painel de licenças)
'=============================================================================

'O plano desta empresa tem o projeto/recurso (código do painel: "MDFE", "WHATSAPP", "OS"...)?
'Licença sem a lista (avaliação, licença antiga) ou não lida = liberado: quem bloqueia a falta de licença é a tela de bloqueio.
'Para recursos que passam pelo servidor (WhatsApp), quem decide é o servidor, sempre com o plano atual.
'Estrito = True: só libera com o recurso marcado no painel (licença sem a lista ou não lida = bloqueado).
Public Function LicTemRecurso(ByVal Codigo As String, Optional ByVal Estrito As Boolean = False) As Boolean
   On Error GoTo Falha
   Dim r As ADODB.Recordset, d As LicDados

   LicTemRecurso = Not Estrito
   Set r = dbData.OpenRecordset("SELECT Token FROM od.Licenca WHERE Id = 1;")
   If r.EOF Then Exit Function
   If Not LicLerToken("" & r("Token"), d) Then Exit Function
   r.Close
   If Len(d.Itens) = 0 Then Exit Function
   LicTemRecurso = (InStr(d.Itens, "|" & UCase$(Trim$(Codigo)) & "|") > 0)
   Exit Function
Falha:
   Err.Clear
   LicTemRecurso = Not Estrito
End Function

'Cobrança e promoções por WhatsApp: só para quem tem o recurso WHATSAPP marcado no painel de licenças
Public Function LicTemWhatsApp() As Boolean
   LicTemWhatsApp = LicTemRecurso("WHATSAPP", True)
End Function

'Aviso padrão de recurso fora do plano (ex.: LicMsgForaDoPlano("A emissão de MDF-e")), com o título LIC_TITULO_RECURSO
Public Function LicMsgForaDoPlano(ByVal Recurso As String) As String
   LicMsgForaDoPlano = Recurso & " não faz parte do seu plano atual." & vbCrLf & vbCrLf & _
                       "Quer liberar essa facilidade? Entre em contato com nossa equipe pelo " & SUPORTE & "."
End Function

'Título da janela do aviso: a mensagem do WhatsApp fora do plano usa este; os outros erros, o título da tela
Public Function ZapOnlineTitulo(ByVal Padrao As String) As String
   If mZapForaDoPlano Then ZapOnlineTitulo = LIC_TITULO_RECURSO Else ZapOnlineTitulo = Padrao
End Function

'A última chamada do WhatsApp foi recusada porque o recurso não está no plano (403 do servidor)
Public Function ZapOnlineForaDoPlano() As Boolean
   ZapOnlineForaDoPlano = mZapForaDoPlano
End Function

Public Function ZapOnlineSituacao(ByRef Numero As String, ByRef Nome As String, ByRef Msg As String) As String
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, resp As String

   Numero = "": Nome = ""
   If Not LicConexao(cnpj, chave, base, Msg) Then Exit Function
   If Not ZapOnlineChamar("GET", base & "/whatsapp", "", chave, resp, Msg) Then Exit Function
   Numero = LicJsonTexto(resp, "numero")
   Nome = LicJsonTexto(resp, "nome")
   ZapOnlineSituacao = LicJsonTexto(resp, "situacao")
   Exit Function
Falha:
   Msg = "Falha ao consultar o WhatsApp: " & Err.Description
End Function

'Pede o QR code (cria a conexão no servidor se ainda não existe). Chamar de novo a cada poucos segundos até "conectado":
'o QR muda sozinho. ArquivoQr = BMP na pasta temporária ("" se o QR ainda não ficou pronto).
Public Function ZapOnlineConectar(ByRef ArquivoQr As String, ByRef Numero As String, ByRef Nome As String, _
                                  ByRef Msg As String) As String
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, resp As String

   ArquivoQr = "": Numero = "": Nome = ""
   If Not LicConexao(cnpj, chave, base, Msg) Then Exit Function
   If Not ZapOnlineChamar("POST", base & "/whatsapp/conectar?formato=bmp", "", chave, resp, Msg) Then Exit Function
   ZapOnlineConectar = LicJsonTexto(resp, "situacao")
   Numero = LicJsonTexto(resp, "numero")
   Nome = LicJsonTexto(resp, "nome")
   If ZapOnlineConectar = "conectando" Then ArquivoQr = LicSalvarBmp(LicJsonTexto(resp, "imagem"), "whatsapp_qr.bmp")
   Exit Function
Falha:
   Msg = "Falha ao gerar o QR code: " & Err.Description
End Function

Public Function ZapOnlineDesconectar(ByRef Msg As String) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, resp As String

   If Not LicConexao(cnpj, chave, base, Msg) Then Exit Function
   ZapOnlineDesconectar = ZapOnlineChamar("POST", base & "/whatsapp/desconectar", "", chave, resp, Msg)
   Exit Function
Falha:
   Msg = "Falha ao desconectar o WhatsApp: " & Err.Description
End Function

'Envia Texto para o celular (com DDD). Com Arquivo (PDF, JPG, PNG...), envia o arquivo com o Texto como legenda.
Public Function ZapOnlineEnviar(ByVal Numero As String, ByVal Texto As String, ByVal Arquivo As String, _
                                ByRef Msg As String) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, resp As String, corpo As String, b64 As String, nEsperaAnt As Long

   If Len(LicSoDigitos(Numero)) < 10 Then
      Msg = "Informe o celular com DDD."
      Exit Function
   End If
   corpo = "{""numero"":" & LicJsonStr(Numero) & ",""texto"":" & LicJsonStr(Texto)
   If Len(Arquivo) > 0 Then
      If Dir$(Arquivo) = "" Then
         Msg = "Arquivo não encontrado: " & Arquivo
         Exit Function
      End If
      If FileLen(Arquivo) > 15& * 1024& * 1024& Then
         Msg = "Arquivo muito grande para o WhatsApp (máximo 15 MB)."
         Exit Function
      End If
      b64 = ZapOnlineBase64Arquivo(Arquivo)
      If Len(b64) = 0 Then
         Msg = "Não foi possível ler o arquivo: " & Arquivo
         Exit Function
      End If
      corpo = corpo & ",""arquivo"":""" & b64 & """,""nomeArquivo"":" & LicJsonStr(Mid$(Arquivo, InStrRev(Arquivo, "\") + 1))
   End If
   corpo = corpo & "}"

   If Not LicConexao(cnpj, chave, base, Msg) Then Exit Function
   'Com arquivo (vídeo de até 15 MB = ~20 MB em base64) o upload demora: espera 30 s + 10 s por MB (máx. 5 min)
   nEsperaAnt = mLimiteEspera
   If Len(Arquivo) > 0 Then
      mLimiteEspera = 30 + (FileLen(Arquivo) \ 1048576) * 10
      If mLimiteEspera > 300 Then mLimiteEspera = 300
   End If
   ZapOnlineEnviar = ZapOnlineChamar("POST", base & "/whatsapp/enviar", corpo, chave, resp, Msg)
   mLimiteEspera = nEsperaAnt
   Exit Function
Falha:
   Msg = "Falha ao enviar pelo WhatsApp: " & Err.Description
   mLimiteEspera = nEsperaAnt
End Function

'Link curto das promoções (Texto + link): o servidor devolve o endereço (https://onlinecommerce.com.br/l/Ab3x9Q) que
'redireciona para Url. A mesma Url devolve sempre o mesmo endereço. Para contar quem clicou, cada destinatário recebe
'Endereco & "-" & <nº dele em base 36>.
Public Function ZapOnlineCriarLink(ByVal Url As String, ByRef Endereco As String, ByRef Msg As String) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, resp As String

   Endereco = ""
   If Not LicConexao(cnpj, chave, base, Msg) Then Exit Function
   If Not ZapOnlineChamar("POST", base & "/whatsapp/link", "{""url"":" & LicJsonStr(Url) & "}", chave, resp, Msg) Then Exit Function
   Endereco = LicJsonTexto(resp, "endereco")
   If Len(Endereco) = 0 Then
      Msg = "O servidor não devolveu o link curto. Tente de novo."
      Exit Function
   End If
   ZapOnlineCriarLink = True
   Exit Function
Falha:
   Msg = "Falha ao criar o link curto: " & Err.Description
End Function

'Cliques nos links curtos desde a data: Lista = "destino:quantidade,destino:quantidade" (destino = nº do destinatário em base 36)
Public Function ZapOnlineCliques(ByVal Desde As Date, ByRef Lista As String, ByRef Msg As String) As Boolean
   On Error GoTo Falha
   Dim cnpj As String, chave As String, base As String, resp As String

   Lista = ""
   If Not LicConexao(cnpj, chave, base, Msg) Then Exit Function
   If Not ZapOnlineChamar("GET", base & "/whatsapp/cliques?desde=" & Format$(Desde, "yyyy-mm-dd"), "", chave, resp, Msg) Then Exit Function
   Lista = LicJsonTexto(resp, "cliques")
   ZapOnlineCliques = True
   Exit Function
Falha:
   Msg = "Falha ao consultar os cliques: " & Err.Description
End Function

'200 = True. Senão Msg com o motivo (a "mensagem" do servidor quando vier).
Private Function ZapOnlineChamar(ByVal Metodo As String, ByVal Url As String, ByVal Corpo As String, ByVal Chave As String, _
                                 ByRef Resposta As String, ByRef Msg As String) As Boolean
   Dim st As Long

   mZapForaDoPlano = False
   If Not LicHttp(Metodo, Url, Corpo, Chave, st, Resposta) Then
      Msg = LicSemConexao()
      Exit Function
   End If
   Select Case st
      Case 200
         ZapOnlineChamar = True
      Case 401
         Msg = "Esta instalação não está liberada no servidor de licenças. Fale com o suporte: " & SUPORTE & "."
      Case 403
         mZapForaDoPlano = True
         Msg = LicMsgForaDoPlano("O envio por WhatsApp")
      Case 413
         Msg = "Arquivo muito grande para o WhatsApp (máximo 15 MB)."
      Case 429
         Msg = "Muitas tentativas. Aguarde um minuto e tente de novo."
      Case Else
         Msg = LicJsonTexto(Resposta, "mensagem")
         If Len(Msg) = 0 Then Msg = "O servidor do WhatsApp não respondeu como esperado (" & st & "). Tente de novo."
   End Select
End Function

'Conteúdo do arquivo em base64 (uma linha só). "" se não conseguir ler.
Private Function ZapOnlineBase64Arquivo(ByVal Arquivo As String) As String
   On Error GoTo Falha
   Dim f As Integer, bytes() As Byte, doc As Object, el As Object, s As String

   If FileLen(Arquivo) = 0 Then Exit Function
   f = FreeFile
   Open Arquivo For Binary Access Read As #f
   ReDim bytes(0 To LOF(f) - 1)
   Get #f, , bytes
   Close #f
   Set doc = CreateObject("MSXML2.DOMDocument")
   Set el = doc.createElement("b64")
   el.DataType = "bin.base64"
   el.nodeTypedValue = bytes
   s = el.Text
   ZapOnlineBase64Arquivo = Replace(Replace(s, vbLf, ""), vbCr, "")
   Exit Function
Falha:
   If f > 0 Then Close #f
   ZapOnlineBase64Arquivo = ""
End Function
