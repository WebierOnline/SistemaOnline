VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form Fatura_Servicos
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Taxas e Serviços Extras da Fatura"
   ClientHeight    =   6300
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   9000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
      Begin MSFlexGridLib.MSFlexGrid grdTaxa
         Height          =   2295
         Left            =   120
         TabIndex        =   0
         Top             =   120
         Width           =   8760
         _ExtentX        =   15450
         _ExtentY        =   4047
         _Version        =   393216
         Cols            =   11
         FixedCols       =   0
         SelectionMode   =   1
      End
      Begin VB.CheckBox chkPend
         Caption         =   "Mostrar só as taxas pendentes (ainda não cobradas em fatura)"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   2480
         Value           =   1  'Checked
         Width           =   6000
      End
      Begin VB.Frame fraDados
         Caption         =   " Taxa extra do imóvel (entra na próxima fatura do imóvel) "
         Height          =   2550
         Left            =   120
         TabIndex        =   2
         Top             =   2800
         Width           =   8760
         Begin VB.Label lblImovel
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Locatário / imóvel"
            Height          =   195
            Left            =   150
            TabIndex        =   3
            Top             =   270
            Width           =   2000
         End
         Begin VB.ComboBox cboLocatario
            Height          =   315
            Left            =   150
            TabIndex        =   4
            Top             =   485
            Width           =   6200
         End
         Begin VB.Label lblData
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data"
            Height          =   195
            Left            =   6570
            TabIndex        =   5
            Top             =   270
            Width           =   2000
         End
         Begin VB.TextBox txtData
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6570
            TabIndex        =   6
            Top             =   485
            Width           =   1900
         End
         Begin VB.Label lblRua
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Rua"
            Height          =   195
            Left            =   150
            TabIndex        =   7
            Top             =   880
            Width           =   2000
         End
         Begin VB.TextBox txtRua
            BackColor       =   &H00E0E0E0&
            Locked          =   -1  'True
            Height          =   315
            Left            =   150
            TabIndex        =   8
            Top             =   1095
            Width           =   4000
         End
         Begin VB.Label lblNum
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nº"
            Height          =   195
            Left            =   4290
            TabIndex        =   9
            Top             =   880
            Width           =   2000
         End
         Begin VB.TextBox txtNum
            BackColor       =   &H00E0E0E0&
            Locked          =   -1  'True
            Height          =   315
            Left            =   4290
            TabIndex        =   10
            Top             =   1095
            Width           =   1000
         End
         Begin VB.Label lblBairro
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Bairro"
            Height          =   195
            Left            =   5430
            TabIndex        =   11
            Top             =   880
            Width           =   2000
         End
         Begin VB.TextBox txtBairro
            BackColor       =   &H00E0E0E0&
            Locked          =   -1  'True
            Height          =   315
            Left            =   5430
            TabIndex        =   12
            Top             =   1095
            Width           =   3040
         End
         Begin VB.CheckBox chkServ
            Caption         =   "Cobrar serviços (R$)"
            Height          =   255
            Left            =   150
            TabIndex        =   13
            Top             =   1500
            Width           =   2100
         End
         Begin VB.TextBox txtServ
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   150
            TabIndex        =   14
            Top             =   1790
            Width           =   1900
         End
         Begin VB.CheckBox chkHidr
            Caption         =   "Cobrar hidrômetro (R$)"
            Height          =   255
            Left            =   2290
            TabIndex        =   15
            Top             =   1500
            Width           =   2100
         End
         Begin VB.TextBox txtHidr
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2290
            TabIndex        =   16
            Top             =   1790
            Width           =   1900
         End
         Begin VB.CheckBox chkRelig
            Caption         =   "Cobrar religação (R$)"
            Height          =   255
            Left            =   4430
            TabIndex        =   17
            Top             =   1500
            Width           =   2100
         End
         Begin VB.TextBox txtRelig
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   4430
            TabIndex        =   18
            Top             =   1790
            Width           =   1900
         End
         Begin VB.CheckBox chkDeslig
            Caption         =   "Cobrar desligamento (R$)"
            Height          =   255
            Left            =   6570
            TabIndex        =   19
            Top             =   1500
            Width           =   2100
         End
         Begin VB.TextBox txtDeslig
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6570
            TabIndex        =   20
            Top             =   1790
            Width           =   1900
         End
         Begin VB.Label lblStatus
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   150
            TabIndex        =   21
            Top             =   2230
            Width           =   8000
         End
      End
      Begin VB.Label lblInfo
         BackStyle       =   0  'Transparent
         Caption         =   "Marque o que será cobrado: o valor sugerido vem da tabela de tarifas. Taxa já cobrada em fatura não pode ser alterada nem excluída."
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   5440
         Width           =   8760
      End
      Begin ChamaleonBtn.chameleonButton cmdNovo
         Height          =   375
         Left            =   120
         TabIndex        =   23
         Top             =   5780
         Width           =   1300
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Novo"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         COLTYPE         =   1
         FOCUSR          =   -1  'True
         BCOL            =   12632256
         BCOLO           =   12632256
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdSalvar
         Height          =   375
         Left            =   1500
         TabIndex        =   24
         Top             =   5780
         Width           =   1300
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Salvar"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         COLTYPE         =   1
         FOCUSR          =   -1  'True
         BCOL            =   12632256
         BCOLO           =   12632256
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCancelar
         Height          =   375
         Left            =   2880
         TabIndex        =   25
         Top             =   5780
         Width           =   1300
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Cancelar"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         COLTYPE         =   1
         FOCUSR          =   -1  'True
         BCOL            =   12632256
         BCOLO           =   12632256
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdExcluir
         Height          =   375
         Left            =   4260
         TabIndex        =   26
         Top             =   5780
         Width           =   1300
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Excluir"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         COLTYPE         =   1
         FOCUSR          =   -1  'True
         BCOL            =   12632256
         BCOLO           =   12632256
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdFechar
         Height          =   375
         Left            =   7580
         TabIndex        =   27
         Top             =   5780
         Width           =   1300
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Fechar"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         COLTYPE         =   1
         FOCUSR          =   -1  'True
         BCOL            =   12632256
         BCOLO           =   12632256
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
End
Attribute VB_Name = "Fatura_Servicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Taxas extras da fatura (tabela TAXAS): servico, hidrometro, religacao e desligamento de um imovel.
'A taxa fica PENDENTE (STATUS = 0) ate o Fatura_Cadastro cobrar na fatura do imovel (STATUS = -1, COD_FATURA preenchido).
'Os valores sugeridos vem da tabela de tarifas (FATURA_TARIFA, ver modFaturaTarifa).
Private mCodigo As Long        'CODIGO da taxa em edicao (0 = nova)
Private mCodCli As Long        'CODIGO do imovel (Cliente) escolhido
Private mStatus As Long        '0 = pendente, -1 = ja cobrada
Private mCarregando As Boolean 'True enquanto os campos sao preenchidos por codigo (os Click dos checks nao agem)
Private moCombo As cComboHelper

Private Sub Form_Load()
Set moCombo = New cComboHelper
ConfigurarGrid
CarregarGrid
SetEstado "INICIAL"
End Sub

Private Function SQ(ByVal s As String) As String
SQ = Replace(s, "'", "''")
End Function

Private Function Dinheiro(ByVal s As String) As String
Dinheiro = Replace(CStr(CCur(s)), ",", ".")
End Function

Private Function Moeda(ByVal v As Variant) As Currency
If IsNull(v) Then
    Moeda = 0
ElseIf IsNumeric(v) Then
    Moeda = CCur(v)
Else
    Moeda = 0
End If
End Function

Private Function Texto(ByVal v As Variant) As String
If IsNull(v) Then
    Texto = ""
Else
    Texto = Trim$(CStr(v))
End If
End Function

Private Function Dt(ByVal v As Variant) As String
If IsNull(v) Then
    Dt = ""
ElseIf IsDate(v) Then
    Dt = Format(CDate(v), "dd/mm/yyyy")
Else
    Dt = ""
End If
End Function

Private Sub SetEstado(ByVal sEst As String)
'INICIAL: so Novo/Fechar. NOVO: Salvar/Cancelar. EDITA (taxa pendente da grade): Novo/Salvar/Cancelar/Excluir. COBRADA: so consulta.
Select Case sEst
    Case "INICIAL"
        LimparCampos
        cmdNovo.Enabled = True
        cmdSalvar.Enabled = False
        cmdCancelar.Enabled = False
        cmdExcluir.Enabled = False
        fraDados.Enabled = False
        grdTaxa.HighLight = flexHighlightNever
    Case "NOVO"
        cmdNovo.Enabled = False
        cmdSalvar.Enabled = True
        cmdCancelar.Enabled = True
        cmdExcluir.Enabled = False
        fraDados.Enabled = True
        cboLocatario.Enabled = True
        grdTaxa.HighLight = flexHighlightNever
    Case "EDITA"
        cmdNovo.Enabled = True
        cmdSalvar.Enabled = True
        cmdCancelar.Enabled = True
        cmdExcluir.Enabled = True
        fraDados.Enabled = True
        cboLocatario.Enabled = False      'o imovel nao muda: para outro imovel, exclua e crie nova
        grdTaxa.HighLight = flexHighlightAlways
    Case "COBRADA"
        cmdNovo.Enabled = True
        cmdSalvar.Enabled = False
        cmdCancelar.Enabled = True
        cmdExcluir.Enabled = False
        fraDados.Enabled = False
        grdTaxa.HighLight = flexHighlightAlways
End Select
End Sub

Private Sub LimparCampos()
mCarregando = True
mCodigo = 0
mCodCli = 0
mStatus = 0
cboLocatario.Text = ""
txtData.Text = ""
txtRua.Text = ""
txtNum.Text = ""
txtBairro.Text = ""
chkServ.Value = 0
chkHidr.Value = 0
chkRelig.Value = 0
chkDeslig.Value = 0
txtServ.Text = "0,00"
txtHidr.Text = "0,00"
txtRelig.Text = "0,00"
txtDeslig.Text = "0,00"
txtServ.Enabled = False
txtHidr.Enabled = False
txtRelig.Enabled = False
txtDeslig.Enabled = False
lblStatus.Caption = ""
mCarregando = False
End Sub

Private Sub ConfigurarGrid()
With grdTaxa
    .Cols = 11
    .Rows = 2
    .FixedRows = 1
    .FixedCols = 0
    .SelectionMode = flexSelectionByRow
    .FormatString = "CODIGO|^SITUAÇÃO|^DATA|<LOCATÁRIO|<RUA|^Nº|<BAIRRO|>SERVIÇOS|>HIDRÔMETRO|>RELIGAÇÃO|>DESLIGAM."
    .ColWidth(0) = 0
    .ColWidth(1) = 950
    .ColWidth(2) = 900
    .ColWidth(3) = 2000
    .ColWidth(4) = 1300
    .ColWidth(5) = 500
    .ColWidth(6) = 1300
    .ColWidth(7) = 850
    .ColWidth(8) = 900
    .ColWidth(9) = 900
    .ColWidth(10) = 900
End With
End Sub

Private Sub CarregarGrid()
Dim r As ADODB.Recordset
Dim sWhere As String
Dim sSit As String
Dim i As Long
If chkPend.Value = 1 Then sWhere = " WHERE STATUS = 0"
On Error GoTo deuErro
Set r = dbData.OpenRecordset("SELECT TOP 500 * FROM TAXAS" & sWhere & " ORDER BY CODIGO DESC")
grdTaxa.Redraw = False
grdTaxa.Rows = 1
If Not r Is Nothing Then
    Do While Not r.EOF
        If CBool(r("STATUS")) Then sSit = "COBRADA" Else sSit = "PENDENTE"
        grdTaxa.AddItem r("CODIGO") & vbTab & sSit & vbTab & Dt(r("DATA")) & vbTab & Texto(r("NOME")) & vbTab & _
            Texto(r("RUA")) & vbTab & Texto(r("NUM")) & vbTab & Texto(r("BAIRRO")) & vbTab & _
            Format(Moeda(r("SERVICO")), "#,##0.00") & vbTab & Format(Moeda(r("HIDROMETRO")), "#,##0.00") & vbTab & _
            Format(Moeda(r("RELIGACAO")), "#,##0.00") & vbTab & Format(Moeda(r("DESLIGAMENTO")), "#,##0.00")
        i = grdTaxa.Rows - 1
        grdTaxa.Row = i
        grdTaxa.Col = 1
        grdTaxa.CellFontBold = True
        If sSit = "PENDENTE" Then
            grdTaxa.CellForeColor = RGB(0, 60, 160)
        Else
            grdTaxa.CellForeColor = RGB(110, 110, 110)
        End If
        r.MoveNext
    Loop
    If r.State <> 0 Then r.Close
    Set r = Nothing
End If
If grdTaxa.Rows > 1 Then grdTaxa.Row = 1
grdTaxa.Redraw = True
Exit Sub
deuErro:
grdTaxa.Redraw = True
MsgBox "Não foi possível listar as taxas:" & vbCrLf & Err.Description, vbExclamation, "Taxas"
End Sub

Private Sub CarregarImoveis()
'um item por imovel (linha da tabela Cliente): "LOCATARIO - RUA, NUM"; ItemData = Cliente.CODIGO
Dim r As ADODB.Recordset
Dim sTxt As String
cboLocatario.Clear
Set r = dbData.OpenRecordset("SELECT CODIGO, LOCATARIO, RUA, NUM FROM Cliente ORDER BY LOCATARIO, RUA, NUM")
If r Is Nothing Then Exit Sub
Do While Not r.EOF
    sTxt = Texto(r("LOCATARIO"))
    If Texto(r("RUA")) <> "" Then sTxt = sTxt & " - " & Texto(r("RUA"))
    If Texto(r("NUM")) <> "" Then sTxt = sTxt & ", " & Texto(r("NUM"))
    cboLocatario.AddItem sTxt
    cboLocatario.ItemData(cboLocatario.NewIndex) = CLng(r("CODIGO"))
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
moCombo.AttachTo cboLocatario
End Sub

Private Sub MostrarImovel(ByVal lCodCli As Long)
'preenche rua/numero/bairro do imovel escolhido
Dim r As ADODB.Recordset
Set r = dbData.OpenRecordset("SELECT RUA, NUM, BAIRRO FROM Cliente WHERE CODIGO = " & lCodCli)
If r Is Nothing Then Exit Sub
If Not r.EOF Then
    mCodCli = lCodCli
    txtRua.Text = Texto(r("RUA"))
    txtNum.Text = Texto(r("NUM"))
    txtBairro.Text = Texto(r("BAIRRO"))
End If
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub Mostrar(ByVal lCod As Long)
Dim r As ADODB.Recordset
Set r = dbData.OpenRecordset("SELECT * FROM TAXAS WHERE CODIGO = " & lCod)
If r Is Nothing Then Exit Sub
If r.EOF Then
    If r.State <> 0 Then r.Close
    Exit Sub
End If
LimparCampos
mCarregando = True
mCodigo = lCod
mCodCli = CLng(Moeda(r("COD_LOCATARIO")))
If CBool(r("STATUS")) Then mStatus = -1 Else mStatus = 0
cboLocatario.Text = Texto(r("NOME"))
txtData.Text = Dt(r("DATA"))
txtRua.Text = Texto(r("RUA"))
txtNum.Text = Texto(r("NUM"))
txtBairro.Text = Texto(r("BAIRRO"))
Preencher chkServ, txtServ, Moeda(r("SERVICO"))
Preencher chkHidr, txtHidr, Moeda(r("HIDROMETRO"))
Preencher chkRelig, txtRelig, Moeda(r("RELIGACAO"))
Preencher chkDeslig, txtDeslig, Moeda(r("DESLIGAMENTO"))
If mStatus <> 0 Then
    lblStatus.Caption = "Esta taxa já foi cobrada na fatura " & CStr(Moeda(r("COD_FATURA"))) & " e não pode ser alterada."
End If
mCarregando = False
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub Preencher(ByVal chkX As CheckBox, ByVal txtX As TextBox, ByVal cValor As Currency)
txtX.Text = Format(cValor, "0.00")
If cValor <> 0 Then chkX.Value = 1 Else chkX.Value = 0
txtX.Enabled = (chkX.Value = 1)
End Sub

Private Sub NovaTaxa()
LimparCampos
CarregarImoveis
txtData.Text = Format(Date, "dd/mm/yyyy")
End Sub

Private Function Validar() As Boolean
Dim vNum As Variant
Validar = False
If mCodCli = 0 Then
    MsgBox "Escolha o locatário/imóvel na lista.", vbInformation, "Taxas"
    cboLocatario.SetFocus: Exit Function
End If
If Not IsDate(txtData.Text) Then
    MsgBox "Informe a data (dd/mm/aaaa).", vbInformation, "Taxas"
    txtData.SetFocus: Exit Function
End If
For Each vNum In Array(txtServ, txtHidr, txtRelig, txtDeslig)
    If Not IsNumeric(vNum.Text) Then
        MsgBox "Preencha os valores com números.", vbInformation, "Taxas"
        vNum.SetFocus: Exit Function
    End If
    If CCur(vNum.Text) < 0 Then
        MsgBox "Os valores não podem ser negativos.", vbInformation, "Taxas"
        vNum.SetFocus: Exit Function
    End If
Next
If CCur(txtServ.Text) + CCur(txtHidr.Text) + CCur(txtRelig.Text) + CCur(txtDeslig.Text) = 0 Then
    MsgBox "Marque pelo menos uma taxa e informe o valor.", vbInformation, "Taxas"
    Exit Function
End If
Validar = True
End Function

Private Sub cmdNovo_Click()
NovaTaxa
SetEstado "NOVO"
cboLocatario.SetFocus
End Sub

Private Sub cmdCancelar_Click()
SetEstado "INICIAL"
End Sub

Private Function NomeLocatario() As String
'nome do locatario (coluna LOCATARIO do cadastro), sem o " - rua, numero" que o combo mostra
Dim r As ADODB.Recordset
NomeLocatario = cboLocatario.Text
Set r = dbData.OpenRecordset("SELECT LOCATARIO FROM Cliente WHERE CODIGO = " & mCodCli)
If Not r Is Nothing Then
    If Not r.EOF Then NomeLocatario = Texto(r("LOCATARIO"))
    If r.State <> 0 Then r.Close
End If
Set r = Nothing
End Function

Private Sub cmdSalvar_Click()
Dim sSQL As String
Dim rD As ADODB.Recordset
Dim sErr As String

If mStatus <> 0 Then Exit Sub
If Not Validar Then Exit Sub

On Error GoTo deuErro

'ja existe taxa pendente para este imovel? (a fatura le uma so por vez: altere a existente)
Set rD = dbData.OpenRecordset("SELECT COUNT(*) AS N FROM TAXAS WHERE COD_LOCATARIO = " & mCodCli & " AND STATUS = 0 AND CODIGO <> " & mCodigo & _
    " AND RUA = '" & SQ(txtRua.Text) & "' AND ISNULL(NUM,'') = '" & SQ(txtNum.Text) & "' AND BAIRRO = '" & SQ(txtBairro.Text) & "'")
If Not rD Is Nothing Then
    If Not rD.EOF Then
        If CLng(rD("N")) > 0 Then
            If rD.State <> 0 Then rD.Close
            MsgBox "Este imóvel já tem uma taxa pendente. Selecione-a na lista e altere os valores, em vez de criar outra.", vbInformation, "Taxas"
            Exit Sub
        End If
    End If
    If rD.State <> 0 Then rD.Close
End If
Set rD = Nothing

If mCodigo = 0 Then
    sSQL = "INSERT INTO TAXAS (CODIGO, COD_FATURA, COD_LOCATARIO, NOME, RUA, NUM, BAIRRO, DATA, SERVICO, HIDROMETRO, RELIGACAO, DESLIGAMENTO, STATUS) " & _
           "SELECT ISNULL(MAX(CODIGO), 0) + 1, 0, " & mCodCli & ", '" & SQ(NomeLocatario) & "', '" & SQ(txtRua.Text) & "', '" & SQ(txtNum.Text) & "', '" & SQ(txtBairro.Text) & "', '" & _
           Format(CDate(txtData.Text), "yyyymmdd") & "', " & Dinheiro(txtServ.Text) & ", " & Dinheiro(txtHidr.Text) & ", " & Dinheiro(txtRelig.Text) & ", " & Dinheiro(txtDeslig.Text) & ", 0 FROM TAXAS;"
Else
    sSQL = "UPDATE TAXAS SET DATA = '" & Format(CDate(txtData.Text), "yyyymmdd") & "', SERVICO = " & Dinheiro(txtServ.Text) & ", HIDROMETRO = " & Dinheiro(txtHidr.Text) & _
           ", RELIGACAO = " & Dinheiro(txtRelig.Text) & ", DESLIGAMENTO = " & Dinheiro(txtDeslig.Text) & " WHERE CODIGO = " & mCodigo & " AND STATUS = 0;"
End If
dbData.Execute sSQL

CarregarGrid
SetEstado "INICIAL"
MsgBox "Taxa gravada.", vbInformation, "Taxas"
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Não foi possível gravar a taxa:" & vbCrLf & sErr, vbExclamation, "Taxas"
End Sub

Private Sub cmdExcluir_Click()
Dim sErr As String
If mCodigo = 0 Or mStatus <> 0 Then Exit Sub
If MsgBox("Excluir a taxa pendente de " & cboLocatario.Text & "?", vbQuestion + vbYesNo + vbDefaultButton2, "Taxas") = vbNo Then Exit Sub
On Error GoTo deuErro
dbData.Execute "DELETE FROM TAXAS WHERE CODIGO = " & mCodigo & " AND STATUS = 0"
CarregarGrid
SetEstado "INICIAL"
Exit Sub
deuErro:
sErr = Err.Description
MsgBox "Não foi possível excluir a taxa:" & vbCrLf & sErr, vbExclamation, "Taxas"
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub chkPend_Click()
CarregarGrid
End Sub

Private Sub grdTaxa_Click()
If grdTaxa.Row < 1 Then Exit Sub
If Not IsNumeric(grdTaxa.TextMatrix(grdTaxa.Row, 0)) Then Exit Sub
Mostrar CLng(grdTaxa.TextMatrix(grdTaxa.Row, 0))
If mCodigo = 0 Then Exit Sub
If mStatus = 0 Then SetEstado "EDITA" Else SetEstado "COBRADA"
End Sub

'------------------------------------------------------------ imovel
Private Sub cboLocatario_GotFocus()
If cboLocatario.ListCount = 0 And cboLocatario.Enabled Then CarregarImoveis
SelectControl cboLocatario
End Sub

Private Sub cboLocatario_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboLocatario_LostFocus()
If Not cboLocatario.Enabled Then Exit Sub
If cboLocatario.Text = "" Then mCodCli = 0: Exit Sub
If cboLocatario.ListIndex = -1 Then
    mCodCli = 0
    MsgBox "Locatário inexistente! Escolha um item da lista.", vbExclamation, "Taxas"
    cboLocatario.Text = ""
    Exit Sub
End If
MostrarImovel cboLocatario.ItemData(cboLocatario.ListIndex)
End Sub

Private Sub cboLocatario_Click()
If mCarregando Then Exit Sub
If cboLocatario.ListIndex <> -1 Then MostrarImovel cboLocatario.ItemData(cboLocatario.ListIndex)
End Sub

'------------------------------------------------------------ valores
Private Sub AoMarcar(ByVal chkX As CheckBox, ByVal txtX As TextBox, ByVal cSugerido As Currency)
'marcou: habilita e sugere o valor da tarifa; desmarcou: zera
If chkX.Value = 1 Then
    txtX.Enabled = True
    If Not IsNumeric(txtX.Text) Then txtX.Text = "0,00"
    If CCur(txtX.Text) = 0 Then txtX.Text = Format(cSugerido, "0.00")
    txtX.SetFocus
Else
    txtX.Text = "0,00"
    txtX.Enabled = False
End If
End Sub

Private Sub chkServ_Click()
If mCarregando Then Exit Sub
AoMarcar chkServ, txtServ, 0
End Sub

Private Sub chkHidr_Click()
Dim t As TTarifa
If mCarregando Then Exit Sub
t = Tarifa_Vigente(Date)
AoMarcar chkHidr, txtHidr, CCur(t.TxHidrometro)
End Sub

Private Sub chkRelig_Click()
Dim t As TTarifa
If mCarregando Then Exit Sub
t = Tarifa_Vigente(Date)
AoMarcar chkRelig, txtRelig, CCur(t.TxReligacao)
End Sub

Private Sub chkDeslig_Click()
Dim t As TTarifa
If mCarregando Then Exit Sub
t = Tarifa_Vigente(Date)
AoMarcar chkDeslig, txtDeslig, CCur(t.TxDesligamento)
End Sub

Private Sub SoNumero(ByRef KeyAscii As Integer, ByVal bDecimal As Boolean)
If KeyAscii = 8 Then Exit Sub
If KeyAscii >= 48 And KeyAscii <= 57 Then Exit Sub
If bDecimal And (KeyAscii = 44 Or KeyAscii = 46) Then
    KeyAscii = 44
    Exit Sub
End If
KeyAscii = 0
End Sub

Private Sub FormatarValor(ByVal txtX As TextBox)
If IsNumeric(txtX.Text) Then txtX.Text = Format(CCur(txtX.Text), "0.00") Else txtX.Text = "0,00"
End Sub

Private Sub txtServ_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtServ_LostFocus()
FormatarValor txtServ
End Sub

Private Sub txtHidr_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtHidr_LostFocus()
FormatarValor txtHidr
End Sub

Private Sub txtRelig_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtRelig_LostFocus()
FormatarValor txtRelig
End Sub

Private Sub txtDeslig_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtDeslig_LostFocus()
FormatarValor txtDeslig
End Sub

Private Sub txtData_KeyPress(KeyAscii As Integer)
If KeyAscii = 8 Or KeyAscii = 47 Then Exit Sub
If KeyAscii >= 48 And KeyAscii <= 57 Then Exit Sub
KeyAscii = 0
End Sub

Private Sub txtData_LostFocus()
If IsDate(txtData.Text) Then txtData.Text = Format(CDate(txtData.Text), "dd/mm/yyyy")
End Sub
