VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form Fatura_Tarifa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tarifas e Taxas da Fatura"
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   9000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
      Begin MSFlexGridLib.MSFlexGrid grdTarifa 
         Height          =   2295
         Left            =   120
         TabIndex        =   0
         Top             =   120
         Width           =   8760
         _ExtentX        =   15450
         _ExtentY        =   4047
         _Version        =   393216
         Cols            =   10
         FixedCols       =   0
         SelectionMode   =   1
      End
      Begin VB.Frame fraDados 
         Caption         =   " Valores da tarifa  (PF = pessoa física, PJ = pessoa jurídica; valores em R$ por m³) "
         Height          =   2745
         Left            =   120
         TabIndex        =   1
         Top             =   2520
         Width           =   8760
         Begin VB.Label lblVig 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Vigência (vale a partir de)"
            Height          =   195
            Left            =   150
            TabIndex        =   2
            Top             =   270
            Width           =   2000
         End
         Begin VB.TextBox txtVig 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   150
            TabIndex        =   3
            Top             =   485
            Width           =   1900
         End
         Begin VB.Label lblLimite 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Consumo mínimo cobrado (m³)"
            Height          =   195
            Left            =   2290
            TabIndex        =   4
            Top             =   270
            Width           =   2000
         End
         Begin VB.TextBox txtLimite 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2290
            TabIndex        =   5
            Top             =   485
            Width           =   1900
         End
         Begin VB.Label lblPFAte 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "PF até o mínimo"
            Height          =   195
            Left            =   150
            TabIndex        =   6
            Top             =   880
            Width           =   2000
         End
         Begin VB.TextBox txtPFAte 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   150
            TabIndex        =   7
            Top             =   1095
            Width           =   1900
         End
         Begin VB.Label lblPFAcima 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "PF acima do mínimo"
            Height          =   195
            Left            =   2290
            TabIndex        =   8
            Top             =   880
            Width           =   2000
         End
         Begin VB.TextBox txtPFAcima 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2290
            TabIndex        =   9
            Top             =   1095
            Width           =   1900
         End
         Begin VB.Label lblPJAte 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "PJ até o mínimo"
            Height          =   195
            Left            =   4430
            TabIndex        =   10
            Top             =   880
            Width           =   2000
         End
         Begin VB.TextBox txtPJAte 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   4430
            TabIndex        =   11
            Top             =   1095
            Width           =   1900
         End
         Begin VB.Label lblPJAcima 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "PJ acima do mínimo"
            Height          =   195
            Left            =   6570
            TabIndex        =   12
            Top             =   880
            Width           =   2000
         End
         Begin VB.TextBox txtPJAcima 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6570
            TabIndex        =   13
            Top             =   1095
            Width           =   1900
         End
         Begin VB.Label lblTxHidr 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Taxa de Hidrômetro (R$)"
            Height          =   195
            Left            =   150
            TabIndex        =   14
            Top             =   1490
            Width           =   2000
         End
         Begin VB.TextBox txtTxHidr 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   150
            TabIndex        =   15
            Top             =   1705
            Width           =   1900
         End
         Begin VB.Label lblTxRelig 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Taxa de Religação (R$)"
            Height          =   195
            Left            =   2290
            TabIndex        =   16
            Top             =   1490
            Width           =   2000
         End
         Begin VB.TextBox txtTxRelig 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2290
            TabIndex        =   17
            Top             =   1705
            Width           =   1900
         End
         Begin VB.Label lblTxDeslig 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Taxa de Desligamento (R$)"
            Height          =   195
            Left            =   4430
            TabIndex        =   18
            Top             =   1490
            Width           =   2000
         End
         Begin VB.TextBox txtTxDeslig 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   4430
            TabIndex        =   19
            Top             =   1705
            Width           =   1900
         End
         Begin VB.Label lblMulta 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Multa por atraso (%)"
            Height          =   195
            Left            =   150
            TabIndex        =   20
            Top             =   2100
            Width           =   2000
         End
         Begin VB.TextBox txtMulta 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   150
            TabIndex        =   21
            Top             =   2315
            Width           =   1900
         End
         Begin VB.Label lblJuros 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Juros por dia de atraso (%)"
            Height          =   195
            Left            =   2290
            TabIndex        =   22
            Top             =   2100
            Width           =   2000
         End
         Begin VB.TextBox txtJuros 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2290
            TabIndex        =   23
            Top             =   2315
            Width           =   1900
         End
         Begin VB.Label lblDiaVenc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Dia do vencimento"
            Height          =   195
            Left            =   4430
            TabIndex        =   24
            Top             =   2100
            Width           =   2000
         End
         Begin VB.TextBox txtDiaVenc 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   4430
            TabIndex        =   25
            Top             =   2315
            Width           =   1900
         End
         Begin VB.Label lblDiaCorte 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Dia de corte da leitura"
            Height          =   195
            Left            =   6570
            TabIndex        =   26
            Top             =   2100
            Width           =   2000
         End
         Begin VB.TextBox txtDiaCorte 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6570
            TabIndex        =   27
            Top             =   2315
            Width           =   1900
         End
      End
      Begin ChamaleonBtn.chameleonButton cmdNovo 
         Height          =   375
         Left            =   120
         TabIndex        =   28
         Top             =   5560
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
         TabIndex        =   29
         Top             =   5560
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
         TabIndex        =   30
         Top             =   5560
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
         TabIndex        =   31
         Top             =   5560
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
         TabIndex        =   32
         Top             =   5560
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
      Begin VB.Label lblInfo 
         BackStyle       =   0  'Transparent
         Caption         =   "A fatura usa a tarifa de vigência mais recente que já começou. Leitura feita após o dia de corte vence no mês seguinte."
         Height          =   195
         Left            =   120
         TabIndex        =   33
         Top             =   5300
         Width           =   8760
      End
End
Attribute VB_Name = "Fatura_Tarifa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Cadastro de tarifas e taxas da fatura (tabela FATURA_TARIFA). Cada linha vale a partir da sua VIGENCIA;
'a fatura usa a mais recente que ja comecou (ver modFaturaTarifa.Tarifa_Vigente).
Private mCodigo As Long

Private Sub Form_Load()
ConfigurarGrid
CarregarGrid
SetEstado "INICIAL"
End Sub

Private Sub SetEstado(ByVal sEst As String)
'INICIAL: so Novo/Fechar. NOVO: Salvar/Cancelar. EDITA (linha da grade selecionada): Novo/Salvar/Cancelar/Excluir.
Select Case sEst
    Case "INICIAL"
        LimparCampos
        cmdNovo.Enabled = True
        cmdSalvar.Enabled = False
        cmdCancelar.Enabled = False
        cmdExcluir.Enabled = False
        fraDados.Enabled = False
        grdTarifa.HighLight = flexHighlightNever
    Case "NOVO"
        cmdNovo.Enabled = False
        cmdSalvar.Enabled = True
        cmdCancelar.Enabled = True
        cmdExcluir.Enabled = False
        fraDados.Enabled = True
        grdTarifa.HighLight = flexHighlightNever
    Case "EDITA"
        cmdNovo.Enabled = True
        cmdSalvar.Enabled = True
        cmdCancelar.Enabled = True
        cmdExcluir.Enabled = True
        fraDados.Enabled = True
        grdTarifa.HighLight = flexHighlightAlways
End Select
End Sub

Private Sub LimparCampos()
mCodigo = 0
txtVig.Text = ""
txtLimite.Text = ""
txtPFAte.Text = ""
txtPFAcima.Text = ""
txtPJAte.Text = ""
txtPJAcima.Text = ""
txtTxHidr.Text = ""
txtTxRelig.Text = ""
txtTxDeslig.Text = ""
txtMulta.Text = ""
txtJuros.Text = ""
txtDiaVenc.Text = ""
txtDiaCorte.Text = ""
End Sub

Private Sub ConfigurarGrid()
With grdTarifa
    .Cols = 10
    .Rows = 2
    .FixedRows = 1
    .FixedCols = 0
    .SelectionMode = flexSelectionByRow
    .FormatString = "CODIGO|^SITUAÇÃO|^VIGÊNCIA|^MÍN. m³|>PF ATÉ|>PF ACIMA|>PJ ATÉ|>PJ ACIMA|>MULTA %|>JUROS %/DIA"
    .ColWidth(0) = 0
    .ColWidth(1) = 1050
    .ColWidth(2) = 1050
    .ColWidth(3) = 800
    .ColWidth(4) = 850
    .ColWidth(5) = 900
    .ColWidth(6) = 850
    .ColWidth(7) = 900
    .ColWidth(8) = 1000
    .ColWidth(9) = 1250
End With
End Sub

Private Sub CarregarGrid()
Dim r As ADODB.Recordset
Dim t As TTarifa
Dim i As Long
Dim sSit As String

t = Tarifa_Vigente(Date)
Set r = dbData.OpenRecordset("SELECT * FROM FATURA_TARIFA ORDER BY VIGENCIA DESC, CODIGO DESC")
grdTarifa.Rows = 1
If Not r Is Nothing Then
    Do While Not r.EOF
        If CLng(r("CODIGO")) = t.Codigo Then
            sSit = "VIGENTE"
        ElseIf CDate(r("VIGENCIA")) > Date Then
            sSit = "FUTURA"
        Else
            sSit = "ANTERIOR"
        End If
        grdTarifa.AddItem r("CODIGO") & vbTab & sSit & vbTab & Format(r("VIGENCIA"), "dd/mm/yyyy") & vbTab & r("LIMITE_M3") & vbTab & _
            Format(CCur(r("PF_ATE")), "#,##0.00") & vbTab & Format(CCur(r("PF_ACIMA")), "#,##0.00") & vbTab & _
            Format(CCur(r("PJ_ATE")), "#,##0.00") & vbTab & Format(CCur(r("PJ_ACIMA")), "#,##0.00") & vbTab & _
            Format(CDbl(r("MULTA_PERC")), "0.00") & vbTab & Format(CDbl(r("JUROS_DIA_PERC")), "0.000")
        i = grdTarifa.Rows - 1
        grdTarifa.Row = i
        grdTarifa.Col = 1
        grdTarifa.CellFontBold = True
        If sSit = "VIGENTE" Then
            grdTarifa.CellForeColor = RGB(0, 110, 40)
        ElseIf sSit = "FUTURA" Then
            grdTarifa.CellForeColor = RGB(0, 60, 160)
        Else
            grdTarifa.CellForeColor = RGB(110, 110, 110)
        End If
        r.MoveNext
    Loop
    If r.State <> 0 Then r.Close
    Set r = Nothing
End If
If grdTarifa.Rows > 1 Then grdTarifa.Row = 1
End Sub

Private Sub Mostrar(ByVal lCod As Long)
Dim r As ADODB.Recordset

Set r = dbData.OpenRecordset("SELECT * FROM FATURA_TARIFA WHERE CODIGO = " & lCod)
If r Is Nothing Then Exit Sub
If r.EOF Then
    If r.State <> 0 Then r.Close
    Exit Sub
End If
mCodigo = lCod
txtVig.Text = Format(r("VIGENCIA"), "dd/mm/yyyy")
txtLimite.Text = CStr(r("LIMITE_M3"))
txtPFAte.Text = Format(CCur(r("PF_ATE")), "0.00")
txtPFAcima.Text = Format(CCur(r("PF_ACIMA")), "0.00")
txtPJAte.Text = Format(CCur(r("PJ_ATE")), "0.00")
txtPJAcima.Text = Format(CCur(r("PJ_ACIMA")), "0.00")
txtTxHidr.Text = Format(CCur(r("TX_HIDROMETRO")), "0.00")
txtTxRelig.Text = Format(CCur(r("TX_RELIGACAO")), "0.00")
txtTxDeslig.Text = Format(CCur(r("TX_DESLIGAMENTO")), "0.00")
txtMulta.Text = Format(CDbl(r("MULTA_PERC")), "0.00")
txtJuros.Text = Format(CDbl(r("JUROS_DIA_PERC")), "0.000")
txtDiaVenc.Text = CStr(r("DIA_VENCIMENTO"))
txtDiaCorte.Text = CStr(r("DIA_CORTE"))
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub NovaTarifa()
'campos em branco, ja com os valores da tarifa atual para facilitar (so mudar o que reajustou)
Dim t As TTarifa

t = Tarifa_Vigente(Date)
mCodigo = 0
txtVig.Text = Format(Date, "dd/mm/yyyy")
txtLimite.Text = CStr(t.Limite)
txtPFAte.Text = Format(t.PFAte, "0.00")
txtPFAcima.Text = Format(t.PFAcima, "0.00")
txtPJAte.Text = Format(t.PJAte, "0.00")
txtPJAcima.Text = Format(t.PJAcima, "0.00")
txtTxHidr.Text = Format(t.TxHidrometro, "0.00")
txtTxRelig.Text = Format(t.TxReligacao, "0.00")
txtTxDeslig.Text = Format(t.TxDesligamento, "0.00")
txtMulta.Text = Format(t.MultaPerc, "0.00")
txtJuros.Text = Format(t.JurosDia, "0.000")
txtDiaVenc.Text = CStr(t.DiaVenc)
txtDiaCorte.Text = CStr(t.DiaCorte)
End Sub

Private Function Dinheiro(ByVal s As String) As String
'texto digitado -> numero para SQL (ponto decimal)
Dinheiro = Replace(CStr(CCur(s)), ",", ".")
End Function

Private Function Percentual(ByVal s As String) As String
Percentual = Replace(CStr(CDbl(s)), ",", ".")
End Function

Private Function Validar() As Boolean
Dim i As Long
Dim vNum As Variant

Validar = False
If Not IsDate(txtVig.Text) Then
    MsgBox "Informe a data de vigência (dd/mm/aaaa).", vbInformation, "Tarifas"
    txtVig.SetFocus: Exit Function
End If
For Each vNum In Array(txtLimite, txtPFAte, txtPFAcima, txtPJAte, txtPJAcima, txtTxHidr, txtTxRelig, txtTxDeslig, txtMulta, txtJuros, txtDiaVenc, txtDiaCorte)
    If Not IsNumeric(vNum.Text) Then
        MsgBox "Preencha todos os valores com números.", vbInformation, "Tarifas"
        vNum.SetFocus: Exit Function
    End If
    If CDbl(vNum.Text) < 0 Then
        MsgBox "Não use valores negativos.", vbInformation, "Tarifas"
        vNum.SetFocus: Exit Function
    End If
Next
If Val(txtLimite.Text) < 1 Then
    MsgBox "O consumo mínimo deve ser de pelo menos 1 m³.", vbInformation, "Tarifas"
    txtLimite.SetFocus: Exit Function
End If
If Val(txtDiaVenc.Text) < 1 Or Val(txtDiaVenc.Text) > 28 Then
    MsgBox "O dia do vencimento deve ser de 1 a 28.", vbInformation, "Tarifas"
    txtDiaVenc.SetFocus: Exit Function
End If
If Val(txtDiaCorte.Text) < 0 Or Val(txtDiaCorte.Text) > 31 Then
    MsgBox "O dia de corte da leitura deve ser de 0 a 31.", vbInformation, "Tarifas"
    txtDiaCorte.SetFocus: Exit Function
End If
If CDbl(txtMulta.Text) > 100 Or CDbl(txtJuros.Text) > 100 Then
    MsgBox "Multa e juros são percentuais (0 a 100).", vbInformation, "Tarifas"
    txtMulta.SetFocus: Exit Function
End If
Validar = True
End Function

Private Sub cmdNovo_Click()
NovaTarifa
SetEstado "NOVO"
txtVig.SetFocus
End Sub

Private Sub cmdCancelar_Click()
SetEstado "INICIAL"
End Sub

Private Sub cmdSalvar_Click()
Dim sSQL As String
Dim rD As ADODB.Recordset
Dim sErr As String

If Not Validar Then Exit Sub

On Error GoTo deuErro

'ja existe outra tarifa com a mesma vigencia?
Set rD = dbData.OpenRecordset("SELECT COUNT(*) AS N FROM FATURA_TARIFA WHERE VIGENCIA = '" & Format(CDate(txtVig.Text), "yyyymmdd") & "' AND CODIGO <> " & mCodigo)
If Not rD Is Nothing Then
    If Not rD.EOF Then
        If CLng(rD("N")) > 0 Then
            If rD.State <> 0 Then rD.Close
            MsgBox "Já existe uma tarifa com essa data de vigência. Selecione-a na lista para alterar, ou use outra data.", vbInformation, "Tarifas"
            txtVig.SetFocus
            Exit Sub
        End If
    End If
    If rD.State <> 0 Then rD.Close
End If
Set rD = Nothing

If mCodigo = 0 Then
    sSQL = "INSERT INTO FATURA_TARIFA (VIGENCIA, LIMITE_M3, PF_ATE, PF_ACIMA, PJ_ATE, PJ_ACIMA, TX_HIDROMETRO, TX_RELIGACAO, TX_DESLIGAMENTO, MULTA_PERC, JUROS_DIA_PERC, DIA_VENCIMENTO, DIA_CORTE) VALUES (" & _
           "'" & Format(CDate(txtVig.Text), "yyyymmdd") & "', " & CLng(txtLimite.Text) & ", " & Dinheiro(txtPFAte.Text) & ", " & Dinheiro(txtPFAcima.Text) & ", " & _
           Dinheiro(txtPJAte.Text) & ", " & Dinheiro(txtPJAcima.Text) & ", " & Dinheiro(txtTxHidr.Text) & ", " & Dinheiro(txtTxRelig.Text) & ", " & _
           Dinheiro(txtTxDeslig.Text) & ", " & Percentual(txtMulta.Text) & ", " & Percentual(txtJuros.Text) & ", " & CLng(txtDiaVenc.Text) & ", " & CLng(txtDiaCorte.Text) & ");"
Else
    sSQL = "UPDATE FATURA_TARIFA SET VIGENCIA = '" & Format(CDate(txtVig.Text), "yyyymmdd") & "', LIMITE_M3 = " & CLng(txtLimite.Text) & _
           ", PF_ATE = " & Dinheiro(txtPFAte.Text) & ", PF_ACIMA = " & Dinheiro(txtPFAcima.Text) & ", PJ_ATE = " & Dinheiro(txtPJAte.Text) & _
           ", PJ_ACIMA = " & Dinheiro(txtPJAcima.Text) & ", TX_HIDROMETRO = " & Dinheiro(txtTxHidr.Text) & ", TX_RELIGACAO = " & Dinheiro(txtTxRelig.Text) & _
           ", TX_DESLIGAMENTO = " & Dinheiro(txtTxDeslig.Text) & ", MULTA_PERC = " & Percentual(txtMulta.Text) & ", JUROS_DIA_PERC = " & Percentual(txtJuros.Text) & _
           ", DIA_VENCIMENTO = " & CLng(txtDiaVenc.Text) & ", DIA_CORTE = " & CLng(txtDiaCorte.Text) & " WHERE CODIGO = " & mCodigo & ";"
End If
dbData.Execute sSQL

CarregarGrid
SetEstado "INICIAL"
MsgBox "Tarifa gravada.", vbInformation, "Tarifas"
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Não foi possível gravar a tarifa:" & vbCrLf & sErr, vbExclamation, "Tarifas"
End Sub

Private Sub cmdExcluir_Click()
Dim rD As ADODB.Recordset
Dim sErr As String

If mCodigo = 0 Then Exit Sub
On Error GoTo deuErro

Set rD = dbData.OpenRecordset("SELECT COUNT(*) AS N FROM FATURA_TARIFA")
If Not rD Is Nothing Then
    If Not rD.EOF Then
        If CLng(rD("N")) <= 1 Then
            If rD.State <> 0 Then rD.Close
            MsgBox "Mantenha pelo menos uma tarifa cadastrada.", vbInformation, "Tarifas"
            Exit Sub
        End If
    End If
    If rD.State <> 0 Then rD.Close
End If
Set rD = Nothing

If MsgBox("Excluir a tarifa com vigência em " & txtVig.Text & "?" & vbCr & "As faturas já gravadas não mudam.", vbQuestion + vbYesNo + vbDefaultButton2, "Tarifas") = vbNo Then Exit Sub
dbData.Execute "DELETE FROM FATURA_TARIFA WHERE CODIGO = " & mCodigo
CarregarGrid
SetEstado "INICIAL"
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Não foi possível excluir a tarifa:" & vbCrLf & sErr, vbExclamation, "Tarifas"
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub grdTarifa_Click()
If grdTarifa.Row < 1 Then Exit Sub
If Not IsNumeric(grdTarifa.TextMatrix(grdTarifa.Row, 0)) Then Exit Sub
Mostrar CLng(grdTarifa.TextMatrix(grdTarifa.Row, 0))
If mCodigo > 0 Then SetEstado "EDITA"
End Sub

'------------------------------------------------------------ digitacao
Private Sub SoNumero(ByRef KeyAscii As Integer, ByVal bDecimal As Boolean)
If KeyAscii = 8 Then Exit Sub
If KeyAscii >= 48 And KeyAscii <= 57 Then Exit Sub
If bDecimal And (KeyAscii = 44 Or KeyAscii = 46) Then
    KeyAscii = 44
    Exit Sub
End If
KeyAscii = 0
End Sub

Private Sub txtVig_KeyPress(KeyAscii As Integer)
If KeyAscii = 8 Or KeyAscii = 47 Then Exit Sub
If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtVig_LostFocus()
If IsDate(txtVig.Text) Then txtVig.Text = Format(CDate(txtVig.Text), "dd/mm/yyyy")
End Sub

Private Sub txtPFAte_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtPFAte_LostFocus()
If IsNumeric(txtPFAte.Text) Then txtPFAte.Text = Format(CCur(txtPFAte.Text), "0.00")
End Sub

Private Sub txtPFAcima_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtPFAcima_LostFocus()
If IsNumeric(txtPFAcima.Text) Then txtPFAcima.Text = Format(CCur(txtPFAcima.Text), "0.00")
End Sub

Private Sub txtPJAte_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtPJAte_LostFocus()
If IsNumeric(txtPJAte.Text) Then txtPJAte.Text = Format(CCur(txtPJAte.Text), "0.00")
End Sub

Private Sub txtPJAcima_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtPJAcima_LostFocus()
If IsNumeric(txtPJAcima.Text) Then txtPJAcima.Text = Format(CCur(txtPJAcima.Text), "0.00")
End Sub

Private Sub txtTxHidr_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtTxHidr_LostFocus()
If IsNumeric(txtTxHidr.Text) Then txtTxHidr.Text = Format(CCur(txtTxHidr.Text), "0.00")
End Sub

Private Sub txtTxRelig_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtTxRelig_LostFocus()
If IsNumeric(txtTxRelig.Text) Then txtTxRelig.Text = Format(CCur(txtTxRelig.Text), "0.00")
End Sub

Private Sub txtTxDeslig_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtTxDeslig_LostFocus()
If IsNumeric(txtTxDeslig.Text) Then txtTxDeslig.Text = Format(CCur(txtTxDeslig.Text), "0.00")
End Sub

Private Sub txtMulta_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtJuros_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, True
End Sub

Private Sub txtLimite_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, False
End Sub

Private Sub txtDiaVenc_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, False
End Sub

Private Sub txtDiaCorte_KeyPress(KeyAscii As Integer)
SoNumero KeyAscii, False
End Sub
