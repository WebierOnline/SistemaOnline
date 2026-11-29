VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form Fatura_Pagamento
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pagamento de Fatura"
   ClientHeight    =   7500
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10200
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7500
   ScaleWidth      =   10200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
      Begin VB.Label lblTitulo
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "PAGAMENTO DE FATURA"
         ForeColor       =   &H00800000&
            BeginProperty Font
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         Height          =   450
         Left            =   0
         TabIndex        =   0
         Top             =   90
         Width           =   10200
      End
      Begin VB.Frame fraLoc
         Caption         =   " Locatário "
         Height          =   930
         Left            =   120
         TabIndex        =   1
         Top             =   650
         Width           =   9960
         Begin VB.Label lblLoc
            BackStyle       =   0  'Transparent
            Caption         =   "Locatário (só aparecem os que têm fatura em aberto)"
            Height          =   195
            Left            =   150
            TabIndex        =   2
            Top             =   260
            Width           =   5000
         End
         Begin VB.ComboBox cboLocatario
            Height          =   315
            Left            =   150
            TabIndex        =   3
            Top             =   485
            Width           =   6800
         End
         Begin VB.Label lblContar
            Alignment       =   1
            ForeColor       =   &H000000C0&
            BackStyle       =   0  'Transparent
            Caption         =   ""
            BeginProperty Font
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   7100
            TabIndex        =   4
            Top             =   500
            Width           =   2700
         End
      End
      Begin MSFlexGridLib.MSFlexGrid grdFat
         Height          =   3300
         Left            =   120
         TabIndex        =   5
         Top             =   1650
         Width           =   9960
         _ExtentX        =   17568
         _ExtentY        =   5821
         _Version        =   393216
         Cols            =   9
         FixedCols       =   0
         SelectionMode   =   1
      End
      Begin ChamaleonBtn.chameleonButton cmdTodas
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   5040
         Width           =   1700
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Marcar todas"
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
      Begin ChamaleonBtn.chameleonButton cmdNenhuma
         Height          =   375
         Left            =   1900
         TabIndex        =   7
         Top             =   5040
         Width           =   1700
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Desmarcar todas"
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
      Begin ChamaleonBtn.chameleonButton cmdAntiga
         Height          =   375
         Left            =   3680
         TabIndex        =   8
         Top             =   5040
         Width           =   1700
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Só a mais antiga"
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
      Begin VB.Label lblDica
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Clique na linha (ou use a barra de espaço) para marcar/desmarcar."
         ForeColor       =   &H00606060&
         Height          =   195
         Left            =   5500
         TabIndex        =   9
         Top             =   5130
         Width           =   4580
      End
      Begin VB.Frame fraPag
         Caption         =   " Pagamento "
         Height          =   1350
         Left            =   120
         TabIndex        =   10
         Top             =   5520
         Width           =   9960
         Begin VB.Label lblData
            BackStyle       =   0  'Transparent
            Caption         =   "Data do pagamento"
            Height          =   195
            Left            =   150
            TabIndex        =   11
            Top             =   260
            Width           =   1700
         End
         Begin VB.TextBox txtPagamento
            Alignment       =   2  'Center
            Height          =   315
            Left            =   150
            MaxLength       =   10
            TabIndex        =   12
            Top             =   485
            Width           =   1500
         End
         Begin VB.CheckBox chkMulta
            Caption         =   "Lançar multa e juros na próxima fatura do imóvel"
            Height          =   255
            Left            =   1900
            TabIndex        =   13
            Top             =   520
            Value           =   1  'Checked
            Width           =   4200
         End
         Begin VB.Label lblQtd
            BackStyle       =   0  'Transparent
            Caption         =   "Faturas marcadas: 0"
            Height          =   195
            Left            =   150
            TabIndex        =   14
            Top             =   980
            Width           =   2600
         End
         Begin VB.Label lblResumo
            BackStyle       =   0  'Transparent
            Caption         =   ""
            Height          =   195
            Left            =   2900
            TabIndex        =   15
            Top             =   980
            Width           =   3500
         End
         Begin VB.Label lblTotalT
            Alignment       =   1
            BackStyle       =   0  'Transparent
            Caption         =   "VALOR A RECEBER (R$)"
            BeginProperty Font
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   6500
            TabIndex        =   16
            Top             =   260
            Width           =   3300
         End
         Begin VB.TextBox txtTotal
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BeginProperty Font
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   6500
            Locked          =   -1  'True
            TabIndex        =   17
            Top             =   480
            Width           =   3300
         End
      End
      Begin ChamaleonBtn.chameleonButton cmdPagar
         Height          =   375
         Left            =   6900
         TabIndex        =   18
         Top             =   7000
         Width           =   1900
         _ExtentX        =   2293
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Pagar selecionadas"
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
         Left            =   8900
         TabIndex        =   19
         Top             =   7000
         Width           =   1180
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
Attribute VB_Name = "Fatura_Pagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Pagamento de faturas: lista as faturas em aberto do locatario, o usuario marca as que estao sendo pagas e baixa todas de uma vez.
'Regra de multa/juros (mantida da tela antiga): o que a fatura paga deve de multa e juros NAO e cobrado agora;
'vira um registro em MULTAS (STATUS = 0) que o Fatura_Cadastro cobra na proxima fatura do imovel.
'Em pagamento de varias faturas do mesmo imovel, gera UM registro de multa por imovel (a fatura le um so por vez).

Private Type TFat
    Codigo As Long
    CodLoc As Long
    Nome As String
    Rua As String
    Num As String
    Bairro As String
    Cons As Long
    Venc As Date
    VencOk As Boolean
    Valor As Currency
    Dias As Long
    Multa As Currency
    Juros As Currency
    Sel As Boolean
End Type

Private mFat() As TFat
Private mQtd As Long
Private mNome As String
Private moCombo As cComboHelper

Private Sub Form_Load()
Set moCombo = New cComboHelper
txtPagamento.Text = Format(Date, "dd/mm/yyyy")
ConfigurarGrid
LimparTudo
End Sub

Private Function SQ(ByVal s As String) As String
SQ = Replace(s, "'", "''")
End Function

Private Function Dinheiro(ByVal c As Currency) As String
Dinheiro = Replace(CStr(c), ",", ".")
End Function

Private Function Texto(ByVal v As Variant) As String
If IsNull(v) Then
    Texto = ""
Else
    Texto = Trim$(CStr(v))
End If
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

Private Function DataPagamento() As Date
If IsDate(txtPagamento.Text) Then DataPagamento = CDate(txtPagamento.Text) Else DataPagamento = Date
End Function

Private Sub ConfigurarGrid()
With grdFat
    .Cols = 9
    .Rows = 2
    .FixedRows = 1
    .FixedCols = 0
    .SelectionMode = flexSelectionByRow
    .HighLight = flexHighlightNever
    .FormatString = "^PAGAR|^FATURA|^VENC.|<IMÓVEL|>CONS.|>VALOR|>DIAS|>MULTA|>JUROS"
    .ColWidth(0) = 650
    .ColWidth(1) = 800
    .ColWidth(2) = 1000
    .ColWidth(3) = 2900
    .ColWidth(4) = 650
    .ColWidth(5) = 1000
    .ColWidth(6) = 600
    .ColWidth(7) = 900
    .ColWidth(8) = 900
End With
End Sub

Private Sub LimparTudo()
mQtd = 0
mNome = ""
Erase mFat
grdFat.Rows = 1
lblContar.Caption = ""
AtualizarTotais
End Sub

Private Sub CarregarLocatarios()
'so quem tem fatura em aberto
Dim r As ADODB.Recordset
cboLocatario.Clear
Set r = dbData.OpenRecordset("SELECT DISTINCT NOME FROM FATURA WHERE STATUS = 0 ORDER BY NOME")
If r Is Nothing Then Exit Sub
Do While Not r.EOF
    If Texto(r("NOME")) <> "" Then cboLocatario.AddItem Texto(r("NOME"))
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
moCombo.AttachTo cboLocatario
End Sub

Private Sub CarregarFaturas(ByVal sNome As String)
Dim r As ADODB.Recordset
Dim n As Long
On Error GoTo deuErro
mQtd = 0
Erase mFat
Set r = dbData.OpenRecordset("SELECT COD_FATURA, COD_LOCATARIO, NOME, RUA, NUM, BAIRRO, CONSUMO, VENCIMENTO, VALOR_TOTAL FROM FATURA " & _
    "WHERE NOME = '" & SQ(sNome) & "' AND STATUS = 0 ORDER BY VENCIMENTO, COD_FATURA")
If Not r Is Nothing Then
    Do While Not r.EOF
        n = n + 1
        ReDim Preserve mFat(1 To n)
        With mFat(n)
            .Codigo = CLng(r("COD_FATURA"))
            .CodLoc = CLng(Moeda(r("COD_LOCATARIO")))
            .Nome = Texto(r("NOME"))
            .Rua = Texto(r("RUA"))
            .Num = Texto(r("NUM"))
            .Bairro = Texto(r("BAIRRO"))
            .Cons = CLng(Moeda(r("CONSUMO")))
            .VencOk = False
            If Not IsNull(r("VENCIMENTO")) Then
                If IsDate(r("VENCIMENTO")) Then
                    If Year(CDate(r("VENCIMENTO"))) >= 2000 Then
                        .Venc = CDate(r("VENCIMENTO"))
                        .VencOk = True
                    End If
                End If
            End If
            .Valor = Moeda(r("VALOR_TOTAL"))
            .Sel = False
        End With
        r.MoveNext
    Loop
    If r.State <> 0 Then r.Close
    Set r = Nothing
End If
mQtd = n
mNome = sNome
Recalcular
Exit Sub
deuErro:
MsgBox "Não foi possível listar as faturas:" & vbCrLf & Err.Description, vbExclamation, "Pagamento"
End Sub

Private Sub Recalcular()
'dias de atraso, multa e juros de cada fatura na data de pagamento informada
Dim i As Long
Dim dPag As Date
Dim dJuros As Double
Dim dMulta As Double
Dim lDias As Long
dPag = DataPagamento
dJuros = Tarifa_JurosDia()
dMulta = Tarifa_MultaPerc()
For i = 1 To mQtd
    lDias = 0
    If mFat(i).VencOk Then
        If dPag > mFat(i).Venc Then lDias = DateDiff("d", mFat(i).Venc, dPag)
    End If
    If lDias > 32767 Then lDias = 32767
    mFat(i).Dias = lDias
    If lDias > 0 Then
        mFat(i).Multa = CCur(Round(CDbl(mFat(i).Valor) * dMulta / 100, 2))
        mFat(i).Juros = CCur(Round(CDbl(mFat(i).Valor) * dJuros / 100 * lDias, 2))
    Else
        mFat(i).Multa = 0
        mFat(i).Juros = 0
    End If
Next
MostrarGrid
End Sub

Private Sub MostrarGrid()
Dim i As Long
Dim sVenc As String
Dim sImovel As String
grdFat.Redraw = False
grdFat.Rows = 1
For i = 1 To mQtd
    If mFat(i).VencOk Then sVenc = Format(mFat(i).Venc, "dd/mm/yyyy") Else sVenc = "sem data"
    sImovel = mFat(i).Rua
    If mFat(i).Num <> "" Then sImovel = sImovel & ", " & mFat(i).Num
    grdFat.AddItem IIf(mFat(i).Sel, "X", "") & vbTab & mFat(i).Codigo & vbTab & sVenc & vbTab & sImovel & vbTab & mFat(i).Cons & vbTab & _
        Format(mFat(i).Valor, "#,##0.00") & vbTab & mFat(i).Dias & vbTab & Format(mFat(i).Multa, "#,##0.00") & vbTab & Format(mFat(i).Juros, "#,##0.00")
    PintarLinha i
Next
grdFat.Redraw = True
AtualizarTotais
End Sub

Private Sub PintarLinha(ByVal i As Long)
'linha marcada = fundo azul claro; dias em atraso em vermelho
Dim c As Long
Dim lCor As Long
If mFat(i).Sel Then lCor = RGB(205, 225, 255) Else lCor = RGB(255, 255, 255)
grdFat.Row = i
For c = 0 To grdFat.Cols - 1
    grdFat.Col = c
    grdFat.CellBackColor = lCor
    grdFat.CellFontBold = (c = 0 Or c = 5)
    If c = 6 And mFat(i).Dias > 0 Then
        grdFat.CellForeColor = RGB(192, 0, 0)
    Else
        grdFat.CellForeColor = RGB(0, 0, 0)
    End If
Next
End Sub

Private Sub AtualizarTotais()
Dim i As Long
Dim n As Long
Dim cTotal As Currency
Dim cMultas As Currency
For i = 1 To mQtd
    If mFat(i).Sel Then
        n = n + 1
        cTotal = cTotal + mFat(i).Valor
        cMultas = cMultas + mFat(i).Multa + mFat(i).Juros
    End If
Next
txtTotal.Text = Format(cTotal, "#,##0.00")
lblQtd.Caption = "Faturas marcadas: " & n
If cMultas > 0 Then
    lblResumo.Caption = "Multa + juros: R$ " & Format(cMultas, "#,##0.00") & IIf(chkMulta.Value = 1, " (vai para a próxima fatura)", " (não será lançado)")
Else
    lblResumo.Caption = ""
End If
If mQtd > 0 Then
    lblContar.Caption = mQtd & " conta(s) em aberto"
Else
    lblContar.Caption = ""
End If
cmdPagar.Enabled = (n > 0)
cmdTodas.Enabled = (mQtd > 0)
cmdNenhuma.Enabled = (mQtd > 0)
cmdAntiga.Enabled = (mQtd > 0)
End Sub

Private Sub MarcarTodas(ByVal bMarca As Boolean)
Dim i As Long
For i = 1 To mQtd
    mFat(i).Sel = bMarca
Next
MostrarGrid
End Sub

Private Sub cmdTodas_Click()
MarcarTodas True
End Sub

Private Sub cmdNenhuma_Click()
MarcarTodas False
End Sub

Private Sub cmdAntiga_Click()
'marca so a primeira da lista (a de vencimento mais antigo)
Dim i As Long
For i = 1 To mQtd
    mFat(i).Sel = (i = 1)
Next
MostrarGrid
End Sub

Private Sub Alternar(ByVal lLinha As Long)
If lLinha < 1 Or lLinha > mQtd Then Exit Sub
mFat(lLinha).Sel = Not mFat(lLinha).Sel
grdFat.Redraw = False
If mFat(lLinha).Sel Then grdFat.TextMatrix(lLinha, 0) = "X" Else grdFat.TextMatrix(lLinha, 0) = ""
PintarLinha lLinha
grdFat.Redraw = True
AtualizarTotais
End Sub

Private Sub grdFat_Click()
Alternar grdFat.Row
End Sub

Private Sub grdFat_KeyPress(KeyAscii As Integer)
If KeyAscii = 32 Then Alternar grdFat.Row
End Sub

Private Sub chkMulta_Click()
AtualizarTotais
End Sub

'------------------------------------------------------------ locatario
Private Sub SelecionarLocatario()
Dim sNome As String
sNome = Trim$(cboLocatario.Text)
If sNome = "" Then
    LimparTudo
    Exit Sub
End If
If mQtd > 0 And UCase$(sNome) = UCase$(mNome) Then Exit Sub
CarregarFaturas sNome
If mQtd = 0 Then
    MsgBox "Nenhuma fatura em aberto para esse locatário.", vbInformation, "Pagamento"
    cboLocatario.Text = ""
    LimparTudo
End If
End Sub

Private Sub cboLocatario_GotFocus()
If cboLocatario.ListCount = 0 Then CarregarLocatarios
SelectControl cboLocatario
End Sub

Private Sub cboLocatario_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboLocatario_Click()
SelecionarLocatario
End Sub

Private Sub cboLocatario_LostFocus()
SelecionarLocatario
End Sub

'------------------------------------------------------------ data
Private Sub txtPagamento_KeyPress(KeyAscii As Integer)
If KeyAscii = 8 Or KeyAscii = 47 Then Exit Sub
If KeyAscii >= 48 And KeyAscii <= 57 Then Exit Sub
KeyAscii = 0
End Sub

Private Sub txtPagamento_LostFocus()
If Not IsDate(txtPagamento.Text) Then
    MsgBox "Data de pagamento inválida (dd/mm/aaaa).", vbInformation, "Pagamento"
    txtPagamento.Text = Format(Date, "dd/mm/yyyy")
Else
    txtPagamento.Text = Format(CDate(txtPagamento.Text), "dd/mm/yyyy")
End If
Recalcular
End Sub

'------------------------------------------------------------ pagamento
Private Sub cmdPagar_Click()
Dim i As Long
Dim j As Long
Dim n As Long
Dim cTotal As Currency
Dim cMultas As Currency
Dim bMulta As Boolean
Dim bTrans As Boolean
Dim bAchou As Boolean
Dim lAfet As Long
Dim lMaxMulta As Long
Dim sErr As String
Dim sData As String
Dim rM As ADODB.Recordset
'grupos de multa por imovel (mesmo COD_LOCATARIO + rua + numero + bairro)
Dim gQtd As Long
Dim gCodLoc() As Long
Dim gNome() As String
Dim gRua() As String
Dim gNum() As String
Dim gBairro() As String
Dim gDias() As Long
Dim gMulta() As Currency
Dim gJuros() As Currency

If Not IsDate(txtPagamento.Text) Then
    MsgBox "Informe a data do pagamento.", vbInformation, "Pagamento"
    txtPagamento.SetFocus
    Exit Sub
End If
Recalcular
bMulta = (chkMulta.Value = 1)
For i = 1 To mQtd
    If mFat(i).Sel Then
        n = n + 1
        cTotal = cTotal + mFat(i).Valor
        cMultas = cMultas + mFat(i).Multa + mFat(i).Juros
    End If
Next
If n = 0 Then
    MsgBox "Marque pelo menos uma fatura.", vbInformation, "Pagamento"
    Exit Sub
End If
If MsgBox("Confirmar o pagamento de " & n & " fatura(s) de " & mNome & vbCr & "Valor a receber: R$ " & Format(cTotal, "#,##0.00") & _
    IIf(bMulta And cMultas > 0, vbCr & "Multa e juros (R$ " & Format(cMultas, "#,##0.00") & ") vão para a próxima fatura.", ""), _
    vbQuestion + vbYesNo + vbDefaultButton2, "Pagamento") = vbNo Then Exit Sub

On Error GoTo TrataErro

'agrupa a multa por imovel
If bMulta And cMultas > 0 Then
    For i = 1 To mQtd
        If mFat(i).Sel And (mFat(i).Multa <> 0 Or mFat(i).Juros <> 0) Then
            bAchou = False
            For j = 1 To gQtd
                If gCodLoc(j) = mFat(i).CodLoc And gRua(j) = mFat(i).Rua And gNum(j) = mFat(i).Num And gBairro(j) = mFat(i).Bairro Then
                    gMulta(j) = gMulta(j) + mFat(i).Multa
                    gJuros(j) = gJuros(j) + mFat(i).Juros
                    If mFat(i).Dias > gDias(j) Then gDias(j) = mFat(i).Dias
                    bAchou = True
                    Exit For
                End If
            Next
            If Not bAchou Then
                gQtd = gQtd + 1
                ReDim Preserve gCodLoc(1 To gQtd)
                ReDim Preserve gNome(1 To gQtd)
                ReDim Preserve gRua(1 To gQtd)
                ReDim Preserve gNum(1 To gQtd)
                ReDim Preserve gBairro(1 To gQtd)
                ReDim Preserve gDias(1 To gQtd)
                ReDim Preserve gMulta(1 To gQtd)
                ReDim Preserve gJuros(1 To gQtd)
                gCodLoc(gQtd) = mFat(i).CodLoc
                gNome(gQtd) = mFat(i).Nome
                gRua(gQtd) = mFat(i).Rua
                gNum(gQtd) = mFat(i).Num
                gBairro(gQtd) = mFat(i).Bairro
                gDias(gQtd) = mFat(i).Dias
                gMulta(gQtd) = mFat(i).Multa
                gJuros(gQtd) = mFat(i).Juros
            End If
        End If
    Next
    'ultimo codigo de multa lido ANTES da transacao (nao abrir recordset dentro dela)
    Set rM = dbData.OpenRecordset("SELECT ISNULL(MAX(CODIGO), 0) AS COD FROM MULTAS;")
    If Not rM Is Nothing Then
        If Not rM.EOF Then lMaxMulta = CLng(rM("COD"))
        If rM.State <> 0 Then rM.Close
    End If
    Set rM = Nothing
End If

sData = Format(CDate(txtPagamento.Text), "yyyymmdd")

dbData.Execute "BEGIN TRANSACTION"
bTrans = True
For i = 1 To mQtd
    If mFat(i).Sel Then
        lAfet = 0
        dbData.Execute "UPDATE FATURA SET STATUS = -1, PAGAMENTO = '" & sData & "' WHERE COD_FATURA = " & mFat(i).Codigo & " AND STATUS = 0", lAfet
        If lAfet <> 1 Then
            dbData.Execute "ROLLBACK TRANSACTION"
            bTrans = False
            MsgBox "A fatura " & mFat(i).Codigo & " já foi paga por outro usuário ou o número está repetido." & vbCr & "Nenhum pagamento foi gravado; a lista será recarregada.", vbExclamation, "Pagamento"
            CarregarFaturas mNome
            Exit Sub
        End If
    End If
Next
For j = 1 To gQtd
    lMaxMulta = lMaxMulta + 1
    dbData.Execute "INSERT INTO MULTAS (CODIGO, COD_LOCATARIO, NOME, BAIRRO, RUA, NUM, DIAS, JUROS, MULTA, STATUS) VALUES (" & lMaxMulta & ", " & gCodLoc(j) & ", '" & SQ(gNome(j)) & "', '" & _
        SQ(gBairro(j)) & "', '" & SQ(gRua(j)) & "', '" & SQ(gNum(j)) & "', " & gDias(j) & ", " & Dinheiro(gJuros(j)) & ", " & Dinheiro(gMulta(j)) & ", 0);"
Next
dbData.Execute "COMMIT TRANSACTION"
bTrans = False

MsgBox n & " fatura(s) paga(s). Valor recebido: R$ " & Format(cTotal, "#,##0.00"), vbInformation, "Pagamento"
CarregarFaturas mNome
If mQtd = 0 Then
    cboLocatario.Clear
    cboLocatario.Text = ""
    LimparTudo
End If
cboLocatario.SetFocus
Exit Sub

TrataErro:
sErr = Err.Description
On Error Resume Next
If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
On Error GoTo 0
MsgBox "Não foi possível registrar o pagamento:" & vbCrLf & sErr, vbExclamation, "Pagamento"
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub
