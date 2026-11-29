VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.4#0"; "comctl32.ocx"
Begin VB.Form Fatura_Impressao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impressão de Faturas"
   ClientHeight    =   4200
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6525
   Icon            =   "Fatura_Impressao.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   ScaleHeight     =   4200
   ScaleWidth      =   6525
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Height          =   2400
      Left            =   60
      ScaleHeight     =   2340
      ScaleWidth      =   6315
      TabIndex        =   3
      Top             =   600
      Width           =   6375
      Begin VB.CheckBox chkFatura 
         Appearance      =   0  'Flat
         Caption         =   "SÓ A FATURA VENC.:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   225
         Left            =   60
         TabIndex        =   10
         Top             =   1900
         Width           =   2265
      End
      Begin VB.ComboBox cboFatura 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Enabled         =   0   'False
         Height          =   315
         Left            =   2460
         TabIndex        =   9
         Top             =   1860
         Width           =   2600
      End
      Begin VB.OptionButton optTodos 
         Appearance      =   0  'Flat
         Caption         =   "&TODAS AS FATURAS EM ABERTO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   60
         TabIndex        =   8
         Top             =   60
         Width           =   4500
      End
      Begin VB.OptionButton optMes 
         Appearance      =   0  'Flat
         Caption         =   "&MÊS/ANO DE VENCIMENTO:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   60
         TabIndex        =   7
         Top             =   510
         Value           =   -1  'True
         Width           =   4500
      End
      Begin VB.ComboBox cboMes 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Height          =   315
         Left            =   60
         TabIndex        =   6
         Top             =   810
         Width           =   2300
      End
      Begin VB.ComboBox cboAno 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Height          =   315
         Left            =   2450
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   810
         Width           =   1100
      End
      Begin VB.OptionButton optCliente 
         Appearance      =   0  'Flat
         Caption         =   "&SOMENTE DO IMÓVEL (com fatura em aberto):"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   60
         TabIndex        =   5
         Top             =   1230
         Width           =   4500
      End
      Begin VB.ComboBox cboCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000E&
         Height          =   315
         Left            =   60
         TabIndex        =   4
         Top             =   1515
         Width           =   6195
      End
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir"
      Height          =   735
      Left            =   5715
      Picture         =   "Fatura_Impressao.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir"
      Top             =   3105
      Width           =   735
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   285
      Left            =   0
      TabIndex        =   1
      Top             =   3915
      Width           =   6525
      _ExtentX        =   11509
      _ExtentY        =   503
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   3
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            AutoSize        =   1
            Object.Width           =   7541
            Text            =   "Desenv.: Online.Info - Tel.: (89) 9 9427-5280"
            TextSave        =   "Desenv.: Online.Info - Tel.: (89) 9 9427-5280"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   1940
            MinWidth        =   1940
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1940
            MinWidth        =   1940
            TextSave        =   "15:27"
            Object.Tag             =   ""
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label33 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "IMPRESSÃO DE FATURAS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   435
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   6390
   End
End
Attribute VB_Name = "Fatura_Impressao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Impressao das faturas em aberto: todas, por mes/ano de vencimento, ou so de um imovel (opcionalmente uma fatura so).
Private moCombo As cComboHelper
Private mCodImovel As Long      'imovel cujas faturas estao no cboFatura

Private Function SQ(ByVal s As String) As String
SQ = Replace(s, "'", "''")
End Function

Private Function Texto(ByVal v As Variant) As String
If IsNull(v) Then
    Texto = ""
Else
    Texto = Trim$(CStr(v))
End If
End Function

Private Sub Form_Load()
Set moCombo = New cComboHelper
loadMes
loadAno
loadCliente
StatusBar1.Panels(2).Text = Format(Date, "DD/MM/YY")
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set moCombo = Nothing
End Sub

Private Sub loadMes()
Dim i As Long
cboMes.Clear
For i = 1 To 12
    cboMes.AddItem UCase(MonthName(i))
Next
cboMes.ListIndex = Month(Date) - 1
End Sub

Private Sub loadAno()
'anos que tem fatura em aberto (vencimento invalido, antes de 2000, fica de fora)
Dim r As ADODB.Recordset
Dim i As Long
cboAno.Clear
Set r = dbData.OpenRecordset("SELECT DISTINCT YEAR(VENCIMENTO) AS ANO FROM FATURA WHERE STATUS = 0 AND VENCIMENTO >= '20000101' ORDER BY 1 DESC")
If Not r Is Nothing Then
    Do While Not r.EOF
        cboAno.AddItem CStr(r("ANO"))
        r.MoveNext
    Loop
    If r.State <> 0 Then r.Close
    Set r = Nothing
End If
If cboAno.ListCount = 0 Then cboAno.AddItem CStr(Year(Date))
For i = 0 To cboAno.ListCount - 1
    If cboAno.List(i) = CStr(Year(Date)) Then cboAno.ListIndex = i
Next
If cboAno.ListIndex = -1 Then cboAno.ListIndex = 0
End Sub

Private Sub loadCliente()
'um item por imovel que tem fatura em aberto: "LOCATARIO - RUA, NUM" (ItemData = FATURA.COD_LOCATARIO). Imovel que ja nao existe no cadastro entra pelo nome gravado na fatura
Dim r As ADODB.Recordset
Dim sTxt As String
cboCliente.Clear
Set r = dbData.OpenRecordset("SELECT C.CODIGO AS COD, C.LOCATARIO AS NOME, C.RUA AS RUA, C.NUM AS NUM FROM CLIENTE C WHERE EXISTS (SELECT 1 FROM FATURA F WHERE F.COD_LOCATARIO = C.CODIGO AND F.STATUS = 0) " & _
    "UNION ALL SELECT F.COD_LOCATARIO, MAX(F.NOME), MAX(F.RUA), MAX(F.NUM) FROM FATURA F WHERE F.STATUS = 0 AND F.COD_LOCATARIO IS NOT NULL AND NOT EXISTS (SELECT 1 FROM CLIENTE C WHERE C.CODIGO = F.COD_LOCATARIO) GROUP BY F.COD_LOCATARIO " & _
    "ORDER BY 2, 3, 4")
If r Is Nothing Then Exit Sub
Do While Not r.EOF
    sTxt = UCase$(Texto(r("NOME")))
    If Texto(r("RUA")) <> "" Then sTxt = sTxt & " - " & UCase$(Texto(r("RUA")))
    If Texto(r("NUM")) <> "" Then sTxt = sTxt & ", " & Texto(r("NUM"))
    cboCliente.AddItem sTxt
    cboCliente.ItemData(cboCliente.NewIndex) = CLng(r("COD"))
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub loadFaturas()
'faturas em aberto do imovel escolhido: "dd/mm/aa  (no 12345)"; ItemData = COD_FATURA
Dim r As ADODB.Recordset
Dim sTxt As String
cboFatura.Clear
mCodImovel = 0
If cboCliente.ListIndex = -1 Then Exit Sub
mCodImovel = cboCliente.ItemData(cboCliente.ListIndex)
Set r = dbData.OpenRecordset("SELECT COD_FATURA, VENCIMENTO FROM FATURA WHERE COD_LOCATARIO = " & mCodImovel & " AND STATUS = 0 ORDER BY VENCIMENTO, COD_FATURA")
If r Is Nothing Then Exit Sub
Do While Not r.EOF
    If IsNull(r("VENCIMENTO")) Then
        sTxt = "sem data"
    Else
        sTxt = Format(r("VENCIMENTO"), "dd/mm/yy")
    End If
    cboFatura.AddItem sTxt & "  (nº " & r("COD_FATURA") & ")"
    cboFatura.ItemData(cboFatura.NewIndex) = CLng(r("COD_FATURA"))
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
If chkFatura.Value = 1 And cboFatura.ListCount > 0 Then cboFatura.ListIndex = 0
End Sub

'------------------------------------------------------------ controles
Private Sub cboCliente_Click()
loadFaturas
End Sub

Private Sub cboCliente_LostFocus()
If cboCliente.ListIndex <> -1 Then
    If cboCliente.ItemData(cboCliente.ListIndex) <> mCodImovel Then loadFaturas
End If
End Sub

Private Sub cboCliente_GotFocus()
moCombo.AttachTo cboCliente
End Sub

Private Sub cboCliente_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboFatura_GotFocus()
moCombo.AttachTo cboFatura
End Sub

Private Sub cboMes_GotFocus()
moCombo.AttachTo cboMes
End Sub

Private Sub cboMes_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub chkFatura_Click()
If chkFatura.Value = 1 Then
    cboFatura.Enabled = True
    If cboFatura.ListCount > 0 And cboFatura.ListIndex = -1 Then cboFatura.ListIndex = 0
    cboFatura.SetFocus
Else
    cboFatura.Enabled = False
End If
End Sub

Private Sub optCliente_Click()
cboCliente.SetFocus
End Sub

Private Sub optMes_Click()
cboMes.SetFocus
End Sub

'------------------------------------------------------------ impressao
Private Sub cmdImprimir_Click()
Dim sWhere As String
Dim dIni As Date
Dim dFim As Date

If optTodos.Value = True Then
    sWhere = "STATUS = 0"
ElseIf optMes.Value = True Then
    If cboMes.ListIndex = -1 Then
        MsgBox "Escolha o mês de vencimento.", vbInformation, "Impressão"
        cboMes.SetFocus
        Exit Sub
    End If
    If cboAno.ListIndex = -1 Then
        MsgBox "Escolha o ano de vencimento.", vbInformation, "Impressão"
        cboAno.SetFocus
        Exit Sub
    End If
    dIni = DateSerial(CLng(cboAno.Text), cboMes.ListIndex + 1, 1)
    dFim = DateAdd("m", 1, dIni)
    sWhere = "STATUS = 0 AND VENCIMENTO >= '" & Format(dIni, "yyyymmdd") & "' AND VENCIMENTO < '" & Format(dFim, "yyyymmdd") & "'"
Else
    If cboCliente.ListIndex = -1 Then
        MsgBox "Escolha o imóvel na lista.", vbInformation, "Impressão"
        cboCliente.SetFocus
        Exit Sub
    End If
    sWhere = "STATUS = 0 AND COD_LOCATARIO = " & cboCliente.ItemData(cboCliente.ListIndex)
    If chkFatura.Value = 1 Then
        If cboFatura.ListIndex = -1 Then
            MsgBox "Escolha a fatura (vencimento) que será impressa.", vbInformation, "Impressão"
            cboFatura.SetFocus
            Exit Sub
        End If
        sWhere = sWhere & " AND COD_FATURA = " & cboFatura.ItemData(cboFatura.ListIndex)
    End If
End If
Imprimir sWhere, optTodos.Value
End Sub

Private Sub Imprimir(ByVal sWhere As String, ByVal bConfirmar As Boolean)
Dim r As ADODB.Recordset
Dim n As Long
Dim sErr As String

On Error GoTo deuErro

Set r = dbData.OpenRecordset("SELECT COUNT(*) AS N FROM FATURA WHERE " & sWhere)
If Not r Is Nothing Then
    If Not r.EOF Then n = CLng(r("N"))
    If r.State <> 0 Then r.Close
End If
Set r = Nothing
If n = 0 Then
    MsgBox "NENHUMA FATURA ENCONTRADA !!", vbExclamation, "Impressão"
    Exit Sub
End If
If bConfirmar Or n > 100 Then
    If MsgBox("Serão impressas " & n & " fatura(s). Continuar?", vbQuestion + vbYesNo + vbDefaultButton2, "Impressão") = vbNo Then Exit Sub
End If

Set r = dbData.OpenRecordset("SELECT * FROM FATURA WHERE " & sWhere & " ORDER BY COD_FATURA")
If r Is Nothing Then Exit Sub
If r.EOF Then
    MsgBox "NENHUMA FATURA ENCONTRADA !!", vbExclamation, "Impressão"
    Exit Sub
End If

Me.Hide                          'o relatorio abre por cima: esconde esta tela (modal) enquanto ele esta aberto, como no Fatura_Cadastro
Set Rel_Fatura_Consulta.rsFatura = r
Rel_Fatura_Consulta.Relatorio.NumeroRegistros = n
Rel_Fatura_Consulta.Relatorio.Pagina = pagUsuario
Rel_Fatura_Consulta.Relatorio.MargemDireita = 0
Rel_Fatura_Consulta.Relatorio.MargemEsquerda = 1
Rel_Fatura_Consulta.Relatorio.MargemInferior = 0
Rel_Fatura_Consulta.Relatorio.MargemSuperior = 1
Rel_Fatura_Consulta.Relatorio.AlturaPapel = 296
Rel_Fatura_Consulta.Relatorio.LarguraPapel = 210
Rel_Fatura_Consulta.Relatorio.Ativar
Set r = Nothing
Me.Show 1
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Não foi possível imprimir as faturas:" & vbCrLf & sErr, vbExclamation, "Impressão"
If Not Me.Visible Then Me.Show 1
End Sub
