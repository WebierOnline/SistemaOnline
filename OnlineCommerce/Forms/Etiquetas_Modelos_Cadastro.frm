VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form Etiquetas_Modelos_Cadastro
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Modelos de Etiqueta de Gôndola"
   ClientHeight    =   5640
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8700
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5640
   ScaleWidth      =   8700
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSFlexGridLib.MSFlexGrid gridModelos
      Height          =   2535
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8460
      _ExtentX        =   14923
      _ExtentY        =   4471
      _Version        =   393216
      FixedCols       =   0
      SelectionMode   =   1  'By Row
      ScrollBars      =   2
   End
   Begin VB.Frame fraDados
      Caption         =   "Dados do Modelo"
      Height          =   2175
      Left            =   120
      TabIndex        =   1
      Top             =   2760
      Width           =   8460
      Begin VB.TextBox txtDescricao
         Height          =   315
         Left            =   1500
         MaxLength       =   60
         TabIndex        =   3
         Top             =   300
         Width           =   6795
      End
      Begin VB.TextBox txtLargura
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   6
         TabIndex        =   5
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox txtAltura
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3960
         MaxLength       =   6
         TabIndex        =   7
         Top             =   720
         Width           =   855
      End
      Begin VB.ComboBox cboLinguagem
         Height          =   315
         Left            =   6180
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   720
         Width           =   1335
      End
      Begin VB.TextBox txtMargemEsq
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   5
         TabIndex        =   11
         Top             =   1140
         Width           =   855
      End
      Begin VB.TextBox txtMargemTopo
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3960
         MaxLength       =   5
         TabIndex        =   13
         Top             =   1140
         Width           =   855
      End
      Begin VB.ComboBox cboDpi
         Height          =   315
         Left            =   6180
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1140
         Width           =   1335
      End
      Begin VB.CheckBox chkAtivo
         Caption         =   "Ativo"
         Height          =   255
         Left            =   1500
         TabIndex        =   16
         Top             =   1620
         Value           =   1  'Checked
         Width           =   975
      End
      Begin VB.Label lblAviso
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   2580
         TabIndex        =   17
         Top             =   1650
         Width           =   5715
      End
      Begin VB.Label lblDpi
         Caption         =   "Resolução (dpi):"
         Height          =   255
         Left            =   5040
         TabIndex        =   14
         Top             =   1185
         Width           =   1140
      End
      Begin VB.Label lblMargemTopo
         Caption         =   "Margem topo (mm):"
         Height          =   255
         Left            =   2580
         TabIndex        =   12
         Top             =   1185
         Width           =   1395
      End
      Begin VB.Label lblMargemEsq
         Caption         =   "Margem esq. (mm):"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   1185
         Width           =   1380
      End
      Begin VB.Label lblLinguagem
         Caption         =   "Linguagem:"
         Height          =   255
         Left            =   5040
         TabIndex        =   8
         Top             =   765
         Width           =   1095
      End
      Begin VB.Label lblAltura
         Caption         =   "Altura (mm):"
         Height          =   255
         Left            =   2580
         TabIndex        =   6
         Top             =   765
         Width           =   1335
      End
      Begin VB.Label lblLargura
         Caption         =   "Largura (mm):"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   765
         Width           =   1335
      End
      Begin VB.Label lblDescricao
         Caption         =   "Descrição:"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   345
         Width           =   1335
      End
   End
   Begin ChamaleonBtn.chameleonButton cmdNovo
      Height          =   405
      Left            =   120
      TabIndex        =   18
      Top             =   5100
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   714
      BTYPE           =   3
      TX              =   "&Novo"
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
   Begin ChamaleonBtn.chameleonButton cmdEditar
      Height          =   405
      Left            =   1260
      TabIndex        =   19
      Top             =   5100
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   714
      BTYPE           =   3
      TX              =   "&Editar"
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
      Height          =   405
      Left            =   2400
      TabIndex        =   20
      Top             =   5100
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   714
      BTYPE           =   3
      TX              =   "&Salvar"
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
      Height          =   405
      Left            =   3540
      TabIndex        =   21
      Top             =   5100
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   714
      BTYPE           =   3
      TX              =   "&Cancelar"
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
      Height          =   405
      Left            =   4680
      TabIndex        =   22
      Top             =   5100
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   714
      BTYPE           =   3
      TX              =   "E&xcluir"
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
   Begin ChamaleonBtn.chameleonButton cmdTestar
      Height          =   405
      Left            =   5820
      TabIndex        =   23
      Top             =   5100
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   714
      BTYPE           =   3
      TX              =   "&Imprimir Teste"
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
      Height          =   405
      Left            =   7545
      TabIndex        =   24
      Top             =   5100
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   714
      BTYPE           =   3
      TX              =   "&Fechar"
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
Attribute VB_Name = "Etiquetas_Modelos_Cadastro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Cadastro dos modelos de etiqueta de gôndola (tabela Etiquetas_Modelos, script 209).
'Aberto pelo botão "Modelos" da tela Etiquetas de Gôndola, que garante a tabela antes de abrir.
'"Imprimir Teste" usa a impressora escolhida na tela de etiquetas (gravada neste computador).

Private nCodigoEdicao As Long      'código em edição (0 = novo)
Private bEditando As Boolean

Private Const TITULO As String = "Modelos de Etiqueta"

Private Sub Form_Load()
    cboLinguagem.Clear
    cboLinguagem.AddItem "ZPL"
    cboDpi.Clear
    cboDpi.AddItem "203"
    cboDpi.AddItem "300"
    cboDpi.AddItem "600"
    ExibirGrid
    DesabilitarEdicao
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        If bEditando Then cmdCancelar_Click Else Unload Me
    End If
End Sub

Private Sub ExibirGrid()
    Dim rM As ADODB.Recordset
    With gridModelos
        .Redraw = False
        .Clear
        .Cols = 7
        .Rows = 1
        .FixedRows = 1
        .FixedCols = 0
        .ColWidth(0) = 600
        .ColWidth(1) = 4380
        .ColWidth(2) = 720
        .ColWidth(3) = 720
        .ColWidth(4) = 660
        .ColWidth(5) = 600
        .ColWidth(6) = 540
        .TextMatrix(0, 0) = "Cód."
        .TextMatrix(0, 1) = "DESCRIÇÃO"
        .TextMatrix(0, 2) = "LARG."
        .TextMatrix(0, 3) = "ALT."
        .TextMatrix(0, 4) = "LING."
        .TextMatrix(0, 5) = "DPI"
        .TextMatrix(0, 6) = "ATIVO"
        On Error GoTo Fim
        Set rM = dbData.OpenRecordset("SELECT codigo, descricao, largura_mm, altura_mm, linguagem, dpi, ativo " & _
                                      "FROM Etiquetas_Modelos ORDER BY descricao")
        Do While Not rM.EOF
            .Rows = .Rows + 1
            .TextMatrix(.Rows - 1, 0) = rM("codigo")
            .TextMatrix(.Rows - 1, 1) = Trim$(rM("descricao") & "")
            .TextMatrix(.Rows - 1, 2) = FormatarMM(rM("largura_mm"))
            .TextMatrix(.Rows - 1, 3) = FormatarMM(rM("altura_mm"))
            .TextMatrix(.Rows - 1, 4) = Trim$(rM("linguagem") & "")
            .TextMatrix(.Rows - 1, 5) = rM("dpi")
            .TextMatrix(.Rows - 1, 6) = IIf(rM("ativo"), "SIM", "NÃO")
            rM.MoveNext
        Loop
        rM.Close
        Set rM = Nothing
Fim:
        .Redraw = True
    End With
End Sub

Private Function FormatarMM(ByVal v As Variant) As String
    If IsNull(v) Then Exit Function
    If CDbl(v) = Int(CDbl(v)) Then
        FormatarMM = CStr(CLng(v))
    Else
        FormatarMM = Format$(CDbl(v), "0.0#")
    End If
End Function

'número digitado com vírgula ou ponto; -1 se inválido
Private Function LerNumero(ByVal s As String) As Double
    Dim i As Long, nSep As Long, c As String
    s = Trim$(Replace(s, ",", "."))
    If s = "" Then Exit Function
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c = "." Then
            nSep = nSep + 1
        ElseIf c < "0" Or c > "9" Then
            nSep = 99
        End If
    Next
    If nSep > 1 Or s = "." Then LerNumero = -1: Exit Function
    LerNumero = Val(s)   'Val sempre usa ponto, em qualquer configuração regional
End Function

'recordset aberto? (o Database devolve Nothing ou um recordset fechado quando a consulta falha)
Private Function RsAberto(r As ADODB.Recordset) As Boolean
    If r Is Nothing Then Exit Function
    RsAberto = (r.State = adStateOpen)
End Function

'número para o SQL sempre com ponto decimal
Private Function NumSQL(ByVal v As Double) As String
    NumSQL = Replace(CStr(Round(v, 2)), ",", ".")
End Function

Private Sub HabilitarEdicao()
    bEditando = True
    fraDados.Enabled = True
    gridModelos.Enabled = False
    cmdSalvar.Enabled = True
    cmdCancelar.Enabled = True
    cmdNovo.Enabled = False
    cmdEditar.Enabled = False
    cmdExcluir.Enabled = False
    lblAviso.Caption = ""
End Sub

Private Sub DesabilitarEdicao()
    bEditando = False
    nCodigoEdicao = 0
    LimparCampos
    fraDados.Enabled = False
    gridModelos.Enabled = True
    cmdSalvar.Enabled = False
    cmdCancelar.Enabled = False
    cmdNovo.Enabled = True
    cmdEditar.Enabled = (gridModelos.Rows > 1)
    cmdExcluir.Enabled = (gridModelos.Rows > 1)
    lblAviso.Caption = ""
End Sub

Private Sub LimparCampos()
    txtDescricao.Text = ""
    txtLargura.Text = ""
    txtAltura.Text = ""
    txtMargemEsq.Text = "0"
    txtMargemTopo.Text = "0"
    cboLinguagem.ListIndex = 0
    cboDpi.ListIndex = 0
    chkAtivo.Value = vbChecked
End Sub

Private Sub SelecionarCombo(cbo As ComboBox, ByVal sValor As String)
    Dim i As Long
    For i = 0 To cbo.ListCount - 1
        If StrComp(cbo.List(i), sValor, vbTextCompare) = 0 Then cbo.ListIndex = i: Exit Sub
    Next
    cbo.ListIndex = 0
End Sub

Private Function CodigoSelecionado() As Long
    If gridModelos.Rows < 2 Or gridModelos.Row < 1 Then Exit Function
    CodigoSelecionado = Val(gridModelos.TextMatrix(gridModelos.Row, 0))
End Function

Private Sub cmdNovo_Click()
    LimparCampos
    nCodigoEdicao = 0
    HabilitarEdicao
    txtDescricao.SetFocus
End Sub

Private Sub cmdEditar_Click()
    Dim rM As ADODB.Recordset, nCod As Long
    nCod = CodigoSelecionado()
    If nCod = 0 Then
        MsgBox "Selecione um modelo para editar.", vbExclamation, TITULO
        Exit Sub
    End If
    Set rM = dbData.OpenRecordset("SELECT descricao, largura_mm, altura_mm, linguagem, dpi, margem_esq_mm, margem_topo_mm, ativo " & _
                                  "FROM Etiquetas_Modelos WHERE codigo = " & nCod)
    If Not RsAberto(rM) Then Exit Sub
    If rM.EOF Then
        rM.Close
        MsgBox "Modelo não encontrado.", vbExclamation, TITULO
        ExibirGrid
        Exit Sub
    End If
    txtDescricao.Text = Trim$(rM("descricao") & "")
    txtLargura.Text = FormatarMM(rM("largura_mm"))
    txtAltura.Text = FormatarMM(rM("altura_mm"))
    txtMargemEsq.Text = FormatarMM(rM("margem_esq_mm"))
    txtMargemTopo.Text = FormatarMM(rM("margem_topo_mm"))
    SelecionarCombo cboLinguagem, Trim$(rM("linguagem") & "")
    SelecionarCombo cboDpi, CStr(rM("dpi"))
    chkAtivo.Value = IIf(rM("ativo"), vbChecked, vbUnchecked)
    rM.Close
    Set rM = Nothing
    nCodigoEdicao = nCod
    HabilitarEdicao
    txtDescricao.SetFocus
End Sub

'confere os campos e devolve o modelo pronto; False com o aviso em lblAviso
Private Function LerCampos(m As EtqModelo) As Boolean
    Dim ctl As Control
    lblAviso.Caption = ""
    m.Codigo = nCodigoEdicao
    m.Descricao = Trim$(txtDescricao.Text)
    m.LarguraMM = LerNumero(txtLargura.Text)
    m.AlturaMM = LerNumero(txtAltura.Text)
    m.MargemEsqMM = LerNumero(txtMargemEsq.Text)
    m.MargemTopoMM = LerNumero(txtMargemTopo.Text)
    m.Linguagem = cboLinguagem.Text
    m.Dpi = Val(cboDpi.Text)

    If m.Descricao = "" Then
        lblAviso.Caption = "* Informe a descrição do modelo.": Set ctl = txtDescricao
    ElseIf m.LarguraMM < 20 Or m.LarguraMM > 210 Then
        lblAviso.Caption = "* Largura entre 20 e 210 mm.": Set ctl = txtLargura
    ElseIf m.AlturaMM < 10 Or m.AlturaMM > 150 Then
        lblAviso.Caption = "* Altura entre 10 e 150 mm.": Set ctl = txtAltura
    ElseIf m.MargemEsqMM < 0 Or m.MargemEsqMM > 20 Then
        lblAviso.Caption = "* Margem esquerda entre 0 e 20 mm.": Set ctl = txtMargemEsq
    ElseIf m.MargemTopoMM < 0 Or m.MargemTopoMM > 20 Then
        lblAviso.Caption = "* Margem do topo entre 0 e 20 mm.": Set ctl = txtMargemTopo
    End If
    If Not ctl Is Nothing Then
        ctl.SetFocus
        Exit Function
    End If
    LerCampos = True
End Function

Private Sub cmdSalvar_Click()
    Dim m As EtqModelo, sDesc As String, rD As ADODB.Recordset
    If Not LerCampos(m) Then Exit Sub
    sDesc = Replace(m.Descricao, "'", "''")

    Set rD = dbData.OpenRecordset("SELECT COUNT(*) AS n FROM Etiquetas_Modelos WHERE descricao = '" & sDesc & "' AND codigo <> " & nCodigoEdicao)
    If RsAberto(rD) Then
        If rD("n") > 0 Then
            rD.Close
            lblAviso.Caption = "* Já existe um modelo com essa descrição."
            txtDescricao.SetFocus
            Exit Sub
        End If
        rD.Close
    End If

    If nCodigoEdicao = 0 Then
        If Not dbData.Execute("INSERT INTO Etiquetas_Modelos (descricao, largura_mm, altura_mm, linguagem, dpi, margem_esq_mm, margem_topo_mm, ativo) VALUES ('" & _
                              sDesc & "', " & NumSQL(m.LarguraMM) & ", " & NumSQL(m.AlturaMM) & ", '" & m.Linguagem & "', " & m.Dpi & ", " & _
                              NumSQL(m.MargemEsqMM) & ", " & NumSQL(m.MargemTopoMM) & ", " & IIf(chkAtivo.Value = vbChecked, 1, 0) & ")") Then Exit Sub
    Else
        If Not dbData.Execute("UPDATE Etiquetas_Modelos SET descricao = '" & sDesc & "', largura_mm = " & NumSQL(m.LarguraMM) & _
                              ", altura_mm = " & NumSQL(m.AlturaMM) & ", linguagem = '" & m.Linguagem & "', dpi = " & m.Dpi & _
                              ", margem_esq_mm = " & NumSQL(m.MargemEsqMM) & ", margem_topo_mm = " & NumSQL(m.MargemTopoMM) & _
                              ", ativo = " & IIf(chkAtivo.Value = vbChecked, 1, 0) & " WHERE codigo = " & nCodigoEdicao) Then Exit Sub
    End If
    ExibirGrid
    DesabilitarEdicao
End Sub

Private Sub cmdCancelar_Click()
    DesabilitarEdicao
End Sub

Private Sub cmdExcluir_Click()
    Dim nCod As Long
    nCod = CodigoSelecionado()
    If nCod = 0 Then
        MsgBox "Selecione um modelo para excluir.", vbExclamation, TITULO
        Exit Sub
    End If
    If MsgBox("Excluir o modelo """ & gridModelos.TextMatrix(gridModelos.Row, 1) & """?" & vbCrLf & _
              "Se quiser só tirá-lo da lista, use Editar e desmarque Ativo.", vbQuestion + vbYesNo + vbDefaultButton2, TITULO) = vbNo Then Exit Sub
    If dbData.Execute("DELETE FROM Etiquetas_Modelos WHERE codigo = " & nCod) Then
        If EtqModeloSalvo() = nCod Then EtqSalvarModelo 0
        ExibirGrid
        DesabilitarEdicao
    End If
End Sub

'imprime uma etiqueta de exemplo com o modelo em edição (ou o selecionado na lista)
Private Sub cmdTestar_Click()
    Dim m As EtqModelo, sImp As String, sErro As String
    If bEditando Then
        If Not LerCampos(m) Then Exit Sub
    Else
        If CodigoSelecionado() = 0 Then
            MsgBox "Selecione um modelo para testar.", vbExclamation, TITULO
            Exit Sub
        End If
        If Not EtqCarregarModelo(CodigoSelecionado(), m) Then
            MsgBox "Não foi possível ler o modelo.", vbExclamation, TITULO
            Exit Sub
        End If
    End If
    If UCase$(m.Linguagem) <> "ZPL" Then
        MsgBox "A linguagem """ & m.Linguagem & """ ainda não é suportada.", vbExclamation, TITULO
        Exit Sub
    End If
    sImp = EtqImpressoraSalva()
    If sImp = "" Then
        MsgBox "Escolha a impressora na tela Etiquetas de Gôndola antes de testar.", vbExclamation, TITULO
        Exit Sub
    End If
    If EtqEnviarRaw(sImp, EtqGondolaZPL(m, "PRODUTO TESTE " & FormatarMM(m.LarguraMM) & " X " & FormatarMM(m.AlturaMM) & " MM", 12.34, "UN", "7896371000038", 1), sErro) Then
        MsgBox "Etiqueta de teste enviada para """ & sImp & """." & vbCrLf & _
               "Se saiu fora de posição, ajuste as margens; se pulou etiquetas, use Calibrar.", vbInformation, TITULO
    Else
        MsgBox sErro, vbExclamation, TITULO
    End If
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub gridModelos_DblClick()
    If Not bEditando Then cmdEditar_Click
End Sub

Private Sub txtLargura_KeyPress(KeyAscii As Integer)
    KeyAscii = SoNumeroDecimal(KeyAscii)
End Sub

Private Sub txtAltura_KeyPress(KeyAscii As Integer)
    KeyAscii = SoNumeroDecimal(KeyAscii)
End Sub

Private Sub txtMargemEsq_KeyPress(KeyAscii As Integer)
    KeyAscii = SoNumeroDecimal(KeyAscii)
End Sub

Private Sub txtMargemTopo_KeyPress(KeyAscii As Integer)
    KeyAscii = SoNumeroDecimal(KeyAscii)
End Sub

Private Function SoNumeroDecimal(ByVal KeyAscii As Integer) As Integer
    Select Case KeyAscii
        Case vbKeyBack, 48 To 57: SoNumeroDecimal = KeyAscii
        Case 44, 46: SoNumeroDecimal = 44
        Case Else: SoNumeroDecimal = 0
    End Select
End Function
