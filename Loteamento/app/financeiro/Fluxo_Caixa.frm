VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "ChamaleonBtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Fluxo_Caixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "FLUXO DE CAIXA"
   ClientHeight    =   10125
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4770
   Icon            =   "Fluxo_Caixa.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10125
   ScaleWidth      =   4770
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Height          =   1005
      Left            =   60
      ScaleHeight     =   945
      ScaleWidth      =   4575
      TabIndex        =   0
      Top             =   1080
      Width           =   4635
      Begin VB.OptionButton optMensal 
         Caption         =   "&Mensal"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   540
         Width           =   1155
      End
      Begin VB.OptionButton optTodos 
         Caption         =   "&Todos"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.Frame frmMensal 
         Enabled         =   0   'False
         Height          =   915
         Left            =   1800
         TabIndex        =   13
         Top             =   -10
         Width           =   2715
         Begin VB.ComboBox cboMes 
            Height          =   315
            Left            =   120
            TabIndex        =   15
            Top             =   480
            Width           =   1515
         End
         Begin VB.ComboBox cboAno 
            Height          =   315
            Left            =   1680
            Sorted          =   -1  'True
            TabIndex        =   14
            Top             =   480
            Width           =   975
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Mês"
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
            Left            =   120
            TabIndex        =   17
            Top             =   240
            Width           =   360
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Ano"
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
            Left            =   1680
            TabIndex        =   16
            Top             =   240
            Width           =   345
         End
      End
   End
   Begin VB.PictureBox Picture2 
      Height          =   6615
      Left            =   60
      ScaleHeight     =   6555
      ScaleWidth      =   4575
      TabIndex        =   1
      Top             =   2100
      Width           =   4635
      Begin MSFlexGridLib.MSFlexGrid Grid 
         Height          =   5775
         Left            =   120
         TabIndex        =   21
         Top             =   60
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   10186
         _Version        =   393216
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Totais"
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
         Left            =   3060
         TabIndex        =   10
         Top             =   6000
         Width           =   540
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Saídas"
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
         Left            =   1620
         TabIndex        =   9
         Top             =   6000
         Width           =   615
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Entradas"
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
         Left            =   180
         TabIndex        =   8
         Top             =   6000
         Width           =   765
      End
      Begin VB.Label lblTotalSaida 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   225
         Left            =   1620
         TabIndex        =   7
         Top             =   6240
         Width           =   1365
      End
      Begin VB.Label lblTotalEntrada 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   225
         Left            =   180
         TabIndex        =   6
         Top             =   6240
         Width           =   1365
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   225
         Left            =   3060
         TabIndex        =   5
         Top             =   6240
         Width           =   1365
      End
   End
   Begin ChamaleonBtn.chameleonButton cmdExibir 
      Height          =   615
      Left            =   60
      TabIndex        =   2
      Top             =   9180
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1085
      BTYPE           =   3
      TX              =   "&Exibir"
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
      MICON           =   "Fluxo_Caixa.frx":23D2
      PICN            =   "Fluxo_Caixa.frx":23EE
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdImprimir 
      Height          =   615
      Left            =   1680
      TabIndex        =   3
      Top             =   9180
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   1085
      BTYPE           =   3
      TX              =   "&Imprimir"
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
      MICON           =   "Fluxo_Caixa.frx":2CC8
      PICN            =   "Fluxo_Caixa.frx":2CE4
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdSair 
      Height          =   615
      Left            =   3240
      TabIndex        =   4
      Top             =   9180
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1085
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
      MICON           =   "Fluxo_Caixa.frx":2FFE
      PICN            =   "Fluxo_Caixa.frx":301A
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   60
      ScaleHeight     =   945
      ScaleWidth      =   4605
      TabIndex        =   11
      Top             =   60
      Width           =   4635
      Begin VB.Image Image1 
         Height          =   825
         Left            =   60
         Picture         =   "Fluxo_Caixa.frx":3334
         Top             =   60
         Width           =   1080
      End
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "FLUXO DE CAIXA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Left            =   1320
         TabIndex        =   12
         Top             =   300
         Width           =   2640
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   22
      Top             =   9855
      Width           =   4770
      _ExtentX        =   8414
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   4075
            Text            =   "Online.Info - Informática"
            TextSave        =   "Online.Info - Informática"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "21:53"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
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
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Dê um duplo-clique para ver o caixa em detalhes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   195
      Left            =   285
      TabIndex        =   20
      Top             =   8820
      Width           =   4170
   End
End
Attribute VB_Name = "Fluxo_Caixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private moCombo As cComboHelper
Private printSQL As String

Private Sub cboAno_GotFocus()
   Dim iAno As Integer, FirstYear As Integer, LastYear As Integer
   Dim i As Integer
   
   cboAno.Clear
   
   iAno = Year(Date)
   FirstYear = iAno - 2
   LastYear = iAno + 2
   
   For i = FirstYear To LastYear
      cboAno.AddItem i
   Next
   
   'For i = iAno To FirstYear Step -1
   '   cboAno.AddItem i
   'Next
   
   'iAno = iAno + 1
   'For i = iAno To LastYear
   '   cboAno.AddItem i
   'Next
   
   moCombo.AttachTo cboAno
End Sub

Private Sub cboMes_GotFocus()
   Dim vMes As Integer
   
   cboMES.Clear
   
   For vMes = 1 To 12
      cboMES.AddItem StrConv(MonthName(vMes), vbProperCase)
   Next
   
   moCombo.AttachTo cboMES
End Sub

Public Function SomaGrid(var_Grid As MSFlexGrid, Col As Integer) As Currency
   Dim i As Integer, Valor As Currency
   
   Valor = 0
   For i = 0 To var_Grid.Rows - 1
      If IsNumeric(var_Grid.TextMatrix(i, Col)) Then
         Valor = Valor + CCur(var_Grid.TextMatrix(i, Col))
      End If
   Next
   
   SomaGrid = Valor
End Function

Private Sub cmdExibir_Click()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   If optTodos.Value = True Then
      sSQL = "SELECT * FROM caixa_dia ORDER BY data_abertura;"
      
   ElseIf optMensal.Value = True Then
      If cboMES.Text = "" Or cboAno.Text = "" Then Exit Sub
      sSQL = "SELECT * FROM caixa_dia WHERE (MONTH(data_abertura) = " & cboMES.ListIndex + 1 & ") AND (YEAR(data_abertura) = " & cboAno & ") ORDER BY data_abertura;"
      
   End If
   
   Set r = dbData.OpenRecordset(sSQL)
   FormatarGrid r
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   printSQL = sSQL
End Sub

Private Sub FormatarGrid(rTabela As ADODB.Recordset)
   Dim i As Integer
   
   With Grid
      .Clear
      .Cols = 6
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 900
      .ColWidth(3) = 1100
      .ColWidth(4) = 1100
      .ColWidth(5) = 1100
      
      For i = 0 To .Cols - 1
         .Col = i
         .Row = 0
         .CellFontBold = True
      Next
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "DATA"
      .TextMatrix(0, 3) = "ENTRADAS"
      .TextMatrix(0, 4) = "SAÍDAS"
      .TextMatrix(0, 5) = "SALDO"
      .Redraw = False
      i = 1
      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            .TextMatrix(.Rows - 1, 1) = rTabela("codigo")
            .TextMatrix(.Rows - 1, 2) = Format(rTabela("data_abertura"), "dd/mm/yy")
            .TextMatrix(.Rows - 1, 3) = Format(rTabela("entrada"), ocMONEY)
            .TextMatrix(.Rows - 1, 4) = Format(rTabela("saida"), ocMONEY)
            .TextMatrix(.Rows - 1, 5) = Format(rTabela("saldo"), ocMONEY)
            
            rTabela.MoveNext
            .Rows = .Rows + 1
            i = i + 1
         Loop
      End If
      
      'MUDAR COR DE FONTE DA COLUNA
      For i = 1 To .Rows - 1
         .Row = i
         .Col = 5
         .CellForeColor = &HC0&
         .CellFontBold = True
      Next
      
      .Rows = .Rows - 1
      .Redraw = True
   End With
   
   lblTotalEntrada.Caption = Format(SomaGrid(Grid, 3), ocMONEY)
   lblTotalSaida.Caption = Format(SomaGrid(Grid, 4), ocMONEY)
   lblTotal.Caption = Format(SomaGrid(Grid, 5), ocMONEY)
End Sub

Private Sub cmdImprimir_Click()
   Dim r As ADODB.Recordset
   
   'colocar o nome da maquina na barra de status
   Dim var_Impressora As String
   Dim oIni As Ini
   
   If optMensal.Value = True Then
      If cboMES.Text = "" Or cboAno.Text = "" Then Exit Sub
   End If
   
   Set oIni = New Ini
   oIni.Arquivo = appPathApp & "config.ini"
   var_Impressora = oIni.LerTexto("DADOS_IMPRESSORA", "impressora")
   Set oIni = Nothing
   
   Me.Hide
   
   Set r = dbData.OpenRecordset(printSQL)
   
   Set REL_Fluxo_Caixa.Relatorio.Recordset = r

   REL_Fluxo_Caixa.dfENTRADAS.Caption = Format(lblTotalEntrada.Caption, ocMONEY)
   REL_Fluxo_Caixa.dfSAIDAS.Caption = Format(lblTotalSaida.Caption, ocMONEY)
   REL_Fluxo_Caixa.dfTOTAIS.Caption = Format(lblTotal.Caption, ocMONEY)

   If optMensal.Value = True Then
      REL_Fluxo_Caixa.dfMES.Caption = "Mês = " & cboMES.Text & "/" & cboAno.Text
   Else
      REL_Fluxo_Caixa.dfMES.Caption = "TODOS"
   End If

   REL_Fluxo_Caixa.Relatorio.NomeImpressora = var_Impressora
   REL_Fluxo_Caixa.Relatorio.Ativar
   Unload REL_Fluxo_Caixa
   
   Me.Show 1
End Sub

Private Sub cmdSair_Click()
   Unload Me
End Sub

Private Sub Form_Activate()
   'cmdExibir_Click
End Sub

Private Sub Form_Load()
   Set moCombo = New cComboHelper
   StatusBar1.Panels(3).Text = Format(Date, "dd/mm/yy")
   cmdExibir_Click
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set moCombo = Nothing
End Sub

Private Sub Grid_DblClick()
   Caixa_Controle_semOS.mskData.Text = Format(Grid.TextMatrix(Grid.Row, 2), "dd/mm/yy")
   Caixa_Controle_semOS.cmdMostrar_Click
   Caixa_Controle_semOS.Show
End Sub

Private Sub optMensal_Click()
   frmMensal.Enabled = True
   cboMES.SetFocus
End Sub

Private Sub optTodos_Click()
   frmMensal.Enabled = False
   cmdExibir_Click
End Sub
