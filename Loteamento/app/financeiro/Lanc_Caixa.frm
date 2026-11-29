VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "ChamaleonBtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Lanc_Caixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "LANÇAMENTOS DE CAIXAS"
   ClientHeight    =   10110
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7875
   ForeColor       =   &H00000000&
   Icon            =   "Lanc_Caixa.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10110
   ScaleWidth      =   7875
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   60
      ScaleHeight     =   945
      ScaleWidth      =   7725
      TabIndex        =   10
      Top             =   60
      Width           =   7755
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "LANÇAMENTOS"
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
         Left            =   2400
         TabIndex        =   11
         Top             =   300
         Width           =   2400
      End
      Begin VB.Image Image1 
         Height          =   825
         Left            =   1020
         Picture         =   "Lanc_Caixa.frx":23D2
         Top             =   60
         Width           =   1080
      End
   End
   Begin VB.PictureBox Picture10 
      Height          =   1215
      Left            =   60
      ScaleHeight     =   1155
      ScaleWidth      =   7695
      TabIndex        =   9
      Top             =   8520
      Width           =   7755
      Begin VB.Frame Frame4 
         Caption         =   "Último Caixa Fechado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   5220
         TabIndex        =   18
         Top             =   60
         Width           =   2415
         Begin VB.TextBox txtConsData 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   720
            Locked          =   -1  'True
            TabIndex        =   20
            Top             =   240
            Width           =   1575
         End
         Begin VB.TextBox txtConsSaldo 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   315
            Left            =   720
            Locked          =   -1  'True
            TabIndex        =   19
            Text            =   "0,00"
            Top             =   600
            Width           =   1575
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Saldo:"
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
            TabIndex        =   22
            Top             =   660
            Width           =   555
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data:"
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
            TabIndex        =   21
            Top             =   300
            Width           =   480
         End
      End
      Begin ChamaleonBtn.chameleonButton cmdSair 
         Height          =   675
         Left            =   300
         TabIndex        =   28
         Top             =   240
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   1191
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
         MICON           =   "Lanc_Caixa.frx":8B13
         PICN            =   "Lanc_Caixa.frx":8B2F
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
   Begin VB.PictureBox Picture2 
      Height          =   6195
      Left            =   60
      ScaleHeight     =   6135
      ScaleWidth      =   7695
      TabIndex        =   8
      Top             =   2280
      Width           =   7755
      Begin MSFlexGridLib.MSFlexGrid Grid 
         Height          =   5835
         Left            =   60
         TabIndex        =   25
         Top             =   60
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   10292
         _Version        =   393216
         BackColor       =   16777215
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "00"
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
         Left            =   7440
         TabIndex        =   27
         Top             =   5940
         Width           =   225
      End
   End
   Begin VB.PictureBox Picture1 
      Height          =   1095
      Left            =   60
      ScaleHeight     =   1035
      ScaleWidth      =   7695
      TabIndex        =   7
      Top             =   1140
      Width           =   7755
      Begin VB.Frame Frame3 
         Caption         =   "Critérios"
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
         Height          =   975
         Left            =   60
         TabIndex        =   15
         Top             =   0
         Width           =   1335
         Begin VB.OptionButton optIntervalo 
            Caption         =   "Intervalo"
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
            TabIndex        =   4
            Top             =   720
            Width           =   1155
         End
         Begin VB.OptionButton optMensal 
            Caption         =   "Mensal"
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
            TabIndex        =   1
            Top             =   480
            Width           =   1035
         End
         Begin VB.OptionButton optTodos 
            Caption         =   "Todos"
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
            TabIndex        =   0
            Top             =   240
            Value           =   -1  'True
            Width           =   915
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Periodo"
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
         Height          =   975
         Left            =   1440
         TabIndex        =   12
         Top             =   0
         Width           =   6195
         Begin VB.ComboBox cboAno 
            Height          =   315
            Left            =   1680
            Sorted          =   -1  'True
            TabIndex        =   3
            Top             =   480
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.ComboBox cboMes 
            Height          =   315
            Left            =   120
            TabIndex        =   2
            Top             =   480
            Visible         =   0   'False
            Width           =   1515
         End
         Begin MSMask.MaskEdBox mskTermino 
            Height          =   315
            Left            =   1200
            TabIndex        =   6
            Top             =   480
            Visible         =   0   'False
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskInicio 
            Height          =   315
            Left            =   120
            TabIndex        =   5
            Top             =   480
            Visible         =   0   'False
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin ChamaleonBtn.chameleonButton cmdExibir 
            Height          =   615
            Left            =   2700
            TabIndex        =   23
            Top             =   240
            Width           =   1250
            _ExtentX        =   2196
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
            MICON           =   "Lanc_Caixa.frx":8E49
            PICN            =   "Lanc_Caixa.frx":8E65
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
            Left            =   4020
            TabIndex        =   24
            Top             =   240
            Width           =   1245
            _ExtentX        =   2196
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
            MICON           =   "Lanc_Caixa.frx":973F
            PICN            =   "Lanc_Caixa.frx":975B
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label lblTermino 
            AutoSize        =   -1  'True
            Caption         =   "Termino"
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
            Left            =   1200
            TabIndex        =   17
            Top             =   240
            Visible         =   0   'False
            Width           =   690
         End
         Begin VB.Label lblInicio 
            AutoSize        =   -1  'True
            Caption         =   "Inicio"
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
            TabIndex        =   16
            Top             =   240
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Label lblAno 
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
            TabIndex        =   14
            Top             =   240
            Visible         =   0   'False
            Width           =   345
         End
         Begin VB.Label lblMes 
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
            TabIndex        =   13
            Top             =   240
            Visible         =   0   'False
            Width           =   360
         End
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   26
      Top             =   9840
      Width           =   7875
      _ExtentX        =   13891
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   9551
            Text            =   "Online.Info - Informática  - Tel.: (89) 3544-2553"
            TextSave        =   "Online.Info - Informática  - Tel.: (89) 3544-2553"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "00:57"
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
End
Attribute VB_Name = "Lanc_Caixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private moCombo As cComboHelper
Private printSQL As String

Private Sub FormatarGrid_Retirada(rTabela As ADODB.Recordset)
   Dim i As Integer
   
   With Grid
      .Clear
      .Cols = 6
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 950
      .ColWidth(2) = 1450
      .ColWidth(3) = 0
      .ColWidth(4) = 3700
      .ColWidth(5) = 1250
      
      .TextMatrix(0, 1) = "DATA"
      .TextMatrix(0, 2) = "TIPO"
      .TextMatrix(0, 3) = "COD_DESCRICAO"
      .TextMatrix(0, 4) = "DESCRICAO"
      .TextMatrix(0, 5) = "VALOR"
      
      'colocar os cabeçalho em negrito
      For i = 0 To .Cols - 1
         .Col = i
         .Row = 0
         .CellFontBold = True
      Next
      
      'centralizar o titulo
      For i = 0 To .Cols - 1
         .Row = 0
         .Col = i
         .CellAlignment = flexAlignCenterCenter
      Next
      
      .Redraw = False
      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            'mudar a cor da coluna
            'For i = 1 To .Rows - 1
            '   .Row = i
            '   .Col = 6
            '   .CellBackColor = &HC0FFFF
            'Next
            
            'ALINHAMENTO
            .ColAlignment(1) = 3
            
            .TextMatrix(.Rows - 1, 1) = Format(rTabela("data"), "dd/mm/yy")
            .TextMatrix(.Rows - 1, 2) = rTabela("tipo")
            .TextMatrix(.Rows - 1, 3) = rTabela("cod_descricao")
            .TextMatrix(.Rows - 1, 4) = rTabela("descricao")
            .TextMatrix(.Rows - 1, 5) = Format(rTabela("valor"), ocMONEY)
            
            rTabela.MoveNext
            .Rows = .Rows + 1
         Loop
      End If
      
      .Redraw = True
      
      .Rows = .Rows - 1
      .BackColor = &HC0FFFF
      
      'SOMAR REGUSTROS
      lblTotal.Caption = Format(SomaGrid(Grid, 5), "##,##0.00")
   End With
End Sub

Public Function SomaGrid(Grid As MSFlexGrid, Col As Integer) As Currency
   Dim i As Integer, Valor As Currency
   
   Valor = 0
   For i = 0 To Grid.Rows - 1
      If IsNumeric(Grid.TextMatrix(i, Col)) Then
         Valor = Valor + CCur(Grid.TextMatrix(i, Col))
      End If
   Next
   
   SomaGrid = Valor
End Function
Private Sub FormatarGrid_Lancamentos(rTabela As ADODB.Recordset)
   Dim i As Integer
   Dim m_Saldo As Currency
   Dim Saldo_Anterior As Currency
   
   With Grid
      .Clear
      .Cols = 7
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 950
      .ColWidth(3) = 1450
      .ColWidth(4) = 1450
      .ColWidth(5) = 1450
      .ColWidth(6) = 1500
      
      .TextMatrix(0, 1) = "CÓD"
      .TextMatrix(0, 2) = "DATA"
      .TextMatrix(0, 3) = "SALDO ANT."
      .TextMatrix(0, 4) = "ENTRADA"
      .TextMatrix(0, 5) = "RETIRADA"
      .TextMatrix(0, 6) = "SALDO ATUAL"
      
      'colocar os cabeçalho em negrito
      For i = 0 To .Cols - 1
         .Col = i
         .Row = 0
         .CellFontBold = True
      Next
      
      'centralizar o titulo
      For i = 0 To .Cols - 1
         .Row = 0
         .Col = i
         .CellAlignment = flexAlignCenterCenter
      Next
      
      .BackColor = &HFFFFFF
      .Redraw = False
        
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            'mudar a cor da coluna
            For i = 1 To .Rows - 1
               .Row = i
               .Col = 6
               .CellBackColor = &HC0FFFF
            Next
            
            'ALINHAMENTO
            .ColAlignment(1) = 3
            
            If .Rows <= 2 Then
               Saldo_Anterior = Format(0, ocMONEY)
            ElseIf .Rows > 2 Then
               Saldo_Anterior = Format(.TextMatrix(.Rows - 2, 6), ocMONEY)
            End If
            
            '.TextMatrix(.Rows - 1, 1) = RS!CODIGO
            .TextMatrix(.Rows - 1, 2) = Format(rTabela("data_abertura"), "dd/mm/yy")
            .TextMatrix(.Rows - 1, 3) = Format(Saldo_Anterior, ocMONEY)
            .TextMatrix(.Rows - 1, 4) = Format(rTabela("saldo"), ocMONEY)
            .TextMatrix(.Rows - 1, 5) = Format(rTabela("soma_retirada"), ocMONEY)
            .TextMatrix(.Rows - 1, 6) = Format(CDbl(.TextMatrix(.Rows - 1, 3)) + CDbl(.TextMatrix(.Rows - 1, 4)) - CDbl(.TextMatrix(.Rows - 1, 5)), ocMONEY)
            
            rTabela.MoveNext
            .Rows = .Rows + 1
         Loop
      End If
      
      .Rows = .Rows - 1
      .Redraw = True
      
      'SOMAR REGUSTROS
      lblTotal.Caption = Format(0, "##,##0.00")
   End With
End Sub

Private Sub Mostrar_Ult_Caixa()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   sSQL = "SELECT TOP 1 codigo, data_abertura, saldo FROM caixa_dia ORDER BY data_abertura DESC;"
   Set r = dbData.OpenRecordset(sSQL)
   
   If Not r.BOF Then
      txtConsSaldo.Text = Format(r("saldo"), ocMONEY)
      txtConsData.Text = Format(r("data_abertura"), "dd/mm/yy")
   End If
   
   If r.State <> 0 Then r.Close
   Set r = Nothing
End Sub

Private Sub PreencherGrid_Lancamentos()
   Dim INDICE As String       'INDICE PARA ORGANIZAR OS DADOS
   Dim Tipo_Data As String
   
   Dim sSQL As String
   Dim r As ADODB.Recordset
   Dim totalRegistros As Long
   
   'If optOrdVencimento.Value = True Then
   '   INDICE = "vencimento"
   'ElseIf optOrdFavorecido.Value = True Then
   '   INDICE = "favorecido"
   'ElseIf optOrdReferente.Value = True Then
   '   INDICE = "descricao"
   'ElseIf optOrdForma.Value = True Then
   '   INDICE = "forma"
   'Else
   '   optOrdVencimento.Value = True
      INDICE = "vencimento"
   'End If

   If optTodos.Value = True Then
      'lblCONmes.Enabled = False
      cboMes.Enabled = False
      cboAno.Enabled = False
      'cmdCONmes.Enabled = False
      'lblCONint1.Enabled = False
      mskInicio.Enabled = False
      'lblCONint2.Enabled = False
      mskTermino.Enabled = False
      'cmdCONintervalo.Enabled = False
      'lblCONnome.Enabled = False
      'cboNome.Enabled = False
      'cmdCONnome.Enabled = False
      'optVencimento.Enabled = False
      'optPagamento.Enabled = False
      'chkPgtoMes.Enabled = False
      'chkPgtoOutros.Enabled = False
      
      'MOSTRAR OS DADOS
      'If cboCONForma.Text = "TODOS" Then
      '   sSQL = "SELECT *, (valor_antigo - ISNULL(haveres, 0)) AS total, ISNULL(haveres, 0) AS hav " & _
      '      "FROM a_pagar WHERE (status = '" & cboCONStatus.Text & "') AND (setor = '" & cboCONsetor.Text & "') " & _
      '      "ORDER BY " & INDICE
      'Else
      '   sSQL = "SELECT *, (valor_antigo - ISNULL(haveres, 0)) AS total, ISNULL(haveres, 0) AS hav " & _
      '      "FROM a_pagar WHERE (status = '" & cboCONStatus.Text & "') AND (setor = '" & cboCONsetor.Text & "') " & _
      '      "AND (forma = '" & cboCONForma.Text & "') ORDER BY " & INDICE
      'End If
      
   ElseIf optMensal.Value = True Then
      If cboMes.Text = "" Or cboAno.Text = "" Then Exit Sub
    
      'INDICE SOMENTE PARA CONSULTA DE DATAS
      'If optVencimento.Value = True Then
      '   INDICE = "vencimento"
      'ElseIf optPagamento.Value = True Then
      '   INDICE = "data_pgto"
      'End If
      
      'DATA DE VENCIMENTO OU PAGAMENTO
      'If optVencimento.Value = True Then
      '   Tipo_Data = "(MONTH(vencimento) = " & cboMes.ListIndex + 1 & ") AND (YEAR(vencimento) = " & cboAno & ")"
      'ElseIf optPagamento.Value = True And chkPgtoOutros.Value = 0 And chkPgtoMes.Value = 0 Then
      '   Tipo_Data = "(MONTH(data_pgto) = " & cboMes.ListIndex + 1 & ") AND (YEAR(data_pgto) = " & cboAno & ")"
      'ElseIf optPagamento.Value = True And chkPgtoOutros.Value = 1 And chkPgtoMes.Value = 0 Then
      '   Tipo_Data = "(MONTH(data_pgto) = " & cboMes.ListIndex + 1 & ") AND (YEAR(data_pgto) = " & cboAno & ") AND (MONTH(vencimento) <> " & cboMes.ListIndex + 1 & ")"
      'ElseIf optPagamento.Value = True And chkPgtoOutros.Value = 0 And chkPgtoMes.Value = 1 Then
      '   Tipo_Data = "(MONTH(data_pgto) = " & cboMes.ListIndex + 1 & ") AND (YEAR(data_pgto) = " & cboAno & ") AND (MONTH(vencimento) = " & cboMes.ListIndex + 1 & " AND (YEAR(vencimento) = " & cboAno & ")"
      'Else
      '   Tipo_Data = "(MONTH(vencimento) = " & cboMes.ListIndex + 1 & ") AND (YEAR(vencimento) = " & cboAno & ")"
      'End If
      
      'MOSTRAR OS DADOS
      'If cboCONForma.Text = "TODOS" Then
      '   sSQL = "SELECT *, (valor_antigo - ISNULL(haveres, 0)) AS total, ISNULL(haveres, 0) AS hav " & _
      '      "FROM a_pagar WHERE " & Tipo_Data & " AND (status = '" & cboCONStatus.Text & "') AND (setor = '" & cboCONsetor.Text & "') " & _
      '      "ORDER BY " & INDICE
      'Else
      '   sSQL = "SELECT *, (valor_antigo - ISNULL(haveres, 0)) AS total, ISNULL(haveres, 0) AS hav " & _
      '      "FROM a_pagar WHERE " & Tipo_Data & " AND (status = '" & cboCONStatus.Text & "') AND (setor = '" & cboCONsetor.Text & "') " & _
      '      "AND (forma = '" & cboCONForma.Text & "') ORDER BY " & INDICE
      'End If
      
   ElseIf optIntervalo.Value = True Then
      If mskInicio.Text = "" Or mskTermino.Text = "" Then Exit Sub
      If Not IsDate(mskInicio.Text) Or Not IsDate(mskTermino.Text) Then Exit Sub
      
      If mskInicio.Text = "" Or mskTermino.Text = "" Then
         ShowMsg "Digite a DATA INICIAL e DATA FINAL!", vbExclamation
         mskInicio.SetFocus
         Exit Sub
      End If
      
      'MOSTRAR OS DADOS
      'If cboCONForma.Text = "TODOS" Then
      '   sSQL = "SELECT *, (valor_antigo - ISNULL(haveres, 0)) AS total, ISNULL(haveres, 0) AS hav " & _
      '      "FROM a_pagar WHERE (status = '" & cboCONStatus.Text & "') AND (setor = '" & cboCONsetor.Text & "') " & _
      '      "AND (vencimento >= '" & Format(Mask1, ocDATA_EUA) & "') AND (vencimento <= '" & Format(Mask2, ocDATA_EUA) & "') " & _
      '      "ORDER BY " & INDICE
      'Else
      '   sSQL = "SELECT *, (valor_antigo - ISNULL(haveres, 0)) AS total, ISNULL(haveres, 0) AS hav " & _
      '      "FROM a_pagar WHERE (status = '" & cboCONStatus.Text & "') AND (setor = '" & cboCONsetor.Text & "') " & _
      '      "AND (forma = '" & cboCONForma.Text & "') AND (vencimento >= '" & Format(Mask1, ocDATA_EUA) & "') " & _
      '      "AND (vencimento <= '" & Format(Mask2, ocDATA_EUA) & "') ORDER BY " & INDICE
      'End If
           
   'ElseIf optNome.Value = True Then
   '   If cboNome.Text = "" Then Exit Sub
   '
   '   'MOSTRAR OS DADOS
   '   If cboCONForma.Text = "TODOS" Then
   '      sSQL = "SELECT *, (valor_antigo - ISNULL(haveres, 0)) AS total, ISNULL(haveres, 0) AS hav " & _
   '         "FROM a_pagar WHERE (status = '" & cboCONStatus.Text & "') AND (setor = '" & cboCONsetor.Text & "') " & _
   '         "AND (favorecido = '" & cboNome.Text & "') ORDER BY " & INDICE
   '   Else
   '      sSQL = "SELECT *, (valor_antigo - ISNULL(haveres, 0)) AS total, ISNULL(haveres, 0) AS hav " & _
   '         "FROM a_pagar WHERE (status = '" & cboCONStatus.Text & "') AND (setor = '" & cboCONsetor.Text & "') " & _
   '         "AND (forma = '" & cboCONForma.Text & "') AND (favorecido = '" & cboNome.Text & "') ORDER BY " & INDICE
   '   End If
   End If
   
   Set r = dbData.OpenRecordset(sSQL, totalRegistros)
   
   'CONTAR REGISTROS - CONTAS
   'txtCONquant.Text = Format(totalRegistros, "00")
   
   If r.State <> 0 Then r.Close
   Set r = Nothing
End Sub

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
   
   'For i = ANO To FirstYear Step -1
   '   cboAno.AddItem i
   'Next
   '
   'iAno = iAno + 1
   'For i = iAno To LastYear
   '   cboAno.AddItem i
   'Next
   
   moCombo.AttachTo cboAno
End Sub

Private Sub cboMes_GotFocus()
   Dim vMes As Integer
   
   cboMes.Clear
   For vMes = 1 To 12
      cboMes.AddItem StrConv(MonthName(vMes), vbProperCase)
   Next
   
   moCombo.AttachTo cboMes
End Sub


Private Sub cmdImprimir_Click()
   'colocar o nome da maquina na barra de status
   Dim var_Impressora As String
   Dim sSQL As String
   Dim r As ADODB.Recordset
   Dim oIni As Ini
   
   Set oIni = New Ini
   oIni.Arquivo = appPathApp & "config.ini"
   var_Impressora = oIni.LerTexto("DADOS_IMPRESSORA", "impressora")
   Set oIni = Nothing
   
   If optTodos.Value = True Then
      sSQL = "SELECT data, saldo, (SELECT ISNULL(SUM(valor), 0) FROM caixa_saldo_retirada WHERE (data = t0.data)) AS soma_retirada " & _
         "FROM caixa_dia AS t0 ORDER BY data;"
      
   ElseIf optMensal.Value = True Then
      If cboMes.Text = "" Then Exit Sub
      sSQL = "SELECT data, saldo, (SELECT ISNULL(SUM(valor), 0) FROM caixa_saldo_retirada WHERE (data = t0.data)) AS soma_retirada " & _
         "FROM caixa_dia AS t0 WHERE (MONTH(data) = " & cboMes.Text & ") AND (YEAR(data) = " & cboAno & ") ORDER BY data;"
      
   ElseIf optIntervalo.Value = True Then
      If mskInicio.Text = "" Or mskTermino.Text = "" Then Exit Sub
      
      sSQL = "SELECT data, saldo, (SELECT ISNULL(SUM(valor), 0) FROM caixa_saldo_retirada WHERE (data = t0.data)) AS soma_retirada " & _
         "FROM caixa_dia AS t0 WHERE (data >= CONVERT(DATETIME, '" & Format(mskInicio, ocDATA) & "', 103)) AND (data <= CONVERT(DATETIME, '" & Format(mskTermino, ocDATA) & "', 103)) ORDER BY data;"
      
   End If
   
   Me.Hide
   
   Set r = dbData.OpenRecordset(printSQL)
   
   Set REL_Lanc_Caixa.Relatorio.Recordset = r
   'REL_Lanc_Caixa.dfData.Caption = Format(txtData.Text, "dd/mm/yy")
   'REL_Lanc_Caixa.dfSaldo.Caption = txtSaldoAtual.Text
   'REL_Lanc_Caixa.dfRelData.Caption = Format(txtConsData.Text, "dd/mm/yy")
   'REL_Lanc_Caixa.dfRelSaldo.Caption = txtConsSaldo.Text
   
   '.TextMatrix(.Rows - 1, 2) = IIf(IsNull(RS!Data) = True, "", Format(RS!Data, "dd/mm/yy"))
   '.TextMatrix(.Rows - 1, 3) = Format(Saldo_Anterior, "##,##0.00")
   '.TextMatrix(.Rows - 1, 4) = Format(IIf(IsNull(RS!SALDO) = True, 0, RS!SALDO), "##,##0.00")
   '.TextMatrix(.Rows - 1, 5) = Format(IIf(IsNull(RS!Soma_retirada) = True, 0, RS!Soma_retirada), "##,##0.00")
   '.TextMatrix(.Rows - 1, 6) = Format(CDbl(.TextMatrix(.Rows - 1, 3)) + CDbl(.TextMatrix(.Rows - 1, 4)) - CDbl(.TextMatrix(.Rows - 1, 5)), "##,##0.00")
   
   REL_Lanc_Caixa.ReportField1.Campo = "DATA"
   REL_Lanc_Caixa.ReportField2.Campo = "rs.Saldo_Anterior"
   REL_Lanc_Caixa.ReportField3.Campo = "SALDO"
   REL_Lanc_Caixa.ReportField4.Campo = "Soma_retirada"
   REL_Lanc_Caixa.ReportField5.Campo = "SALDO_ANTERIOR"

   REL_Lanc_Caixa.ReportField1.Formato = "dd/mm/yy"
   REL_Lanc_Caixa.Relatorio.NomeImpressora = var_Impressora
   REL_Lanc_Caixa.Relatorio.Ativar
   Unload REL_Lanc_Caixa
   
   Me.Show 1
End Sub

Private Sub cmdSair_Click()
   Unload Me
End Sub

Private Sub cmdExibir_Click()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   If optTodos.Value = True Then
      sSQL = "SELECT data_abertura, saldo, (SELECT ISNULL(SUM(valor), 0) FROM caixa_saldo_retirada WHERE (data = t0.data_abertura)) AS soma_retirada " & _
            "FROM caixa_dia AS t0 WHERE status = 1 ORDER BY data_abertura;"
            
   ElseIf optMensal.Value = True Then
      If cboMes.Text = "" Then Exit Sub
      
      sSQL = "SELECT data_abertura, saldo, (SELECT ISNULL(SUM(valor), 0) FROM caixa_saldo_retirada WHERE (data = t0.data_abertura)) AS soma_retirada " & _
         "FROM caixa_dia AS t0 WHERE (MONTH(data_abertura) = " & cboMes.ListIndex + 1 & ") AND (YEAR(data_abertura) = " & cboAno & ") ORDER BY data_abertura;"
   
   ElseIf optIntervalo.Value = True Then
      If mskInicio.Text = "" Or mskTermino.Text = "" Then Exit Sub
      
      sSQL = "SELECT data_abertura, saldo, (SELECT ISNULL(SUM(valor), 0) FROM caixa_saldo_retirada WHERE (data = t0.data_abertura)) AS soma_retirada " & _
         "FROM caixa_dia AS t0 WHERE (data_abertura >= CONVERT(DATETIME, '" & Format(mskInicio, ocDATA) & "', 103)) AND (data_abertura <= CONVERT(DATETIME, '" & Format(mskTermino, ocDATA) & "', 103)) ORDER BY data_abertura;"
   
   End If
   
   Set r = dbData.OpenRecordset(sSQL)
   
   FormatarGrid_Lancamentos r
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   printSQL = sSQL
End Sub

Private Sub Form_Load()
   Set moCombo = New cComboHelper
   StatusBar1.Panels(3).Text = Format(Date, "dd/mm/yy")
   cmdExibir_Click
   Mostrar_Ult_Caixa
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set moCombo = Nothing
End Sub

Private Sub Grid_DblClick()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   If Grid.Col = 0 Then Exit Sub
   If Grid.Col = 1 Then
   
   If Not IsDate(Grid.TextMatrix(Grid.Row, 2)) = True Then Exit Sub
   
   sSQL = "SELECT * FROM caixa_saldo_retirada WHERE (data = CONVERT(DATETIME, '" & Format(Grid.TextMatrix(Grid.Row, 2), ocDATA) & "', 103)) ORDER BY codigo;"
   Set r = dbData.OpenRecordset(sSQL)
   
   FormatarGrid_Retirada r
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   End If
End Sub

Private Sub mskInicio_KeyPress(KeyAscii As Integer)
   mskInicio.Mask = "##/##/##"
End Sub

Private Sub mskTermino_KeyPress(KeyAscii As Integer)
   mskTermino.Mask = "##/##/##"
End Sub

Private Sub mskTermino_LostFocus()
   cmdExibir.SetFocus
End Sub

Private Sub optIntervalo_Click()
   lblMes.Visible = False
   lblAno.Visible = False
   cboMes.Visible = False
   cboAno.Visible = False
   lblInicio.Visible = True
   lblTermino.Visible = True
   mskInicio.Visible = True
   mskTermino.Visible = True
   mskInicio.SetFocus
End Sub

Private Sub optMensal_Click()
   lblMes.Visible = True
   lblAno.Visible = True
   cboMes.Visible = True
   cboAno.Visible = True
   lblInicio.Visible = False
   lblTermino.Visible = False
   mskInicio.Visible = False
   mskTermino.Visible = False
   cboMes.SetFocus
End Sub

Private Sub optTodos_Click()
   lblMes.Visible = False
   lblAno.Visible = False
   cboMes.Visible = False
   cboAno.Visible = False
   lblInicio.Visible = False
   lblTermino.Visible = False
   mskInicio.Visible = False
   mskTermino.Visible = False
   cmdExibir_Click
End Sub
