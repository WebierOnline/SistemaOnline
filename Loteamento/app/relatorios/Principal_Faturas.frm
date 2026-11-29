VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form Principal_Faturas 
   Caption         =   "FATURAS"
   ClientHeight    =   6150
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5130
   Icon            =   "Principal_Faturas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   5130
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Height          =   4755
      Left            =   2640
      ScaleHeight     =   4695
      ScaleWidth      =   2415
      TabIndex        =   3
      Top             =   1080
      Width           =   2475
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   60
      ScaleHeight     =   945
      ScaleWidth      =   4965
      TabIndex        =   1
      Top             =   0
      Width           =   4995
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FATURAS"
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
         Left            =   1710
         TabIndex        =   2
         Top             =   300
         Width           =   1500
      End
      Begin VB.Image Image1 
         Height          =   825
         Left            =   360
         Picture         =   "Principal_Faturas.frx":23D2
         Top             =   60
         Width           =   960
      End
   End
   Begin VB.PictureBox Picture2 
      Height          =   4755
      Left            =   60
      ScaleHeight     =   4695
      ScaleWidth      =   2415
      TabIndex        =   0
      Top             =   1020
      Width           =   2475
      Begin ChamaleonBtn.chameleonButton cmdFaturas 
         Height          =   615
         Left            =   60
         TabIndex        =   4
         Top             =   60
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Faturas"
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
         MICON           =   "Principal_Faturas.frx":8D04
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCliente 
         Height          =   615
         Left            =   60
         TabIndex        =   6
         Top             =   720
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Clientes"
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
         MICON           =   "Principal_Faturas.frx":8D20
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton CmdServico 
         Height          =   615
         Left            =   60
         TabIndex        =   7
         ToolTipText     =   "Cadastro de Serviços"
         Top             =   1380
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Serviços"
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
         MICON           =   "Principal_Faturas.frx":8D3C
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdPagamento 
         Height          =   615
         Left            =   60
         TabIndex        =   8
         Top             =   2040
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Pagamento"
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
         MICON           =   "Principal_Faturas.frx":8D58
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpressao 
         Height          =   615
         Left            =   60
         TabIndex        =   9
         Top             =   2700
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Impressão"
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
         MICON           =   "Principal_Faturas.frx":8D74
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdListaMoradores 
         Height          =   615
         Left            =   60
         TabIndex        =   10
         Top             =   3360
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Lista de Moradores"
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
         MICON           =   "Principal_Faturas.frx":8D90
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdTarifas 
         Height          =   615
         Left            =   60
         TabIndex        =   11
         Top             =   4020
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Tarifas e Taxas"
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
         MICON           =   "Principal_Faturas.frx":8D90
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   5
      Top             =   5880
      Width           =   5130
      _ExtentX        =   9049
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   4578
            MinWidth        =   2117
            Text            =   "Online.Info (89) 9 8817-7036"
            TextSave        =   "Online.Info (89) 9 8817-7036"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "11:05"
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
Attribute VB_Name = "Principal_Faturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdAniversario_Click()
   On Error GoTo erro
   Unload Me
   Aniversariantes.Show 1
   Exit Sub
   
erro:
   If Err.Number = 400 Then Unload Aniversariantes
End Sub



Private Sub cmdIMPReciboAvulso_Click()
   Unload Me
   Recibos_Avulso.Show 1
End Sub

Private Sub cmdIMPPromissoria_Click()
   Unload Me
   Promissoria.Show 1
End Sub

Private Sub cmdCliente_Click()
Unload Me
Fatura_Cliente_Cadastro.Show 1
End Sub

Private Sub cmdFaturas_Click()
Unload Me
Fatura_Cadastro.Show 1
End Sub

Private Sub cmdImpressao_Click()
Unload Me
Fatura_Impressao.Show 1
End Sub

Private Sub cmdListaMoradores_Click()
Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT MAX(FATURA.COD_FATURA) as varCodFatura, CLIENTE.CODIGO as varCodLoc, CLIENTE.LOCATARIO as varLocatario, FATURA.RUA as varRua, FATURA.NUM as varNum, FATURA.BAIRRO as varBairro " & _
"FROM FATURA INNER JOIN CLIENTE ON FATURA.COD_LOCATARIO = CLIENTE.CODIGO " & _
"group by CLIENTE.CODIGO, CLIENTE.LOCATARIO, FATURA.RUA, FATURA.NUM, FATURA.BAIRRO ORDER BY FATURA.RUA, FATURA.NUM"

'sSQL = "SELECT DISTINCT FATURA.COD_FATURA as varCodFatura, CLIENTE.CODIGO as varCodLoc, CLIENTE.LOCATARIO as varLocatario, FATURA.RUA as varRua, FATURA.NUM as varNum, FATURA.BAIRRO as varBairro, FATURA.LEITURA_FINAL as varUltimaLeitura " & _
'"FROM FATURA INNER JOIN CLIENTE ON FATURA.COD_LOCATARIO = CLIENTE.CODIGO " & _
'"ORDER BY COD_FATURA DESC"

Set r = dbData.OpenRecordset(sSQL)

Me.Hide
Principal_Faturas.Hide

Set Fatura_Rel_ListaMoradores.Relatorio.Recordset = r
'Fatura_Rel_ListaMoradores.txtRua.Caption = " " & r!varrua
'Fatura_Rel_ListaMoradores.txtNum.Caption = " " & r!varnum
'Fatura_Rel_ListaMoradores.ReportField1.Caption = REL_Aniversariantes.ReportField1.Caption & " " & cboMes.Text
'Fatura_Rel_ListaMoradores.Label1.Caption = "A " & r2("fantasia") & " deseja a todos um feliz anivesário."
'REL_Aniversariantes.Relatorio.NomeImpressora = var_Impressora
Fatura_Rel_ListaMoradores.Relatorio.Ativar
Unload Fatura_Rel_ListaMoradores

Me.Show

'Fatura_Rel_ListaMoradores.Show 1
End Sub


Private Sub cmdPagamento_Click()
Unload Me
Fatura_Pagamento.Show 1
End Sub

Private Sub CmdServico_Click()
Unload Me
Fatura_Servicos.Show 1
End Sub

Private Sub cmdTarifas_Click()
Unload Me
Fatura_Tarifa.Show 1
End Sub

Private Sub Form_Load()
   StatusBar1.Panels(3).Text = Format(Date, "dd/mm/yy")
End Sub
