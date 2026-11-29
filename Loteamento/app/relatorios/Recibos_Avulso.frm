VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "ChamaleonBtn.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Recibos_Avulso 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RECIBO"
   ClientHeight    =   4170
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5265
   Icon            =   "Recibos_Avulso.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4170
   ScaleWidth      =   5265
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   675
      Left            =   60
      ScaleHeight     =   645
      ScaleWidth      =   5085
      TabIndex        =   8
      Top             =   60
      Width           =   5115
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "RECIBO AVULSO"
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
         Left            =   1260
         TabIndex        =   9
         Top             =   180
         Width           =   2580
      End
      Begin VB.Image Image1 
         Height          =   645
         Left            =   300
         Picture         =   "Recibos_Avulso.frx":23D2
         Top             =   0
         Width           =   735
      End
   End
   Begin VB.PictureBox Picture1 
      Height          =   2235
      Left            =   60
      ScaleHeight     =   2175
      ScaleWidth      =   5055
      TabIndex        =   6
      Top             =   840
      Width           =   5115
      Begin VB.ComboBox cboReferente 
         Height          =   315
         Left            =   60
         TabIndex        =   1
         Top             =   960
         Width           =   4935
      End
      Begin VB.TextBox txtValor 
         Height          =   315
         Left            =   1320
         TabIndex        =   3
         Top             =   1620
         Width           =   1395
      End
      Begin MSMask.MaskEdBox mskData 
         Height          =   315
         Left            =   60
         TabIndex        =   2
         Top             =   1620
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtCliente 
         Height          =   315
         Left            =   60
         MaxLength       =   80
         TabIndex        =   0
         Top             =   300
         Width           =   4935
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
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
         Left            =   1380
         TabIndex        =   12
         Top             =   1380
         Width           =   510
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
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
         Left            =   60
         TabIndex        =   11
         Top             =   1380
         Width           =   480
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Referente:"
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
         Left            =   60
         TabIndex        =   10
         Top             =   720
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Recebemos de:"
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
         Left            =   60
         TabIndex        =   7
         Top             =   60
         Width           =   1335
      End
   End
   Begin ChamaleonBtn.chameleonButton cmdFechar 
      Height          =   615
      Left            =   3540
      TabIndex        =   5
      Top             =   3180
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   1085
      BTYPE           =   3
      TX              =   "&Sair"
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
      MICON           =   "Recibos_Avulso.frx":8742
      PICN            =   "Recibos_Avulso.frx":875E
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
      Left            =   60
      TabIndex        =   4
      Top             =   3180
      Width           =   1635
      _ExtentX        =   2884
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
      MICON           =   "Recibos_Avulso.frx":8A78
      PICN            =   "Recibos_Avulso.frx":8A94
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   13
      Top             =   3900
      Width           =   5265
      _ExtentX        =   9287
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   4948
            Text            =   "Online.Info - Informática"
            TextSave        =   "Online.Info - Informática"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "11:24"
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
Attribute VB_Name = "Recibos_Avulso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private moCombo As cComboHelper

Private Sub cboReferente_GotFocus()
   cboReferente.Clear
   cboReferente.AddItem "COMPRA DE MATERIAL"
   cboReferente.AddItem "PAGAMENTO DE CONTA"
   moCombo.AttachTo cboReferente
End Sub

Private Sub cmdFechar_Click()
   Unload Me
End Sub

Private Sub cmdImprimir_Click()
'   If cboParcela.Text = "" Or cboParcela.Text = "NENHUMA PARCELA ENCONTRADA" Then
'      MsgBox "Nenhuma parcela para ser impressa !!", vbInformation
'      Exit Sub
'   End If

'   If cboPedido.Text = "NENHUM PEDIDO" Then
'      ShowMsg "ESSE PEDIDO NÃO PODE SER IMPRESSO", vbExclamation
'      Exit Sub
'   End If

   Me.Hide
   Principal_Impressao.Hide
   
   'colocar o nome da maquina na barra de status
   Dim var_Impressora As String
   Dim oIni As Ini
   
   Set oIni = New Ini
   oIni.Arquivo = appPathApp & "config.ini"
   var_Impressora = oIni.LerTexto("DADOS_IMPRESSORA", "impressora")
   Set oIni = Nothing
   
   With REL_Recibo_Avulso
      .txtCliente.Caption = UCase(txtCliente.Text)
      .txtValor.Caption = UCase(NumeroExtenso(txtValor.Text, True))
      .txthead.Caption = "R$ " & Format(txtValor.Text, "##,##0.00")
      .txtProveniente.Caption = cboReferente
      .txtData.Caption = "Uruçuí-PI, " & Day(mskData) & " de " & MonthName(Month(mskData)) & " de " & Year(mskData)
      .Relatorio.NumeroRegistros = 1
      '.Relatorio.NomeImpressora = var_Impressora
      .Relatorio.Ativar
   End With
   Unload REL_Recibo_Avulso
   
   Me.Show 1
End Sub

Private Sub Form_Load()
   Set moCombo = New cComboHelper
   mskData.Text = Format(Date, "dd/mm/yy")
   StatusBar1.Panels(3).Text = Format(Date, "dd/mm/yy")
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set moCombo = Nothing
End Sub

Private Sub mskData_GotFocus()
   SelectControl mskData
End Sub

Private Sub mskData_KeyPress(KeyAscii As Integer)
   mskData.Mask = "##/##/##"
End Sub

Private Sub txtValor_LostFocus()
   txtValor.Text = Format(txtValor.Text, "##,##0.00")
End Sub
