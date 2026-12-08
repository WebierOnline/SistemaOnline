VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Begin VB.Form frmExportarProdutos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportar produtos"
   ClientHeight    =   2235
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2235
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   " Planilha de produtos (.csv do Excel) "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   4695
      Begin VB.OptionButton optWhatsapp 
         Caption         =   "Enviar por WhatsApp"
         Height          =   315
         Left            =   360
         TabIndex        =   2
         Top             =   1080
         Width           =   4215
      End
      Begin VB.OptionButton optEmail 
         Caption         =   "Enviar por e-mail"
         Height          =   315
         Left            =   360
         TabIndex        =   1
         Top             =   720
         Width           =   4275
      End
      Begin VB.OptionButton optSalvar 
         Caption         =   "Salvar .csv neste computador"
         Height          =   315
         Left            =   360
         TabIndex        =   0
         Top             =   360
         Value           =   -1  'True
         Width           =   4275
      End
   End
   Begin ChamaleonBtn.chameleonButton cmdOK 
      Default         =   -1  'True
      Height          =   375
      Left            =   60
      TabIndex        =   4
      Top             =   1800
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      BTYPE           =   3
      TX              =   "OK"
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
      BCOL            =   15790320
      BCOLO           =   15790320
      FCOL            =   0
      FCOLO           =   0
      MCOL            =   12632256
      MPTR            =   1
      MICON           =   "frmExportarProdutos.frx":0000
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
      Cancel          =   -1  'True
      Height          =   375
      Left            =   3180
      TabIndex        =   5
      Top             =   1800
      Width           =   1575
      _ExtentX        =   2778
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
      BCOL            =   15790320
      BCOLO           =   15790320
      FCOL            =   0
      FCOLO           =   0
      MCOL            =   12632256
      MPTR            =   1
      MICON           =   "frmExportarProdutos.frx":001C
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
Attribute VB_Name = "frmExportarProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Escolha da saída da planilha de produtos (modExportarProdutos).
'Escolha: 0 = cancelou, 1 = salvar .csv, 2 = e-mail, 3 = WhatsApp
Public Escolha As Integer

Private Sub cmdOK_Click()
If optSalvar.Value Then
    Escolha = 1
ElseIf optEmail.Value Then
    Escolha = 2
ElseIf optWhatsapp.Value Then
    Escolha = 3
End If
Me.Hide
End Sub

Private Sub cmdCancelar_Click()
Escolha = 0
Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
If UnloadMode = vbFormControlMenu Then
    Escolha = 0
    Cancel = True
    Me.Hide
End If
End Sub

'Mostra a tela e devolve a escolha (0 = cancelou)
Public Function Perguntar(Optional ByVal sQuadro As String = "", Optional ByVal sTitulo As String = "") As Integer
Escolha = 0
If sQuadro <> "" Then Frame1.Caption = sQuadro      'ex.: planilha de clientes
If sTitulo <> "" Then Me.Caption = sTitulo
optSalvar.Value = True
'WhatsApp só para quem tem o recurso WHATSAPP no plano (painel de licenças)
optWhatsapp.Enabled = LicTemWhatsApp()
If Not optWhatsapp.Enabled Then optWhatsapp.Caption = "Enviar por WhatsApp (fora do plano)"
Me.Show vbModal
Perguntar = Escolha
End Function

'Mesma tela para a importação (Importar do Produtos_Cadastro). Devolve 1 = atualizar lista, 2 = outro sistema, 0 = cancelou
Public Function PerguntarImportacao(Optional ByVal sNome As String = "produtos") As Integer
Escolha = 0
Me.Caption = "Importar " & sNome
Frame1.Caption = " Importar planilha (.csv) "
If sNome = "produtos" Then
   optSalvar.Caption = "Atualizar lista de produtos (tributos e cadastro)"
Else
   optSalvar.Caption = "Atualizar lista de " & sNome & " (pelo código)"
End If
optEmail.Caption = "Importar de outro sistema (" & sNome & " novos)"
optWhatsapp.Visible = False
optSalvar.Value = True
Me.Show vbModal
PerguntarImportacao = Escolha
End Function
