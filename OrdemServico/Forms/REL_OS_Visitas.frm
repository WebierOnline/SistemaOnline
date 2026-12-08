VERSION 5.00
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.4#0"; "ReportX.Ocx"
Begin VB.Form REL_OS_Visitas 
   Caption         =   "Form1"
   ClientHeight    =   6300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12300
   LinkTopic       =   "Form1"
   ScaleHeight     =   111.125
   ScaleMode       =   6  'Millimeter
   ScaleWidth      =   216.959
   StartUpPosition =   3  'Windows Default
   Begin ReportX.ReportMain ReportMain1 
      Height          =   480
      Left            =   8220
      TabIndex        =   1
      Top             =   5700
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Titulo          =   ""
      TipoColunas     =   1
      MargemEsquerda  =   1
      MargemDireita   =   1
      Registrado      =   0   'False
      Visualizar      =   0   'False
   End
   Begin ReportX.ReportSection SecaoHeader 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      Top             =   1035
      Width           =   12300
      _ExtentX        =   21696
      _ExtentY        =   1587
      Tipo            =   2
      Begin ReportX.ReportField txtDHead 
         Height          =   420
         Left            =   630
         TabIndex        =   2
         Top             =   30
         Width           =   10080
         _ExtentX        =   21484
         _ExtentY        =   741
         Caption         =   "AGENDA DE VISITAS"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblFiltro 
         Height          =   270
         Left            =   630
         TabIndex        =   3
         Top             =   570
         Width           =   750
         _ExtentX        =   1322
         _ExtentY        =   476
         Caption         =   "FILTRO:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField txtFiltro 
         Height          =   270
         Left            =   1380
         TabIndex        =   4
         Top             =   570
         Width           =   6800
         _ExtentX        =   11993
         _ExtentY        =   476
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblEmitido 
         Height          =   270
         Left            =   8300
         TabIndex        =   5
         Top             =   570
         Width           =   1000
         _ExtentX        =   1763
         _ExtentY        =   476
         Caption         =   "EMITIDO EM:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField txtEmitido 
         Height          =   270
         Left            =   9350
         TabIndex        =   6
         Top             =   570
         Width           =   1360
         _ExtentX        =   2398
         _ExtentY        =   476
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851}
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
         AlinhamentoVertical=   1
      End
      Begin VB.Line LinhaTitulo 
         BorderStyle     =   3  'Dot
         X1              =   570
         X2              =   10710
         Y1              =   480
         Y2              =   480
      End
      Begin VB.Line LinhaHeader 
         BorderStyle     =   3  'Dot
         X1              =   570
         X2              =   10710
         Y1              =   880
         Y2              =   880
      End
   End
   Begin ReportX.ReportSection SecaoDetalhe 
      Align           =   1  'Align Top
      Height          =   240
      Left            =   0
      Top             =   795
      Width           =   12300
      _ExtentX        =   21696
      _ExtentY        =   423
      AutoEncolher    =   -1  'True
      AutoExpandir    =   -1  'True
      Begin ReportX.ReportField rpfParagrafo 
         Height          =   210
         Left            =   630
         TabIndex        =   17
         Top             =   0
         Width           =   10080
         _ExtentX        =   18800
         _ExtentY        =   370
         Campo           =   "Paragrafo"
         Caption         =   ""
         TipoCampo       =   64
         Formula         =   -1  'True
         WordWrap        =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TamanhoAuto     =   -1  'True
         Justificar      =   -1  'True
      End
   End
End
Attribute VB_Name = "REL_OS_Visitas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private colParagrafos As Collection
Private colNegrito As Collection
Private colTamanho As Collection
Private pIndice As Long
Private pTextoAtual As String

Public Sub LimparParagrafos()
    Set colParagrafos = New Collection
    Set colNegrito = New Collection
    Set colTamanho = New Collection
    pIndice = 0
End Sub

Public Sub AdicionarParagrafo(ByVal sTexto As String, Optional ByVal bNegrito As Boolean = False, Optional ByVal dTamanho As Double = 8.25)
    If colParagrafos Is Nothing Then LimparParagrafos
    colParagrafos.Add sTexto
    colNegrito.Add bNegrito
    colTamanho.Add dTamanho
End Sub

Public Function ContagemParagrafos() As Long
    If colParagrafos Is Nothing Then
        ContagemParagrafos = 0
    Else
        ContagemParagrafos = colParagrafos.Count
    End If
End Function

Private Sub Form_Load()

End Sub

Private Sub ReportMain1_IniciarRelatorio(ByVal Impressora As Boolean, Cancelar As Boolean)
    If Not Impressora Then
        pIndice = 0
    End If
End Sub

Private Sub ReportMain1_ValidarRegistro(Invalido As Boolean, Cancelar As Boolean)
    pIndice = pIndice + 1
    If pIndice >= 1 And pIndice <= colParagrafos.Count Then
        pTextoAtual = colParagrafos(pIndice)
    Else
        pTextoAtual = ""
    End If
End Sub

Private Sub ReportMain1_FormulaCampo(ByVal Campo As String, Valor As Variant)
    Select Case Campo
        Case "Paragrafo": Valor = pTextoAtual
    End Select
End Sub

Private Sub ReportMain1_IniciarSecao(ByVal Secao As ReportX.TSecao, ByVal Ordem As Byte)
    If Secao = secDetalhe Then
        If pIndice >= 1 And pIndice <= colParagrafos.Count Then
            rpfParagrafo.Font.Bold = colNegrito(pIndice)
            rpfParagrafo.Font.Size = colTamanho(pIndice)
        End If
    End If
End Sub

Private Sub ReportMain1_Erro(ByVal Numero As Long)
    MsgBox "Erro ao gerar a Agenda de Visitas: " & Numero & vbCrLf & Error(Numero), vbCritical, "Impressão"
End Sub

