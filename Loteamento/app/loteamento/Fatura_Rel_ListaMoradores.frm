VERSION 5.00
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.4#0"; "ReportX.Ocx"
Begin VB.Form Fatura_Rel_ListaMoradores 
   ClientHeight    =   3660
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11955
   LinkTopic       =   "Form2"
   ScaleHeight     =   64.558
   ScaleMode       =   6  'Millimeter
   ScaleWidth      =   210.873
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin ReportX.ReportSection ReportSection2 
      Align           =   1  'Align Top
      Height          =   570
      Left            =   0
      Top             =   1935
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   1005
      AutoEncolher    =   -1  'True
      AutoExpandir    =   -1  'True
      Begin ReportX.ReportField txtRua 
         Height          =   270
         Left            =   120
         TabIndex        =   7
         Top             =   0
         Width           =   3075
         _ExtentX        =   5424
         _ExtentY        =   476
         Campo           =   "varRua"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
      End
      Begin ReportX.ReportField txtNum 
         Height          =   270
         Left            =   3240
         TabIndex        =   8
         Top             =   0
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   476
         Campo           =   "varNum"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
      End
      Begin ReportX.ReportField txtLocatario 
         Height          =   270
         Left            =   4140
         TabIndex        =   9
         Top             =   0
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   476
         Campo           =   "varLocatario"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
      End
      Begin ReportX.ReportField txtLeitura 
         Height          =   270
         Left            =   9240
         TabIndex        =   11
         Top             =   0
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   476
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
      End
   End
   Begin ReportX.ReportSection ReportSection1 
      Align           =   1  'Align Top
      Height          =   1935
      Left            =   0
      Top             =   0
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   3413
      Tipo            =   2
      Begin ReportX.ReportField ReportField1 
         Height          =   330
         Left            =   2505
         TabIndex        =   1
         Top             =   330
         Width           =   8940
         _ExtentX        =   15769
         _ExtentY        =   582
         Linhas          =   2
         Caption         =   "ASSOCIAÇÃO DOS MORADORES DO PORTAL DOS CERRADOS"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField2 
         Height          =   330
         Left            =   2505
         TabIndex        =   2
         Top             =   645
         Width           =   8940
         _ExtentX        =   15769
         _ExtentY        =   582
         Linhas          =   2
         Caption         =   "ROD. PI 247 KM 7.4, PORTAL DOS CERRADOS - FONE (89) 9985-2177"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField3 
         Height          =   330
         Left            =   2505
         TabIndex        =   3
         Top             =   960
         Width           =   8940
         _ExtentX        =   15769
         _ExtentY        =   582
         Linhas          =   2
         Caption         =   "URUÇUÍ - PIAUÍ"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
         AlinhamentoVertical=   1
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data da Leitura: ___/___/___"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8040
         TabIndex        =   12
         Top             =   1260
         Width           =   3510
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Leitura"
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
         Left            =   9240
         TabIndex        =   10
         Top             =   1680
         Width           =   600
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Locatário"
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
         Left            =   4200
         TabIndex        =   6
         Top             =   1680
         Width           =   810
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Núm"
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
         Left            =   3240
         TabIndex        =   5
         Top             =   1680
         Width           =   390
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço"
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
         Top             =   1680
         Width           =   825
      End
      Begin VB.Image Image1 
         Height          =   1500
         Left            =   120
         Picture         =   "Fatura_Rel_ListaMoradores.frx":0000
         Stretch         =   -1  'True
         Top             =   60
         Width           =   2385
      End
   End
   Begin ReportX.ReportMain Relatorio 
      Height          =   480
      Left            =   240
      TabIndex        =   0
      Top             =   2760
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Titulo          =   ""
      Registrado      =   0   'False
   End
End
Attribute VB_Name = "Fatura_Rel_ListaMoradores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sSQL As String
Dim r As ADODB.Recordset

Private Sub Form_Load()

'sSQL = "SELECT TOP 1 CLIENTE.CODIGO as varCodLoc, CLIENTE.LOCATARIO as varLocatario, FATURA.COD_FATURA as varCodFatura, FATURA.RUA as varRua, FATURA.NUM as varNum, FATURA.BAIRRO as varBairro " & _
'"FROM FATURA INNER JOIN CLIENTE ON FATURA.COD_LOCATARIO = CLIENTE.CODIGO " & _
'"ORDER BY COD_FATURA DESC"
'Set r = dbData.OpenRecordset(sSQL)

'txtRua.Caption = " " & r!RUA
'txtNum.Caption = " " & r!NUM
'txtBairro.Caption = " " & r!bairro
'txtLocatario.Caption = " " & Mid(r!LOCATARIO, 1, 40)
'txtLeitura.Caption = " "
'Relatorio.NumeroRegistros = r.RecordCount
'Relatorio.Ativar
End Sub

Private Sub Relatorio_IniciarSecao(ByVal Secao As ReportX.TSecao, ByVal Ordem As Byte)

'aqui eu preencho com os dados do Cliente

'If r.EOF Then Exit Sub

'txtRua.Caption = " " & r!RUA
'txtNum.Caption = " " & r!NUM
'txtBairro.Caption = " " & r!bairro
'txtLocatario.Caption = " " & Mid(r!LOCATARIO, 1, 40)
'txtLeitura.Caption = " "

'r2.FindLast "COD_LOCATARIO = " & r!Codigo

'If r2.NoMatch Then
'    txtFinal.Caption = " "
'Else
'    txtFinal.Caption = " " & r2!LEITURA_FINAL
'End If

'r.MoveNext
End Sub
