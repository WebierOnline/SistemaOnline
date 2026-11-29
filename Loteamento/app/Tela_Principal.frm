VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.MDIForm Tela_Principal 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ONLINE COMMERCE - Automação Comercial"
   ClientHeight    =   8310
   ClientLeft      =   1065
   ClientTop       =   645
   ClientWidth     =   16155
   Icon            =   "Tela_Principal.frx":0000
   LinkTopic       =   "MDIForm1"
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BackColor       =   &H00C0C0C0&
      Height          =   840
      Left            =   0
      ScaleHeight     =   780
      ScaleWidth      =   16095
      TabIndex        =   1
      Top             =   0
      Width           =   16155
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   14640
         TabIndex        =   5
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtSenha 
         Height          =   285
         Left            =   14640
         TabIndex        =   4
         Top             =   300
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtNivel 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   15300
         TabIndex        =   3
         Top             =   300
         Visible         =   0   'False
         Width           =   795
      End
      Begin VB.TextBox txtCodFuncionario 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   14880
         TabIndex        =   2
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
      Begin ChamaleonBtn.chameleonButton cmdCaixa 
         Height          =   750
         Left            =   3900
         TabIndex        =   6
         ToolTipText     =   "FINANCEIRO"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   13160660
         BCOLO           =   13160660
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":23D2
         PICN            =   "Tela_Principal.frx":23EE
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
         Height          =   750
         Left            =   4680
         TabIndex        =   7
         ToolTipText     =   "Impressões"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":8835
         PICN            =   "Tela_Principal.frx":8851
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdOS 
         Height          =   750
         Left            =   2340
         TabIndex        =   8
         ToolTipText     =   "Ordem de Serviços"
         Top             =   0
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":E933
         PICN            =   "Tela_Principal.frx":E94F
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCadClientes 
         Height          =   750
         Left            =   780
         TabIndex        =   9
         ToolTipText     =   "Cadastro de Clientes"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":F002
         PICN            =   "Tela_Principal.frx":F01E
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdLogon 
         Height          =   750
         Left            =   10
         TabIndex        =   10
         ToolTipText     =   "Logoff"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":149DA
         PICN            =   "Tela_Principal.frx":149F6
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdContasApagar 
         Height          =   750
         Left            =   5520
         TabIndex        =   11
         ToolTipText     =   "Contas á Pagar"
         Top             =   15
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":1B127
         PICN            =   "Tela_Principal.frx":1B143
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdContasAreceber 
         Height          =   750
         Left            =   6240
         TabIndex        =   12
         ToolTipText     =   "Contas à Receber"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":1CED5
         PICN            =   "Tela_Principal.frx":1CEF1
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCompromissos 
         Height          =   750
         Left            =   7020
         TabIndex        =   13
         ToolTipText     =   "Compromissos"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
         ENAB            =   0   'False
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":1D6ED
         PICN            =   "Tela_Principal.frx":1D709
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdRecados 
         Height          =   750
         Left            =   7800
         TabIndex        =   14
         ToolTipText     =   "Recados"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
         ENAB            =   0   'False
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":23A4D
         PICN            =   "Tela_Principal.frx":23A69
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdTelefone 
         Height          =   750
         Left            =   8580
         TabIndex        =   15
         ToolTipText     =   "Lista Telefonica"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":293B4
         PICN            =   "Tela_Principal.frx":293D0
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCalculadora 
         Height          =   750
         Left            =   9360
         TabIndex        =   16
         ToolTipText     =   "Calculadora"
         Top             =   10
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":2FBC7
         PICN            =   "Tela_Principal.frx":2FBE3
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCadCursos 
         Height          =   750
         Left            =   11700
         TabIndex        =   17
         ToolTipText     =   "Cadastro de Pacotes"
         Top             =   0
         Visible         =   0   'False
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":2FFDD
         PICN            =   "Tela_Principal.frx":2FFF9
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCadMatricula 
         Height          =   750
         Left            =   12480
         TabIndex        =   18
         ToolTipText     =   "Matricula"
         Top             =   0
         Visible         =   0   'False
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":30794
         PICN            =   "Tela_Principal.frx":307B0
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAgendamento 
         Height          =   750
         Left            =   14040
         TabIndex        =   19
         ToolTipText     =   "Agendamento"
         Top             =   0
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":30C9F
         PICN            =   "Tela_Principal.frx":30CBB
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdFaturas 
         Height          =   750
         Left            =   1560
         TabIndex        =   21
         ToolTipText     =   "Cadastro de Faturas"
         Top             =   0
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   1323
         BTYPE           =   3
         TX              =   ""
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
         BCOL            =   16777215
         BCOLO           =   16777215
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "Tela_Principal.frx":311E8
         PICN            =   "Tela_Principal.frx":31204
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label lblAlerta 
         AutoSize        =   -1  'True
         Caption         =   "[ COMPROMISSO ]"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   195
         Left            =   14460
         TabIndex        =   20
         Top             =   540
         Visible         =   0   'False
         Width           =   1635
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   0
      Top             =   8055
      Width           =   16155
      _ExtentX        =   28496
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   5
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   17277
            Text            =   "Desenv.: Online.Info - Tel.: (89) 9 9427-5280"
            TextSave        =   "Desenv.: Online.Info - Tel.: (89) 9 9427-5280"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   3175
            MinWidth        =   3175
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   3175
            MinWidth        =   3175
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "15:27"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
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
   Begin VB.Timer trmEstoque2 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   1020
      Top             =   4920
   End
   Begin VB.Timer trmAlerta 
      Enabled         =   0   'False
      Interval        =   600
      Left            =   1980
      Top             =   4920
   End
   Begin VB.Timer trmAgenda 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   1560
      Top             =   4920
   End
   Begin VB.Timer trmEstoque 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   600
      Top             =   4920
   End
   Begin VB.Menu menusistema 
      Caption         =   "&Sistema"
      Begin VB.Menu Menu_SIS 
         Caption         =   "&Banco de Dados"
         Begin VB.Menu Menu_Sistema_Backup 
            Caption         =   "&Backup"
         End
         Begin VB.Menu Menu_Sistema_LimparTabelas 
            Caption         =   "&Limpar Tabelas"
         End
      End
      Begin VB.Menu Menu_SIS_Config 
         Caption         =   "&Configurações"
      End
      Begin VB.Menu Menu_CAD_Empresa 
         Caption         =   "&Licença"
      End
      Begin VB.Menu Menu_Sistema_PagarLicenca 
         Caption         =   "&Pagar mensalidade (Pix)"
      End
      Begin VB.Menu menuseparar1 
         Caption         =   "-"
      End
      Begin VB.Menu menulogoff 
         Caption         =   "&LogOff"
      End
      Begin VB.Menu menusair 
         Caption         =   "&Sair"
      End
   End
   Begin VB.Menu Menu_CAD 
      Caption         =   "&Cadastro"
      Begin VB.Menu Menu_CAD_Clientes 
         Caption         =   "&Clientes"
      End
      Begin VB.Menu Menu_CAD_Faturas 
         Caption         =   "Faturas"
      End
      Begin VB.Menu Menu_CAD_Taxas 
         Caption         =   "Valores e Taxas"
      End
      Begin VB.Menu Menu_CAD_Funcionarios 
         Caption         =   "F&uncionários"
      End
      Begin VB.Menu Menu_CAD_Setores 
         Caption         =   "S&etores"
      End
      Begin VB.Menu Menu_CAD_Usuario 
         Caption         =   "&Usuário"
      End
   End
   Begin VB.Menu Menu_IMP 
      Caption         =   "&Impressões"
      Begin VB.Menu Menu_IMP_Faturas 
         Caption         =   "&Faturas"
      End
      Begin VB.Menu Menu_IMP_Recibo 
         Caption         =   "&Recibo"
      End
      Begin VB.Menu Menu_IMP_RecAvulso 
         Caption         =   "&Recibo Avulso"
      End
      Begin VB.Menu Menu_IMP_Promissoria 
         Caption         =   "P&romissória"
      End
      Begin VB.Menu Menu_IMP_Produtos 
         Caption         =   "&Lista de Produtos"
      End
      Begin VB.Menu Menu_IMP_Aniversariantes 
         Caption         =   "&Aniversariantes"
      End
      Begin VB.Menu Menu_IMP_Moradores 
         Caption         =   "L&ista de Moradores"
      End
   End
   Begin VB.Menu Menu_Contas 
      Caption         =   "&Financeiro"
      Begin VB.Menu Menu_CONS_Lancamentos 
         Caption         =   "&Lançamentos"
      End
      Begin VB.Menu Menu_CONS_Fluxo 
         Caption         =   "&Fluxo de Caixa"
      End
      Begin VB.Menu Menu_Fin_traco 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_Fin_Parcelas 
         Caption         =   "&Parcelas"
      End
      Begin VB.Menu Menu_Fin_Suprimentos 
         Caption         =   "&Suprimentos"
      End
      Begin VB.Menu Menu_Fin_Sangria 
         Caption         =   "S&angria"
      End
      Begin VB.Menu Menu_Fin_Caixa 
         Caption         =   "&Caixa"
      End
      Begin VB.Menu Menu_Fin_traco2 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_Fin_APagar 
         Caption         =   "À Pagar"
      End
      Begin VB.Menu Menu_Fin_AReceber 
         Caption         =   "À Receber"
      End
      Begin VB.Menu Menu_Fin_traco3 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_Fin_Cheque 
         Caption         =   "C&heque - Controle"
      End
   End
   Begin VB.Menu Menu_Diversos 
      Caption         =   "&Diversos"
      Begin VB.Menu Menu_Diversos_Compromissos 
         Caption         =   "&Compromissos"
         Enabled         =   0   'False
      End
      Begin VB.Menu Menu_Diversos_Recados 
         Caption         =   "&Recados"
         Enabled         =   0   'False
      End
      Begin VB.Menu Menu_Diversos_Calculadora 
         Caption         =   "&Calculadora"
      End
      Begin VB.Menu Menu_Diversos_Almoxerifado 
         Caption         =   "&Almoxarifado"
         Enabled         =   0   'False
      End
      Begin VB.Menu Menu_Diversos_Lista 
         Caption         =   "&Telefones"
      End
   End
   Begin VB.Menu Menu_Ajuda 
      Caption         =   "Aj&uda"
      Begin VB.Menu menuajudaonline 
         Caption         =   "&Sobre Nós"
      End
   End
End
Attribute VB_Name = "Tela_Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim oCfg As ConfigItem
Private Sub Conf_TipoEmpresa()
Dim varTipoEmpresa As String
Set oCfg = sysConfig("TIPO_EMPRESA")
varTipoEmpresa = oCfg.Value

cmdCadClientes.ToolTipText = "Cadastro de Clientes"

Menu_CAD_Clientes.Caption = "Clientes"
'Menu_CAD_Planos.Visible = False
'Menu_CAD_Matricula.Visible = False
'Menu_CAD_Agendamento.Visible = False
'Menu_CAD_Parcelas.Visible = False
'Menu_PROD.Visible = True
'Menu_VEN.Visible = True
'Menu_CONS_Vendas.Visible = True
'Menu_PROD_BuscaRapida.Visible = True
'Menu_IMP_Produtos.Visible = True

cmdLogon.Visible = True
cmdLogon.Left = 10
cmdCadClientes.Visible = True
cmdCadClientes.Left = 780
'cmdCadProdutos.Visible = True
'cmdCadProdutos.Left = 1560
'cmdConsulta.Visible = True
'cmdConsulta.Left = 2340
cmdImpressao.Visible = True
cmdImpressao.Left = 3120
'cmdVendasConsRapida.Visible = True
'cmdVendasConsRapida.Left = 3900
cmdCaixa.Visible = True
cmdCaixa.Left = 4680
cmdContasApagar.Visible = True
cmdContasApagar.Left = 5460
cmdContasAreceber.Visible = True
cmdContasAreceber.Left = 6240
cmdCompromissos.Visible = True
cmdCompromissos.Left = 7020
cmdRecados.Visible = True
cmdRecados.Left = 7800
cmdTelefone.Visible = True
cmdTelefone.Left = 8580
cmdCalculadora.Visible = True
cmdCalculadora.Left = 9360
'cmdOS.Visible = True    'coloquei esses 2 objetos na rotina Habilitar_OS
'cmdOS.Left = 10140
'cmdConsultaOS.Visible = True
'cmdConsultaOS.Left = 10920

'cmdCriarParcelas.Visible = False
cmdAgendamento.Visible = False
cmdCadCursos.Visible = False
cmdCadMatricula.Visible = False

Set oCfg = Nothing
End Sub

Sub VerificaAgenda()
  ' On Local Error GoTo TrataErro
   'Dim sSQL As String
   'Dim r As ADODB.Recordset
   
   'Dim Data As String, Hora As String
   'Dim Agenda As String
   
   'Data = Format(Now, ocDATA_EUA)
   'Hora = Format(Now, ocHRMN)
   
   'sSQL = "SELECT * FROM compromissos WHERE (data <= '" & Data & "') AND (hora <= '" & Hora & "') AND (status = 'À fazer');"
   'Set r = dbData.OpenRecordset(sSQL)
   
   'If r.BOF Or r.RecordCount = 0 Then
   '   trmAlerta.Enabled = False
   '   lblAlerta.Visible = False
   'Else
   '   trmAlerta.Enabled = True
   'End If
   
   'If r.State <> 0 Then r.Close
   'Set r = Nothing
   'Exit Sub
   
'TrataErro:
   'ShowMsg "BANCO DE DADOS AUSENTE!" & vbCrLf & "Verifique o cabo da rede.", vbInformation
End Sub

Private Sub cmdCadClientes_Click()
Fatura_Cliente_Cadastro.Show 1
End Sub


Private Sub cmdCadProdutos_Click()

End Sub

Private Sub cmdCalculadora_Click()
   Menu_Diversos_Calculadora_Click
End Sub

Private Sub cmdCriarParcelas_Click()

End Sub

Private Sub cmdFaturas_Click()
Fatura_Cadastro.Show 1
End Sub


Private Sub cmdOS_Click()
Fatura_Servicos.Show 1
End Sub

Private Sub lblalerta_DblClick()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   Dim Data As String, hora As String
   Dim Agenda As String
   
   Data = Format(Now, ocDATA)
   hora = Format(Now, ocHRMN)
   
   'sSQL = "SELECT * FROM compromissos WHERE (data <= " & Format$(Data, ocDATA_EUA) & ") AND (hora <= " & Hora & ") AND (status = 'À fazer') ORDER BY hora;"
   'Set r = dbData.OpenRecordset(sSQL)
   
   'If r.BOF Or r.RecordCount = 0 Then
   '   trmAlerta.Enabled = False
   '   lblAlerta.Visible = False
   '   If r.State <> 0 Then r.Close
   '   Set r = Nothing
   '   Exit Sub
   'End If
   
   trmAlerta.Enabled = True
   
   'Do While Not r.EOF
    '  Agenda = vbCrLf & "Código: " & r("codigo") & vbCrLf & _
    '     "Data: " & r("data") & "    Hora: " & r("hora") & vbCrLf & _
    '     "Para: " & r("para") & vbCrLf & _
    '    "Tipo: " & r("tipo") & vbCrLf & _
     '    "Compromisso: " & r("compromisso")
      
    '  ShowMsg Agenda, vbInformation
      
   '   r.MoveNext
  ' Loop
   
   'If r.State <> 0 Then r.Close
  ' Set r = Nothing
End Sub
Private Sub cmdCaixa_Click()
   Principal_Caixa.Show
End Sub
Private Sub cmdContasApagar_Click()
Menu_Fin_APagar_Click
End Sub
Private Sub cmdContasAreceber_Click()
   'Menu_Fin_AReceber_Click
End Sub
Private Sub cmdImpressao_Click()
Principal_Impressao.Show
End Sub
Private Sub cmdLogon_Click()
   menulogoff_Click
End Sub
Private Sub cmdTelefone_Click()
   Menu_Diversos_Lista_Click
End Sub
Private Sub MDIForm_Load()
Dim oCfg As ConfigItem
   
   On Local Error Resume Next
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   If Screen.Height / Screen.TwipsPerPixelX = 768 Then
      Tela_Principal.Picture = LoadPicture(appPathApp & "Tela_Principal_1024x768.jpg")
   End If
   
   If Screen.Height / Screen.TwipsPerPixelX = 600 Then
      Tela_Principal.Picture = LoadPicture(appPathApp & "Tela_Principal_800x600.jpg")
   End If
   
   'ver a licensa de uso
   sSQL = "SELECT fantasia FROM empresa;"
   Set r = dbData.OpenRecordset(sSQL)
   
   If Not r.EOF Then
      StatusBar1.Panels(1).Text = "Este programa está licenciado para " & r("fantasia") & ".  <Denuncia: (89) 3544-2553>"
   End If
   
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   VerificaAgenda
   Conf_TipoEmpresa
   StatusBar1.Panels(5).Text = Format(Date, "dd/mm/yy")
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
   Set Picture = Nothing
   EncerrarPrograma
End Sub


Private Sub Menu_CAD_Clientes_Click()
Fatura_Cliente_Cadastro.Show 1
End Sub

Private Sub Menu_CAD_Empresa_Click()
Empresa_Cadastro.Show
End Sub

Private Sub Menu_Sistema_PagarLicenca_Click()
   'Antecipar a mensalidade pelo Pix (painel de licenças)
   LicPagarMensalidade Val(txtCodFuncionario.Text)
End Sub

Private Sub Menu_CAD_Faturas_Click()
Fatura_Cadastro.Show 1
End Sub

Private Sub Menu_CAD_Funcionarios_Click()
   If Tela_Principal.txtNivel.Text <> "1" Then
      ShowMsg "Seu nível de acesso não permite a essa operação!", vbInformation
      Exit Sub
   End If
   
   Funcionario_Cadastro.Show 1
End Sub

Private Sub Menu_CAD_Setores_Click()
   Setor_Cadastro.Show 1
End Sub

Private Sub Menu_CAD_Taxas_Click()
Fatura_Tarifa.Show 1
End Sub

Private Sub Menu_CAD_Usuario_Click()
Usuario.Show 1
End Sub

Private Sub Menu_CONS_Fluxo_Click()
   'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
   Fluxo_Caixa.Show
End Sub

Private Sub Menu_CONS_Lancamentos_Click()
   'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
   Lanc_Caixa.Show 1
End Sub

Private Sub Menu_Diversos_Calculadora_Click()
   On Error GoTo er
   AppActivate "Calculadora", True
   Exit Sub
   
er:
   Select Case Err.Number
      Case 5: Shell "calc.exe", vbNormalFocus
      Case Else: Resume Next
   End Select
End Sub

Private Sub Menu_Diversos_Lista_Click()
   Telefone_Consulta.Show 1
End Sub

Private Sub Menu_Fin_APagar_Click()
If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
Contas_Cadastro.Show 1
End Sub

Public Sub Menu_Fin_AReceber_Click()
   Receber_Cadastro.Show 1
End Sub

Public Sub Menu_Fin_Caixa_Click()
   'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
   Caixa_Controle_semOS.Show
End Sub

Private Sub Menu_Fin_Cheque_Click()
Cheque.Show 1
End Sub

Private Sub Menu_Fin_Parcelas_Click()
Fatura_Pagamento.Show 1
End Sub

Public Sub Menu_Fin_Sangria_Click()
   Caixa_Saida.Show 1
End Sub

Public Sub Menu_Fin_Suprimentos_Click()
   Caixa_Suprimento.Show 1
End Sub

Private Sub Menu_IMP_Aniversariantes_Click()
   Aniversariantes.Show 1
End Sub

Private Sub Menu_IMP_Clientes_Click()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   'sSQL = "SELECT *, iif(STATUS = 0 , 'INATIVO' , 'ATIVO') as var_STATUS FROM CLIENTE order by NOME"
   
   sSQL = "SELECT *, CASE status WHEN 0 THEN 'INATIVO' WHEN 1 THEN 'ATIVO' END AS var_status FROM cliente ORDER BY nome;"
   Set r = dbData.OpenRecordset(sSQL)
   
   'Unload Me
   Set Imp_ListaClientes.Relatorio.Recordset = r
   Imp_ListaClientes.Relatorio.Ativar
   Unload Imp_ListaClientes
   
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   Me.Show
End Sub

Private Sub Menu_IMP_Faturas_Click()
Fatura_Impressao.Show 1
End Sub

Private Sub Menu_IMP_Moradores_Click()
Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT CODIGO AS varCodLoc, LOCATARIO AS varLocatario, RUA AS varRua, NUM AS varNum, Bairro AS varBairro FROM cliente WHERE (STATUS = 1) ORDER BY varRua, varNum"

'sSQL = "SELECT MAX(FATURA.COD_FATURA) as varCodFatura, CLIENTE.CODIGO as varCodLoc, CLIENTE.LOCATARIO as varLocatario, FATURA.RUA as varRua, FATURA.NUM as varNum, FATURA.BAIRRO as varBairro " & _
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


Private Sub Menu_IMP_Produtos_Click()
    Dim sSQL As String
    Dim r As ADODB.Recordset
    
    sSQL = "SELECT produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, " & _
      "produtos.descricao AS var_desc, produtos.prateleira AS var_Prat, produtos.unid_medida AS var_Med, " & _
      "produtos.quant_estoque AS var_Quant, produtos_entrada_itens.custo AS var_Custo, " & _
      "produtos_entrada_itens.frete_valor_compra AS var_Frete, produtos_entrada_itens.imposto_valor_compra AS var_ImpCompra, " & _
      "produtos_entrada_itens.custo_compra AS var_VlrCompra, produtos_entrada_itens.imposto_valor_venda AS var_ImpVenda, " & _
      "produtos_entrada_itens.lucro_valor AS var_Lucro, ISNULL(produtos_entrada_itens.venda, 0) AS VENDA " & _
      "FROM produtos LEFT JOIN ultimas_entradas ON produtos.codigo = ultimas_entradas.codigo_produto " & _
      "LEFT JOIN produtos_entrada_itens ON ultimas_entradas.codigo_produto = produtos_entrada_itens.codigo_produto " & _
      "AND ultimas_entradas.ultentrada = produtos_entrada_itens.codigo_entrada " & _
      "WHERE (produtos.ativo = 1) " & _
      "ORDER BY produtos.descricao;"
    
    Set r = dbData.OpenRecordset(sSQL)
    
   'Unload Me
   'Set Imp_ListaProdutos.Relatorio.Recordset = r
   'Imp_ListaProdutos.Relatorio.Ativar
   'Unload Imp_ListaProdutos
   
   'If Not r Is Nothing Then If r.State <> 0 Then r.Close
   'Set r = Nothing
   
   Me.Show
End Sub

Private Sub Menu_IMP_Promissoria_Click()
   Promissoria.Show 1
End Sub

Private Sub Menu_IMP_RecAvulso_Click()
   Recibos_Avulso.Show 1
End Sub

Private Sub Menu_IMP_Recibo_Click()
   Recibo.Show 1
End Sub

Private Sub Menu_SIS_Config_Click()
   Configuracao_Geral.Show 1
End Sub

Private Sub Menu_Sistema_Backup_Click()
Dim ComandoSQL As String, e As String, nomeArquivo As String, nomeArquivo2 As String
Dim sSQL As String, r As ADODB.Recordset
   
    sSQL = "SELECT TOP 1 * FROM empresa ORDER BY fantasia;"
    Set r = dbData.OpenRecordset(sSQL)
    
    Set oCfg = sysConfig("BACKUP_PASTA")
    If oCfg.Value = "" Then
       MsgBox "O Caminho onde será salvo o BACKUP não foi definido!", vbExclamation + vbOKOnly, "ATENÇÃO"
       Exit Sub
    End If
    If MsgBox("Mantenha o BACKUP sempre atualizado." & Chr(13) & "Deseja Realizar o BACKUP agora?", vbYesNo + vbQuestion, "ATENÇÃO") = vbYes Then
       nomeArquivo = oCfg.Value & IIf(Right(oCfg.Value, 1) = "\", "", "\") & Retira(r("cnpj"), "./- ", UM_A_UM) & "_Backup_" & Format(Date, "yyyymmdd") & "_" & Format(Time, "hhmmss") & ".bak"
       ComandoSQL = "BACKUP DATABASE [Cyber_Base] TO DISK = '" & nomeArquivo & "' WITH NOINIT , NOUNLOAD , NAME = 'sa', NOSKIP , STATS = 10, NOFORMAT"
       Screen.MousePointer = vbHourglass
       e$ = SQLExecuta(ComandoSQL)
       Screen.MousePointer = vbDefault
       If e$ <> "" Then
           MsgBox e$, vbCritical, "BACKUP - ERRO"
           Exit Sub
       Else
           If IniciaComponenteCompactacao Then
              Screen.MousePointer = vbHourglass
              nomeArquivo2 = CompactarBackup(nomeArquivo)
              Screen.MousePointer = vbDefault
           End If
       End If
    End If
End Sub

Private Sub Menu_Sistema_LimparTabelas_Click()
If StatusBar1.Panels(2).Text <> "PROGRAMADOR" Then MsgBox "Somento o programador por executar essa tarefa!", vbInformation, "Aviso do Sistema": Exit Sub

If ShowMsg("Deseja limpar todas as tabelas?", vbInformation + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub

dbData.Execute "DELETE FROM a_pagar WHERE codigo <> 0;"
dbData.Execute "DELETE FROM a_pagar_haver WHERE codigo <> 0;"
dbData.Execute "DELETE FROM acessorios WHERE codigo <> 0;"
dbData.Execute "DELETE FROM caixa_dia WHERE codigo <> 0;"
dbData.Execute "DELETE FROM caixa_entrada WHERE codigo <> 0;"
dbData.Execute "DELETE FROM caixa_saida WHERE codigo <> 0;"
dbData.Execute "DELETE FROM caixa_saldo WHERE codigo <> 0;"
dbData.Execute "DELETE FROM caixa_saldo_retirada WHERE codigo <> 0;"
dbData.Execute "DELETE FROM caixa_troco WHERE codigo <> 0;"
dbData.Execute "DELETE FROM carros WHERE COD_CARRO <> 0;"
dbData.Execute "DELETE FROM cheque WHERE codigo <> 0;"
dbData.Execute "DELETE FROM cliente WHERE codigo >1;"
dbData.Execute "DELETE FROM empresa;"
dbData.Execute "DELETE FROM fornecedor WHERE codigo <> 0;"
dbData.Execute "DELETE FROM parcelas ;"
dbData.Execute "DELETE FROM parcelas_haver ;"
dbData.Execute "DELETE FROM pedidos WHERE COD_PEDIDO <> 0;"
dbData.Execute "DELETE FROM pedidos_itens WHERE codigo <> 0;"
dbData.Execute "DELETE FROM produtos WHERE codigo <> 0;"
dbData.Execute "DELETE FROM produtos_comp WHERE codigo <> 0;"
dbData.Execute "DELETE FROM produtos_comprar WHERE codigo <> 0;"
dbData.Execute "DELETE FROM produtos_entrada"
dbData.Execute "DELETE FROM produtos_entrada_itens WHERE codigo <> 0;"
dbData.Execute "DELETE FROM produtos_saida WHERE codigo <> 0;"
dbData.Execute "DELETE FROM produtos_precos"
dbData.Execute "DELETE FROM recados WHERE codigo <> 0;"
dbData.Execute "DELETE FROM servicos WHERE codigo <> 0;"
dbData.Execute "DELETE FROM telefone WHERE codigo <> 0;"
dbData.Execute "DELETE FROM setor WHERE COD_SETOR <> 0;"
dbData.Execute "DELETE FROM produtos_composicao WHERE codigo <> 0;"
dbData.Execute "DELETE FROM compromissos WHERE codigo <> 0;"
dbData.Execute "DELETE FROM a_receber_haver WHERE codigo <> 0;"
dbData.Execute "DELETE FROM a_receber_parcelas "
dbData.Execute "DELETE FROM a_receber_produtos "
dbData.Execute "DELETE FROM NotaFiscal WHERE CodigoNota <> 0;"
dbData.Execute "DELETE FROM NotaFiscalItens "
dbData.Execute "DELETE FROM TbNFCe WHERE IdNFProd <> 0;"
dbData.Execute "DELETE FROM TbNFCe_Itens WHERE IdNFProd <> 0;"
dbData.Execute "DELETE FROM os WHERE COD_OS <> 0;"
dbData.Execute "DELETE FROM os_acessorios WHERE codigo <> 0;"
dbData.Execute "DELETE FROM os_servicos WHERE codigo <> 0;"
dbData.Execute "DELETE FROM OS_SITUACAO WHERE codigo <> 0;"
dbData.Execute "DELETE FROM OS_SITUACAO_CADASTRO WHERE codigo <> 0;"
dbData.Execute "DELETE FROM a_receber "
dbData.Execute "DELETE FROM funcionario WHERE codigo > 1;"
dbData.Execute "DELETE FROM Usuario WHERE codigo > 1;"
dbData.Execute "DELETE FROM Usuario_Acessos WHERE Cod_Usuario > 1;"
End Sub


Private Sub menuajudaonline_Click()
   Copyright.Show 1
End Sub

Private Sub menulogoff_Click()
   Me.MousePointer = 11
   Unload Me
   Senha.Show 1
   Me.MousePointer = 0
End Sub

Private Sub menusair_Click()
   EncerrarPrograma
End Sub

Private Sub trmAgenda_Timer()
   VerificaAgenda
End Sub

Private Sub trmAlerta_Timer()
   DoEvents
   lblAlerta.Visible = Not lblAlerta.Visible
End Sub

Private Sub trmEstoque_Timer()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   sSQL = "SELECT quant_estoque, quant_min FROM produtos WHERE (quant_estoque < quant_min) ORDER BY codigo;"
   Set r = dbData.OpenRecordset(sSQL)
   
   If r.BOF Then
      StatusBar1.Panels(3).Text = ""
   Else
      trmEstoque2.Enabled = True
   End If
End Sub

Private Sub trmEstoque2_Timer()
   Static bAviso As Boolean
   StatusBar1.Panels(3).Text = IIf(bAviso, "", "ESTOQUE MÍNIMO")
   bAviso = Not bAviso
End Sub

Private Sub StatusBar1_PanelClick(ByVal Panel As MSComctlLib.Panel)
   Select Case Panel.Index
      Case 1
      Case 2
      Case 3
         'Consulta_Estoque_Minimo.Show 1
      Case 4
      Case 5
   End Select
End Sub
