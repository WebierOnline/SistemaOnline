VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSComm32.Ocx"
Begin VB.Form PDV 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   11160
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   15375
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "PDV.frx":0000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   Picture         =   "PDV.frx":0ECA
   ScaleHeight     =   11160
   ScaleWidth      =   15375
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picAguarde 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   1680
      Picture         =   "PDV.frx":FEAD
      ScaleHeight     =   1095
      ScaleWidth      =   2895
      TabIndex        =   159
      Top             =   3180
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.PictureBox frmSenha 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      ForeColor       =   &H80000008&
      Height          =   1455
      Left            =   11700
      ScaleHeight     =   1425
      ScaleWidth      =   2025
      TabIndex        =   96
      Top             =   1740
      Visible         =   0   'False
      Width           =   2055
      Begin VB.ComboBox cboUsuario 
         Height          =   315
         Left            =   120
         TabIndex        =   95
         Top             =   360
         Width           =   1815
      End
      Begin VB.TextBox txtNivelUsuario 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         TabIndex        =   111
         Top             =   60
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtCodUsuario 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1140
         TabIndex        =   109
         Top             =   60
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtSenha 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   120
         PasswordChar    =   "*"
         TabIndex        =   97
         Top             =   1020
         Width           =   1335
      End
      Begin ChamaleonBtn.chameleonButton cmdSenha 
         Height          =   315
         Left            =   1500
         TabIndex        =   98
         Top             =   1020
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   556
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
         BCOL            =   12632256
         BCOLO           =   12632256
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "PDV.frx":10EE5
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin MSMask.MaskEdBox mskCPF 
         Height          =   315
         Left            =   120
         TabIndex        =   120
         Top             =   360
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         MaxLength       =   14
         Mask            =   "###.###.###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Usuário"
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
         TabIndex        =   110
         Top             =   120
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Senha"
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
         TabIndex        =   99
         Top             =   780
         Width           =   555
      End
   End
   Begin VB.Frame frmAvancado 
      BackColor       =   &H00C0FFFF&
      Caption         =   "MENU AVANÇADO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6435
      Left            =   8520
      TabIndex        =   82
      Top             =   1680
      Visible         =   0   'False
      Width           =   3135
      Begin ChamaleonBtn.chameleonButton cmdAvanClientes 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   83
         Top             =   480
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Cadastro de Clientes"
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
         MICON           =   "PDV.frx":10F01
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanProdutos 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   84
         Top             =   840
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Cadastro de Produtos"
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
         MICON           =   "PDV.frx":10F1D
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanFinanceiro 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   85
         Top             =   1560
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Financeiro"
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
         MICON           =   "PDV.frx":10F39
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanPedReabrir 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   86
         Top             =   4320
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Consultar"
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
         MICON           =   "PDV.frx":10F55
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanNFCe 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   87
         Top             =   6000
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Consultar"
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
         MICON           =   "PDV.frx":10F71
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanVendaReiniciar 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   88
         Top             =   5040
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Reiniciar"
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
         MICON           =   "PDV.frx":10F8D
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanVendaPausar 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   91
         Top             =   4680
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Pausar"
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
         MICON           =   "PDV.frx":10FA9
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanVendaTransferir 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   92
         Top             =   5400
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Transferir"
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
         MICON           =   "PDV.frx":10FC5
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanSaidaProd 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   141
         Top             =   1200
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Saída de Produtos"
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
         MICON           =   "PDV.frx":10FE1
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanCarne 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   153
         Top             =   3360
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Carnê"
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
         MICON           =   "PDV.frx":10FFD
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanEtiquetas 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   154
         Top             =   3720
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Etiquetas"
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
         MICON           =   "PDV.frx":11019
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanRecibo 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   155
         Top             =   2640
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Recibo"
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
         MICON           =   "PDV.frx":11035
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAvanRecAvulso 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   156
         Top             =   3000
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Recibo Avulso"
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
         MICON           =   "PDV.frx":11051
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdLicenca 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   157
         Top             =   1920
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Licença"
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
         MICON           =   "PDV.frx":1106D
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label lblNfce2 
         AutoSize        =   -1  'True
         Caption         =   "!"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   1860
         TabIndex        =   143
         Top             =   4260
         Width           =   75
      End
      Begin VB.Label Label26 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "NFCe"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   94
         Top             =   5760
         Width           =   2685
      End
      Begin VB.Label Label25 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "IMPRESSÕES"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   93
         Top             =   2400
         Width           =   2685
      End
      Begin VB.Label Label24 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "VENDAS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   240
         TabIndex        =   90
         Top             =   4080
         Width           =   2685
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "GERAL"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   195
         Left            =   180
         TabIndex        =   89
         Top             =   240
         Width           =   2685
      End
   End
   Begin VB.Frame frmVendaFechamento 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9615
      Left            =   7020
      TabIndex        =   50
      Top             =   240
      Visible         =   0   'False
      Width           =   7515
      Begin VB.Frame frmFormaRapida 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Forma de Pagamentos:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3855
         Left            =   120
         TabIndex        =   164
         Top             =   2940
         Width           =   7275
         Begin VB.Frame frmRecebiveis 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Recebíveis "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1695
            Left            =   660
            TabIndex        =   169
            Top             =   2040
            Width           =   6075
            Begin VB.ComboBox cboformaPgto 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   2640
               TabIndex        =   25
               Top             =   480
               Width           =   2175
            End
            Begin VB.ComboBox cboFormaPgtoEntrada 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   2640
               TabIndex        =   27
               Top             =   840
               Width           =   2175
            End
            Begin VB.TextBox txtValorRest 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1560
               Locked          =   -1  'True
               TabIndex        =   24
               TabStop         =   0   'False
               Text            =   "0"
               Top             =   480
               Width           =   1035
            End
            Begin VB.TextBox txtEntrada 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1560
               TabIndex        =   26
               Text            =   "0"
               Top             =   840
               Width           =   1035
            End
            Begin VB.ComboBox cboformaPgtoTerceira 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   2640
               TabIndex        =   29
               Top             =   1200
               Width           =   2175
            End
            Begin VB.TextBox txtValorTerceira 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1560
               TabIndex        =   28
               Text            =   "0"
               Top             =   1200
               Width           =   1035
            End
            Begin VB.Label lblFormaParcelas 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Forma de Pgto:"
               Height          =   195
               Left            =   420
               TabIndex        =   174
               Top             =   240
               Width           =   1080
            End
            Begin VB.Label lblValorParc 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor:"
               Height          =   195
               Left            =   2160
               TabIndex        =   173
               Top             =   240
               Width           =   405
            End
            Begin VB.Label lblSegundoPGTO 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "TRANSFERÊNCIA:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   120
               TabIndex        =   172
               Top             =   510
               Width           =   1350
            End
            Begin VB.Label lblPrimeiroPGTO 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "TRANSFERÊNCIA:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   120
               TabIndex        =   171
               Top             =   870
               Width           =   1350
            End
            Begin VB.Label lblTerceiroPGTO 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "TRANSFERÊNCIA:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   120
               TabIndex        =   170
               Top             =   1230
               Width           =   1350
            End
         End
         Begin VB.Image imgDinheiroDesa 
            Height          =   825
            Left            =   840
            Picture         =   "PDV.frx":11089
            Stretch         =   -1  'True
            Top             =   230
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgPixDesa 
            Height          =   810
            Left            =   2830
            Picture         =   "PDV.frx":12B6C
            Stretch         =   -1  'True
            Top             =   230
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgDebitoDesa 
            Height          =   825
            Left            =   4830
            Picture         =   "PDV.frx":1445B
            Stretch         =   -1  'True
            Top             =   230
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgCreditoDesa 
            Height          =   810
            Left            =   840
            Picture         =   "PDV.frx":15EEF
            Stretch         =   -1  'True
            Top             =   1140
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgOutrosDesa 
            Height          =   825
            Left            =   4830
            Picture         =   "PDV.frx":179CC
            Stretch         =   -1  'True
            Top             =   1140
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgCredLojaDesa 
            Height          =   825
            Left            =   2830
            Picture         =   "PDV.frx":19528
            Stretch         =   -1  'True
            Top             =   1140
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgCredLojaSel 
            Height          =   825
            Left            =   2830
            Picture         =   "PDV.frx":1B170
            Stretch         =   -1  'True
            Top             =   1140
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgCredLoja 
            Height          =   825
            Left            =   2830
            Picture         =   "PDV.frx":1CB8E
            Top             =   1140
            Width           =   1650
         End
         Begin VB.Image imgOutrosSel 
            Height          =   825
            Left            =   4830
            Picture         =   "PDV.frx":1E4BB
            Stretch         =   -1  'True
            Top             =   1140
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgCreditoSel 
            Height          =   825
            Left            =   840
            Picture         =   "PDV.frx":1FEAF
            Stretch         =   -1  'True
            Top             =   1140
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgDebitoSel 
            Height          =   825
            Left            =   4830
            Picture         =   "PDV.frx":21828
            Stretch         =   -1  'True
            Top             =   230
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgPixSel 
            Height          =   825
            Left            =   2830
            Picture         =   "PDV.frx":23110
            Stretch         =   -1  'True
            Top             =   230
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgDinheiroSel 
            Height          =   825
            Left            =   840
            Picture         =   "PDV.frx":24A16
            Stretch         =   -1  'True
            Top             =   230
            Visible         =   0   'False
            Width           =   1620
         End
         Begin VB.Image imgOutros 
            Height          =   825
            Left            =   4830
            Picture         =   "PDV.frx":263D8
            Top             =   1140
            Width           =   1650
         End
         Begin VB.Image imgDinheiro 
            Height          =   825
            Left            =   840
            Picture         =   "PDV.frx":27CA6
            Top             =   230
            Width           =   1620
         End
         Begin VB.Image imgCredito 
            Height          =   825
            Left            =   840
            Picture         =   "PDV.frx":2957C
            Top             =   1140
            Width           =   1620
         End
         Begin VB.Image imgDebito 
            Height          =   825
            Left            =   4830
            Picture         =   "PDV.frx":2AE59
            Top             =   230
            Width           =   1635
         End
         Begin VB.Image imgPix 
            Height          =   825
            Left            =   2830
            Picture         =   "PDV.frx":2C672
            Top             =   230
            Width           =   1635
         End
      End
      Begin VB.CommandButton Command1 
         Caption         =   "X"
         Height          =   195
         Left            =   7320
         TabIndex        =   119
         Top             =   60
         Width           =   195
      End
      Begin VB.Frame Frame17 
         BackColor       =   &H00C0FFFF&
         Height          =   855
         Left            =   3960
         TabIndex        =   114
         Top             =   6780
         Width           =   3435
         Begin VB.TextBox txtRecebido 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   60
            TabIndex        =   23
            Top             =   420
            Width           =   1875
         End
         Begin VB.TextBox txtTroco 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   1980
            Locked          =   -1  'True
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   420
            Width           =   1335
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Troco:"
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
            Left            =   1980
            TabIndex        =   116
            Top             =   180
            Width           =   570
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Recebido:"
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
            TabIndex        =   115
            Top             =   180
            Width           =   885
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Forma Pagamento"
         Height          =   615
         Left            =   3360
         TabIndex        =   113
         Top             =   240
         Width           =   1695
         Begin VB.ComboBox cboTipoPgto 
            Height          =   315
            Left            =   60
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame Frame16 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Quant. de Forma de Pgto"
         Height          =   615
         Left            =   5100
         TabIndex        =   112
         Top             =   240
         Width           =   2295
         Begin VB.ComboBox cboQuantForma 
            Height          =   315
            Left            =   60
            TabIndex        =   15
            Top             =   240
            Width           =   2175
         End
      End
      Begin VB.Timer tmrDebito 
         Enabled         =   0   'False
         Interval        =   150
         Left            =   60
         Top             =   9180
      End
      Begin VB.Frame Frame12 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Usuário"
         Height          =   615
         Left            =   120
         TabIndex        =   67
         Top             =   240
         Width           =   3195
         Begin VB.TextBox txtFuncAP 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   840
            Locked          =   -1  'True
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   240
            Width           =   2235
         End
         Begin VB.TextBox txtCodFuncAP 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   120
            TabIndex        =   13
            Top             =   240
            Width           =   675
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00C0FFFF&
         Height          =   1455
         Left            =   120
         TabIndex        =   58
         Top             =   7620
         Width           =   7275
         Begin ChamaleonBtn.chameleonButton cmdCal1 
            Height          =   315
            Left            =   3780
            TabIndex        =   36
            TabStop         =   0   'False
            Tag             =   "Calendario"
            Top             =   1020
            Width           =   315
            _ExtentX        =   556
            _ExtentY        =   556
            BTYPE           =   8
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
            BCOL            =   15790320
            BCOLO           =   15790320
            FCOL            =   0
            FCOLO           =   0
            MCOL            =   12632256
            MPTR            =   1
            MICON           =   "PDV.frx":2DE5E
            PICN            =   "PDV.frx":2DE7A
            PICH            =   "PDV.frx":301CD
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.ComboBox cboCliente 
            Height          =   315
            Left            =   120
            TabIndex        =   31
            Top             =   420
            Width           =   7035
         End
         Begin VB.TextBox txtValorParc 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1620
            Locked          =   -1  'True
            TabIndex        =   34
            Text            =   "0"
            Top             =   1020
            Width           =   1155
         End
         Begin VB.ComboBox cboQuantParc 
            Height          =   315
            Left            =   120
            TabIndex        =   32
            Text            =   "1"
            Top             =   1020
            Width           =   735
         End
         Begin VB.TextBox txtCodCliente 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   6360
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   120
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.ComboBox cboPrazo 
            Height          =   315
            Left            =   900
            TabIndex        =   33
            Text            =   "30"
            Top             =   1020
            Width           =   675
         End
         Begin MSMask.MaskEdBox mskInicio 
            Height          =   315
            Left            =   2820
            TabIndex        =   35
            Top             =   1020
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskTermino 
            Height          =   315
            Left            =   4080
            TabIndex        =   37
            Top             =   1020
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin VB.Label lblTermino 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Termino:"
            Height          =   195
            Left            =   4080
            TabIndex        =   66
            Top             =   780
            Width           =   615
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Parc.:"
            Height          =   195
            Left            =   1620
            TabIndex        =   65
            Top             =   780
            Width           =   825
         End
         Begin VB.Label lblQtdeParc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Quant:"
            Height          =   195
            Left            =   120
            TabIndex        =   64
            Top             =   780
            Width           =   480
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cliente"
            Height          =   195
            Left            =   120
            TabIndex        =   62
            Top             =   180
            Width           =   480
         End
         Begin VB.Label lblQuantParc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Prazo:"
            Height          =   195
            Left            =   900
            TabIndex        =   61
            Top             =   780
            Width           =   450
         End
         Begin VB.Label lblInicio 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Inicio:"
            Height          =   195
            Left            =   2820
            TabIndex        =   60
            Top             =   780
            Width           =   420
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00C0FFFF&
         Height          =   2115
         Left            =   3960
         TabIndex        =   53
         Top             =   840
         Width           =   3435
         Begin VB.TextBox txtFrete 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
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
            Left            =   2520
            TabIndex        =   22
            ToolTipText     =   "Pressiona a tecla ""ENTER"" para desconto em dinheiro."
            Top             =   1320
            Width           =   855
         End
         Begin VB.TextBox txtAcresc 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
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
            Left            =   2520
            TabIndex        =   21
            ToolTipText     =   "Pressiona a tecla ""ENTER"" para desconto em dinheiro."
            Top             =   960
            Width           =   855
         End
         Begin VB.TextBox txtAcrescDinheiro 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFC0&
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
            Left            =   60
            TabIndex        =   41
            Top             =   480
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.TextBox txtDescDinheiro 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFC0&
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
            Left            =   60
            TabIndex        =   39
            Top             =   120
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.TextBox txtDescItens 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFC0FF&
            Height          =   315
            Left            =   120
            TabIndex        =   122
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.TextBox txtSubTotal 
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
            Left            =   1860
            Locked          =   -1  'True
            TabIndex        =   40
            TabStop         =   0   'False
            Text            =   "0,00"
            Top             =   240
            Width           =   1515
         End
         Begin VB.TextBox txtDesc 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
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
            Left            =   2520
            TabIndex        =   18
            ToolTipText     =   "Pressiona a tecla ""ENTER"" para desconto em dinheiro."
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox txtTotalDesc 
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
            Left            =   1920
            Locked          =   -1  'True
            TabIndex        =   44
            TabStop         =   0   'False
            Text            =   "0,00"
            Top             =   1680
            Width           =   1455
         End
         Begin VB.PictureBox Picture3 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   0  'None
            Height          =   210
            Left            =   1620
            ScaleHeight     =   210
            ScaleWidth      =   915
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   660
            Width           =   915
            Begin VB.OptionButton optDescPorc 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0FFFF&
               Caption         =   "%"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   210
               Left            =   480
               TabIndex        =   17
               TabStop         =   0   'False
               Top             =   0
               Value           =   -1  'True
               Width           =   435
            End
            Begin VB.OptionButton optDescRS 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0FFFF&
               Caption         =   "R$"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   225
               Left            =   0
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   0
               Width           =   495
            End
         End
         Begin VB.PictureBox Picture4 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   0  'None
            Height          =   210
            Left            =   1620
            ScaleHeight     =   210
            ScaleWidth      =   1035
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   1020
            Width           =   1035
            Begin VB.OptionButton optAscrescPorc 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0FFFF&
               Caption         =   "%"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   225
               Left            =   480
               TabIndex        =   20
               TabStop         =   0   'False
               Top             =   0
               Value           =   -1  'True
               Width           =   435
            End
            Begin VB.OptionButton optAscrescRS 
               Appearance      =   0  'Flat
               BackColor       =   &H00C0FFFF&
               Caption         =   "R$"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   225
               Left            =   0
               TabIndex        =   19
               TabStop         =   0   'False
               Top             =   0
               Width           =   495
            End
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Entrega:"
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
            Left            =   1740
            TabIndex        =   160
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Desc."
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
            Left            =   1080
            TabIndex        =   57
            Top             =   660
            Width           =   510
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Acresc."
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
            Left            =   960
            TabIndex        =   70
            Top             =   1020
            Width           =   660
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total:"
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
            TabIndex        =   56
            Top             =   1740
            Width           =   510
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SubTotal:"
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
            Left            =   960
            TabIndex        =   55
            Top             =   300
            Width           =   840
         End
      End
      Begin ChamaleonBtn.chameleonButton cmdFinalizar 
         Height          =   315
         Left            =   5520
         TabIndex        =   38
         Top             =   9180
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Finalizar"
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
         MICON           =   "PDV.frx":32520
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
         Height          =   315
         Left            =   6480
         TabIndex        =   42
         Top             =   9180
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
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
         BCOL            =   12632256
         BCOLO           =   12632256
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "PDV.frx":3253C
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpOrcamentoCompleto 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   120
         TabIndex        =   117
         Top             =   900
         Visible         =   0   'False
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Completa"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         MICON           =   "PDV.frx":32558
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Use F9 + ENTER para fechar rapidamente uma venda no PIX. "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   450
         Left            =   180
         TabIndex        =   166
         Top             =   1440
         Width           =   2655
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dica:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   180
         TabIndex        =   165
         Top             =   1260
         Width           =   375
      End
      Begin VB.Label lblInfoDebito 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "POR FAVOR, ENCAMINHE O CLIENTE PARA GERÊNCIA"
         Height          =   195
         Left            =   120
         TabIndex        =   76
         Top             =   9240
         Visible         =   0   'False
         Width           =   4215
      End
   End
   Begin VB.Frame frmCashBack 
      BackColor       =   &H00C0FFFF&
      Caption         =   "CashBack"
      Height          =   4275
      Left            =   360
      TabIndex        =   161
      Top             =   1620
      Visible         =   0   'False
      Width           =   5355
      Begin MSComctlLib.ListView lstCashBack 
         Height          =   3555
         Left            =   120
         TabIndex        =   162
         Top             =   240
         Visible         =   0   'False
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   6271
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   0
         NumItems        =   0
      End
      Begin ChamaleonBtn.chameleonButton cmdUsarEscolhidos 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   1500
         TabIndex        =   163
         Top             =   3840
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Usar Marcados"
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
         MICON           =   "PDV.frx":32574
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdMarcarTodos 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   120
         TabIndex        =   80
         Top             =   3840
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Marcar Todos"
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
         MICON           =   "PDV.frx":32590
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCancelarCashback 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   3780
         TabIndex        =   158
         Top             =   3840
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Fechar"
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
         MICON           =   "PDV.frx":325AC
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
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   5000
      Left            =   1080
      Top             =   10200
   End
   Begin VB.Frame frmCaixaFechado 
      BackColor       =   &H00C0C0FF&
      Caption         =   "AVISO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   6780
      TabIndex        =   147
      Top             =   3840
      Visible         =   0   'False
      Width           =   7755
      Begin ChamaleonBtn.chameleonButton cmdOrcamento 
         CausesValidation=   0   'False
         Height          =   495
         Left            =   4080
         TabIndex        =   148
         Top             =   960
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   873
         BTYPE           =   3
         TX              =   "2 - ORÇAMENTO"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         MICON           =   "PDV.frx":325C8
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAbrirCaixa 
         CausesValidation=   0   'False
         Height          =   495
         Left            =   1500
         TabIndex        =   149
         Top             =   960
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   873
         BTYPE           =   3
         TX              =   "1 - ABRIR O CAIXA"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         MICON           =   "PDV.frx":325E4
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SEU CAIXA ENCONTRA-SE FECHADO!"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1140
         TabIndex        =   150
         Top             =   360
         Width           =   5760
      End
   End
   Begin VB.Frame frmTipoVenda 
      Caption         =   "Tipo de Venda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1875
      Left            =   6480
      TabIndex        =   100
      Top             =   3780
      Width           =   8295
      Begin VB.Frame Frame15 
         Caption         =   "ATACADO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1275
         Left            =   4200
         TabIndex        =   104
         Top             =   360
         Width           =   3915
         Begin ChamaleonBtn.chameleonButton cmdAV 
            CausesValidation=   0   'False
            Height          =   495
            Left            =   180
            TabIndex        =   105
            Top             =   480
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   873
            BTYPE           =   3
            TX              =   "3 - À VISTA"
            ENAB            =   -1  'True
            BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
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
            MICON           =   "PDV.frx":32600
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdAP 
            CausesValidation=   0   'False
            Height          =   495
            Left            =   2040
            TabIndex        =   106
            Top             =   480
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   873
            BTYPE           =   3
            TX              =   "4 - CRÉDITO"
            ENAB            =   -1  'True
            BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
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
            MICON           =   "PDV.frx":3261C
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
      Begin VB.Frame Frame14 
         Caption         =   "VAREJO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1275
         Left            =   180
         TabIndex        =   101
         Top             =   360
         Width           =   3915
         Begin ChamaleonBtn.chameleonButton cmdVV 
            CausesValidation=   0   'False
            Height          =   495
            Left            =   180
            TabIndex        =   102
            Top             =   480
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   873
            BTYPE           =   3
            TX              =   "1 - À VISTA"
            ENAB            =   -1  'True
            BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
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
            MICON           =   "PDV.frx":32638
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdVP 
            CausesValidation=   0   'False
            Height          =   495
            Left            =   2040
            TabIndex        =   103
            Top             =   480
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   873
            BTYPE           =   3
            TX              =   "2 - À PRAZO"
            ENAB            =   -1  'True
            BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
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
            MICON           =   "PDV.frx":32654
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
   End
   Begin VB.Frame frmProdutoNaoCadastrado 
      BackColor       =   &H00C0C0FF&
      Caption         =   "AVISO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   6780
      TabIndex        =   130
      Top             =   3840
      Visible         =   0   'False
      Width           =   7755
      Begin ChamaleonBtn.chameleonButton cmdCadastarProduto 
         CausesValidation=   0   'False
         Height          =   495
         Left            =   2640
         TabIndex        =   131
         Top             =   960
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   873
         BTYPE           =   3
         TX              =   "F2 - CADASTRO RÁPIDO"
         ENAB            =   0   'False
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         MICON           =   "PDV.frx":32670
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdUsarCadastrado 
         CausesValidation=   0   'False
         Height          =   495
         Left            =   240
         TabIndex        =   133
         Top             =   960
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   873
         BTYPE           =   3
         TX              =   "F1 - USAR PRODUTO AVULSO"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         MICON           =   "PDV.frx":3268C
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdNaoCadastrar 
         CausesValidation=   0   'False
         Height          =   495
         Left            =   5160
         TabIndex        =   134
         Top             =   960
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   873
         BTYPE           =   3
         TX              =   "F3 - NÃO CADASTRAR"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         MICON           =   "PDV.frx":326A8
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PRODUTO NÃO CADASTRADO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1440
         TabIndex        =   132
         Top             =   360
         Width           =   4620
      End
   End
   Begin VB.Frame frmProdutoAvulso 
      BackColor       =   &H00C0C0FF&
      Caption         =   "PRODUTO AVULSO"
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
      Left            =   8760
      TabIndex        =   135
      Top             =   4140
      Visible         =   0   'False
      Width           =   4395
      Begin VB.TextBox txtDescProdAvulso 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   180
         Locked          =   -1  'True
         TabIndex        =   139
         Text            =   "PRODUTO AVULSO"
         Top             =   600
         Width           =   2295
      End
      Begin VB.TextBox txtValorProdAvulso 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         TabIndex        =   137
         Top             =   600
         Width           =   1215
      End
      Begin ChamaleonBtn.chameleonButton cmdOKProdAvulso 
         CausesValidation=   0   'False
         Height          =   315
         Left            =   3780
         TabIndex        =   138
         Top             =   600
         Width           =   435
         _ExtentX        =   767
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "OK"
         ENAB            =   -1  'True
         BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         MICON           =   "PDV.frx":326C4
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor"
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
         Left            =   2520
         TabIndex        =   140
         Top             =   360
         Width           =   450
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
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
         TabIndex        =   136
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   120
      TabIndex        =   152
      Top             =   7800
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Timer TimerInternet 
      Interval        =   15000
      Left            =   120
      Top             =   10200
   End
   Begin VB.Timer tmrNfcePisca 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   2040
      Top             =   10200
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   120
      TabIndex        =   151
      Top             =   7320
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtQuant 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2940
      MaxLength       =   6
      TabIndex        =   1
      Top             =   8880
      Width           =   2835
   End
   Begin VB.Frame frmProduto 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Informação do Produto"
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
      Height          =   1155
      Left            =   540
      TabIndex        =   123
      Top             =   3780
      Visible         =   0   'False
      Width           =   5115
      Begin VB.TextBox txtInfVenda 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2640
         TabIndex        =   128
         Top             =   720
         Width           =   795
      End
      Begin VB.TextBox txtInfMargem 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         TabIndex        =   127
         Top             =   720
         Width           =   795
      End
      Begin VB.TextBox txtInfCusto 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   960
         TabIndex        =   126
         Top             =   720
         Width           =   795
      End
      Begin VB.TextBox txtInfQuant 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   125
         Top             =   720
         Width           =   795
      End
      Begin VB.TextBox txtInfDesc 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   120
         TabIndex        =   124
         Top             =   360
         Width           =   4875
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "x"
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
         Left            =   4920
         TabIndex        =   129
         Top             =   120
         Width           =   105
      End
   End
   Begin VB.TextBox txtNivel 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   10740
      TabIndex        =   121
      Top             =   8940
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.TextBox txtHoraCompra 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8760
      TabIndex        =   118
      Top             =   9840
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.TextBox txtDataCompra 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8760
      TabIndex        =   108
      Top             =   9540
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.CommandButton cmdMinimizar 
      Caption         =   "-"
      CausesValidation=   0   'False
      Height          =   255
      Left            =   14760
      TabIndex        =   78
      Top             =   0
      Width           =   255
   End
   Begin MSComctlLib.ListView lstBusca 
      Height          =   2895
      Left            =   360
      TabIndex        =   75
      Top             =   6720
      Visible         =   0   'False
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   5106
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   0
      NumItems        =   0
   End
   Begin VB.Frame frmMaquina 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Maquina"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   5940
      TabIndex        =   71
      Top             =   10140
      Visible         =   0   'False
      Width           =   2595
      Begin VB.ComboBox cboMaquina 
         Height          =   315
         Left            =   120
         TabIndex        =   72
         Top             =   240
         Width           =   1815
      End
      Begin ChamaleonBtn.chameleonButton cmdMaqOK 
         Height          =   315
         Left            =   1980
         TabIndex        =   73
         Top             =   240
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   556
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
         BCOL            =   12632256
         BCOLO           =   12632256
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "PDV.frx":326E0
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
   Begin VB.TextBox txtCodFunc 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   10740
      TabIndex        =   68
      Top             =   8640
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtCodBarraPeso 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   8760
      TabIndex        =   52
      Top             =   10140
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.TextBox txtCodItem 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   11160
      TabIndex        =   51
      Top             =   900
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.TextBox txtUnidMed 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8820
      TabIndex        =   49
      Top             =   900
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtCodPedido 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   13020
      Locked          =   -1  'True
      TabIndex        =   48
      TabStop         =   0   'False
      ToolTipText     =   "Código da Venda"
      Top             =   480
      Width           =   1875
   End
   Begin VB.TextBox txtCodProduto 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9960
      TabIndex        =   47
      Top             =   900
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "x"
      CausesValidation=   0   'False
      Height          =   255
      Left            =   15060
      TabIndex        =   9
      Top             =   0
      Width           =   255
   End
   Begin VB.TextBox txtTotalGeral 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   675
      Left            =   12000
      Locked          =   -1  'True
      TabIndex        =   46
      Top             =   8820
      Width           =   3015
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2940
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   10080
      Width           =   2835
   End
   Begin VB.TextBox txtValor 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2940
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   7680
      Width           =   2835
   End
   Begin ChamaleonBtn.chameleonButton cmdFinalizarAvista 
      CausesValidation=   0   'False
      Height          =   435
      Left            =   6060
      TabIndex        =   5
      Top             =   7940
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   767
      BTYPE           =   3
      TX              =   "Venda à Vista  [F10]"
      ENAB            =   -1  'True
      BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
      MICON           =   "PDV.frx":326FC
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdRemover 
      CausesValidation=   0   'False
      Height          =   435
      Left            =   12360
      TabIndex        =   10
      Top             =   7940
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   767
      BTYPE           =   3
      TX              =   "Remover Item"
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
      MICON           =   "PDV.frx":32718
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdFinalizarPrazo 
      CausesValidation=   0   'False
      Height          =   435
      Left            =   7740
      TabIndex        =   6
      Top             =   7940
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   767
      BTYPE           =   3
      TX              =   "Venda à Prazo [F12]"
      ENAB            =   -1  'True
      BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
      MICON           =   "PDV.frx":32734
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdAlterar 
      Height          =   315
      Left            =   9240
      TabIndex        =   63
      Top             =   9000
      Visible         =   0   'False
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   556
      BTYPE           =   3
      TX              =   "Finalizar"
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
      MICON           =   "PDV.frx":32750
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdOrçamento 
      CausesValidation=   0   'False
      Height          =   435
      Left            =   9420
      TabIndex        =   7
      Top             =   7940
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   767
      BTYPE           =   3
      TX              =   "Orçamento"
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
      MICON           =   "PDV.frx":3276C
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdAvancado 
      CausesValidation=   0   'False
      Height          =   435
      Left            =   13560
      TabIndex        =   11
      Top             =   7940
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   767
      BTYPE           =   3
      TX              =   "Avançado"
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
      MICON           =   "PDV.frx":32788
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin VB.TextBox txtCodBarra 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   360
      TabIndex        =   0
      Top             =   6480
      Width           =   5415
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   107
      Top             =   10890
      Width           =   15375
      _ExtentX        =   27120
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   9
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   8766
            MinWidth        =   1411
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2822
            MinWidth        =   2822
            Object.ToolTipText     =   "Usuário logado no PDV"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2364
            MinWidth        =   2364
            Object.ToolTipText     =   "Caixa atual"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   1765
            MinWidth        =   1765
            Object.ToolTipText     =   "Maquina atual"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            Object.ToolTipText     =   "Cód. do caixa atual"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2824
            MinWidth        =   2824
            Object.ToolTipText     =   "Conexão com o banco de dados"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2822
            MinWidth        =   2822
            Object.ToolTipText     =   "Conexão com a internet desta máquina"
         EndProperty
         BeginProperty Panel8 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Object.Width           =   2293
            MinWidth        =   2293
            TextSave        =   "17/11/2026"
            Object.ToolTipText     =   "Data atual"
         EndProperty
         BeginProperty Panel9 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1411
            MinWidth        =   1411
            TextSave        =   "10:45"
            Object.ToolTipText     =   "Hora atual"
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
   Begin ChamaleonBtn.chameleonButton cmdCancelarPedido 
      CausesValidation=   0   'False
      Height          =   435
      Left            =   11100
      TabIndex        =   8
      Top             =   7940
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   767
      BTYPE           =   3
      TX              =   "Cancelar"
      ENAB            =   -1  'True
      BeginProperty FONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
      MICON           =   "PDV.frx":327A4
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdInfProduto 
      CausesValidation=   0   'False
      Height          =   435
      Left            =   14700
      TabIndex        =   12
      Top             =   7940
      Width           =   315
      _ExtentX        =   556
      _ExtentY        =   767
      BTYPE           =   3
      TX              =   "..."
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
      MICON           =   "PDV.frx":327C0
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin MSCommLib.MSComm MSComm1 
      Left            =   240
      Top             =   9240
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
      InBufferSize    =   2024
      NullDiscard     =   -1  'True
      RThreshold      =   1
      RTSEnable       =   -1  'True
      EOFEnable       =   -1  'True
   End
   Begin MSFlexGridLib.MSFlexGrid Grid 
      CausesValidation=   0   'False
      Height          =   6255
      Left            =   6120
      TabIndex        =   4
      Top             =   1620
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   11033
      _Version        =   393216
      BackColorBkg    =   16777215
      SelectionMode   =   1
      BorderStyle     =   0
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Use F12 para vendas À Prazo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   210
      Left            =   6180
      TabIndex        =   167
      Top             =   9900
      Width           =   2655
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dica:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   6180
      TabIndex        =   168
      Top             =   9540
      Width           =   375
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Use F10 para vendas À Vista"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   210
      Left            =   6180
      TabIndex        =   176
      Top             =   9720
      Width           =   2655
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblCert 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "Certificado digital vencido!"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   210
      Left            =   9780
      TabIndex        =   175
      Top             =   10620
      Visible         =   0   'False
      Width           =   2205
   End
   Begin VB.Image imgCert 
      Height          =   375
      Left            =   9360
      Picture         =   "PDV.frx":327DC
      Stretch         =   -1  'True
      Top             =   10440
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Image imgNfce1 
      Height          =   375
      Left            =   12480
      Picture         =   "PDV.frx":33064
      Stretch         =   -1  'True
      Top             =   10440
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label lblAlerta 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   ".::ALERTAS::."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   13605
      TabIndex        =   146
      Top             =   9660
      Width           =   990
   End
   Begin VB.Label lblRotuloAberto 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Caixa Atual Aberto:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   12780
      TabIndex        =   145
      Top             =   9900
      Width           =   1410
   End
   Begin VB.Label lblDataAberturaCaixa 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "00/00/0000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   210
      Left            =   14445
      TabIndex        =   144
      Top             =   9900
      Width           =   810
   End
   Begin VB.Label lblNfce1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "Existe NFCe não Transmitida!"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   210
      Left            =   12900
      TabIndex        =   142
      Top             =   10620
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Label lblQuantTipo 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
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
      Height          =   255
      Left            =   13260
      TabIndex        =   81
      Top             =   9660
      Width           =   1755
   End
   Begin VB.Label lblTipoPedido 
      Height          =   315
      Left            =   10800
      TabIndex        =   79
      Top             =   9600
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Label lblInfoBusca 
      BackStyle       =   0  'Transparent
      Caption         =   "PESQUISANDO PRODUTOS. AGUARDE..."
      Height          =   375
      Left            =   360
      TabIndex        =   77
      Top             =   5640
      Visible         =   0   'False
      Width           =   5415
   End
   Begin VB.Label lblEstornar 
      Height          =   315
      Left            =   10800
      TabIndex        =   74
      Top             =   9960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Image imLogoCupom 
      Height          =   1125
      Left            =   -60
      Picture         =   "PDV.frx":338EC
      Top             =   9540
      Visible         =   0   'False
      Width           =   2850
   End
   Begin VB.Label lblDesc 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   855
      Left            =   420
      TabIndex        =   45
      Top             =   360
      Width           =   12375
   End
   Begin VB.Menu mnuMenu 
      Caption         =   "Menu"
      Visible         =   0   'False
      Begin VB.Menu mnuVendas 
         Caption         =   "Vendas"
         Begin VB.Menu mnuPausar 
            Caption         =   "Pausar"
         End
         Begin VB.Menu mnuReiniciar 
            Caption         =   "Reiniciar"
         End
         Begin VB.Menu mnuTransferir 
            Caption         =   "Transferir"
         End
      End
   End
End
Attribute VB_Name = "PDV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private moCombo As New cComboHelper
Private Declare Function SendMessageForma Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Const CB_SHOWDROPDOWN_F = &H14F
Private vCertVencido As Boolean       'True = certificado digital desta maquina vencido ou nao encontrado (verificado depois do login / a cada venda): o PDV nao emite NFCe
Private vPerguntarImpressoraDepois As Boolean   'venda com Pix dinamico: a pergunta "Impressora Pronta?" (define se gera a NFCe) so e feita depois do QR Code
Private vSlotForma As Integer          'forma rapida: 1 = 1a forma (cboFormaPgtoEntrada), 2 = forma unica ou 2a forma (cboformaPgto)
Private vFormaRapida2Ant As Boolean    'forma rapida: estava com 2 formas na ultima atualizacao (para voltar ao slot 1 quando passa a ter 2)
Private vOutros1 As Boolean      'OUTROS marcado: 1a forma (cboFormaPgtoEntrada) / 2a (cboformaPgto) / 3a (reservado)
Private vOutros2 As Boolean
Private vOutros3 As Boolean
Private vAguardandoEnvioNFCeAuto As Boolean   'internet voltou, esperando a venda atual (se houver) terminar pra disparar o envio automatico
Dim varValorRealDesc As Currency    'impressão do valor do desconto em dinheiro na impressão do pedido
Dim varValorRealAcresc As Currency  'impressão do valor do acrescimo em dinheiro na impressão do pedido
Dim varValorRealFrete As Currency   'valor do frete em dinheiro gravado no pedido/NFCe

Public lNovoCod As Long     'usado em varias partes do sistema para autonumeração
Dim vUsandoCashBack As Boolean  'usando no cashback para não limitar desconto no caso de cashback
Dim var_Venda As Currency   'usado na função adicionar produtos
Dim var_Quant As Double     'usado na função adicionar produtos
Dim var_Data As Date        'usado na função adicionar produtos
Dim vQtde As Double         'usado na função adicionar produtos
Dim var_Custo As Currency   'usado na função adicionar produtos

Dim NumCopias As Integer            'usada para saber o numero de copias para imprimir
Dim ii As Integer                   'usada para saber o numero de copias para imprimir
Dim varTipoImpressaoAV As String    'tipo de impressão da venda avista (cupom ou folha)

Dim LOG_NovoCod As Long
Dim vDataFlexivel As Boolean
Public vQuantItensVenda As Integer  'quantidade de registros na venda
Public vDescItensVenda As Currency  'valor de desconto para cada item

Dim vFabBalanca As String    'balança
Dim Retorno As Long          'balança
Dim peso As String * 5      'balança

Dim NFCe_OK As Boolean   'verificar se os dados estao ok para emitir NFCe
Dim PararFechamentoVenda As Boolean
Dim vBotaoOrcamento As Boolean
Dim vBotaoOrcAtivo As Boolean

Dim CAIXA_FECHADO As Boolean    'caixa
Dim vLoginConcluido As Boolean          'True depois do login do PDV - o aviso de caixa antigo so aparece depois dele
Dim vDataAberturaCaixa As Date          'data de abertura do caixa aberto desta maquina (0 = nenhum)
Dim vCaixaReaberto As Boolean            'caixa aberto foi reaberto pelo Fluxo_Caixa (caixa_dia.REABERTO) - nao e tratado como caixa antigo
Dim vAvisoCaixaAntigoMostrado As Boolean   'a mensagem completa aparece uma vez por execucao
Dim vAvisoRelogioMostrado As Boolean   'o aviso de relogio errado aparece uma vez por abertura
Private Const HORA_LIMITE_CAIXA_ANTIGO = 6   'caixa aberto de ontem so e "antigo" a partir das 6h de hoje (bares/distribuidoras viram a madrugada)
Dim varCodCaixa As Long         'caixa
Dim vBloqueadoPorFalhaConexao As Boolean    'controla se os botoes de aãço foram desabilitados por queda de conexao (Verificar_Caixa)

Dim Msg_Prop As String
Dim VERIFICAR_QUANTIDADE As Boolean
Dim EXISTENCIA_PRODUTO As Boolean
Dim Passou_Limite As Boolean
Dim Cliente_Debito As Boolean
'Dim varLiberarVendaDevedor As Boolean
Dim vValorRececido As Currency
Dim vValorTroco As Currency

Dim strRecebe As String 'Pegar peso balança
Dim vUsarBalanca As String 'confirmar se tem balança no pc
Dim PesoF4 As Boolean

'Dim Liberar As Boolean  'desabilitei pq nao entendi a necessidade

Dim varQuantParc As String  'usado na criação das parcelas
Dim varValorParc As String  'usado na criação das parcelas
Dim i As Integer            'usado na criação das parcelas

Dim totalRegistros As Long

'TABELA CONFIGURAÇÃO - VARIAVEIS
Public TipoValorVenda As String
Public varTipoValorVenda As String
Public varSegurancaAvancada As String
Public vDeclararRecebedor As String
Public vLimitarCompra As String

Public vCashbackAV As String            'cashback A vista SIM/NÃO
Public vCashbackAP As String            'cashback A prazo SIM/NÃO
Public vCashbackValorAV As String       'cashback Valor vista SIM/NÃO
Public vCashbackValorAP As String       'cashback Valor Prazo SIM/NÃO
Public vCashbackLimite As String        'cashback Limite
Public vCashbackCodigosUsados As String  'CODIGOs de Pedidos_Cashback marcados no frmCashBack (vazio = usar todos)
Public vCashbackClienteAtual As String   'ultimo txtCodCliente visto - pra so resetar cashback em troca REAL de cliente

Public tipoEmpresa As Integer
Public bFechAV As Boolean       'impressão avista
Public iCopiasAV As Integer     'impressão avista
Public bEntregaAV As Boolean    'impressão avista
Public vImprimirVendaAV As Boolean       'impressão avista
Public vConfImprimirVendaAV As Boolean   'impressão avista
Public vTipoImpressaoVendaAV As Integer       'impressão avista
Public bFechAP As Boolean       'impressão aprazo
Public iCopiasAP As Integer     'impressão aprazo
Public bEntregaAP As Boolean    'impressão aprazo
Public vImprimirVendaAP As Boolean       'impressão aprazo
Public vConfImprimirVendaAP As Boolean   'impressão aprazo
Public vTipoImpressaoVendaAP As Integer       'impressão aprazo
Public bFechORC As Boolean      'impressão orçamento
Public iCopiasORC As Integer    'impressão orçamento
Public bEntregaORC As Boolean   'impressão orçamento
Public bImprORC As Boolean      'impressão orçamento
Public bConfImprORC As Boolean  'impressão orçamento
Public iImprORC As Integer      'impressão orçamento
Public vPortaBalanca As String
Public vNFCeImprimir As String  'Perguntar se deseja imprimir a NFCe
Public vNFCeConfImp As String   'Confirmar a impressão de NFCe
Public vNFCeConfCPF As String   'Confirmar a inclussão do cpf na NFCe
Public vNFCeConfPrazo As String   'Confirmar se vai emitir NFCe nas vendas a prazo
Public vNFCeCombinarImp As String   'Combinar Impressão de Pedido com NFCe
Public vTipoParcelaImpressao As Integer   'se será parcelas resumidas ou detalhada no cabeçalho da impressão

Public varConfCartaoCredito As Integer      'ver se tem acrescimento venda cartao credito
Public varConfCartaodebito As Integer       'ver se tem acrescimento venda cartao debito
Public varLoginFunc As Integer              'ver o tipo de identificação de funcionario 1=login 2=codigo

Dim varTipoPgto As String       'venda a prazo e orçamento
Dim varTipoCartao As String     'venda a prazo e orçamento

'arquivo .ini
Public cCfg As ConfigItem
Public oIni As ini
Public var_Caixa As String
Public var_Maquina As String
'Public var_ImpTermica As String
'Public var_ImpNFCe As String
Public vConfImprimeNFCeLocal As String
Public bIdentMaq As Boolean
'Public varLoginFunc As String
Public varTipoEtiqueta As String
Public varTipoLogin As String

'desconto
Public vTipoDesc As String
Public vLimitarDesc As String
Public vDescCartaoDebito As String
Public vDescCartaoCredito As String
Public vLiberacaoGerente As String
Public vValorDescFixoAV As String
Public vValorDescFixoAP As String
Public vValorDescGradualAV1 As String
Public vValorDescGradualAP1 As String
Public vValorDescGradualAV2 As String
Public vValorDescGradualAP2 As String
Public vValorDescGradualAV3 As String
Public vValorDescGradualAP3 As String
Public vMargemDescGradual1 As String
Public vMargemDescGradual2 As String
Public vMargemDescGradual3 As String

Dim varNomeBotao As String              'variavel usando para saber qual botao acionou a senha
Dim vCodUsuario As Long             'variavel para saber o que pode liberar para o usuario

'buscar o produto na hora de Venda
Public varUnidMed As String
Public varCodBarra As String
Public varCodProdMed As String
Dim varPeso As String

'venda por caixa fechada (Produtos.EANCaixa / Fracionamento)
Dim mVendaCaixa As Boolean      'True quando o codigo lido e o EAN da caixa
Dim mFatorCaixa As Double       'unidades por caixa (Produtos.Fracionamento)
Dim mColValorCX As Integer     '0 = nao verificado, 1 = Produtos_Precos.VALOR_CX existe, 2 = nao existe
Dim mColCaixa As Integer        '0 = nao verificado, 1 = pedidos_itens.VendaCaixa existe, 2 = nao existe

Dim vEtapa As Integer           'desconto gradual
Dim sSQL As String
Dim r As ADODB.Recordset
Dim sSQL2 As String
Dim r2 As ADODB.Recordset
Dim rCliente As ADODB.Recordset
Dim rNFCe As ADODB.Recordset
Dim rNFCeItens As ADODB.Recordset

'abrir o link para pagamento via aplicativo
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
    (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, _
    ByVal lpParameters As String, ByVal lpDirectory As String, _
    ByVal nShowCmd As Long) As Long

Private Const SW_SHOWNORMAL = 1

'usado pelo lblConexaoInternet - verifica conexao com a internet da maquina (nao tem relacao com o banco de dados)
Private Declare Function InternetGetConnectedState Lib "wininet.dll" (ByRef lpdwFlags As Long, ByVal dwReserved As Long) As Long

Private Function TemConexaoInternet() As Boolean
Dim vFlags As Long
TemConexaoInternet = (InternetGetConnectedState(vFlags, 0) <> 0)
End Function

Private Sub AtualizarLabelConexaoInternet()
If TemConexaoInternet() Then
    StatusBar1.Panels(7).Text = "CONECTADO"
Else
    StatusBar1.Panels(7).Text = "DESCONECTADO"
End If
End Sub



Private Function VendaEmAndamentoComProdutos() As Boolean
VendaEmAndamentoComProdutos = (Val(txtCodPedido.Text) > 0 And Grid.Rows > 1)
End Function

Private Sub EnviarNFCePendentesAutomatico()
'envio automatico e silencioso das NFCe de contingência pendentes - sem MsgBox de resumo, tem que ser rapido
dbData.Execute "UPDATE Empresa SET NFCeOffline = 0"   'internet voltou - desliga o modo offline antes de reenviar as pendentes
Dim vCaptionOriginal As String
vCaptionOriginal = lblInfoBusca.Caption
lblInfoBusca.Caption = "TRANSMITINDO CUPONS FISCAIS PENDENTES. AGUARDE..."
lblInfoBusca.Visible = True
lblInfoBusca.Refresh

cmdFinalizar.Enabled = False
If CAIXA_FECHADO = True Then
Else
    cmdFinalizarAvista.Enabled = False
    cmdFinalizarPrazo.Enabled = False
    cmdOrçamento.Enabled = False
    cmdCancelarPedido.Enabled = False
    cmdRemover.Enabled = False
    cmdAvancado.Enabled = False
    cmdInfProduto.Enabled = False
    Grid.Enabled = False
    txtCodBarra.Enabled = False
    txtValor.Enabled = False
    txtQuant.Enabled = False
    txtTotal.Enabled = False
End If
DoEvents

TransmitirTodasNFCePendentes

cmdFinalizar.Enabled = True
If CAIXA_FECHADO = True Then
Else
    cmdFinalizarAvista.Enabled = True
    cmdFinalizarPrazo.Enabled = True
    cmdOrçamento.Enabled = True
    cmdCancelarPedido.Enabled = True
    cmdRemover.Enabled = True
    cmdAvancado.Enabled = True
    cmdInfProduto.Enabled = True
    Grid.Enabled = True
    txtCodBarra.Enabled = True
    txtValor.Enabled = True
    txtQuant.Enabled = True
    txtTotal.Enabled = True
End If

lblInfoBusca.Visible = False
lblInfoBusca.Caption = vCaptionOriginal
End Sub

'Depois do login: confere a validade do certificado digital instalado NESTA maquina (lida pela DLL).
'Vencido = avisa, mostra o alerta visual (imgCert/lblCert) e desativa a emissao de NFCe; faltando 6 dias ou menos (ou vence hoje) = so avisa.
Private Sub VerificarCertificadoPDV()
Dim nDias As Long, dVenc As Date
vCertVencido = False
imgCert.Visible = False
lblCert.Visible = False
If vConfImprimeNFCeLocal <> "SIM" Then Exit Sub   'maquina que nao emite NFCe nao precisa de certificado
If Not CertificadoDiasRestantes(nDias, dVenc) Then
    If MsgCertificadoAusente() <> "" Then MarcarCertificadoAusente MsgCertificadoAusente()
    Exit Sub
End If
If nDias < 0 Then
    MarcarCertificadoVencido MsgCertificadoVencido()
ElseIf nDias = 0 Then
    MsgBox "Seu certificado digital vence HOJE (" & Format(dVenc, "dd/mm/yyyy") & ")!" & vbCr & vbCr & "Renove o certificado com o contador para não ficar sem emitir cupom fiscal.", vbExclamation, "CERTIFICADO DIGITAL"
ElseIf nDias <= 6 Then
    MsgBox "Faltam " & nDias & " dia(s) para vencer o seu certificado digital (" & Format(dVenc, "dd/mm/yyyy") & ")." & vbCr & vbCr & "Renove o certificado com o contador para não ficar sem emitir cupom fiscal.", vbInformation, "CERTIFICADO DIGITAL"
End If
End Sub

'Certificado vencido ou nao encontrado nesta maquina (no login, ao fechar uma venda ou quando a transmissao falha):
'liga o alerta visual, avisa e desativa a emissao de NFCe neste PDV
Private Sub MarcarCertificadoVencido(ByVal sMsg As String)
BloquearNFCeCertificado sMsg, "Certificado digital vencido!", "CERTIFICADO DIGITAL VENCIDO", "o certificado ser renovado"
End Sub

Private Sub MarcarCertificadoAusente(ByVal sMsg As String)
BloquearNFCeCertificado sMsg, "Certificado digital não encontrado!", "CERTIFICADO DIGITAL", "o certificado ser instalado"
End Sub

Private Sub BloquearNFCeCertificado(ByVal sMsg As String, ByVal sRotulo As String, ByVal sTitulo As String, ByVal sAte As String)
vCertVencido = True
lblCert.Caption = sRotulo
imgCert.Visible = True
lblCert.Visible = True
MsgBox sMsg & vbCr & vbCr & "A emissão de cupom fiscal (NFCe) fica DESATIVADA neste PDV até " & sAte & " e o PDV reaberto.", vbCritical, sTitulo
End Sub

Private Sub VerificarConexaoParaNFCe(ByRef pNFCeContingencia As Boolean)
'chamado antes de NFCe_OK = True - confere a internet na hora exata (nao usa o Caption do
'lblConexaoInternet, que so atualiza a cada 15s via TimerInternet e pode estar desatualizado)
If Not TemConexaoInternet() Then
    pNFCeContingencia = True
    dbData.Execute "UPDATE Empresa SET NFCeOffline = 1"   'grava no banco de verdade - ConfiguraDLLNFeNFCe le esse campo ao vivo pra decidir o tpEmis
    MsgBox "Sem conexão com a internet nesta máquina." & vbCr & "O cupom fiscal será gerado em modo CONTINGÊNCIA (offline) e transmitido à SEFAZ assim que a conexão for restabelecida.", vbExclamation, "NFCe - Sem Internet"
End If
End Sub

Private Sub SugerirContingenciaSeSefazCaida()
'chamado quando TransmitirNFCe falha com internet ok e produtos validos (EncontroErroNFCe=False) -
'confere o status do servico da SEFAZ (NFCe) e sugere ativar a contingência manual se ela estiver fora do ar
If Not TemConexaoInternet() Then Exit Sub
'certificado vencido: a SEFAZ recusa a conexao, entao o motivo real e esse (nao rede/SEFAZ)
Dim sCertVenc As String
sCertVenc = MsgCertificadoVencido()   'DLL (cache do dia)
If sCertVenc <> "" Then
    MarcarCertificadoVencido sCertVenc
    Exit Sub
ElseIf MsgCertificadoAusente() <> "" Then
    MarcarCertificadoAusente MsgCertificadoAusente()
    Exit Sub
End If
NFeResposta = ""   'limpa antes - se ConsultaStatus também falhar (ex: erro de DNS), nao queremos ler um valor antigo
ConsultaStatus 65, True
If NFeResposta = "" Then
    MsgBox "A transmissão da NFCe falhou mesmo com internet nesta máquina, e não foi possível nem consultar o status da SEFAZ." & vbCr & vbCr & _
       "Pode ser um problema de rede local ou da SEFAZ. Se persistir, considere ativar o modo CONTINGÊNCIA (ContigenciaNFCe) no cadastro da empresa.", _
       vbExclamation, "NFCe - Falha de Comunicação"
ElseIf Left(NFeResposta, 3) <> "107" Then
    MsgBox "A transmissão da NFCe falhou mesmo com internet nesta máquina." & vbCr & vbCr & _
       "Status da SEFAZ: " & NFeResposta & vbCr & vbCr & _
       "Pode ser que a SEFAZ esteja fora do ar. Se confirmar, ative o modo CONTINGÊNCIA (ContigenciaNFCe) no cadastro da empresa.", _
       vbExclamation, "NFCe - Possível Contingência SEFAZ"
End If
End Sub

Private Sub BuscarClienteConsumidor()
If lblEstornar.Caption <> "ESTORNO" And lblEstornar.Caption <> "REIMPRESSÃO" Then
    'If cboCliente.Text = "" Then
        sSQL = "SELECT DISTINCT nome, codigo FROM cliente WHERE codigo = 1;"
        Set r = dbData.OpenRecordset(sSQL)
        If Not r.BOF Then
            cboCliente.Text = r("nome")
            txtCodCliente.Text = r("codigo")
                    
            If r.State <> 0 Then r.Close
            Set r = Nothing
        Else
            MsgBox "Cliente CONSUMIDOR ausente!", vbInformation, "Aviso do Sistema"
            Exit Sub
        End If
    'End If
End If


moCombo.AttachTo cboCliente

End Sub

Private Sub CriarNovoPedido()
vQuantItensVenda = 0
vDescItensVenda = 0

Dim bTrans As Boolean
On Error GoTo ErrHandlerNovoPedido

If varTipoValorVenda = 1 Then
    'verificar se o pedido está livre
    Dim var_NroPedido As Long
    var_NroPedido = ExistePedidoLivre
    
    'Nenhum pedido livre
    If var_NroPedido = -1 Then
       dbData.Execute "BEGIN TRANSACTION"
       bTrans = True
       txtCodPedido = AutoNumeracao_Pedido
       dbData.Execute "INSERT INTO pedidos (cod_pedido, data_compra, status_pedido, caixa, codcaixa, maquina, cancelado, reaberto, orcamento) VALUES (" & txtCodPedido.Text & ", '" & Format$(Now, "yyyy-dd-MM") & "', 0, '" & var_Caixa & "', " & varCodCaixa & ", '" & var_Maquina & "', 0, 0, 0);"
       dbData.Execute "COMMIT TRANSACTION"
       bTrans = False
    Else
       txtCodPedido = var_NroPedido
    End If
    HabilitaObjetosVenda False
    'If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
ElseIf varTipoValorVenda = 2 Then
    'txtCodBarra.Enabled = False
    'If CAIXA_FECHADO = False Then frmTipoVenda.Visible = True
    If txtCodPedido.Text = "" Then
        frmTipoVenda.Visible = True
        HabilitaObjetosVenda True
    Else
        'frmTipoVenda.Visible = False
        'HabilitaObjetosVenda False
        If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
    End If
    'txtCodBarra.SetFocus
End If
Exit Sub

ErrHandlerNovoPedido:
   If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
   MsgBox "Erro ao criar o novo pedido: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub DANFCeImpressao()
'Dim anoEmes As String, Arquivo As String
'Dim sistNFe As snfe.Util
'Dim NomeImpNFCe As String

'    Set sistNFe = New snfe.Util
'    Set cCfg = sysConfig("NOME_IMP_NFCE")
'    NomeImpNFCe = cCfg.Value
'    Set cCfg = Nothing
    
'    dirXML = SQLExecutaRetorno("SELECT DiretorioXML FROM Empresa", "DiretorioXML", App.Path)
'    dirXML = IIf(Right(dirXML, 1) = "\", dirXML, dirXML & "\")
'    xCaminhoXML = dirXML & "nfe\arquivos\procNFe\" & NFeChaveAcesso & "-procNFe.xml"
'    anoEmes = dirXML & "nfe\arquivos\procNFe\" & Format(Date, "yyyymm") & "\"
'    xCaminhoPDF = dirXML & "nfe\arquivos\PDF\NFe" & NFeChaveAcesso & ".pdf"
'    If Not Existe(xCaminhoXML) Then xCaminhoXML = anoEmes & NFeChaveAcesso & "-procNFe.xml"
    
'    Call sistNFe.DANFCeImprimir(xCaminhoXML, "", "", True, NomeImpNFCe, True, xCaminhoPDF, False, False, 0, "")
End Sub



Private Sub ImprimirVendaAPsemPergunta()
If iCopiasAP <> 0 Then
    'If bEntregaAP Then
    '      If ShowMsg("Desesa Imprimir o pedido para ENTREGAR?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
     '        NumCopias = iCopiasAP + 1
     '     Else
     '        NumCopias = iCopiasAP
     '     End If
    'Else
       NumCopias = iCopiasAP
    'End If
Else
    NumCopias = 1
End If

'If vImprimirVendaAP Then       'Confirma se vai ter impressão
'    If vConfImprimirVendaAP Then
'        If ShowMsg("Desesa Imprimir o pedido?", vbQuestion + vbYesNo + vbDefaultButton1) = vbYes Then
            For ii = 1 To NumCopias
                If vTipoImpressaoVendaAP = 1 Then
                    Imprimir_Pedido
                ElseIf vTipoImpressaoVendaAP = 2 Then
                    Imprimir_CupomSerrilha
                ElseIf vTipoImpressaoVendaAP = 3 Then
                    Imprimir_CupomGuilhotina
                End If
            Next
        'End If
'    Else
'        For ii = 1 To NumCopias
'            If vTipoImpressaoVendaAP = 1 Then
'                Imprimir_Pedido
'            ElseIf vTipoImpressaoVendaAP = 2 Then
'                Imprimir_CupomSerrilha
'            ElseIf vTipoImpressaoVendaAP = 3 Then
'                Imprimir_CupomGuilhotina
'            End If
'        Next
'    End If
'End If  'final do vConfImprimirVendaAP
''End If      'final do vImprimirVendaAP
End Sub
Private Sub ImprimirVendaAP()
If iCopiasAP <> 0 Then
    If bEntregaAP Then
          If ShowMsg("Desesa Imprimir o pedido para ENTREGAR?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
             NumCopias = iCopiasAP + 1
          Else
             NumCopias = iCopiasAP
          End If
    Else
       NumCopias = iCopiasAP
    End If
Else
    NumCopias = 1
End If

If vImprimirVendaAP Then       'Confirma se vai ter impressão
    If vConfImprimirVendaAP Then
        If ShowMsg("Desesa Imprimir o pedido?", vbQuestion + vbYesNo + vbDefaultButton1) = vbYes Then
            For ii = 1 To NumCopias
                If vTipoImpressaoVendaAP = 1 Then
                    Imprimir_Pedido
                ElseIf vTipoImpressaoVendaAP = 2 Then
                    Imprimir_CupomSerrilha
                ElseIf vTipoImpressaoVendaAP = 3 Then
                    Imprimir_CupomGuilhotina
                End If
            Next
        End If
    Else
        For ii = 1 To NumCopias
            If vTipoImpressaoVendaAP = 1 Then
                Imprimir_Pedido
            ElseIf vTipoImpressaoVendaAP = 2 Then
                Imprimir_CupomSerrilha
            ElseIf vTipoImpressaoVendaAP = 3 Then
                Imprimir_CupomGuilhotina
            End If
        Next
    End If
End If  'final do vConfImprimirVendaAP
'End If      'final do vImprimirVendaAP
End Sub

Private Sub ImprimirVendaAVsemPergunta()
'Numero de copias
If iCopiasAV <> 0 Then    'saber a quantidade de copias
    'If bEntregaAV Then
    '    If ShowMsg("Desesa Imprimir o pedido para ENTREGAR?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
    '        NumCopias = iCopiasAV + 1
    '    Else
    '        NumCopias = iCopiasAV
    '    End If
    'Else
        NumCopias = iCopiasAV
    'End If
Else
    NumCopias = "1"
End If

'tipos de impressões
'If vImprimirVendaAV Then        'se deseja imprimir
'   If vConfImprimirVendaAV Then     'se é para confirmar se deve perguntar sobre a impressão
'      If ShowMsg("Desesa Imprimir o pedido?", vbQuestion + vbYesNo + vbDefaultButton1) = vbYes Then
            For ii = 1 To NumCopias
                If vTipoImpressaoVendaAV = 1 Then
                    Imprimir_Pedido
                ElseIf vTipoImpressaoVendaAV = 2 Then
                    Imprimir_CupomSerrilha
                ElseIf vTipoImpressaoVendaAV = 3 Then
                    Imprimir_CupomGuilhotina
                End If
            Next
'      End If
'   Else
'        For ii = 1 To NumCopias
'            If vTipoImpressaoVendaAV = 1 Then
'                Imprimir_Pedido
'            ElseIf vTipoImpressaoVendaAV = 2 Then
'                Imprimir_CupomSerrilha
'            ElseIf vTipoImpressaoVendaAV = 3 Then
'                Imprimir_CupomGuilhotina
'            End If
'        Next
'   End If
'End If
End Sub
Private Sub ImprimirVendaAV()
'Numero de copias
If iCopiasAV <> 0 Then    'saber a quantidade de copias
    If bEntregaAV Then
        If ShowMsg("Desesa Imprimir o pedido para ENTREGAR?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
            NumCopias = iCopiasAV + 1
        Else
            NumCopias = iCopiasAV
        End If
    Else
        NumCopias = iCopiasAV
    End If
Else
    NumCopias = "1"
End If

'tipos de impressões
If vImprimirVendaAV Then        'se deseja imprimir
   If vConfImprimirVendaAV Then     'se é para confirmar se deve perguntar sobre a impressão
      If ShowMsg("Desesa Imprimir o pedido?", vbQuestion + vbYesNo + vbDefaultButton1) = vbYes Then
            For ii = 1 To NumCopias
                If vTipoImpressaoVendaAV = 1 Then
                    Imprimir_Pedido
                ElseIf vTipoImpressaoVendaAV = 2 Then
                    Imprimir_CupomSerrilha
                ElseIf vTipoImpressaoVendaAV = 3 Then
                    Imprimir_CupomGuilhotina
                End If
            Next
      End If
   Else
        For ii = 1 To NumCopias
            If vTipoImpressaoVendaAV = 1 Then
                Imprimir_Pedido
            ElseIf vTipoImpressaoVendaAV = 2 Then
                Imprimir_CupomSerrilha
            ElseIf vTipoImpressaoVendaAV = 3 Then
                Imprimir_CupomGuilhotina
            End If
        Next
   End If
End If
End Sub


Private Sub Mostrar_Desconto()
If vTipoDesc = "1" Then
    txtDesc.Text = FormatNumber(0, 2)
ElseIf vTipoDesc = "2" Then
    If cboTipoPgto.Text = "À VISTA" Then
        txtDesc.Text = FormatNumber(vValorDescFixoAV, 2)
    ElseIf cboTipoPgto.Text = "À PRAZO" Then
        txtDesc.Text = FormatNumber(vValorDescFixoAP, 2)
    ElseIf cboTipoPgto.Text = "ORÇAMENTO" Then
        txtDesc.Text = FormatNumber(vValorDescFixoAV, 2)
    End If
ElseIf vTipoDesc = "3" Then
    Dim vSubtotal As Currency
    vSubtotal = txtSubtotal.Text

If vSubtotal <= vMargemDescGradual1 Then
    vEtapa = 1
ElseIf vSubtotal > vMargemDescGradual1 And vSubtotal <= vMargemDescGradual2 Then
    vEtapa = 2
ElseIf vSubtotal > vMargemDescGradual2 Then
    vEtapa = 3
Else
    vEtapa = 1
End If

    If cboTipoPgto.Text = "À VISTA" Then
        If vEtapa = 1 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAV1, 2)
        ElseIf vEtapa = 2 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAV2, 2)
        ElseIf vEtapa = 3 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAV3, 2)
        End If
    ElseIf cboTipoPgto.Text = "À PRAZO" Then
        If vEtapa = 1 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAP1, 2)
        ElseIf vEtapa = 2 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAP2, 2)
        ElseIf vEtapa = 3 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAP3, 2)
        End If
    ElseIf cboTipoPgto.Text = "ORÇAMENTO" Then
        If vEtapa = 1 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAV1, 2)
        ElseIf vEtapa = 2 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAV2, 2)
        ElseIf vEtapa = 3 Then
            txtDesc.Text = FormatNumber(vValorDescGradualAV3, 2)
        End If
    End If
End If
End Sub

Private Sub MostrarCaixaSenha()
Set oCfg = sysConfig("TIPOLOGIN")
If oCfg.Value = "NOME" Then
    frmSenha.Visible = True
    cboUsuario.Visible = True
    mskCPF.Visible = False
    cboUsuario.Text = ""
    txtCodUsuario.Text = ""
    txtSenha.Text = ""
    Label1.Caption = "Usuário:"
Else
    frmSenha.Visible = True
    cboUsuario.Visible = False
    mskCPF.Visible = True
    txtSenha.Text = ""
    mskCPF.Mask = ""
    mskCPF.Text = ""
    mskCPF.Mask = "###.###.###-##"
    Label1.Caption = "CPF:"
    If mskCPF.Visible = True Then mskCPF.SetFocus
End If
End Sub


Public Sub Permissoes()
    'If LerPermissoesUsuario(vCodUsuario, 3) = True Then
    '    Menu_PROD_Simples.Enabled = True
    'Else
    '    Menu_PROD_Simples.Enabled = False
    'End If
    
    'If LerPermissoesUsuario(vCodUsuario, 4) = True Then
    '    Menu_CAD_Usuario.Enabled = True
    'Else
    '    Menu_CAD_Usuario.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 5) = True Then
    '    Menu_CONS_Fluxo.Enabled = True
    'Else
    '    Menu_CONS_Fluxo.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 6) = True Then
    '    Menu_CONS_Lancamentos.Enabled = True
    'Else
    '    Menu_CONS_Lancamentos.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 7) = True Then
    '    Menu_PROD_Entrada.Enabled = True
    'Else
    '    Menu_PROD_Entrada.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 8) = True Then
    '    Menu_Entrada_Estoque.Enabled = True
    'Else
    '    Menu_Entrada_Estoque.Enabled = False
    'End If
    If LerPermissoesUsuario(vCodFunc, 9) = True Then
        cmdAvanSaidaProd.Enabled = True
    Else
        cmdAvanSaidaProd.Enabled = False
    End If
    
    'If LerPermissoesUsuario(vCodUsuario, 10) = True Then
    '    Menu_CAD_Empresa.Enabled = True
    'Else
    '    Menu_CAD_Empresa.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 11) = True Then
    '    Menu_SIS_Config.Enabled = True
    'Else
    '    Menu_SIS_Config.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 12) = True Then
    '    Menu_Fin_APagar.Enabled = True
    '    cmdContasApagar.Enabled = True
    'Else
    '    Menu_Fin_APagar.Enabled = False
    '    cmdContasApagar.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 13) = True Then
    '    Menu_Fin_Parcelas.Enabled = True
    '    'cmdContasApagar.Enabled = True
    'Else
    '    Menu_Fin_Parcelas.Enabled = False
    '    'cmdContasApagar.Enabled = False
    
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 14) = True Then
    '    Menu_Fin_AReceber.Enabled = True
    'Else
    '    Menu_Fin_AReceber.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 15) = True Then
    '    Menu_Fin_Sangria.Enabled = True
    'Else
    '    Menu_Fin_Sangria.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 16) = True Then
    '    Menu_Fin_Retirada.Enabled = True
    'Else
    '    Menu_Fin_Retirada.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 17) = True Then
    '    Menu_Fin_Suprimentos.Enabled = True
    'Else
    '    Menu_Fin_Suprimentos.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 18) = True Then
    '    Menu_Fin_Caixa.Enabled = True
    'Else
    '    Menu_Fin_Caixa.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 19) = True Then
    '    Menu_CONS_Vendas.Enabled = True
    'Else
    '    Menu_CONS_Vendas.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 20) = True Then
    '    Menu_CONS_VendasPorProdutos.Enabled = True
    'Else
    '    Menu_CONS_VendasPorProdutos.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 21) = True Then
    '    Menu_CONS_VendasPorProdutosAgrupados.Enabled = True
    'Else
    '    Menu_CONS_VendasPorProdutosAgrupados.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 22) = True Then
    '    Menu_CONS_EntradaPorProdutos.Enabled = True
    'Else
    '    Menu_CONS_EntradaPorProdutos.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 23) = True Then
    '    Menu_CONS_EntradaPorProdAgrupadas.Enabled = True
    'Else
    '    Menu_CONS_EntradaPorProdAgrupadas.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 24) = True Then
    '    Menu_CONS_EntradavsSaida.Enabled = True
    'Else
    '    Menu_CONS_EntradavsSaida.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 25) = True Then
    '    Menu_CONS_Comissoes.Enabled = True
    'Else
    '    Menu_CONS_Comissoes.Enabled = False
    'End If
    'If LerPermissoesUsuario(vCodUsuario, 26) = True Then
    '    Menu_CONS_Parcelas.Enabled = True
    'Else
    '    Menu_CONS_Parcelas.Enabled = False
    'End If
    
    If LerPermissoesUsuario(vCodFunc, 27) = True Then
        cmdAvanProdutos.Enabled = True
    Else
        cmdAvanProdutos.Enabled = False
    End If

    If LerPermissoesUsuario(vCodFunc, 28) = True Then
        cmdAvanFinanceiro.Enabled = True
    Else
        cmdAvanFinanceiro.Enabled = False
    End If
    

End Sub

Public Function LerPermissoesUsuario(vCodUser As Long, permissao As Long) As Boolean
sSQL = "SELECT Usuario_Acessos.Cod_Permissao FROM Usuario INNER JOIN Usuario_Acessos ON Usuario.Codigo = Usuario_Acessos.Cod_Usuario WHERE (Usuario_Acessos.Cod_Usuario = " & vCodUser & ") AND Usuario_Acessos.Cod_Permissao = " & permissao & ";"
Set r = dbData.OpenRecordset(sSQL)

If r.EOF And r.BOF Then
   LerPermissoesUsuario = False ' não achou a permissao
Else
   LerPermissoesUsuario = True 'aqui achou
End If
End Function
Private Sub Preencher_FormaPgto()
If cboTipoPgto.Text = "À VISTA" Then
    cboFormaPgto.AddItem "1 - DINHEIRO"
    cboFormaPgto.AddItem "3 - CARTÃO - DÉBITO"
    cboFormaPgto.AddItem "4 - CARTÃO - CRÉDITO"
    cboFormaPgto.AddItem "5 - CHEQUE"
    cboFormaPgto.AddItem "7 - TRANSFERÊNCIA"
    cboFormaPgto.AddItem "8 - DEPOSITO"
    cboFormaPgto.AddItem "9 - FINANCEIRA"
    cboFormaPgto.AddItem "10 - PIX ESTÁTICO"
    cboFormaPgto.AddItem "11 - PIX DINÂMICO"
Else
    cboFormaPgto.AddItem "2 - PROMISSÓRIA"
    cboFormaPgto.AddItem "5 - CHEQUE"
    cboFormaPgto.AddItem "6 - BOLETO"
End If
End Sub



Private Function ExistePedidoLivre() As Long
Dim sSQL As String
Dim r As ADODB.Recordset
Dim lRet As Long

lRet = -1
sSQL = "SELECT cod_pedido FROM pedidos WHERE (data_compra = '" & Format$(Now, "yyyy-dd-MM") & "') AND (status_pedido = 0) AND (reaberto = 0) AND (maquina = '" & var_Maquina & "') AND (tipo_pedido IS NULL OR tipo_pedido = '') AND (pedidos.cancelado = 0);"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then lRet = r("cod_pedido")
If r.State <> 0 Then r.Close
Set r = Nothing

ExistePedidoLivre = lRet
End Function

Sub FlashColor()
   Dim i As Integer
   Dim bCor(1 To 2) As OLE_COLOR, fCor(1 To 2) As OLE_COLOR
   Dim Start As Single, Finish As Single
   
   bCor(1) = RGB(225, 0, 0)
   bCor(2) = frmVendaFechamento.BackColor
   fCor(1) = frmVendaFechamento.BackColor
   fCor(2) = RGB(225, 0, 0)
   
   For i = 1 To 2
      Start = Timer
      Finish = Start + 0.5
      Do
         DoEvents
         lblInfoDebito.BackColor = bCor(i)
         lblInfoDebito.ForeColor = fCor(i)
      Loop While Timer < Finish
   Next
   
   Erase bCor
   Erase fCor
End Sub

Private Sub pTransferirVendaCaixa()
   Dim fPDV As ListarPDV
   Dim bExecutado As Boolean
   
   'Avisa o usuáriio sobre a autorização e solicita confirmação
   If ShowMsg("A transferência deste pedido para outro caixa requer autorização." & vbCr & vbCr & _
      "Deseja realmente executar esta operação?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub
   
   Set fPDV = New ListarPDV
   fPDV.Show vbModal
   bExecutado = fPDV.Done
   Unload fPDV
   Set fPDV = Nothing
   
   If bExecutado Then
      'Reinicia o form para uma nova venda
      LimparObjetos_Pedido
      txtTotalGeral.Text = ""
      LimparGrid_Pedido
      LimparObjetos_Prazo
      txtCodPedido.Text = ""
      lblEstornar.Caption = ""
      Form_Load
      txtCodBarra.SetFocus
      
      frmAvancado.Visible = False
      frmVendaFechamento.Visible = False
      'Liberar = False
   End If
End Sub

Private Sub Abrir_Pedido_Reimpressao()
Dim sSQL As String
Dim r As ADODB.Recordset, IdNFProd As Long

If txtCodPedido.Text = "" Then Exit Sub
   
cmdFinalizarAvista.Visible = False
cmdFinalizarPrazo.Visible = False
cmdCancelarPedido.Visible = False
cmdRemover.Visible = False
cmdOrçamento.Visible = False
cmdAvancado.Visible = False
frmAvancado.Visible = False
frmSenha.Visible = False
   
   sSQL = "SELECT * FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
   Set r = dbData.OpenRecordset(sSQL)
   
    If Not r.BOF Then
      If r("tipo_pagamento") = "À Prazo" Or r("tipo_pagamento") = "À PRAZO" Then
        cboTipoPgto.Text = "À PRAZO"
      Else
        cboTipoPgto.Text = "À VISTA"
      End If
        
        frmVendaFechamento.Visible = True
        
        If r("TIPO_ACRESCIMO") = "R" Then
           optAscrescRS.Value = True
        Else
           optAscrescPorc.Value = True
        End If

         txtAcresc.Text = FormatNumber(r("valor_acrescimo"), 2)
        
        If r("tipo_desc") = "R" Then
           optDescRS.Value = True
        Else
           optDescPorc.Value = True
        End If
        
        txtDesc.Text = FormatNumber(r("valor_desc"), 2)
        
        If r("pagamento") = "DINHEIRO" Then
            cboFormaPgto.Text = "1 - DINHEIRO"
        ElseIf r("pagamento") = "PROMISSORIA" Then
            cboFormaPgto.Text = "2 - PROMISSÓRIA"
        ElseIf r("pagamento") = "CARTAO" And r("TIPO_CARTAO") = "D" Then
            cboFormaPgto.Text = "3 - CARTÃO - DÉBITO"
        ElseIf r("pagamento") = "CARTAO" And r("TIPO_CARTAO") = "C" Then
            cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO"
        ElseIf r("pagamento") = "CHEQUE" Then
            cboFormaPgto.Text = "5 - CHEQUE"
        ElseIf r("pagamento") = "BOLETO" Then
            cboFormaPgto.Text = "6 - BOLETO"
        End If
         
         txtDataCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
         txtSubtotal.Text = Format(r("subtotal"), ocMONEY)
         txtTotalDesc.Text = Format(r("total"), ocMONEY)
         'txtValorParc.Text = Format(r("valor_parc"), ocMONEY)
         txtEntrada.Text = Format(r("entrada"), ocMONEY)
         'cboPrazo.Text = ValidateNull(r("prazo"))
         'cboQuantParc.Text = ValidateNull(r("parcelas"))
         'mskInicio.Text = Format(r("vencimento"), "dd/mm/yy")
         txtCodFuncAP.Text = r("cod_funcionario")
         txtCodCliente.Text = r("cod_cliente")
         
         cmdFinalizar.Visible = False
         cmdCancelar.Visible = False
         frmVendaFechamento.Enabled = False
   
      sSQL = "SELECT IdNFProd FROM TbNFCe WHERE Num_OS_VD_Origem  = " & txtCodPedido.Text
      IdNFProd = SQLExecutaRetorno(sSQL, "IdNFProd", 0)
      If IdNFProd > 0 Then
         sSQL = "SELECT NFCeChaveAcesso, NFCeProtocolo, NFCeCancelada, NFCeCanceladaProtocolo, NFCeCanceladaJustificativa FROM TbNFCe WHERE IdNFProd = " & IdNFProd
         NFeChaveAcesso = SQLExecutaRetorno(sSQL, "NFCeChaveAcesso", "")
         'DANFCeImpressao
      End If
   End If
End Sub


Private Sub Adicionar_Produto()
'VerificarUnidadeMedidas

'Dim sSQL As String             'desativei no dia 12/04/2024
'Dim r As ADODB.Recordset       'desativei no dia 12/04/2024

If txtCodBarra.Text = "" Or txtCodProduto.Text = "" Then Exit Sub

'venda por caixa (ligada em txtCodBarra_Validate): guarda e desliga para nao vazar para a proxima leitura
Dim bCaixa As Boolean, dFatorCaixa As Double
bCaixa = mVendaCaixa
dFatorCaixa = mFatorCaixa
mVendaCaixa = False
mFatorCaixa = 1

'localizar o valor do produto
If bCaixa Then
    'caixa fechada: sempre preco de atacado (AV a vista / AP a prazo; modo de preco unico usa AV); se o atacado nao estiver preenchido, cai no varejo
    Dim sColCaixa As String
    Dim sCxSel As String
    sColCaixa = "VALOR_AV"
    'valor da caixa (Produtos_Precos.VALOR_CX): ultimo valor informado (>0); sem ele usa o atacado
    sCxSel = ""
    If TemColValorCX() Then sCxSel = "ISNULL((SELECT TOP 1 pcx.VALOR_CX FROM Produtos_Precos pcx WHERE pcx.COD_PRODUTO = produtos.codigo AND pcx.VALOR_CX > 0 ORDER BY pcx.CODIGO DESC), 0) AS vValorCX, "
    If varTipoValorVenda = 2 Then
        If TipoValorVenda = "VP" Or TipoValorVenda = "AP" Then sColCaixa = "VALOR_AP" Else sColCaixa = "VALOR_AV"
    End If
    sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, produtos.PEDIRPESO, " & sCxSel & _
    "(SELECT TOP 1 ISNULL(NULLIF(Produtos_Precos." & sColCaixa & ", 0), Produtos_Precos.VALOR_VV) FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, " & _
    "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS vcusto " & _
    "FROM produtos WHERE (produtos.codigo = '" & txtCodProduto & "') AND (produtos.ativo = 1) " & _
    "ORDER BY produtos.codigo;"
ElseIf varTipoValorVenda = 1 Then
    sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, produtos.PEDIRPESO, " & _
    "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, " & _
    "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS vcusto " & _
    "FROM produtos WHERE (produtos.codigo = '" & txtCodProduto & "') AND (produtos.ativo = 1) " & _
    "ORDER BY produtos.codigo;"
    
ElseIf varTipoValorVenda = 2 Then
    If TipoValorVenda = "VV" Then
        sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, produtos.PEDIRPESO, " & _
        "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, " & _
    "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS vcusto " & _
        "FROM produtos WHERE (produtos.codigo = '" & txtCodProduto & "') AND (produtos.ativo = 1) " & _
        "ORDER BY produtos.codigo;"
    ElseIf TipoValorVenda = "VP" Then
        sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, produtos.PEDIRPESO, " & _
        "(SELECT TOP 1 Produtos_Precos.VALOR_VP FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, " & _
    "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS vcusto " & _
        "FROM produtos WHERE (produtos.codigo = '" & txtCodProduto & "') AND (produtos.ativo = 1) " & _
        "ORDER BY produtos.codigo;"
    ElseIf TipoValorVenda = "AV" Then
        sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, produtos.PEDIRPESO, " & _
        "(SELECT TOP 1 Produtos_Precos.VALOR_AV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, " & _
    "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS vcusto " & _
        "FROM produtos WHERE (produtos.codigo = '" & txtCodProduto & "') AND (produtos.ativo = 1) " & _
        "ORDER BY produtos.codigo;"
    ElseIf TipoValorVenda = "AP" Then
        sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, produtos.PEDIRPESO, " & _
        "(SELECT TOP 1 Produtos_Precos.VALOR_AP FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, " & _
    "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS vcusto " & _
        "FROM produtos WHERE (produtos.codigo = '" & txtCodProduto & "') AND (produtos.ativo = 1) " & _
        "ORDER BY produtos.codigo;"
    Else
        sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, produtos.PEDIRPESO, " & _
        "(SELECT TOP 1 Produtos_Precos.VALOR_VP FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, " & _
    "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS vcusto " & _
        "FROM produtos WHERE (produtos.codigo = '" & txtCodProduto & "') AND (produtos.ativo = 1) " & _
        "ORDER BY produtos.codigo;"
    End If
End If
Set r = dbData.OpenRecordset(sSQL)

If r.BOF Then
        MsgBox "PRODUTO NÃO CADASTRADO!", vbCritical, "Alerta"
        vPedirPeso = False
        Exit Sub
Else
    If Left(txtCodBarra.Text, 1) = "2" And Len(txtCodBarra.Text) = 13 Then
        vPedirPeso = False
    Else
        vPedirPeso = Abs(CBool(r("PEDIRPESO")))
    End If
End If

'If Grid.Rows >= 2 Then
'    If Not r.EOF Then
'        vPedirPeso = Abs(CBool(r("PEDIRPESO")))
'    Else
'        vPedirPeso = False
'    End If
'End If

'setar as variaveis com dados do registro
'Dim var_Venda As Currency      'desativei no dia 12/04/2024
'Dim var_Quant As Double        'desativei no dia 12/04/2024
'Dim var_Data As Date           'desativei no dia 12/04/2024
'Dim vQtde As Double            'desativei no dia 12/04/2024
'Dim var_Custo As Currency      'desativei no dia 12/04/2024

If txtCodProduto.Text = "1" Then
    If txtValorProdAvulso.Text = "" Then
        var_Venda = "0"
    Else
        var_Venda = txtValorProdAvulso.Text
    End If
Else
    var_Venda = ValidateNull(r("venda"))
End If

If txtCodProduto.Text = "1" Then
    If txtValorProdAvulso.Text = "" Then
        var_Custo = "0"
    Else
        var_Custo = txtValorProdAvulso.Text
    End If
Else
    var_Custo = ValidateNull(r("vcusto"))
End If

'caixa fechada com valor da caixa: preco unitario = valor da caixa / unidades (3 casas); o total da linha e gravado exato depois do insert
Dim dValorCX As Double
If bCaixa And TemColValorCX() Then
    If Not IsNull(r("vValorCX")) Then dValorCX = CDbl(r("vValorCX"))
End If
If bCaixa And dValorCX > 0 And dFatorCaixa > 0 Then var_Venda = CCur(Int(dValorCX / dFatorCaixa * 1000 + 0.5) / 1000)

var_Quant = r("vQuant")
var_Data = Date
varUnidMed = r("vUnid")
vQtde = ValidateNull(r("vQuant"))

'======INICIO DA INSERÇÃO=================
'Dim lNovoCod As Long
Dim itemVenda As Long
Dim varIndiceItem As Long

'Verifica se o produto está no grid
itemVenda = existeVenda(txtCodProduto.Text, bCaixa)

'ver se a quantidade que está sendo vendida passo do limite do estoque
If bEstNeg = False Then
    If vQtde <= 0 Then
        If r("vCodProduto") <> 1 Then
            ShowMsg "A quantidade em estoque é insuficiente.", vbExclamation
            LimparObjetos_Produto
            Exit Sub
        End If
    ElseIf vQtde > 0 Then
        Dim varQuantGrid As Double
        Dim varQuantSobrando As Double
        'soma o produto em todas as linhas do carrinho (unidade + caixa)
        varQuantGrid = QuantNoCarrinho(CLng(txtCodProduto.Text))

        If varQuantGrid >= vQtde Or (bCaixa And (varQuantGrid + dFatorCaixa) > vQtde) Then
            MsgBox "Quantidade não disponivel!", vbInformation, "Aviso do Sistema"
            LimparObjetos_Produto
            txtCodBarra.SetFocus
            Exit Sub
        End If
    End If
End If

'pegar o peso
Dim varQuantMedidas As Double
If varUnidMed = "KG" Then
    If Left(txtCodBarra.Text, 1) = "2" And Len(txtCodBarra.Text) = 13 Then
        If varTipoEtiqueta = "5" Then
            varQuantMedidas = Mid(txtCodBarra, 8, 5) / 1000
        ElseIf varTipoEtiqueta = "4" Then
            varQuantMedidas = Mid(txtCodBarra, 8, 5) / 1000
        ElseIf varTipoEtiqueta = "7" Then
            varQuantMedidas = Mid(txtCodBarra, 8, 5) / 1000
        ElseIf varTipoEtiqueta = "2" Then
            varQuantMedidas = Mid(txtCodBarra, 8, 5) / 1000
        End If
    Else
        varQuantMedidas = 1
    End If
Else
    varQuantMedidas = 1
End If

'caixa fechada: entra a quantidade de unidades da caixa (Produtos.Fracionamento)
If bCaixa Then varQuantMedidas = dFatorCaixa

'adicionar registos
If txtCodProduto.Text = "1" Then
       lNovoCod = AutoNumeracao_Itens
       varIndiceItem = AutoNumeracao_Indice
       sSQL = "INSERT INTO pedidos_itens (codigo, cod_pedido, cod_produto, preco, custo, quantidade, data, tipo_venda, item, cancelado, desconto, subtotal, total) VALUES (" & _
          lNovoCod & ", " & txtCodPedido.Text & ", " & txtCodProduto.Text & ", " & Replace(CCur(var_Venda), ",", ".") & ", " & Replace(CCur(var_Custo), ",", ".") & ", " & Replace(varQuantMedidas, ",", ".") & ", '" & Format$(var_Data, "yyyy-dd-MM") & "', 'VENDA', " & varIndiceItem & ", 0, 0, ((" & Replace(CCur(var_Venda), ",", ".") & ")*(" & Replace(varQuantMedidas, ",", ".") & ")), ((" & Replace(CCur(var_Venda), ",", ".") & ")*(" & Replace(varQuantMedidas, ",", ".") & ")));"
Else
    If varUnidMed = "KG" Then
           lNovoCod = AutoNumeracao_Itens
           varIndiceItem = AutoNumeracao_Indice
           sSQL = "INSERT INTO pedidos_itens (codigo, cod_pedido, cod_produto, preco, custo, quantidade, data, tipo_venda, item, cancelado, desconto, subtotal, total) VALUES (" & _
              lNovoCod & ", " & txtCodPedido.Text & ", " & txtCodProduto.Text & ", " & Replace(CCur(var_Venda), ",", ".") & ", " & Replace(CCur(var_Custo), ",", ".") & ", " & Replace(varQuantMedidas, ",", ".") & ", '" & Format$(var_Data, "yyyy-dd-MM") & "', 'VENDA', " & varIndiceItem & ", 0, 0, ((" & Replace(CCur(var_Venda), ",", ".") & ")*(" & Replace(varQuantMedidas, ",", ".") & ")), ((" & Replace(CCur(var_Venda), ",", ".") & ")*(" & Replace(varQuantMedidas, ",", ".") & ")));"
    Else
        If itemVenda = -1 Then
           lNovoCod = AutoNumeracao_Itens
           varIndiceItem = AutoNumeracao_Indice
           sSQL = "INSERT INTO pedidos_itens (codigo, cod_pedido, cod_produto, preco, custo, quantidade, data, tipo_venda, item, cancelado, desconto, subtotal, total) VALUES (" & _
              lNovoCod & ", " & txtCodPedido.Text & ", " & txtCodProduto.Text & ", " & Replace(CCur(var_Venda), ",", ".") & ", " & Replace(CCur(var_Custo), ",", ".") & ", " & Replace(varQuantMedidas, ",", ".") & ", '" & Format$(var_Data, "yyyy-dd-MM") & "', 'VENDA', " & varIndiceItem & ", 0, 0, ((" & Replace(CCur(var_Venda), ",", ".") & ")*(" & Replace(varQuantMedidas, ",", ".") & ")), ((" & Replace(CCur(var_Venda), ",", ".") & ")*(" & Replace(varQuantMedidas, ",", ".") & ")));"
        Else
           sSQL = "UPDATE pedidos_itens SET " & _
              "quantidade = quantidade + " & Replace(varQuantMedidas, ",", ".") & ", SUBTOTAL =(" & Replace(CCur(var_Venda), ",", ".") & ")*(quantidade + " & Replace(varQuantMedidas, ",", ".") & "), TOTAL =(" & Replace(CCur(var_Venda), ",", ".") & ")*(quantidade + " & Replace(varQuantMedidas, ",", ".") & ")  WHERE (codigo = " & Grid.TextMatrix(itemVenda, 1) & ");"
        End If
    End If
End If
   
'Debug.Print sSQL
dbData.Execute sSQL

'venda por caixa: marca a linha recem criada (separa da linha de unidade do mesmo produto)
If bCaixa Then
   If varUnidMed = "KG" Or itemVenda = -1 Then dbData.Execute "UPDATE pedidos_itens SET VendaCaixa = 1 WHERE (codigo = " & lNovoCod & ");"
   If dValorCX > 0 And dFatorCaixa > 0 Then
      'total exato = no de caixas x valor da caixa (o preco unitario tem so 3 casas e pode sobrar/faltar centavo)
      Dim lCodLinhaCx As Long
      Dim sValCx As String, sFatCx As String
      If varUnidMed = "KG" Or itemVenda = -1 Then lCodLinhaCx = lNovoCod Else lCodLinhaCx = CLng(Grid.TextMatrix(itemVenda, 1))
      sValCx = Replace(CStr(CCur(dValorCX)), ",", ".")
      sFatCx = Replace(CStr(dFatorCaixa), ",", ".")
      dbData.Execute "UPDATE pedidos_itens SET subtotal = ROUND(quantidade / " & sFatCx & ", 0) * " & sValCx & ", total = ROUND(quantidade / " & sFatCx & ", 0) * " & sValCx & " WHERE (codigo = " & lCodLinhaCx & ");"
   End If
End If

LimparObjetos_Produto

End Sub

Private Function AutoNumeracao_Indice() As Long
Dim sSQL As String
Dim r As ADODB.Recordset
Dim varIndiceItem As Long

varIndiceItem = 1
sSQL = "SELECT ISNULL(MAX(item), 0) as ultimo_item FROM pedidos_itens where COD_PEDIDO = '" & Val(txtCodPedido.Text) & "' ;"
Set r = dbData.OpenRecordset(sSQL)

If Not r.BOF Then varIndiceItem = r("ultimo_item") + 1

If r.State <> 0 Then r.Close
Set r = Nothing

AutoNumeracao_Indice = varIndiceItem
End Function

Function existeVenda(ByVal CodProduto As Long, Optional ByVal bCaixa As Boolean = False) As Long
'Linha do carrinho do produto. Venda por caixa fechada fica em linha propria (pedidos_itens.VendaCaixa = 1),
'separada da linha de unidade do mesmo produto (precos diferentes). Sem a coluna, comporta-se como antes.
Dim i As Integer
Dim sCaixas As String
Dim bCarregou As Boolean

existeVenda = -1

For i = 1 To Grid.Rows - 1
   If Grid.TextMatrix(i, 2) = CodProduto Then
      If Not TemColVendaCaixa() Then
         existeVenda = i
         Exit Function
      Else
         If Not bCarregou Then
            sCaixas = CodigosLinhasCaixa()
            bCarregou = True
         End If
         If (InStr(sCaixas, "," & Grid.TextMatrix(i, 1) & ",") > 0) = bCaixa Then
            existeVenda = i
            Exit Function
         End If
      End If
   End If
Next
End Function

Private Function TemColVendaCaixa() As Boolean
'True se a coluna pedidos_itens.VendaCaixa existe (script AlterTable_PedidosItens_AddVendaCaixa); verifica uma vez
Dim r As ADODB.Recordset
If mColCaixa = 0 Then
   Set r = dbData.OpenRecordset("SELECT COL_LENGTH('pedidos_itens', 'VendaCaixa') AS c")
   If dbData.FalhouPorConexao Then Exit Function
   If IsNull(r("c")) Then mColCaixa = 2 Else mColCaixa = 1
   If r.State <> 0 Then r.Close
   Set r = Nothing
End If
TemColVendaCaixa = (mColCaixa = 1)
End Function

Private Function TemColValorCX() As Boolean
'True se a coluna Produtos_Precos.VALOR_CX existe (script AlterTable_ProdutosPrecos_AddValorCX); verifica uma vez
Dim r As ADODB.Recordset
If mColValorCX = 0 Then
   Set r = dbData.OpenRecordset("SELECT COL_LENGTH('Produtos_Precos', 'VALOR_CX') AS c")
   If dbData.FalhouPorConexao Then Exit Function
   If IsNull(r("c")) Then mColValorCX = 2 Else mColValorCX = 1
   If r.State <> 0 Then r.Close
   Set r = Nothing
End If
TemColValorCX = (mColValorCX = 1)
End Function

Private Function CodigosLinhasCaixa() As String
'codigos (pedidos_itens.codigo) das linhas de venda por caixa do pedido atual, no formato ",12,15,"
Dim r As ADODB.Recordset
CodigosLinhasCaixa = ","
If txtCodPedido.Text = "" Then Exit Function
Set r = dbData.OpenRecordset("SELECT codigo FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (VendaCaixa = 1);")
Do While Not r.EOF
   CodigosLinhasCaixa = CodigosLinhasCaixa & r("codigo") & ","
   r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
End Function

Private Function QuantNoCarrinho(ByVal CodProduto As Long, Optional ByVal lExcluirCodigo As Long = 0) As Double
'soma a quantidade do produto em todas as linhas do carrinho (unidade + caixa); lExcluirCodigo = linha a desconsiderar (edicao)
Dim i As Integer
For i = 1 To Grid.Rows - 1
   If Grid.TextMatrix(i, 2) = CodProduto Then
      If lExcluirCodigo = 0 Or Val(Grid.TextMatrix(i, 1)) <> lExcluirCodigo Then
         If IsNumeric(Grid.TextMatrix(i, 5)) Then QuantNoCarrinho = QuantNoCarrinho + CDbl(Grid.TextMatrix(i, 5))
      End If
   End If
Next
End Function

Private Function LocalizarPorEANCaixa(ByVal sEAN As String) As ADODB.Recordset
'Procura o produto pelo EAN da CAIXA fechada (Produtos.EANCaixa). Achando, devolve o produto da unidade e, se
'Fracionamento > 1, liga mVendaCaixa/mFatorCaixa (a venda entra com a quantidade da caixa, preco de atacado).
Dim r As ADODB.Recordset
Dim dFator As Double
Set LocalizarPorEANCaixa = Nothing
mVendaCaixa = False
mFatorCaixa = 1
If Not TemColVendaCaixa() Then Exit Function    'sem a coluna nova nao da pra separar as linhas: nao trata caixa
sEAN = Trim$(sEAN)
If sEAN = "" Or Not IsNumeric(sEAN) Then Exit Function

Set r = dbData.OpenRecordset("SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, produtos.Fracionamento AS vFracao " & _
   "FROM produtos WHERE (produtos.EANCaixa = '" & Replace(sEAN, "'", "''") & "') AND (produtos.ativo = 1) ORDER BY produtos.codigo;")
If r.BOF Then
   If r.State <> 0 Then r.Close
   Set r = Nothing
   Exit Function
End If
dFator = Val(Replace(CStr(ValidateNull(r("vFracao"))), ",", "."))
If dFator > 1 Then
   mVendaCaixa = True
   mFatorCaixa = dFator
End If
Set LocalizarPorEANCaixa = r
End Function

Function ArredondaCentavos(Valor As String) As String
   ArredondaCentavos = ((Int(Valor * 20)) + IIf(Int((Valor * 20)) <> (Valor * 20), 1, 0)) / 20
End Function

Private Function AutoNumeracao_Itens() As Long
   Dim sSQL As String
   Dim r As ADODB.Recordset
   'Dim lNovoCod As Long
   
   lNovoCod = 1
   sSQL = "SELECT ISNULL(MAX(codigo), 0) as ultimo_item FROM pedidos_itens;"
   Set r = dbData.OpenRecordset(sSQL)
   
   If Not r.BOF Then lNovoCod = r("ultimo_item") + 1
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   AutoNumeracao_Itens = lNovoCod
End Function

Private Function AutoNumeracao_LOG() As Long
   Dim sSQL As String
   Dim r As ADODB.Recordset
   'Dim lNovoCod As Long
   
   lNovoCod = 1
   sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultimo_log FROM log;"
   Set r = dbData.OpenRecordset(sSQL)
   If Not r.BOF Then lNovoCod = r("ultimo_log") + 1
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   AutoNumeracao_LOG = lNovoCod
End Function

Private Function Autonumeracao_Cashback() As Long
'Dim sSQL As String
'Dim r As ADODB.Recordset
'Dim lNovoCod As Long

sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultimo_Cashback FROM Pedidos_Cashback WITH (UPDLOCK, HOLDLOCK);"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then lNovoCod = r("ultimo_Cashback") + 1
If r.State <> 0 Then r.Close
Set r = Nothing

Autonumeracao_Cashback = lNovoCod
End Function

Private Function Autonumeracao_Parcelas() As Long
'Dim sSQL As String
'Dim r As ADODB.Recordset
'Dim lNovoCod As Long

sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultima_parcela FROM parcelas WITH (UPDLOCK, HOLDLOCK);"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then lNovoCod = r("ultima_parcela") + 1
If r.State <> 0 Then r.Close
Set r = Nothing

Autonumeracao_Parcelas = lNovoCod
End Function
Private Function AutoNumeracao_Pedido() As Long
'Dim sSQL As String
'Dim r As ADODB.Recordset
'Dim lNovoCod As Long

'pegar o código do ultimo pedido
lNovoCod = 1
sSQL = "SELECT ISNULL(MAX(cod_pedido), 0) AS ultimo FROM pedidos WITH (UPDLOCK, HOLDLOCK);"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then lNovoCod = r("ultimo") + 1
If r.State <> 0 Then r.Close
Set r = Nothing

AutoNumeracao_Pedido = lNovoCod
End Function



Private Sub Calcular_Desconto()
'SABER O VALOR DO DESCONTO=====================================================
'If cboTipoPgto.Text = "À VISTA" Then
'        If vValorDescFixoAV <> "0,00" Then
'           If txtDesc.Text <> vValorDescFixoAV And txtDesc.Text <> "0,00" Then
'                txtDesc.Text = Format(txtDesc, ocMONEY)
'           ElseIf txtDesc.Text <> vValorDescFixoAV And txtDesc.Text = "0,00" Then
'                txtDesc.Text = Format(vValorDescFixoAV, ocMONEY)
'           ElseIf txtDesc.Text = vValorDescFixoAV And txtDesc.Text = "0,00" Then
'                txtDesc.Text = Format(vValorDescFixoAV, ocMONEY)
'           End If
'        Else
'           txtDesc.Text = Format(txtDesc, ocMONEY)
'        End If
'ElseIf cboTipoPgto.Text = "À PRAZO" Then
'        If vValorDescFixoAP <> "0,00" Then
'           If txtDesc.Text <> vValorDescFixoAP And txtDesc.Text <> "0,00" Then
'                txtDesc.Text = Format(txtDesc, ocMONEY)
'           ElseIf txtDesc.Text <> vValorDescFixoAP And txtDesc.Text = "0,00" Then
'                txtDesc.Text = Format(vValorDescFixoAP, ocMONEY)
'           ElseIf txtDesc.Text = vValorDescFixoAP And txtDesc.Text = "0,00" Then
'                txtDesc.Text = Format(vValorDescFixoAP, ocMONEY)
'           End If
'        Else
'           txtDesc.Text = Format(txtDesc, ocMONEY)
'        End If
'ElseIf cboTipoPgto.Text = "ORÇAMENTO" Then
'    If cboFormaPgto.Text <> "3 - CARTÃO - DÉBITO" And cboFormaPgto.Text <> "4 - CARTÃO - CRÉDITO" Then
'        If vValorDescFixoAV <> "0,00" Then
'           txtDesc.Text = Format(vValorDescFixoAV, ocMONEY)
'        Else
'           txtDesc.Text = Format(txtDesc, ocMONEY)
'        End If
'    Else
'        txtDesc.Text = Format(txtDesc, ocMONEY)
'    End If
'End If

'CALCULAR O VALOR DAS PARCELAS
If txtSubtotal.Text = "" Or txtSubtotal.Text = "0,00" Then Exit Sub
If txtDesc.Text = "" Then txtDesc.Text = FormatNumber(0, 2)
If txtAcresc.Text = "" Then txtAcresc.Text = FormatNumber(0, 2)
If txtFrete.Text = "" Then txtFrete.Text = FormatNumber(0, 2)

Dim varValorSubTotalDebito As Currency
Dim varValorSubTotalCredito As Currency
Dim varSubTotalBruto As Currency
Dim varSubTotalLiquido As Currency

varSubTotalBruto = txtSubtotal.Text

'If cboformaPgto.Text = "3 - CARTÃO - DÉBITO" Then
'   If txtDesc.Text <> "0,00" And txtAcresc.Text = "0,00" Then     'com desconto sem acrescimo
'      If optDescRS.Value = True Then
'         varSubTotalBruto = Format(CCur(txtSubTotal.Text) - CCur(txtDesc.Text), ocMONEY)
'      ElseIf optDescPorc.Value = True Then
'         varSubTotalBruto = Format(CCur(txtSubTotal.Text) - ((CCur(txtSubTotal.Text) * CCur(txtDesc.Text)) / 100), ocMONEY)
'      End If
'   ElseIf txtAcresc.Text <> "0,00" And txtDesc.Text = "0,00" Then    'sem desconto com acrescim0
'      If optAscrescRS.Value = True Then
'         varSubTotalBruto = Format(CCur(txtSubTotal.Text) + CCur(txtAcresc.Text), ocMONEY)
'      ElseIf optAscrescPorc.Value = True Then
'         varSubTotalBruto = Format(CCur(txtSubTotal.Text) + ((CCur(txtSubTotal.Text) * CCur(txtAcresc.Text)) / 100), ocMONEY)
'      End If
'   Else
'      varSubTotalBruto = Format(txtSubTotal.Text, ocMONEY)
'   End If

'    Dim varValorTaxaDebito As Currency
    
'    If varConfCartaodebito = "1" Then
'        Set oCfg = sysConfig("ACRESC_DEBITO_VALOR")
'        varValorTaxaDebito = oCfg.Value
'        Set oCfg = Nothing
        
'        varValorSubTotalDebito = Format(CCur(varSubTotalBruto) + ((CCur(varSubTotalBruto) * CCur(varValorTaxaDebito)) / 100), ocMONEY)
'    Else
'        varValorSubTotalDebito = CCur(varSubTotalBruto)
'    End If

'    txtTotalDesc.Text = Format(varValorSubTotalDebito, ocMONEY)
'    txtValorRest.Text = Format(varValorSubTotalDebito, ocMONEY) 'esse
    
'ElseIf cboformaPgto.Text = "4 - CARTÃO - CRÉDITO" Or cboFormaPgtoEntrada.Text = "4 - CARTÃO - CRÉDITO" Then
'   'txtDesc.Text = "0,00"
'   If txtDesc.Text <> "0,00" And txtAcresc.Text = "0,00" Then     'com desconto sem acrescimo
'      If optDescRS.Value = True Then
'         varSubTotalBruto = Format(CCur(txtSubTotal.Text) - CCur(txtDesc.Text), ocMONEY)
'      ElseIf optDescPorc.Value = True Then
'         varSubTotalBruto = Format(CCur(txtSubTotal.Text) - ((CCur(txtSubTotal.Text) * CCur(txtDesc.Text)) / 100), ocMONEY)
'      End If
'   ElseIf txtAcresc.Text <> "0,00" And txtDesc.Text = "0,00" Then    'sem desconto com acrescim0
'      If optAscrescRS.Value = True Then
'         varSubTotalBruto = Format(CCur(txtSubTotal.Text) + CCur(txtAcresc.Text), ocMONEY)
'      ElseIf optAscrescPorc.Value = True Then
'         varSubTotalBruto = Format(CCur(txtSubTotal.Text) + ((CCur(txtSubTotal.Text) * CCur(txtAcresc.Text)) / 100), ocMONEY)
'      End If
'   Else
'      varSubTotalBruto = Format(txtSubTotal.Text, ocMONEY)
'   End If

'    Dim varValorTaxaCredito As Currency
    
'    If varConfCartaoCredito = "1" Then
'        Set oCfg = sysConfig("ACRESC_CREDITO_VALOR")
'        varValorTaxaCredito = oCfg.Value
'        Set oCfg = Nothing
        
'        varValorSubTotalCredito = Format(CCur(varSubTotalBruto) + ((CCur(varSubTotalBruto) * CCur(varValorTaxaCredito)) / 100), ocMONEY)
'    Else
'        varValorSubTotalCredito = CCur(varSubTotalBruto)
'    End If

'    txtTotalDesc.Text = Format(varValorSubTotalCredito, ocMONEY)
'    txtValorRest.Text = Format(varValorSubTotalCredito, ocMONEY) 'esse
    
    
'Else
   Dim vFrete As Currency
vFrete = CCur(txtFrete.Text)

If txtDesc.Text <> "0,00" And txtAcresc.Text = "0,00" Then     'com desconto sem acrescimo
      
      If optDescRS.Value = True Then
         txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) - CCur(txtDesc.Text) + vFrete, 2)
      ElseIf optDescPorc.Value = True Then
         'txtTotalDesc.Text = Format(CCur(txtSubTotal.Text) - ((CCur(txtSubTotal.Text) * CDbl(txtDesc.Text)) / 100), ocMONEY)
         txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) - Round(((CCur(txtSubtotal.Text) * CCur(txtDesc.Text)) / 100), 2) + vFrete, 2)
      End If
   ElseIf txtAcresc.Text <> "0,00" And txtDesc.Text = "0,00" Then    'sem desconto com acrescim0
      If optAscrescRS.Value = True Then
         txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) + CCur(txtAcresc.Text) + vFrete, 2)
      ElseIf optAscrescPorc.Value = True Then
         txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) + ((CCur(txtSubtotal.Text) * CDbl(txtAcresc.Text)) / 100) + vFrete, 2)
      End If
      
      
   ElseIf txtAcresc.Text <> "0,00" And txtDesc.Text <> "0,00" Then    'com desconto com acrescim0
    'ACRESCIMO
    Dim vDesc As Currency
    Dim vAcresc As Currency
    Dim vTotDescAcresc As Currency

    'desconto e acrescimo sao sempre calculados cada um contra o SUBTOTAL bruto, nunca um
    'sobre o valor liquido do outro - mesmo criterio que varValorRealDesc/varValorRealAcresc
    'ja usam mais na frente (cmdFinalizar_Click) pra gravar ValorDescReal/ValorAcrescReal.
    'Antes, quando o acrescimo era %, calculava sobre o valor ja descontado (vDesc), divergindo
    'do ValorAcrescReal real e deixando txtTotalDesc (usado no total/pagamento) menor que o
    'total real da nota - SEFAZ rejeitava "Total dos pagamentos menor que o valor total da nota"
    If optDescRS.Value = True Then
        vDesc = CCur(txtDesc.Text)
    Else
        vDesc = Round(((CCur(txtSubtotal.Text) * CCur(txtDesc.Text)) / 100), 2)
    End If

    If optAscrescRS.Value = True Then
        vAcresc = CCur(txtAcresc.Text)
    Else
        vAcresc = Round(((CCur(txtSubtotal.Text) * CCur(txtAcresc.Text)) / 100), 2)
    End If

    vTotDescAcresc = CCur(txtSubtotal.Text) - vDesc + vAcresc + vFrete
    txtTotalDesc.Text = FormatNumber(vTotDescAcresc, 2)
   Else
      txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) + vFrete, 2)
   End If
'End If
   
   Mostrar_ValorRestante

If optDescRS.Value = True Then      'desconto em dinheiro
    If txtDesc.Text = "0,00" Then
        'txtDescItens.Text = FormatNumber(0, 2)
        vDescItensVenda = FormatNumber(0, 2)
    Else
        'converter o desconto em dinheiro em porcentagem - baseado no valor do desconto
        'contra o subtotal. NAO pode usar txtTotalDesc aqui: com acrescimo junto, ele reflete
        'o total liquido (subtotal - desconto + acrescimo), contaminando a % com o acrescimo
        'e podendo gerar desconto negativo rateado num item (achado com desconto R$ 2,00 +
        'acrescimo R$ 8,00 - SEFAZ rejeitou: Total do Desconto difere do somatorio dos itens)
        If txtDesc.Text = "" Then Exit Sub
        If txtSubtotal.Text = "" Then Exit Sub

        Dim varValorDescProc As Double
        Dim A As Currency

        A = txtSubtotal.Text

        varValorDescProc = (CCur(txtDesc.Text) / CCur(A)) * 100
        vDescItensVenda = Abs(FormatNumber(varValorDescProc, 2))
        vDescItensVenda = FormatNumber(vDescItensVenda, 2)
    End If
   
Else
    'txtDescItens.Text = FormatNumber(txtDesc.Text, 2)
    vDescItensVenda = FormatNumber(txtDesc.Text, 2)
End If

'MsgBox vDescItensVenda

Calcular_Troco
End Sub
Private Sub Calcular_Parcelas()
If txtTotalDesc.Text = "0,00" Or txtValorRest.Text = "0,00" Or cboQuantParc.Text = "" Then Exit Sub

Dim var_ValorRest As Currency
Dim QUANT As Integer
Dim RESULTADO As Currency

var_ValorRest = txtValorRest.Text
If cboQuantParc.Text = "0" Then cboQuantParc.Text = "1"
QUANT = cboQuantParc.Text

RESULTADO = CCur(var_ValorRest / QUANT)
txtValorParc = Format(RESULTADO, ocMONEY)
End Sub

Private Sub Calcular_Total()
Dim var_Quant As Double
Dim var_VALOR As Currency, var_Total As Currency

If LTrim(txtQuant) = "," Then txtQuant.Text = "0,"
If txtQuant.Text = "0," Then
    txtQuant.SelStart = Len(txtQuant.Text)
End If

If LTrim(txtValor) = "," Then txtValor.Text = "0,"
If txtValor.Text = "0," Then
    txtValor.SelStart = Len(txtValor.Text)
End If

If txtQuant.Text = "" Then var_Quant = 1 Else var_Quant = txtQuant.Text
If txtValor.Text = "" Then var_VALOR = 0 Else var_VALOR = txtValor.Text

var_Total = var_VALOR * var_Quant
txtTotal.Text = Format(var_Total, ocMONEY)
End Sub

Private Sub Calcular_Troco()
Dim VAR_GERAL As Currency, VAR_RECEBIDO As Currency, var_Troco As Currency

If txtTotalDesc.Text = "" Or txtRecebido.Text = "" Then Exit Sub

If txtRecebido.Text = "0,00" Or txtRecebido.Text = "" Then
   txtTroco.Text = Format(0, ocMONEY)
   txtRecebido.Text = Format(0, ocMONEY)
Else
   VAR_GERAL = txtTotalDesc.Text
   VAR_RECEBIDO = txtRecebido.Text
    If VAR_RECEBIDO > VAR_GERAL Then
        var_Troco = VAR_RECEBIDO - VAR_GERAL
    Else
        var_Troco = 0
    End If
   txtTroco.Text = Format(var_Troco, ocMONEY)
End If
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

Private Sub FormatarGrid_Produtos(rTabela As ADODB.Recordset)
   Dim i As Integer
   Dim bCx As Boolean
   
   With Grid
      .Clear
      .Cols = 7
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 0
      .ColWidth(3) = 6050
      .ColWidth(4) = 900
      .ColWidth(5) = 750
      .ColWidth(6) = 900
      
      For i = 0 To .Cols - 1
         .Col = i
         .Row = 0
         .CellFontBold = True
      Next
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "COD_PRODUTO"
      .TextMatrix(0, 3) = "DESCRIMINAÇÃO"
      .TextMatrix(0, 4) = "PREÇO"
      .TextMatrix(0, 5) = "QTDE"
      .TextMatrix(0, 6) = "TOTAL"
      .Redraw = False
      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            .TextMatrix(.Rows - 1, 1) = rTabela("codigo")
            .TextMatrix(.Rows - 1, 2) = rTabela("cod_produto")
            
            If tipoEmpresa = 4 Then
               .TextMatrix(.Rows - 1, 3) = rTabela("descricao") & " /  " & rTabela("var_tam") & " / " & rTabela("var_fab")
            Else
               .TextMatrix(.Rows - 1, 3) = rTabela("descricao") & " /  " & rTabela("var_fab") & " / " & rTabela("var_ref")
            End If
            
            .TextMatrix(.Rows - 1, 4) = Format(rTabela("preco"), ocMONEY)
            .TextMatrix(.Rows - 1, 5) = rTabela("quantidade")
            .TextMatrix(.Rows - 1, 6) = Format(rTabela("total"), ocMONEY)

            'marca a linha vendida por caixa fechada (quantidade continua em unidades)
            bCx = False
            On Error Resume Next
            bCx = (CLng(rTabela("vCx")) <> 0)
            On Error GoTo 0
            If bCx Then .TextMatrix(.Rows - 1, 3) = .TextMatrix(.Rows - 1, 3) & "  [CAIXA]"
            
            rTabela.MoveNext
            .Rows = .Rows + 1
            i = i + 1
         Loop
      End If
      
      .Rows = .Rows - 1
      .Redraw = True
   End With
   
   txtTotalGeral.Text = Format(SomaGrid(Grid, 6), ocMONEY)
End Sub
Private Sub Imprimir_CupomGuilhotina()
   'On Error GoTo Tratar_Erro
   Dim sSQL As String
   Dim r As ADODB.Recordset
   Dim rP As ADODB.Recordset
   Dim rPR As ADODB.Recordset
   Dim rI As ADODB.Recordset
   Dim rF As ADODB.Recordset
   Dim rParc As ADODB.Recordset
   
   Dim i As Integer
   Dim f As Integer
   
   If txtCodPedido.Text = "" Then Exit Sub
   
   sSQL = "SELECT TOP 1 * FROM empresa ORDER BY fantasia;"
   Set r = dbData.OpenRecordset(sSQL)
   
   'consultar funcionario do pedido
   Set rP = dbData.OpenRecordset("SELECT cod_funcionario, TIPO_PAGAMENTO, PAGAMENTO FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");")
   Set rPR = dbData.OpenRecordset("SELECT * FROM Pedidos_Recebedor WHERE (cod_pedido = " & txtCodPedido.Text & ");")
   Set rF = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rP("cod_funcionario") & ");")
   Set rParc = dbData.OpenRecordset("SELECT COD_PEDIDO, NUMERO, PAGAMENTO, DATA, VALOR_FINAL, (CASE WHEN FORMA_PGTO = 'CARTAO' THEN (CASE WHEN TIPO_CARTAO = 'D' THEN 'CARTÃO DÉBITO' ELSE 'CARTÃO CRÉDITO' END) ELSE isnull(FORMA_PGTO, '') END) AS varFormaPgto FROM parcelas WHERE (cod_pedido = " & txtCodPedido.Text & ") order by NUMERO;")
   
   'Recupera um número de arquivo disponível
   f = FreeFile()
   
   'pegar o nome da impressora no ini
   'Dim oIni As Ini 'desativei aqui 09/11/22
   ''Dim var_ImpTermica As String
   
   Set oIni = New ini
   oIni.arquivo = appPathApp & "config.ini"
   var_ImpTermica = oIni.LerTexto("IMPRESSORA_TERMICA", "impressora")
   Set oIni = Nothing
   
   Dim Prt As Printer
   Dim oldPrinter As String
   
   'Armazena o nome da impressora atual
   oldPrinter = Printer.DeviceName
   
   ' Find and use the printer just selected in the ListBox
   For Each Prt In Printers
      If Prt.DeviceName = var_ImpTermica Then
         Set Printer = Prt
         Exit For
      End If
   Next
   
      With Printer
         .ScaleMode = vbPixels
         .PaintPicture imLogoCupom.Picture, 100, 0, 372, 150
         
         For i = 1 To 6
            Printer.Print " "
         Next
         
         .ScaleMode = vbCentimeters
         .FontName = "courier new"
         '.PrintQuality = vbPRPQHigh
         
         Fonte 8, False, False
         Printer.Print String(40, "-")
         Fonte 10, True, False
         Printer.Print Tab((35 - Len(r("fantasia"))) / 2); r("fantasia")   'Esse /2 é p/ centralizar
         Fonte 10, False, False
         'Printer.Print Tab((35 - Len(r("razao"))) / 2); r("razao")
         Printer.Print " "
         Fonte 8, False, False
         Printer.Print r("endereco") & ", " & r("cidade") & "-" & r("estado")
         Printer.Print "FONE: "; r("telefone") & " - " & r("celular") & ""                                        '& " - (89) 9986-3739"
         Fonte 8, False, False
         Printer.Print "CNPJ:"; r("cnpj") & "  IE:" & r("ie")
         Printer.Print " "
         
         Fonte 10, True, False
         If cboTipoPgto.Text = "ORÇAMENTO" Then
            Printer.Print Tab(10); "O R Ç A M E N T O"
         ElseIf cboTipoPgto.Text = "CONSIGNADO" Then
            Printer.Print Tab(10); "C O N S I G N A D O"
         Else
            Printer.Print Tab(10); "CUPOM DE VENDA"
         End If
         
         Fonte 8, False, False
         Printer.Print Tab(2); Format(Date, "dd/mm/yy"); " "; Format(Time, "hh:mm"); " "; "CÓD:"; Format(txtCodPedido.Text, "000000"); " "; rF("nome")

         Fonte 8, False, False
         Printer.Print Tab(2); "Tipo de Pgto:"; rP("TIPO_PAGAMENTO"); "  "; "Forma:"; rP("PAGAMENTO")

         Fonte 8, False, False
         Printer.Print String(40, "-")
         Printer.Print Tab(0); "DESCRIÇÃO";
         Printer.Print Tab(20); "PREÇO";
         Printer.Print Tab(26); "QTDE";
         Printer.Print Tab(35); "TOTAL"
         Printer.Print String(40, "-")
         
         sSQL = "SELECT pedidos_itens.codigo, pedidos_itens.cod_pedido, pedidos_itens.preco, pedidos_itens.quantidade, (pedidos_itens.preco * pedidos_itens.quantidade) as total, produtos.descricao " & _
            "FROM pedidos_itens INNER JOIN produtos ON pedidos_itens.cod_produto = produtos.codigo " & _
            "WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ") ORDER BY pedidos_itens.codigo DESC;"
         Set rI = dbData.OpenRecordset(sSQL)
         
         Do While Not rI.EOF
            '---------------imprime os dados da tabela----------------------------
            Printer.Print Tab(0); rI("descricao");
            Printer.Print Tab(19); Format$(Format$(rI("preco"), "0.00"), "@@@@@@@");
            Printer.Print Tab(26); Format$(Format$(rI("quantidade"), "0.000"), "@@@@@@@");
            Printer.Print Tab(33); Format$(Format$(rI("total"), "0.00"), "@@@@@@@")
            
            rI.MoveNext                 'vai para o proximo registro
         Loop
         
         Printer.Print String(40, "-")

            Fonte 8, False, False
            Printer.Print Tab(0); "*** PARCELAS ***";
            Printer.Print Tab(0); "No.";
            If cboTipoPgto.Text = "À PRAZO" Then
                Printer.Print Tab(5); "VENC.";
            Else
                Printer.Print Tab(5); "PGTO";
            End If
            Printer.Print Tab(17); "VALOR";
            Printer.Print Tab(25); "FORMA"
         
             Do While Not rParc.EOF
                Printer.Print Tab(0); rParc("NUMERO");
                If cboTipoPgto.Text = "À PRAZO" Then
                    Printer.Print Tab(5); Format$(Format$(rParc("DATA"), "dd/mm/yy"), "@@@@@@@");
                Else
                    Printer.Print Tab(5); Format$(Format$(rParc("PAGAMENTO"), "dd/mm/yy"), "@@@@@@@");
                End If
                Printer.Print Tab(15); Format$(Format$(rParc("VALOR_FINAL"), "0.00"), "@@@@@@@");
                Printer.Print Tab(25); rParc("varFormaPgto")
                
                rParc.MoveNext                 'vai para o proximo registro
            Loop
         
            For i = 1 To 1
               Printer.Print " "
            Next
         
         If cboTipoPgto.Text = "À PRAZO" Then
            'sub-total
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "SubTotal: ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtSubtotal.Text, "0.00"), "@@@@@@@@")
            
            'desconto
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "Desc.(%): ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtDesc.Text, "0.00"), "@@@@@@@@")
            
            'total
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "Total: ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtTotalDesc.Text, "0.00"), "@@@@@@@@")
            
         ElseIf cboTipoPgto.Text = "À VISTA" Then
         
            'sub-total
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "SubTotal: ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtSubtotal.Text, "0.00"), "@@@@@@@@")
            
            'desconto
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "Desc.(%): ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtDesc.Text, "0.00"), "@@@@@@@@")
            
            'total
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "Total: ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtTotalDesc.Text, "0.00"), "@@@@@@@@")
            
            Printer.Print
            
            'Recebido
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "Receb.: ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtRecebido.Text, "0.00"), "@@@@@@@@")
            
            'Troco
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "Troco: ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtTroco.Text, "0.00"), "@@@@@@@@")
         ElseIf cboTipoPgto.Text = "ORÇAMENTO" Then
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "SubTotal: ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtSubtotal.Text, "0.00"), "@@@@@@@@")
            
            'desconto
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "Desc.(%): ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtDesc.Text, "0.00"), "@@@@@@@@")
            
            'total
            Fonte 8, False, False
            Printer.Print Tab(0); Tab(20); "Total: ";
            
            Fonte 10, True, False
            Printer.Print Tab(25); Format$(Format$(txtTotalDesc.Text, "0.00"), "@@@@@@@@")
            
            Printer.Print
            
            'Recebido
            'Fonte 8, False, False
            'Printer.Print Tab(0); Tab(20); "Receb.: ";
            
            'Fonte 10, True, False
            'Printer.Print Tab(25); Format$(Format$(txtRecebido.Text, "0.00"), "@@@@@@@@")
            
            'Troco
            'Fonte 8, False, False
            'Printer.Print Tab(0); Tab(20); "Troco: ";
            
            'Fonte 10, True, False
            'Printer.Print Tab(25); Format$(Format$(txtTroco.Text, "0.00"), "@@@@@@@@")
         End If
         
         Printer.Print
         
         Fonte 8, False, False
         If cboTipoPgto.Text <> "CONSIGNADO" Then
            Printer.Print Tab((40 - Len("ESTE CUPOM NÃO TEM VALOR FISCAL")) / 2); "ESTE CUPOM NÃO TEM VALOR FISCAL"
         Else
            Printer.Print Tab((40 - Len("[AVISO]: O produto deverá ser entregue")) / 2); "[AVISO]: O produto deverá ser entregue"
         End If
         
         Fonte 8, False, False
         
         If cboTipoPgto.Text <> "CONSIGNADO" Then
            Printer.Print Tab((40 - Len("Obrigado pela preferência")) / 2); "Obrigado pela preferência"
         Else
            Printer.Print Tab((40 - Len("no máximo em 24 horas.")) / 2); "no máximo em 24 horas."
         End If
         
         For i = 1 To 4
               Printer.Print " "
         Next
         
        If cboTipoPgto.Text <> "ORÇAMENTO" Then
            Printer.Print Tab((40 - Len("______________________________________")) / 2); "______________________________________"
            Printer.Print Tab((40 - Len(cboCliente.Text)) / 2); cboCliente.Text
            If cboTipoPgto.Text <> "CONSIGNADO" Then
                If cboTipoPgto.Text = "À PRAZO" Then
                    Printer.Print Tab((40 - Len("VENCIMENTO:" & mskInicio.Text)) / 2); "Pagar em:" & Format(mskInicio.Text, "dd/mm/yy")
                Else
                    Printer.Print Tab((40 - Len("VENCIMENTO:" & mskInicio.Text)) / 2); "Pago em:" & Format(mskInicio.Text, "dd/mm/yy")
                End If
            Else
                Printer.Print Tab((40 - Len("DATA:" & Date)) / 2); "Recebido em:" & Format(Date, "dd/mm/yy")
            End If
        End If
        
        For i = 1 To 2
            Printer.Print " "
        Next
        
        'DADOS DO RECECEDOR
        If cboTipoPgto.Text <> "ORÇAMENTO" And cboTipoPgto.Text <> "CONSIGNADO" Then
            If vDeclararRecebedor = "SIM" Then
                If Not rPR.EOF Then
                    Printer.Print Tab((40 - Len("______________________________________")) / 2); "______________________________________"
                    Printer.Print Tab((40 - Len(rPR("Recebedor"))) / 2); rPR("Recebedor")
                    Printer.Print Tab((40 - Len("RECEBEDOR")) / 2); "RECEBEDOR"
                    Printer.Print Tab((40 - Len("Recebido em:" & Date)) / 2); "Recebido em:" & Format(Date, "dd/mm/yy")
                End If
            End If
        End If
        

         'For i = 1 To 10
         'Print #f, ""
         'Next
        
      Close #f
      .EndDoc
      'rsPedidos.Close
      'rsFunc.Close
      'RS.Close
      'BD.Close
   End With
   
Tratar_Erro:
   ' Atribui a impressora inicial
   'For Each Prt In Printers
   '   If Prt.DeviceName = oldPrinter Then
   '      Set Printer = Prt
   '      Exit For
   '   End If
   'Next
   
   If Not r Is Nothing Then If r.State <> 0 Then r.Close
   If Not rP Is Nothing Then If rP.State <> 0 Then rP.Close
   If Not rPR Is Nothing Then If rPR.State <> 0 Then rPR.Close
   If Not rI Is Nothing Then If rI.State <> 0 Then rI.Close
   If Not rF Is Nothing Then If rF.State <> 0 Then rF.Close
   If Not rParc Is Nothing Then If rParc.State <> 0 Then rParc.Close
   
   'If Err.Number = 52 Then
    '  ShowMsg "Impressora não esta pronta ou está com problemas, Verifique !!!", vbInformation
    '  Printer.KillDoc
    '  Exit Sub
   'End If
End Sub
Private Sub Imprimir_CupomSerrilha()
   'On Error GoTo TrataErro
   Dim sSQL As String
   Dim r As ADODB.Recordset
   Dim rP As ADODB.Recordset
   Dim rI As ADODB.Recordset
   Dim rF As ADODB.Recordset
   
   Dim i As Integer
   Dim f As Integer
   
   sSQL = "SELECT TOP 1 * FROM empresa ORDER BY fantasia;"
   Set r = dbData.OpenRecordset(sSQL)
   
   'consultar funcionario do pedido
   Set rP = dbData.OpenRecordset("SELECT * FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");")
   Set rF = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rP("cod_funcionario") & ");")
   
   f = FreeFile()
   
   'Open "LPT1" For Output As #1
   Open "\\BALCAO01\termica" For Output As #f
      Print #f, Chr$(27) & Chr(15)
      Print #f, Spc(0); "----------------------------------------------------------------"
      Print #f, Tab((60 - Len(r("fantasia"))) / 2); r("fantasia")
      Print #f, Tab((60 - Len(r("razao"))) / 2); r("razao")
      Print #f, Tab((60 - Len(r("endereco") & ", " & r("cidade") & "-" & r("estado"))) / 2); r("endereco") & ", " & r("cidade") & "-" & r("estado")
      Print #f, Tab((60 - Len(r("telefone"))) / 2); r("telefone")
      Print #f, Tab((60 - Len(r("cnpj") & "  IE:" & r("ie"))) / 2); r("cnpj") & "  IE:" & r("ie")
      Print #f, ""
      Print #f, Spc(0); Format(Date, "dd/mm/yy"); Spc(3); Format(Time, "hh:mm"); Spc(4); "No. Cupom:"; Spc(1); Format(txtCodPedido.Text, "000000"); Spc(3); "Usuario:"; Spc(1); rF("nome")
      Print #f, ""
      Print #f, Spc(0); "                       C   U   P   O   M                     "
      Print #f, Spc(0); "----------------------------------------------------------------"
      Print #f, Tab(0); "DESCRICAO"; Tab(40); "PRECO"; Tab(48); "QUANT"; Tab(56); "TOTAL"
      Print #f, Spc(0); "----------------------------------------------------------------"

         sSQL = "SELECT pedidos_itens.codigo, pedidos_itens.cod_pedido, pedidos_itens.preco, pedidos_itens.quantidade, (pedidos_itens.preco * pedidos_itens.quantidade) as total, produtos.descricao " & _
            "FROM pedidos_itens INNER JOIN produtos ON pedidos_itens.cod_produto = produtos.codigo " & _
            "WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ") ORDER BY pedidos_itens.codigo DESC;"
         Set rI = dbData.OpenRecordset(sSQL)
      
      Do While Not rI.EOF
         Print #f, Tab(0); rI("descricao"); Tab(38); Format$(Format$(r("preco"), "0.00"), "@@@@@@@"); Tab(46); Format$(Format$(rI("quantidade"), "0.000"), "@@@@@@@"); Tab(54); Format$(Format$(rI("total"), "0.00"), "@@@@@@@")
         rI.MoveNext
      Loop
      
      Print #f, Spc(0); "----------------------------------------------------------------"
      Print #f, Tab(45); "TOTAL: "; Tab(54); Format$(Format$(txtTotalDesc.Text, "0.00"), "@@@@@@@@")
      Print #f, ""
      Print #f, Tab((60 - Len("ESTE CUPOM NAO TEM VALOR FISCAL")) / 2); "ESTE CUPOM NAO TEM VALOR FISCAL"
      Print #f, Tab((60 - Len("Obrigado pela preferencia")) / 2); "Obrigado pela preferencia"
      Print #f, ""
      Print #f, ""
      Print #f, ""
      Print #f, ""
      Print #f, ""
      Print #f, ""
      Print #f, ""
      Print #f, ""
   Close #f
   
   If Not r Is Nothing Then If r.State <> 0 Then r.Close
   If Not rP Is Nothing Then If rP.State <> 0 Then rP.Close
   If Not rI Is Nothing Then If rI.State <> 0 Then rI.Close
   If Not rF Is Nothing Then If rF.State <> 0 Then rF.Close
   

'TrataErro:
   'MsgBox Err.Description, vbCritical, "Erro no Sistema, Impressora Inoperante"
End Sub

Private Sub Fonte(tamanho As Byte, Negrito As Boolean, Italico As Boolean) 'Altera a fonte
   Printer.FontSize = tamanho
   Printer.FontBold = Negrito
   Printer.FontItalic = Italico
End Sub

Private Sub LimparGrid_Pedido()
Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT * FROM pedidos_itens WHERE 0 = 1;"
Set r = dbData.OpenRecordset(sSQL)
FormatarGrid_Produtos r
If Not r.State <> 0 Then r.Close
Set r = Nothing

lblQuantTipo.Caption = ""
End Sub

Private Sub LimparObjetos_Pedido()
'txtTotalGeral.Text = ""
txtRecebido.Text = ""
txtTroco.Text = ""
lblDesc.Caption = ""
txtValor.Text = ""
txtQuant.Text = ""
txtTotal.Text = ""
cmdFinalizarAvista.Visible = True
cmdFinalizarPrazo.Visible = True
cmdCancelarPedido.Visible = True
cmdRemover.Visible = True
If lblEstornar.Caption <> "ESTORNO" Then cmdOrçamento.Visible = True
cmdAvancado.Visible = True
cmdFechar.Visible = True
cmdFinalizar.Visible = True
cmdCancelar.Visible = True
'cmdPausarCompra.Visible = True
frmVendaFechamento.Enabled = True
lblEstornar.Caption = ""
End Sub

Private Sub LimparObjetos_Prazo()
If lblEstornar.Caption = "ESTORNO" Then
   txtEntrada.Text = Format(0, ocMONEY)
   txtValorTerceira.Text = Format(0, ocMONEY)
   cboPrazo.Text = "30"
   txtValorParc.Text = Format(0, ocMONEY)
   mskInicio.Mask = ""
   mskInicio.Text = ""
   optDescPorc.Value = True
   'txtDesc.Text = "0,00"
   'txtAcresc.Text = "0,00"
   cboQuantParc.Text = "1"
ElseIf lblEstornar.Caption = "REIMPRESSÃO" Then
   Exit Sub
Else
   If cboTipoPgto.Text <> "À VISTA" Then txtCodCliente.Text = ""
   If cboTipoPgto.Text <> "À VISTA" Then cboCliente.Text = ""
   txtEntrada.Text = Format(0, ocMONEY)
   txtValorTerceira.Text = Format(0, ocMONEY)
   cboPrazo.Text = "30"
   txtValorParc.Text = Format(0, ocMONEY)
   mskInicio.Mask = ""
   mskInicio.Text = ""
   'optDescPorc.Value = True
   txtDesc.Text = "0,00"
   txtAcresc.Text = "0,00"
   txtFrete.Text = "0,00"
   cboQuantParc.Text = "1"
   If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
   If varLoginFunc = "2" Then txtFuncAP.Text = ""
End If
End Sub

Private Sub LimparObjetos_Produto()
'lblDesc.Caption = ""
txtTotal.Text = Format(0, ocMONEY)
txtQuant.Text = ""
txtValor.Text = Format(0, ocMONEY)
txtUnidMed.Text = ""
txtCodProduto.Text = ""
txtCodItem.Text = ""
txtCodBarraPeso.Text = ""
txtCodBarra.Text = ""
txtValorProdAvulso.Text = ""
End Sub

Private Sub Mostrar_Descricao_Produto()
'Verifica_QuantEstoque

Dim sSQL As String
Dim r As ADODB.Recordset

If txtCodBarra.Text = "" Then Exit Sub

sSQL = "SELECT produtos.codigo AS var_codprod, produtos.descricao AS var_desc, produtos.unid_medida AS var_unidmed, " & _
   "NULL AS var_venda, produtos_entrada_itens.CodigoProduto, produtos.cod_barra, produtos.ativo, " & _
   "produtos_entrada_itens.codigo FROM produtos INNER JOIN produtos_entrada_itens ON produtos.codigo = produtos_entrada_itens.CodigoProduto " & _
   "WHERE (produtos.cod_barra = '" & txtCodBarra.Text & "') AND (produtos.ativo = 1) ORDER BY produtos_entrada_itens.codigo DESC;"

Set r = dbData.OpenRecordset(sSQL)

If r.BOF Then
   ShowMsg "Produto Inexistente!", vbCritical
   LimparObjetos_Produto
   txtCodBarra.SetFocus
   GoTo SairProc
End If

'rs.MoveLast
lblDesc.Caption = r("var_desc")
txtValor.Text = Format(r("var_venda"), ocMONEY)
txtUnidMed.Text = Format(r("var_unidmed"), ocMONEY)

'Set cCfg = sysConfig("TIPO_EMPRESA")
'tipoEmpresa = cCfg.Value
'Set cCfg = Nothing

If tipoEmpresa = 4 Then
   txtQuant.Text = 1
Else
   If Left(txtCodBarraPeso.Text, 1) <> "2" Then
      txtQuant.Text = 1
   Else
      'calcular kilo pelas gramas
      'If txtUnidMed.Text = "KG" Then
      '   txtQuant = Mid(txtCodBarraPeso, 8, 5) / 1000
      'Else
      '   txtQuant = Mid(txtCodBarraPeso, 8, 5)
      'End If

      'calcular kilo pelas preço
      'If txtUnidMed.Text = "KG" Then
      '   txtQuant = Mid(txtCodBarraPeso, 8, 5) / 1000
      'Else
         Dim ValorCompra As Currency
         Dim ValorKilo As Currency
         Dim peso As Double
         
         ValorKilo = CCur(txtValor.Text)
         ValorCompra = CCur(Mid(txtCodBarraPeso, 8, 5)) / 100
         peso = ValorCompra / CDbl(ValorKilo)
         
         txtQuant = peso
         
      'End If
   End If
End If

txtCodProduto.Text = r("var_codprod")
Calcular_Total
   
SairProc:
   If Not r Is Nothing Then If r.State <> 0 Then r.Close
   Set r = Nothing
End Sub

Private Sub Mostrar_Produto_Alterar()
'Dim sSQL As String
'Dim r As ADODB.Recordset

If txtCodItem.Text = "" Then Exit Sub

sSQL = "SELECT pedidos_itens.codigo, pedidos_itens.cod_pedido, pedidos_itens.preco, pedidos_itens.quantidade, produtos.descricao " & _
   "FROM pedidos_itens INNER JOIN produtos ON pedidos_itens.cod_produto = produtos.codigo " & _
   "WHERE (pedidos_itens.codigo = " & txtCodItem.Text & ");"

Set r = dbData.OpenRecordset(sSQL)

 txtQuant.Enabled = True
 
If Not r.BOF Then
    txtCodProduto.Text = r("codigo")
    lblDesc.Caption = r("descricao")
    'txtCodBarra.Text = r("var_codbarra")
    txtValor.Text = Format(r("preco"), ocMONEY)
    txtQuant.Text = Format(r("quantidade"), ocPESO)
    If r.State <> 0 Then r.Close
    Set r = Nothing
    Calcular_Total
    txtQuant.BackColor = &HC0FFC0
    cmdFinalizarAvista.Enabled = False
    cmdFinalizarPrazo.Enabled = False
    cmdOrçamento.Enabled = False
    cmdCancelarPedido.Enabled = False
    cmdRemover.Enabled = False
    cmdAvancado.Enabled = False
    cmdInfProduto.Enabled = False
    txtCodBarra.Enabled = False
    txtQuant.SetFocus
End If


End Sub

Private Sub ConsultarProdutosNFCe()
If txtCodPedido.Text = "" Then Exit Sub
Dim varCodProduto As Long

Dim ProdutoEAN As Boolean
Dim ProdutoNCM As Boolean
Dim ProdutoCFOP As Boolean
Dim ProdutoCST As Boolean

Dim i As Integer

Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT pedidos_itens.codigo, produtos.codigo as varCodProd, produtos.ean, produtos.ncm, produtos.cfop, produtos.icmscst, produtos.descricao, produtos.unid_medida, pedidos_itens.cod_produto " & _
   "FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
   "WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ") ORDER BY pedidos_itens.codigo DESC;"
Set r = dbData.OpenRecordset(sSQL)


For i = 1 To r.RecordCount
    varCodProduto = r!varCodProd
    
    If r!EAN Is Nothing Or IsNull(r!EAN) Or IsEmpty(r!EAN) Or r!EAN = "" Then
        'NFCe_OK = True
        ProdutoEAN = True
    Else
        If Len(r!EAN) < 13 Then
            MsgBox "Produto " & r!descricao & " nao tem EAN ou não está incorreto"
            If ShowMsg("Deseja atualizar o produto " & r!descricao & " ?", vbInformation + vbYesNo) = vbYes Then
                Load Produtos_Cadastro
                Produtos_Cadastro.SSTab1.Tab = 0
                Produtos_Cadastro.cmdNovo.Enabled = False
                Produtos_Cadastro.cmdSalvar.Enabled = False
                Produtos_Cadastro.cmdCancelar.Enabled = False
                Produtos_Cadastro.cmdAlterar.Enabled = True
                Produtos_Cadastro.cmdExcluir.Enabled = True
                Produtos_Cadastro.txtCodigo.Text = varCodProduto
                Produtos_Cadastro.Show
                ProdutoEAN = False
                'PararFechamentoVenda = True
                'Exit Sub
            Else
                MsgBox "Não será possivel transmitir essa NFCe enquanto não corrigir os erros!", vbInformation, "Aviso do Sistema"
                ProdutoEAN = False
                'PararFechamentoVenda = True
                'Exit Sub
            End If
        Else 'se for igual ou maior
            ProdutoEAN = True
        End If
    End If

    If Len(r!NCM) < 8 Or r!NCM = Empty Then
        MsgBox "Produto " & r!descricao & " nao tem NCM ou não está incorreto"
        If ShowMsg("Deseja atualizar o produto " & r!descricao & " ?", vbInformation + vbYesNo) = vbYes Then
            Load Produtos_Cadastro
            Produtos_Cadastro.SSTab1.Tab = 0
            Produtos_Cadastro.cmdNovo.Enabled = False
            Produtos_Cadastro.cmdSalvar.Enabled = False
            Produtos_Cadastro.cmdCancelar.Enabled = False
            Produtos_Cadastro.cmdAlterar.Enabled = True
            Produtos_Cadastro.cmdExcluir.Enabled = True
            Produtos_Cadastro.txtCodigo.Text = varCodProduto
            Produtos_Cadastro.Show
            ProdutoNCM = False
            'PararFechamentoVenda = True
            'Exit Sub
        Else
            MsgBox "Não será possivel transmitir essa NFCe enquanto nao corrigir os erros!", vbInformation, "Aviso do Sistema"
            'NFCe_OK = False
            ProdutoNCM = False
            'Exit Sub
        End If
    Else
        ProdutoNCM = True
    End If
    
    If Len(r!CFOP) < 4 Or r!CFOP = Empty Then
        MsgBox "Produto " & r!descricao & " nao tem CFOP ou não está incorreto"
        If ShowMsg("Deseja atualizar o produto " & r!descricao & " ?", vbInformation + vbYesNo) = vbYes Then
            Load Produtos_Cadastro
            Produtos_Cadastro.SSTab1.Tab = 0
            Produtos_Cadastro.cmdNovo.Enabled = False
            Produtos_Cadastro.cmdSalvar.Enabled = False
            Produtos_Cadastro.cmdCancelar.Enabled = False
            Produtos_Cadastro.cmdAlterar.Enabled = True
            Produtos_Cadastro.cmdExcluir.Enabled = True
            Produtos_Cadastro.txtCodigo.Text = varCodProduto
            Produtos_Cadastro.Show
            ProdutoCFOP = False
            'PararFechamentoVenda = True
            'Exit Sub
        Else
            MsgBox "Não será possivel transmitir essa NFCe enquanto nao corrigir os erros!", vbInformation, "Aviso do Sistema"
            'NFCe_OK = False
            ProdutoCFOP = False
            'Exit Sub
        End If
    Else
        ProdutoCFOP = True
    End If
    
    If Len(r!ICMSCST) < 3 Or r!ICMSCST = Empty Then
        MsgBox "Produto " & r!descricao & " nao tem CST ou não está incorreto"
        If ShowMsg("Deseja atualizar o produto " & r!descricao & " ?", vbInformation + vbYesNo) = vbYes Then
            Load Produtos_Cadastro
            Produtos_Cadastro.SSTab1.Tab = 0
            Produtos_Cadastro.cmdNovo.Enabled = False
            Produtos_Cadastro.cmdSalvar.Enabled = False
            Produtos_Cadastro.cmdCancelar.Enabled = False
            Produtos_Cadastro.cmdAlterar.Enabled = True
            Produtos_Cadastro.cmdExcluir.Enabled = True
            Produtos_Cadastro.txtCodigo.Text = varCodProduto
            Produtos_Cadastro.Show
            ProdutoCST = False
            'PararFechamentoVenda = True
            'Exit Sub
        Else
            MsgBox "Não será possivel transmitir essa NFCe enquanto nao corrigir os erros!", vbInformation, "Aviso do Sistema"
            'NFCe_OK = False
            ProdutoCST = False
        End If
    Else
        ProdutoCST = True
    End If
    
r.MoveNext
Next

    If ProdutoEAN = False Or ProdutoNCM = False Or ProdutoCFOP = False Or ProdutoCST = False Then
        PararFechamentoVenda = True
    Else
        PararFechamentoVenda = False
    End If

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub MostrarGrid_Produtos()
If txtCodPedido.Text = "" Then Exit Sub

'Dim sSQL As String
'Dim r As ADODB.Recordset

'linha de caixa fechada: total = subtotal gravado (valor da caixa exato), nao preco x quantidade
Dim sTotGrid As String, sCxGrid As String
If TemColVendaCaixa() Then
   sTotGrid = "(CASE WHEN pedidos_itens.VendaCaixa = 1 THEN pedidos_itens.subtotal ELSE (pedidos_itens.preco * pedidos_itens.quantidade) END)"
   sCxGrid = "ISNULL(pedidos_itens.VendaCaixa, 0) AS vCx"
Else
   sTotGrid = "(pedidos_itens.preco * pedidos_itens.quantidade)"
   sCxGrid = "0 AS vCx"
End If

sSQL = "SELECT pedidos_itens.codigo, produtos.ref AS var_ref, produtos.tamanho AS var_tam, produtos.fabricante AS var_fab, pedidos_itens.cod_produto, produtos.descricao, pedidos_itens.preco, produtos.PEDIRPESO, " & _
   "pedidos_itens.quantidade, " & sTotGrid & " as total, " & sCxGrid & " FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
   "WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ") ORDER BY pedidos_itens.codigo DESC;"
Set r = dbData.OpenRecordset(sSQL, totalRegistros)
'Debug.Print sSQL

If dbData.FalhouPorConexao Then Exit Sub   'sem conexao - mantem o grid como esta, nao sobrescreve com resultado vazio

'If Grid.Rows >= 2 Then
'    If Not r.EOF Then
'        vPedirPeso = Abs(CBool(r("PEDIRPESO")))
'    Else
'        vPedirPeso = False
'    End If
'End If

If r.RecordCount <> 0 Then
    lblQuantTipo.Caption = Format(totalRegistros, "00") & " tipo(s)"
    vQuantItensVenda = totalRegistros
Else
    lblQuantTipo.Caption = ""
    vQuantItensVenda = 0
End If

FormatarGrid_Produtos r

'If vPedirPeso = True Then
'    If frmVendaFechamento.Visible = False Then
'        If frmProdutoNaoCadastrado.Visible = False Then Grid_DblClick
'    End If
'End If

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub
Private Sub Mostrar_ValorRestante()
Dim Valor As Currency
Dim QUANT As Integer
Dim ENTRADA As Currency
Dim RESULTADO As Currency
Dim VALOR_SENTRADA As Currency
Dim TERCEIRA As Currency

If txtEntrada.Text <> "" Then
    If txtEntrada.Text = "0,00" Then ENTRADA = 0 Else ENTRADA = txtEntrada.Text
    If txtTotalDesc.Text = "" Then Valor = 0 Else Valor = txtTotalDesc.Text
    TERCEIRA = 0
    If cboQuantForma.Text = "3 - FORMAS" Then
        If IsNumeric(txtValorTerceira.Text) Then TERCEIRA = CCur(txtValorTerceira.Text)
    End If
    If TERCEIRA > 0 Then
        If ENTRADA + TERCEIRA > Valor Then
            'passou do total: avisa quanto resta para a 2ª e 3ª formas e desfaz a terceira (o restante volta ao valor anterior)
            If ENTRADA >= Valor Then
                MsgBox "Valor da 1ª forma igual ou superior ao valor da venda!", vbExclamation, "Aviso do Sistema"
            Else
                MsgBox "A soma dos valores informados é superior ao valor da venda!" & vbCrLf & vbCrLf & _
                       "Restam " & Format(Valor - ENTRADA, ocMONEY) & " para dividir entre a 2ª e a 3ª forma.", vbExclamation, "Aviso do Sistema"
            End If
            TERCEIRA = 0
            txtValorTerceira.Text = Format(0, ocMONEY)
        End If
    Else
        If ENTRADA > Valor Then MsgBox "Valor da entrada superior ao valor da venda!", vbExclamation, "Aviso do Sistema"
    End If
    VALOR_SENTRADA = Valor - ENTRADA - TERCEIRA
    txtValorRest.Text = Format(VALOR_SENTRADA, ocMONEY)
End If
End Sub

'Recalcula o valor restante (txtValorRest) enquanto o operador digita na 1a (txtEntrada) ou na 3a (txtValorTerceira) forma.
'Silencioso: se a soma passar do total nao avisa nem altera nada (o aviso e o desfazer ficam no LostFocus, em Mostrar_ValorRestante)
Private Sub Mostrar_ValorRestanteDigitando(oTxt As TextBox)
Dim oAtivo As Object
Dim Valor As Currency, ENTRADA As Currency, TERCEIRA As Currency
On Error Resume Next
Set oAtivo = Me.ActiveControl
On Error GoTo 0
If oAtivo Is Nothing Then Exit Sub
If Not (oAtivo Is oTxt) Then Exit Sub          'so quando e o operador digitando (nao quando o codigo preenche o campo)
If txtTotalGeral.Text = "" Then Exit Sub
If Not IsNumeric(txtTotalDesc.Text) Then Exit Sub
Valor = CCur(txtTotalDesc.Text)
If IsNumeric(txtEntrada.Text) Then ENTRADA = CCur(txtEntrada.Text)
If cboQuantForma.Text = "3 - FORMAS" Then
    If IsNumeric(txtValorTerceira.Text) Then TERCEIRA = CCur(txtValorTerceira.Text)
End If
If ENTRADA + TERCEIRA > Valor Then Exit Sub
txtValorRest.Text = Format(Valor - ENTRADA - TERCEIRA, ocMONEY)
End Sub

Private Sub Verificar_NFCe()
'Dim sSQL As String
'Dim r As ADODB.Recordset

sSQL = "SELECT IdNFProd " & _
       "FROM TbNFCe " & _
       "WHERE (DataEmissao = CONVERT(date, GETDATE())) and TbNFCe.NFCeEnviada = 0 and TbNFCe.NFCeCancelada = 0 and TbNFCe.Inutilizada = 0;"
       'Debug.Print sSQL
Set r = dbData.OpenRecordset(sSQL)

If r.BOF Then
    lblAlerta.Visible = False
    lblNfce1.Visible = False
    lblNfce2.Visible = False
    imgNfce1.Visible = False
    tmrNfcePisca.Enabled = False
Else
    lblAlerta.Visible = True
    lblNfce1.Visible = True
    lblNfce2.Visible = True
    imgNfce1.Visible = True
    tmrNfcePisca.Enabled = True
End If
End Sub

Private Sub cmdCancelarCashback_Click()
frmCashBack.Visible = False
End Sub

'pisca o aviso de NFCe nao transmitida (lblNfce1 + imgNfce1 juntos)
Private Sub tmrNfcePisca_Timer()
    lblNfce1.Visible = Not lblNfce1.Visible
    imgNfce1.Visible = Not imgNfce1.Visible
End Sub

Private Sub cboCliente_Change()
'cboCliente_LostFocus
End Sub

Private Sub cboCliente_Click()
CboCliente_LostFocus
End Sub

Private Sub CboCliente_GotFocus()
Dim sSQL As String
Dim r As ADODB.Recordset

'If cboCliente.Text <> "CONSUMIDOR" Then
    If cboCliente.ListCount = 0 Then
       sSQL = "SELECT DISTINCT nome, codigo FROM cliente WHERE STATUS = 1 ORDER BY nome;"
       Set r = dbData.OpenRecordset(sSQL)
       
       Do While Not r.EOF
          cboCliente.AddItem r("nome")
          cboCliente.ItemData(cboCliente.NewIndex) = r("codigo")
          r.MoveNext
       Loop
    End If
'End If

moCombo.AttachTo cboCliente
End Sub

Private Sub CboCliente_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
If KeyAscii = 13 Then
      CboCliente_LostFocus
      cmdFinalizar_Click
End If
End Sub

Private Sub CboCliente_LostFocus()
On Error GoTo TrataErro

'Dim sSQL As String             'desativei dia 13/05/24
'Dim r As ADODB.Recordset       'desativei dia 13/05/24

If cboCliente.Text <> "CONSUMIDOR" Then
    If Cliente_Debito = True Then
       tmrDebito.Enabled = True
       lblInfoDebito.Visible = True
       Cliente_Debito = True
    Else
       tmrDebito.Enabled = False
       lblInfoDebito.Visible = False
       Cliente_Debito = False
    End If
End If

    If lblEstornar.Caption = "ESTORNO" And lblEstornar.Caption <> "REIMPRESSÃO" Then
       If cboCliente.Text = "" Then txtCodCliente.Text = "": Exit Sub
       'If cboCliente.ListIndex = -1 Then txtCodCliente.Text = "": Exit Sub
       txtCodCliente = cboCliente.ItemData(cboCliente.ListIndex)
       Exit Sub
    End If
    
    If lblEstornar.Caption = "" Then
         If cboCliente.ListIndex = -1 Then
            sSQL = "SELECT codigo, nome FROM cliente WHERE (nome = '" & cboCliente.Text & "');"
            Set r = dbData.OpenRecordset(sSQL)
            
            If Not r.BOF Then
               'cboCliente.Text = r("nome")
               txtCodCliente.Text = r("codigo")
            Else
                txtCodCliente.Text = ""
            End If
            
            If r.State <> 0 Then r.Close
            Set r = Nothing
        Else
            txtCodCliente = cboCliente.ItemData(cboCliente.ListIndex)
        End If
    End If

TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub

Private Sub cboformaPgto_Change()
Calcular_Desconto
AtualizarFormaRapida
End Sub

Private Sub cboformaPgto_Click()
Calcular_Desconto
If FormaRapidaCodigo(cboFormaPgto.Text) <> "OUT" Then vOutros2 = False
AtualizarFormaRapida
End Sub


Private Sub cboformaPgto_GotFocus()
Dim varTexto As String
vSlotForma = 2
varTexto = cboFormaPgto.Text
    cboFormaPgto.Clear
    Preencher_FormaPgto
cboFormaPgto.Text = varTexto
SelectControl cboFormaPgto
moCombo.AttachTo cboFormaPgto
AtualizarFormaRapida
End Sub


Private Sub cboFormaPgto_LostFocus()
ChecarDescontoCartao cboFormaPgto
End Sub

Private Sub cboFormaPgtoEntrada_Change()
Calcular_Desconto
AtualizarFormaRapida
End Sub

Private Sub cboFormaPgtoEntrada_Click()
Calcular_Desconto
If FormaRapidaCodigo(cboFormaPgtoEntrada.Text) <> "OUT" Then vOutros1 = False
AtualizarFormaRapida
End Sub


Private Sub cboFormaPgtoEntrada_GotFocus()
Dim varTextoEnt As String
vSlotForma = 1
varTextoEnt = cboFormaPgtoEntrada.Text
cboFormaPgtoEntrada.Clear
cboFormaPgtoEntrada.AddItem "1 - DINHEIRO"
cboFormaPgtoEntrada.AddItem "3 - CARTÃO - DÉBITO"
cboFormaPgtoEntrada.AddItem "4 - CARTÃO - CRÉDITO"
cboFormaPgtoEntrada.AddItem "5 - CHEQUE"
cboFormaPgtoEntrada.AddItem "6 - BOLETO"
cboFormaPgtoEntrada.AddItem "7 - TRANSFERÊNCIA"
cboFormaPgtoEntrada.AddItem "8 - DEPOSITO"
cboFormaPgtoEntrada.AddItem "10 - PIX ESTÁTICO"
cboFormaPgtoEntrada.AddItem "11 - PIX DINÂMICO"
cboFormaPgtoEntrada.Text = varTextoEnt
AtualizarFormaRapida
End Sub


Private Sub cboFormaPgtoEntrada_LostFocus()
ChecarDescontoCartao cboFormaPgtoEntrada
End Sub

Private Sub cboformaPgtoTerceira_Change()
Calcular_Desconto
AtualizarFormaRapida
End Sub

Private Sub cboformaPgtoTerceira_Click()
Calcular_Desconto
If FormaRapidaCodigo(cboformaPgtoTerceira.Text) <> "OUT" Then vOutros3 = False
AtualizarFormaRapida
End Sub

Private Sub cboformaPgtoTerceira_GotFocus()
Dim varTexto As String
vSlotForma = 3
varTexto = cboformaPgtoTerceira.Text
cboformaPgtoTerceira.Clear
cboformaPgtoTerceira.AddItem "1 - DINHEIRO"
cboformaPgtoTerceira.AddItem "3 - CARTÃO - DÉBITO"
cboformaPgtoTerceira.AddItem "4 - CARTÃO - CRÉDITO"
cboformaPgtoTerceira.AddItem "5 - CHEQUE"
cboformaPgtoTerceira.AddItem "7 - TRANSFERÊNCIA"
cboformaPgtoTerceira.AddItem "8 - DEPOSITO"
cboformaPgtoTerceira.AddItem "9 - FINANCEIRA"
cboformaPgtoTerceira.AddItem "10 - PIX ESTÁTICO"
cboformaPgtoTerceira.AddItem "11 - PIX DINÂMICO"
cboformaPgtoTerceira.Text = varTexto
AtualizarFormaRapida
End Sub

Private Sub cboformaPgtoTerceira_LostFocus()
ChecarDescontoCartao cboformaPgtoTerceira
End Sub

Private Sub cboMaquina_GotFocus()
   cboMaquina.Clear
   cboMaquina.AddItem "CAIXA01"
   cboMaquina.AddItem "CAIXA02"
   cboMaquina.AddItem "CAIXA03"
   moCombo.AttachTo cboMaquina
End Sub

Private Sub cboPrazo_Change()
Calcular_Prazo
End Sub

Private Sub cboPrazo_Click()
   Calcular_Prazo
End Sub

Private Sub cboPrazo_GotFocus()
Dim varTexto As String
varTexto = cboPrazo.Text
   cboPrazo.Clear
   cboPrazo.AddItem "5"
   cboPrazo.AddItem "10"
   cboPrazo.AddItem "15"
   cboPrazo.AddItem "20"
   cboPrazo.AddItem "30"
cboPrazo.Text = varTexto
SelectControl cboPrazo
   moCombo.AttachTo cboPrazo
End Sub

Private Sub cboQuantForma_Change()
Dim bAntes As Boolean
bAntes = vFormaRapida2Ant
cboQuantForma_LostFocus
Mostrar_ValorRestante
AtualizarFormaRapida
If FormaRapidaDuasFormas() And Not bAntes And frmVendaFechamento.Visible Then
    On Error Resume Next
    If txtEntrada.Enabled And txtEntrada.Visible Then txtEntrada.SetFocus
End If
End Sub

Private Sub cboQuantForma_Click()
cboQuantForma_Change
End Sub


Private Sub cboQuantForma_GotFocus()
Dim varTexto As String
varTexto = cboQuantForma.Text
    cboQuantForma.Clear
If cboTipoPgto.Text = "À VISTA" Then
    cboQuantForma.AddItem "1 - FORMA"
    cboQuantForma.AddItem "2 - FORMAS"
    cboQuantForma.AddItem "3 - FORMAS"
ElseIf cboTipoPgto.Text = "À PRAZO" Then
    cboQuantForma.AddItem "1 - SEM ENTRADA"
    cboQuantForma.AddItem "2 - COM ENTRADA"
End If

cboQuantForma.Text = varTexto
SelectControl cboQuantForma
moCombo.AttachTo cboQuantForma
End Sub


Private Sub cboQuantForma_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      cmdFinalizar_Click
End If
End Sub

Private Sub cboQuantForma_LostFocus()
If cboQuantForma.Text = "1 - FORMA" Then
    txtEntrada.Enabled = False
    cboFormaPgtoEntrada.Enabled = False
    cboFormaPgto.Enabled = True
    lblFormaParcelas.Enabled = True
    lblValorParc.Enabled = True
    txtValorRest.Enabled = True
    txtEntrada.Text = Format(0, ocMONEY)
    'txtValorRest.Locked = True
ElseIf cboQuantForma.Text = "2 - FORMAS" Then
    txtEntrada.Enabled = True
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Enabled = True
    lblFormaParcelas.Enabled = True
    lblValorParc.Enabled = True
    txtValorRest.Enabled = True
    'txtValorRest.Locked = True
ElseIf cboQuantForma.Text = "3 - FORMAS" Then
    txtEntrada.Enabled = True
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Enabled = True
    lblFormaParcelas.Enabled = True
    lblValorParc.Enabled = True
    txtValorRest.Enabled = True
    If cboformaPgtoTerceira.Text = "" Then cboformaPgtoTerceira.Text = "1 - DINHEIRO"
ElseIf cboQuantForma.Text = "1 - SEM ENTRADA" Then
    txtEntrada.Enabled = False
    cboFormaPgtoEntrada.Enabled = False
    cboFormaPgto.Enabled = True
    lblFormaParcelas.Enabled = True
    lblValorParc.Enabled = True
    txtValorRest.Enabled = True
    txtEntrada.Text = Format(0, ocMONEY)
    'txtValorRest.Locked = True
ElseIf cboQuantForma.Text = "2 - COM ENTRADA" Then
    txtEntrada.Enabled = True
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Enabled = True
    lblFormaParcelas.Enabled = True
    lblValorParc.Enabled = True
    txtValorRest.Enabled = True
    'txtValorRest.Locked = True
End If
'3a forma: so existe com "3 - FORMAS"
If cboQuantForma.Text <> "3 - FORMAS" Then txtValorTerceira.Text = Format(0, ocMONEY)
txtValorTerceira.Enabled = (cboQuantForma.Text = "3 - FORMAS")
cboformaPgtoTerceira.Enabled = (cboQuantForma.Text = "3 - FORMAS")
End Sub


Private Sub cboQuantParc_Change()
Calcular_Parcelas
Calcular_Prazo
End Sub

Private Sub cboQuantParc_Click()
   Calcular_Parcelas
   Calcular_Prazo
End Sub

Private Sub cboQuantParc_GotFocus()
Dim i As Integer
Dim varTexto As String
varTexto = cboQuantParc.Text

   cboQuantParc.Clear
   For i = 1 To 15
      cboQuantParc.AddItem i
   Next
cboQuantParc.Text = varTexto
SelectControl cboQuantParc
moCombo.AttachTo cboQuantParc
End Sub

Private Sub cboQuantParc_LostFocus()
Calcular_Parcelas
Calcular_Prazo
End Sub
Private Sub cboTipoPgto_Change()
If cboTipoPgto.Text = "À VISTA" Then
    txtEntrada.Enabled = False
    cboPrazo.Enabled = False
    txtValorRest.Enabled = False
    txtValorParc.Enabled = False
    Label7.Enabled = False
    lblQuantParc.Enabled = False
    lblValorParc.Enabled = False
    
    lblQtdeParc.Enabled = False
    cboQuantParc.Enabled = False
    
    
    lblInicio.Enabled = False
    lblInicio.Caption = "Data"
    mskInicio.Enabled = False
    cmdCal1.Enabled = False
    
    lblTermino.Visible = False
    mskTermino.Visible = False
    
    cboFormaPgtoEntrada.Enabled = False
    BuscarClienteConsumidor
    cboFormaPgto.Text = "1 - DINHEIRO"
    cboFormaPgtoEntrada.Text = "1 - DINHEIRO"
ElseIf cboTipoPgto.Text = "À PRAZO" Then
    txtEntrada.Enabled = True
    cboPrazo.Enabled = True
    txtValorRest.Enabled = True
    txtValorParc.Enabled = True
    Label7.Enabled = True
    lblQuantParc.Enabled = True
    lblValorParc.Enabled = True
    
    lblQtdeParc.Enabled = True
    cboQuantParc.Enabled = True
    
    lblInicio.Enabled = True
    lblInicio.Caption = "Inicio"
    mskInicio.Enabled = True
    
    
    lblTermino.Enabled = True
    mskTermino.Enabled = True
    lblTermino.Visible = True
    mskTermino.Visible = True
    
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Text = "1 - PROMISSÓRIA"
    cboFormaPgtoEntrada.Text = "1 - DINHEIRO"
ElseIf cboTipoPgto.Text = "ORÇAMENTO" Then
    txtEntrada.Enabled = False
    cboPrazo.Enabled = True
    txtValorRest.Enabled = False
    txtValorParc.Enabled = False
    lblQuantParc.Enabled = False
    lblValorParc.Enabled = False
    Label7.Enabled = False
    
    lblQuantParc.Enabled = True
    lblQtdeParc.Enabled = True
    cboQuantParc.Enabled = True
    
    lblInicio.Enabled = True
    lblInicio.Caption = "Data"
    mskInicio.Enabled = True
    cmdCal1.Enabled = True
    
    If cboQuantParc = "1" Then
        lblTermino.Enabled = False
        mskTermino.Enabled = False
        lblTermino.Visible = False
        mskTermino.Visible = False
    Else
        lblTermino.Enabled = False
        mskTermino.Enabled = False
        lblTermino.Visible = True
        mskTermino.Visible = True
    End If
    
    BuscarClienteConsumidor
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Text = "1 - DINHEIRO"
    cboFormaPgtoEntrada.Text = "1 - DINHEIRO"
End If
vOutros1 = False: vOutros2 = False: vOutros3 = False
AtualizarFormaRapida
End Sub
Private Sub cboUsuario_GotFocus()
Dim sSQL As String
Dim r As ADODB.Recordset
cboUsuario.Clear
sSQL = "SELECT codigo, login FROM usuario WHERE (visivel = 1) ORDER BY login;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboUsuario.AddItem r("login")
   cboUsuario.ItemData(cboUsuario.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

moCombo.AttachTo cboUsuario
End Sub
Private Sub cboUsuario_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub
Private Sub cboUsuario_LostFocus()
On Error GoTo TrataErro

If cboUsuario.Text = "" Then txtCodUsuario.Text = "": txtNivelUsuario.Text = "": Exit Sub
If cboUsuario.ListIndex = -1 Then txtCodUsuario.Text = "": txtNivelUsuario.Text = "": Exit Sub
txtCodUsuario = cboUsuario.ItemData(cboUsuario.ListIndex)

TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub


Private Sub PegarPesoUrano()
Dim comandobalanca As String
comandobalanca = Chr(4)
enviaComandoSerial (comandobalanca)
End Sub








Private Sub cmdAbrirCaixa_Click()
   Me.Hide
   Caixa_Fechamento.Show 1
   Unload PDV
End Sub

Private Sub cmdAP_Click()
TipoValorVenda = "AP"
frmTipoVenda.Visible = False
'verificar se o pedido está livre
Dim var_NroPedido As Long
var_NroPedido = ExistePedidoLivre

Dim bTrans As Boolean
On Error GoTo ErrHandlerNovoPedido

'Nenhum pedido livre
If var_NroPedido = -1 Then
   dbData.Execute "BEGIN TRANSACTION"
   bTrans = True
   txtCodPedido = AutoNumeracao_Pedido
   dbData.Execute "INSERT INTO pedidos (cod_pedido, data_compra, status_pedido, caixa, codcaixa, maquina, cancelado, reaberto, orcamento) VALUES (" & txtCodPedido.Text & ", '" & Format$(Now, "yyyy-dd-MM") & "', 0, '" & var_Caixa & "', " & varCodCaixa & ", '" & var_Maquina & "', 0, 0, 0);"
   dbData.Execute "COMMIT TRANSACTION"
   bTrans = False
Else
   txtCodPedido = var_NroPedido
End If

HabilitaObjetosVenda False
txtCodBarra.SetFocus
Exit Sub

ErrHandlerNovoPedido:
   If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
   MsgBox "Erro ao criar o novo pedido: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub cmdAV_Click()
TipoValorVenda = "AV"
frmTipoVenda.Visible = False
'verificar se o pedido está livre
Dim var_NroPedido As Long
var_NroPedido = ExistePedidoLivre

Dim bTrans As Boolean
On Error GoTo ErrHandlerNovoPedido

'Nenhum pedido livre
If var_NroPedido = -1 Then
   dbData.Execute "BEGIN TRANSACTION"
   bTrans = True
   txtCodPedido = AutoNumeracao_Pedido
   dbData.Execute "INSERT INTO pedidos (cod_pedido, data_compra, status_pedido, caixa, codcaixa, maquina, reaberto, cancelado, orcamento) VALUES (" & txtCodPedido.Text & ", '" & Format$(Now, "yyyy-dd-MM") & "', 0, '" & var_Caixa & "', " & varCodCaixa & ", '" & var_Maquina & "', 0, 0, 0);"
   dbData.Execute "COMMIT TRANSACTION"
   bTrans = False
Else
   txtCodPedido = var_NroPedido
End If

HabilitaObjetosVenda False
txtCodBarra.SetFocus

    'If LerPermissoesUsuario(vCodUsuario, 18) = True Then
     '    Menu_Fin_Caixa.Enabled = True
     'Else
Exit Sub

ErrHandlerNovoPedido:
   If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
   MsgBox "Erro ao criar o novo pedido: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub cmdAvancado_Click()
If varSegurancaAvancada = "SIM" Then
    'MostrarCaixaSenha
Else
    If vCodFunc = 0 Then
        vCodFunc = txtCodFuncAP.Text
        Permissoes
    End If
End If

If frmAvancado.Visible = False Then
   frmAvancado.Visible = True
   frmTipoVenda.Visible = False
   HabilitaObjetosVenda True
   txtSenha.Text = ""
Else
   frmAvancado.Visible = False
   frmSenha.Visible = False
   
   If varTipoValorVenda = 2 Then
     If CAIXA_FECHADO = False Then frmTipoVenda.Visible = True
   End If
   
   If CAIXA_FECHADO = False Then
        If varTipoValorVenda <> 2 Then
            HabilitaObjetosVenda False
            txtCodBarra.SetFocus
        End If
    End If
End If
End Sub

Private Sub cmdAvancado_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
'    If Button = vbLeftButton Then
'        Dim NumeroDeItensNoMenu As Integer
'        NumeroDeItensNoMenu = 1
'        Me.PopupMenu mnuMenu, , cmdAvancado.Left, cmdAvancado.Top - cmdAvancado.Height - (330 * (NumeroDeItensNoMenu - 1)) + 70
'    End If
End Sub


Private Sub cmdAvanCarne_Click()
Carne.Show 1
End Sub

Private Sub cmdAvanClientes_Click()
varNomeBotao = "Cliente"
If varSegurancaAvancada = "SIM" Then
    Set oCfg = sysConfig("TIPOLOGIN")
    If oCfg.Value = "NOME" Then
        frmSenha.Visible = True
        cboUsuario.Visible = True
        mskCPF.Visible = False
        cboUsuario.Text = ""
        txtCodUsuario.Text = ""
        txtSenha.Text = ""
        Label1.Caption = "Usuário:"
    Else
        frmSenha.Visible = True
        cboUsuario.Visible = False
        mskCPF.Visible = True
        txtSenha.Text = ""
        mskCPF.Mask = ""
        mskCPF.Text = ""
        mskCPF.Mask = "###.###.###-##"
        Label1.Caption = "CPF:"
        If mskCPF.Visible = True Then mskCPF.SetFocus
    End If
Else
    Clientes_Cadastro.Show 1
    cboCliente.Clear
    txtSenha.Text = ""
    frmSenha.Visible = False
    frmAvancado.Visible = False
    HabilitaObjetosVenda False
End If

End Sub

Private Sub cmdAvanEtiquetas_Click()
Etiquetas_Impressao.Show 1
End Sub

Private Sub cmdAvanFinanceiro_Click()
varNomeBotao = "Financeiro"
If varSegurancaAvancada = "SIM" Then
    Set oCfg = sysConfig("TIPOLOGIN")
    If oCfg.Value = "NOME" Then
        frmSenha.Visible = True
        cboUsuario.Visible = True
        mskCPF.Visible = False
        cboUsuario.Text = ""
        txtCodUsuario.Text = ""
        txtSenha.Text = ""
        Label1.Caption = "Usuário:"
        If cboUsuario.Visible = True Then cboUsuario.SetFocus
    Else
        frmSenha.Visible = True
        cboUsuario.Visible = False
        mskCPF.Visible = True
        txtSenha.Text = ""
        mskCPF.Mask = ""
        mskCPF.Text = ""
        mskCPF.Mask = "###.###.###-##"
        Label1.Caption = "CPF:"
        If mskCPF.Visible = True Then mskCPF.SetFocus
    End If
Else
    vChamouCaixa = "PDV"
    Me.Hide
    Principal_Caixa.Show 1
    'If txtCodFunc.Text <> "" Then Principal_Caixa.txtCodFunc.Text = txtCodFunc.Text Else Principal_Caixa.txtCodFunc.Text = "1"
    txtSenha.Text = ""
    frmSenha.Visible = False
    frmAvancado.Visible = False
End If
HabilitaObjetosVenda True
End Sub

Private Sub cmdAvanNFCe_Click()
varNomeBotao = "NFCe"
If varSegurancaAvancada = "SIM" Then
    Set oCfg = sysConfig("TIPOLOGIN")
    If oCfg.Value = "NOME" Then
        frmSenha.Visible = True
        cboUsuario.Visible = True
        mskCPF.Visible = False
        cboUsuario.Text = ""
        txtCodUsuario.Text = ""
        txtSenha.Text = ""
        Label1.Caption = "Usuário:"
    Else
        frmSenha.Visible = True
        cboUsuario.Visible = False
        mskCPF.Visible = True
        txtSenha.Text = ""
        mskCPF.Mask = ""
        mskCPF.Text = ""
        mskCPF.Mask = "###.###.###-##"
        Label1.Caption = "CPF:"
        If mskCPF.Visible = True Then mskCPF.SetFocus
    End If
Else
    NFCe_Consultar.Show
    txtSenha.Text = ""
    frmSenha.Visible = False
    frmAvancado.Visible = False
End If
HabilitaObjetosVenda True
End Sub

Private Sub cmdAvanPedReabrir_Click()
If Grid.Rows >= 2 And lblEstornar.Caption = "ESTORNO" Then
    MsgBox "Existe um estorno em aberto. Finalize-o!", vbInformation, "Aviso do Sistema"
    frmAvancado.Visible = False
    HabilitaObjetosVenda False
    txtCodBarra.SetFocus
    Exit Sub
ElseIf Grid.Rows >= 2 And lblEstornar.Caption <> "ESTORNO" Then
    MsgBox "Existe um pedido em aberto. Finalize ou cancele o pedido!", vbInformation, "Aviso do Sistema"
    frmAvancado.Visible = False
    HabilitaObjetosVenda False
    txtCodBarra.SetFocus
    Exit Sub
Else
    varNomeBotao = "Pedidos"
    
    If varSegurancaAvancada = "SIM" Then
        MostrarCaixaSenha
    Else
        'Estonar.LerPermissoesUsuario vCodUsuario
        cboUsuario.Text = ""
        txtCodUsuario.Text = ""
        txtSenha.Text = ""
        frmAvancado.Visible = False
        Estonar.Hide
        Estonar.lblCodUser1.Visible = True
        Estonar.lblCodUser2.Visible = True
        Estonar.lblUser1.Visible = True
        Estonar.lblUser2.Visible = True
        Estonar.lblCodUser2.Caption = txtCodFunc.Text
        Estonar.lblUser2.Caption = PDV.StatusBar1.Panels(2).Text
        Estonar.Show 1
    End If
End If
HabilitaObjetosVenda True
End Sub

Private Sub cmdAvanProdutos_Click()
varNomeBotao = "Produtos"
If varSegurancaAvancada = "SIM" Then
    Set oCfg = sysConfig("TIPOLOGIN")
    If oCfg.Value = "NOME" Then
        frmSenha.Visible = True
        cboUsuario.Visible = True
        mskCPF.Visible = False
        cboUsuario.Text = ""
        txtCodUsuario.Text = ""
        txtSenha.Text = ""
        Label1.Caption = "Usuário:"
    Else
        frmSenha.Visible = True
        cboUsuario.Visible = False
        mskCPF.Visible = True
        txtSenha.Text = ""
        mskCPF.Mask = ""
        mskCPF.Text = ""
        mskCPF.Mask = "###.###.###-##"
        Label1.Caption = "CPF:"
        If mskCPF.Visible = True Then mskCPF.SetFocus
    End If
Else
    'Estonar.PegarCodUsuario (r("codigo"))   'desativei pq  tenho que entender pq tem esse código aqui
    Produtos_Cadastro.Show 1
    txtSenha.Text = ""
    frmSenha.Visible = False
    frmAvancado.Visible = False
End If
HabilitaObjetosVenda True
End Sub

Private Sub cmdAvanRecAvulso_Click()
Recibos_Avulso.Show 1
End Sub

Private Sub cmdAvanRecibo_Click()
Recibo.Show 1
End Sub

Private Sub cmdAvanSaidaProd_Click()
Produtos_Saida_Estoque.Show 1
frmAvancado.Visible = False
HabilitaObjetosVenda True
End Sub

Private Sub cmdAvanVendaPausar_Click()
'Solicita confirmação do usuário
If ShowMsg("Confirma a operação de pausa nesta venda?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub

'Atualiza o status do pedido
dbData.Execute "UPDATE pedidos SET status_pedido = -1, data_compra = '" & Format$(Now, "yyyy-dd-MM") & "', caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', maquina = '" & var_Maquina & "' WHERE (cod_pedido = " & txtCodPedido & ");"

'Reinicia o form para uma nova venda
LimparObjetos_Pedido
txtTotalGeral.Text = ""
LimparGrid_Pedido
LimparObjetos_Prazo
txtCodPedido.Text = ""
lblEstornar.Caption = ""
Form_Load
txtCodBarra.SetFocus

frmVendaFechamento.Visible = False
'Liberar = False
End Sub

Private Sub cmdAvanVendaReiniciar_Click()
Dim bTrans As Boolean
If Grid.Rows >= 2 And txtTotalGeral.Text <> "" Then
   If ShowMsg("Existe uma venda em aberto. Deseja sair e cancelar a venda?", vbQuestion + vbYesNo + vbDefaultButton1) = vbNo Then
      frmAvancado.Visible = False
      frmSenha.Visible = False
      Exit Sub
   End If
      
   On Error GoTo ErrHandlerReiniciar
   dbData.Execute "BEGIN TRANSACTION"
   bTrans = True
   dbData.Execute "DELETE FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
   dbData.Execute "DELETE FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ");"
   dbData.Execute "COMMIT TRANSACTION"
   bTrans = False
   On Error GoTo 0
   LimparGrid_Pedido
End If

Dim rPos As RECT
Dim lLft As Long, lTop As Long
Dim fVda As ReinicarVenda
Dim xList As ListItem

Dim sSQL As String
Dim r As ADODB.Recordset
Dim bCancel As Boolean
Dim lNroPedido As Long

Set fVda = New ReinicarVenda
Load fVda

lLft = (Screen.Width - fVda.Width) / 2
lTop = (Screen.Height - fVda.Height) / 2

'Carrega os pedidos pausados
sSQL = "SELECT pedidos.cod_pedido, pedidos.data_compra, ISNULL((SELECT SUM(pedidos_itens.total) FROM pedidos_itens WHERE pedidos_itens.cod_pedido = pedidos.cod_pedido), 0) AS total FROM pedidos WHERE (status_pedido = -1) AND (caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "');"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   Set xList = fVda.lvwPed.ListItems.Add
   xList.Text = r("cod_pedido")
   xList.SubItems(1) = Format$(r("data_compra"), "dd/mm/yyyy")
   xList.SubItems(2) = Format$(r("total"), ocMONEY)
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing
   
fVda.Move lLft, lTop
fVda.Show vbModal

bCancel = fVda.Cancelled
lNroPedido = fVda.OrderNumber

If bCancel Then Exit Sub

Unload fVda
Set fVda = Nothing

'Aqui abre a venda
frmAvancado.Visible = False
txtCodPedido = lNroPedido
MudarPedidoReaberto
MostrarGrid_Produtos
Exit Sub

ErrHandlerReiniciar:
   If bTrans Then
      dbData.Execute "ROLLBACK TRANSACTION"
      bTrans = False
   End If
   MsgBox "Erro ao cancelar a venda: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub cmdAvanVendaTransferir_Click()
pTransferirVendaCaixa
End Sub

'Relogio do computador coerente? Vendas e OS gravam a data/hora do PROPRIO computador; com a pilha da placa-mae fraca o
'Windows liga com a data da BIOS (ex.: 2022) e so corrige depois. Compara com (1) a abertura do caixa, que nao pode ser
'posterior a hoje, e (2) a hora do servidor SQL (diferenca maior que 24h). Mostra a mensagem e devolve False se nao confere.
'Sem resposta do banco nao bloqueia por causa desta checagem.
Private Function RelogioConfere() As Boolean
Dim rsH As ADODB.Recordset
Dim dServidor As Date
Dim sDetalhe As String

RelogioConfere = True
On Error GoTo SemChecagem

If vDataAberturaCaixa <> 0 Then
   If Date < vDataAberturaCaixa Then
      sDetalhe = "A data do computador (" & Format(Date, "dd/mm/yyyy") & ") é anterior à abertura do caixa (" & Format(vDataAberturaCaixa, "dd/mm/yyyy") & ")."
   End If
End If

If sDetalhe = "" Then
   Set rsH = dbData.OpenRecordset("SELECT GETDATE() AS agora;")
   If Not rsH.EOF Then
      If Not IsNull(rsH("agora")) Then dServidor = CDate(rsH("agora"))
   End If
   If rsH.State <> 0 Then rsH.Close
   Set rsH = Nothing

   If dServidor <> 0 Then
      If Abs(DateDiff("n", dServidor, Now)) > 1440 Then
         sDetalhe = "O computador está com data e hora diferentes do servidor (computador: " & Format(Now, "dd/mm/yyyy hh:nn") & " / servidor: " & Format(dServidor, "dd/mm/yyyy hh:nn") & ")."
      End If
   End If
End If

If sDetalhe <> "" Then
   RelogioConfere = False
   MsgBox "ATENÇÃO: DATA DO COMPUTADOR INCORRETA" & vbCrLf & vbCrLf & sDetalhe & vbCrLf & vbCrLf & _
          "Acerte a data e a hora do Windows antes de vender, para que a venda não seja gravada com a data errada.", vbExclamation, "Aviso do Sistema"
End If
Exit Function

SemChecagem:
RelogioConfere = True
End Function

'Le caixa_dia.REABERTO do registro atual (a coluna e gravada pelo Fluxo_Caixa ao reabrir um caixa antigo);
'procura pelo nome para nao quebrar em banco sem a coluna
Private Function CaixaMarcadoReaberto(rs As ADODB.Recordset) As Boolean
Dim f As ADODB.Field
CaixaMarcadoReaberto = False
For Each f In rs.Fields
    If UCase(f.Name) = "REABERTO" Then
       If Not IsNull(f.Value) Then CaixaMarcadoReaberto = CBool(f.Value)
       Exit For
    End If
Next
End Function

'Caixa aberto de um dia anterior so e "antigo" depois das 6h da manha do dia seguinte
'(bares e distribuidoras abrem num dia e fecham na madrugada, sem alerta nem bloqueio)
Private Function CaixaAntigoVencido() As Boolean
CaixaAntigoVencido = False
If vDataAberturaCaixa = 0 Then Exit Function
If vCaixaReaberto Then Exit Function   'reaberto de proposito (troca/devolucao de venda de outro dia): nao bloqueia
If Now >= DateAdd("h", 24 + HORA_LIMITE_CAIXA_ANTIGO, vDataAberturaCaixa) Then CaixaAntigoVencido = True
End Function

'Caixa antigo aberto: bloqueia as vendas (reaproveita o bloqueio de caixa fechado, com o botao levando ao
'fechamento) e, depois do login, avisa no rodape (lblRotuloAberto) e numa mensagem unica
Private Sub AtualizarAvisoCaixaAntigo()
If CaixaAntigoVencido() Then
    CAIXA_FECHADO = True
    Label12.Caption = "FECHE O CAIXA ANTIGO!"
    cmdAbrirCaixa.Caption = "1 - FECHAR O CAIXA"

    If vLoginConcluido Then
        lblRotuloAberto.Caption = "ATENÇÃO: CAIXA ANTIGO ABERTO (" & Format(vDataAberturaCaixa, "dd/mm/yy") & ")"
        lblRotuloAberto.ForeColor = vbRed
        lblRotuloAberto.FontBold = True
        lblRotuloAberto.Left = 15255 - lblRotuloAberto.Width   'mantem a borda direita onde estava a data
        lblRotuloAberto.Visible = True
        lblDataAberturaCaixa.Visible = False
        lblAlerta.Visible = True

        If Not vAvisoCaixaAntigoMostrado Then
            vAvisoCaixaAntigoMostrado = True
            MsgBox "ATENÇÃO: CAIXA ANTIGO ABERTO (" & Format(vDataAberturaCaixa, "dd/mm/yy") & ")" & vbCrLf & vbCrLf & _
                   "Identificamos que o caixa do dia anterior não foi fechado." & vbCrLf & _
                   "O que fazer? Feche o caixa antigo antes de iniciar as vendas de hoje.", vbExclamation, "Aviso do Sistema"
        End If
    End If
Else
    Label12.Caption = "SEU CAIXA ENCONTRA-SE FECHADO!"
    cmdAbrirCaixa.Caption = "1 - ABRIR O CAIXA"
    lblRotuloAberto.Caption = "Caixa Atual Aberto:"
    lblRotuloAberto.ForeColor = vbBlack
    lblRotuloAberto.FontBold = False
    lblRotuloAberto.Left = 12780
    lblRotuloAberto.Visible = False
    lblDataAberturaCaixa.Visible = False
    lblAlerta.Visible = False
End If

'relogio do computador errado: avisa uma vez depois do login (o bloqueio e ao finalizar a venda)
If vLoginConcluido And Not vAvisoRelogioMostrado Then
    vAvisoRelogioMostrado = True
    RelogioConfere
End If
End Sub

Private Sub Verificar_Caixa()
sSQL = "SELECT * " & _
       "FROM caixa_dia " & _
       "WHERE (caixa = '" & StatusBar1.Panels(3).Text & "') and caixa_dia.status = 0;"
Set r = dbData.OpenRecordset(sSQL)

If dbData.FalhouPorConexao Then
    'sem conexao - nao sabe se o caixa esta realmente aberto ou fechado, so bloqueia as acoes que dependem do banco
    vBloqueadoPorFalhaConexao = True
    Timer2.Enabled = True   'passa a verificar sozinho, em segundo plano, se a conexao volta
    StatusBar1.Panels(6).Text = "DESCONECTADO"
    cmdFinalizarAvista.Enabled = False
    cmdFinalizarPrazo.Enabled = False
    cmdOrçamento.Enabled = False
    cmdCancelarPedido.Enabled = False
    cmdRemover.Enabled = False
    cmdAvancado.Enabled = False
    cmdInfProduto.Enabled = False
    txtCodBarra.Enabled = False
    txtQuant.Enabled = False
    txtValor.Enabled = False
    Exit Sub
End If

'chegou aqui = a conexao com o banco esta ok agora (senao teria dado Exit Sub acima) - atualiza
'sempre, nao so na transicao de volta de uma falha, senao o painel fica vazio numa sessao que
'nunca teve problema de conexao (achado: painel aparecia sem nada)
StatusBar1.Panels(6).Text = "CONECTADO"

If vBloqueadoPorFalhaConexao Then
    'conexao voltou - devolve o controle desses botoes para a logica normal abaixo (que decide o estado real deles)
    vBloqueadoPorFalhaConexao = False
    cmdFinalizarAvista.Enabled = True
    cmdFinalizarPrazo.Enabled = True
    cmdOrçamento.Enabled = True
    cmdCancelarPedido.Enabled = True
    cmdRemover.Enabled = True
    cmdAvancado.Enabled = True
    cmdInfProduto.Enabled = True
    txtCodBarra.Enabled = True
    txtQuant.Enabled = True
    txtValor.Enabled = True
End If

If r.BOF Then
    varCodCaixa = CInt(0)
    StatusBar1.Panels(5).Text = Format(varCodCaixa, "0000")
    CAIXA_FECHADO = True
    vDataAberturaCaixa = 0
    vCaixaReaberto = False
Else
    vDataAberturaCaixa = Int(CDate(r("DATA_ABERTURA")))
    vCaixaReaberto = CaixaMarcadoReaberto(r)
    varCodCaixa = CInt(r("codcaixa"))
    StatusBar1.Panels(5).Text = Format(varCodCaixa, "0000")
    lblDataAberturaCaixa.Caption = CDate(r("DATA_ABERTURA"))
    CAIXA_FECHADO = False
End If
AtualizarAvisoCaixaAntigo

If CAIXA_FECHADO = True Then
    If vBotaoOrcamento = False Then
        txtCodBarra.Enabled = False
        txtValor.Enabled = False
        txtQuant.Enabled = False
        txtTotal.Enabled = False
        txtTotalGeral.Enabled = False
        cmdAlterar.Enabled = False
        cmdFinalizarAvista.Enabled = False
        cmdFinalizarPrazo.Enabled = False
        cmdOrçamento.Enabled = False
        cmdCancelarPedido.Enabled = False
        cmdRemover.Enabled = False
        cmdAvancado.Enabled = False
        cmdInfProduto.Enabled = False
        Grid.Enabled = False
        frmCaixaFechado.Visible = True
        Exit Sub
    Else
        txtCodBarra.Enabled = True
        txtValor.Enabled = True
        txtQuant.Enabled = True
        txtTotal.Enabled = True
        txtTotalGeral.Enabled = True
        cmdAlterar.Enabled = True
        cmdFinalizarAvista.Enabled = False
        cmdFinalizarPrazo.Enabled = False
        cmdOrçamento.Enabled = True
        cmdCancelarPedido.Enabled = True
        cmdRemover.Enabled = True
        cmdAvancado.Enabled = False
        cmdInfProduto.Enabled = False
        frmCaixaFechado.Visible = False
        Grid.Enabled = True
        StatusBar1.Panels(5).Text = Format(0, "0000")
    End If
Else
    If varTipoValorVenda = 2 Then
        If lblEstornar.Caption <> "ESTORNO" Then
            txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
            CriarNovoPedido
        End If
    Else
        'HabilitaObjetosVenda False     'desabilitei no dia 21/05/2024 desconto habilitava essa opção
   End If
End If
End Sub


Private Sub cmdCadastarProduto_Click()
frmProdutoNaoCadastrado.Visible = False
txtCodBarra.Enabled = True
txtQuant.Enabled = True
Produtos_CadastoRapido.Show 1
End Sub

Private Sub cmdCal1_Click()
Dim varData As Variant
Dim fCal As Calendario

varData = Empty                    'Inicializa a variável

Set fCal = New Calendario      'Cria o form de calendário
fCal.Show vbModal

varData = fCal.DateSelected    'Recupera a data selecionada

Unload fCal                           'Fecha o form
Set fCal = Nothing                   'Destrói a variável

If Not IsDate(varData) Then Exit Sub   'Valida a data
If varData = 0 Then Exit Sub

mskInicio = Format(varData, "dd/mm/yy")   'Exibe a data no campo
vDataFlexivel = True
Calcular_Prazo
End Sub

Private Sub cmdCancelar_Click()
If lblEstornar.Caption = "ESTORNO" Then
        HabilitaObjetosVenda False
        LimparObjetos_Prazo
        frmVendaFechamento.Visible = False
        txtTotalGeral.Text = Format(txtSubtotal.Text, ocMONEY)
        cmdFinalizarAvista.Enabled = True
        cmdFinalizarPrazo.Enabled = True
        cmdOrçamento.Enabled = False
        cmdCancelarPedido.Enabled = False
        cmdRemover.Enabled = True
        cmdAvancado.Enabled = False
        cmdInfProduto.Enabled = True
        Grid.Enabled = True
        txtCodBarra.Enabled = True
        txtValor.Enabled = True
        txtQuant.Enabled = True
        txtTotal.Enabled = True
        If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
Else
    If vBotaoOrcAtivo = True Then
        HabilitaObjetosVenda True
        vBotaoOrcamento = False
        vBotaoOrcAtivo = False
        LimparObjetos_Prazo
        frmVendaFechamento.Visible = False
        Form_Load
    Else
        HabilitaObjetosVenda False
        frmVendaFechamento.Visible = False
        txtTotalGeral.Text = Format(txtSubtotal.Text, ocMONEY)
        cmdFinalizarAvista.Enabled = True
        cmdFinalizarPrazo.Enabled = True
        cmdOrçamento.Enabled = True
        cmdCancelarPedido.Enabled = True
        cmdRemover.Enabled = True
        cmdAvancado.Enabled = True
        cmdInfProduto.Enabled = True
        Grid.Enabled = True
        txtCodBarra.Enabled = True
        txtValor.Enabled = True
        txtQuant.Enabled = True
        txtTotal.Enabled = True
        LimparObjetos_Prazo
        If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
    End If
End If
vUsandoCashBack = False
frmCashBack.Visible = False
vCashbackCodigosUsados = ""
End Sub

Private Sub cmdCancelarPedido_Click()
Dim bTrans As Boolean
If txtQuant.BackColor = &HC0FFC0 Then
    txtQuant_KeyPress (13)
End If

If lblEstornar.Caption <> "ESTORNO" Then
   If Grid.Rows >= 2 Then
      If ShowMsg("Existe uma compra em aberto. Deseja cancelar essa compra?", vbQuestion + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub
        On Error GoTo ErrHandlerCancelarPedido
        dbData.Execute "BEGIN TRANSACTION"
        bTrans = True
        dbData.Execute "DELETE FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ");"
        dbData.Execute "DELETE FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
        dbData.Execute "COMMIT TRANSACTION"
        bTrans = False
        On Error GoTo 0
    End If
    'HabilitaObjetosVenda False
    LimparObjetos_Pedido
    txtTotalGeral.Text = ""
    LimparGrid_Pedido
    LimparObjetos_Prazo
    txtCodPedido.Text = ""
    lblEstornar.Caption = ""
    frmVendaFechamento.Visible = False
    
    
    If vBotaoOrcAtivo = True Then
        HabilitaObjetosVenda True
        vBotaoOrcamento = False
        vBotaoOrcAtivo = False
        Form_Load
    Else
        CriarNovoPedido
        If varTipoValorVenda = 1 Then txtCodBarra.SetFocus
    End If
    
    
    'CriarNovoPedido
    'If varTipoValorVenda = 1 Then txtCodBarra.SetFocus
Else
    MsgBox "Não é permitido cancelar esse pedido dessa forma!", vbInformation, "Aviso do Sistema"
    HabilitaObjetosVenda False
    If varTipoValorVenda = 1 Then txtCodBarra.SetFocus
    Exit Sub
End If

vTipoEdicao = ""
'Dim varPosicao As Boolean
'varPosicao = InStr(1, txtCodBarra.Text, "*")
'MsgBox varPosicao

'Dim seuTextBox As String
'Dim qtdeCapturada As String
'Dim barcodCapturado As String
'Dim arrayString As Variant

'seuTextBox = txtCodBarra.Text

'arrayString = Split(seuTextBox, "*", -1)

'qtdeCapturada = arrayString(0)
'barcodCapturado = arrayString(1)
'MsgBox qtdeCapturada
'MsgBox barcodCapturado
Exit Sub

ErrHandlerCancelarPedido:
   If bTrans Then
      dbData.Execute "ROLLBACK TRANSACTION"
      bTrans = False
   End If
   MsgBox "Erro ao cancelar o pedido: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub Retorna_Produtos_Estoque()
If lblTipoPedido.Caption <> "ORÇAMENTO" Then
   For i = 1 To Grid.Rows - 1
      dbData.Execute "UPDATE produtos SET quant_estoque = quant_estoque + " & Replace(CDbl(Grid.TextMatrix(i, 5)), ",", ".") & " WHERE (codigo = " & Grid.TextMatrix(i, 2) & ");"
   Next
End If
End Sub

Private Sub MudarPedidoReaberto()
sSQL = "UPDATE pedidos SET status_pedido = 0, reaberto = 1, maquina = '" & var_Maquina & "' WHERE (cod_pedido = " & txtCodPedido.Text & ");"
dbData.Execute sSQL

'dbData.Execute "UPDATE Pedidos_Reabertura SET status_pedido = 0 WHERE (cod_pedido = " & txtCodPedido.Text & ");"
End Sub


Private Sub cmdFechar_Click()
Dim bTrans As Boolean
'If txtCodPedido.Text = "" Then Exit Sub

If lblEstornar.Caption = "ESTORNO" Then
    MsgBox "Não é possivel sair de um estorno em aberto, Finalize-o!", vbCritical, "Aviso do Sistema"
    Exit Sub
ElseIf lblEstornar.Caption = "REIMPRESSÃO" Then
    MsgBox "Não é possivel sair de uma reimpressão em aberto, Finalize-a!", vbCritical, "Aviso do Sistema"
    Exit Sub
Else
   If Grid.Rows >= 2 Then
      If ShowMsg("Existe uma compra em aberto. Deseja sair e cancelar a compra?", vbQuestion + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub
        On Error GoTo ErrHandlerFechar
        dbData.Execute "BEGIN TRANSACTION"
        bTrans = True
        dbData.Execute "DELETE FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ");"
        dbData.Execute "DELETE FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
        dbData.Execute "COMMIT TRANSACTION"
        bTrans = False
        On Error GoTo 0
   
   ElseIf txtCodPedido.Text <> "" Then
      dbData.Execute "DELETE FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
   End If
End If

'tirar o sistema da memoria
EncerrarPrograma
Exit Sub

ErrHandlerFechar:
   If bTrans Then
      dbData.Execute "ROLLBACK TRANSACTION"
      bTrans = False
   End If
   MsgBox "Erro ao fechar o PDV: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub RemoverParcelaDuplicadaNumero1()
'remove a parcela numero=1 duplicada do pedido atual, se existirem 2 (mesma logica usada em A VISTA e A PRAZO)
sSQL = "SELECT CODIGO, COD_PEDIDO, NUMERO FROM parcelas " & _
       "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    If r.RecordCount = 2 Then
        dbData.Execute "DELETE FROM parcelas WHERE (CODIGO =(SELECT MAX(CODIGO) FROM parcelas WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1)) );"
    End If
End If
End Sub

Private Sub RatearDescontoItensPedido()
'aplica o desconto no pedido_itens e ajusta o item de maior codigo para bater o valor exato (mesma logica em A VISTA e A PRAZO)
Dim vSomaDescItens As Currency
Dim vValorDescVenda As Currency
Dim vValorSobraDesc As Currency

        If vDescItensVenda <> "0,00" Then
            'adiciona em cada item do pedido o valor do desconto
            sSQL = "UPDATE pedidos_itens SET desconto = ROUND(subtotal * " & Replace(CDbl(vDescItensVenda), ",", ".") & " / 100, 2), total = subtotal - ROUND(subtotal * " & Replace(CDbl(vDescItensVenda), ",", ".") & " / 100, 2), data = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "' where (cod_pedido = " & txtCodPedido.Text & ")"
            dbData.Execute sSQL
            
            'soma todos os descontos dos itens da venda em real
            sSQL = "SELECT SUM(Desconto) AS varSomaDescItens FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            Set r = dbData.OpenRecordset(sSQL)
            
            If Not r.EOF Then
                vSomaDescItens = FormatNumber(ValidateNull(r("varSomaDescItens")), 2)
            End If
            
            'consulto quanto é para ser o valor do desconto em real
            sSQL = "SELECT ValorDescReal FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            Set r = dbData.OpenRecordset(sSQL)
            
            If Not r.EOF Then
                vValorDescVenda = FormatNumber(ValidateNull(r("ValorDescReal")), 2)
            End If
            
            'se o valor total do desconto for maior que a soma dos desconto dos itens da venda
            If vValorDescVenda < vSomaDescItens Then
                vValorSobraDesc = CCur(vSomaDescItens - vValorDescVenda)
                sSQL = "UPDATE pedidos_itens SET Desconto = Desconto - " & Replace(CCur(vValorSobraDesc), ",", ".") & ", Total = Total + " & Replace(CCur(vValorSobraDesc), ",", ".") & " " & _
                        "WHERE (CODIGO = " & _
                "(SELECT MAX(CODIGO) FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")))"
                dbData.Execute sSQL
            ElseIf vValorDescVenda > vSomaDescItens Then
                vValorSobraDesc = CCur(vValorDescVenda - vSomaDescItens)
                sSQL = "UPDATE pedidos_itens SET Desconto = Desconto + " & Replace(CCur(vValorSobraDesc), ",", ".") & ", Total = Total - " & Replace(CCur(vValorSobraDesc), ",", ".") & " " & _
                        "WHERE (CODIGO = " & _
                "(SELECT MAX(CODIGO) FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")))"
                dbData.Execute sSQL
            End If
        Else
            If lblEstornar.Caption = "ESTORNO" Then
                sSQL = "UPDATE pedidos_itens SET Desconto = '0.00', Total = Subtotal " & _
                        "WHERE (cod_pedido = " & txtCodPedido.Text & ")"
                dbData.Execute sSQL
            End If
        End If
End Sub

Private Sub RatearAcrescimoItensPedido()
'aplica o acrescimo (optAscrescRS/optAscrescPorc/txtAcresc) rateado proporcionalmente ao
'subtotal de cada item em pedidos_itens.ValorAcrescimo, e ajusta o item de maior codigo pra
'bater o valor exato - mesmo padrao de rateio/arredondamento do RatearDescontoItensPedido,
'so que pro acrescimo (alimenta TbNFCe_Itens.ValorOutras / TbNFCe.OutrasDespesasAces na NFCe)
Dim vAcrescItensVenda As Currency
Dim vSomaAcrescItens As Currency
Dim vValorAcrescVenda As Currency
Dim vValorSobraAcresc As Currency

        If varValorRealAcresc <> 0 And CCur(txtSubtotal.Text) <> 0 Then
            vAcrescItensVenda = FormatNumber((CCur(varValorRealAcresc) / CCur(txtSubtotal.Text)) * 100, 2)

            'adiciona em cada item do pedido o valor do acrescimo
            sSQL = "UPDATE pedidos_itens SET ValorAcrescimo = (subtotal * " & Replace(CDbl(vAcrescItensVenda), ",", ".") & " / 100) where (cod_pedido = " & txtCodPedido.Text & ")"
            dbData.Execute sSQL

            'soma todos os acrescimos dos itens da venda em real
            sSQL = "SELECT SUM(ValorAcrescimo) AS varSomaAcrescItens FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            Set r = dbData.OpenRecordset(sSQL)

            If Not r.EOF Then
                vSomaAcrescItens = FormatNumber(ValidateNull(r("varSomaAcrescItens")), 2)
            End If

            'consulto quanto e para ser o valor do acrescimo em real
            sSQL = "SELECT ValorAcrescReal FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            Set r = dbData.OpenRecordset(sSQL)

            If Not r.EOF Then
                vValorAcrescVenda = FormatNumber(ValidateNull(r("ValorAcrescReal")), 2)
            End If

            'se o valor total do acrescimo for maior que a soma do acrescimo dos itens da venda
            If vValorAcrescVenda < vSomaAcrescItens Then
                vValorSobraAcresc = CCur(vSomaAcrescItens - vValorAcrescVenda)
                sSQL = "UPDATE pedidos_itens SET ValorAcrescimo = ValorAcrescimo - " & Replace(CCur(vValorSobraAcresc), ",", ".") & " " & _
                        "WHERE (CODIGO = " & _
                "(SELECT MAX(CODIGO) FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")))"
                dbData.Execute sSQL
            ElseIf vValorAcrescVenda > vSomaAcrescItens Then
                vValorSobraAcresc = CCur(vValorAcrescVenda - vSomaAcrescItens)
                sSQL = "UPDATE pedidos_itens SET ValorAcrescimo = ValorAcrescimo + " & Replace(CCur(vValorSobraAcresc), ",", ".") & " " & _
                        "WHERE (CODIGO = " & _
                "(SELECT MAX(CODIGO) FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")))"
                dbData.Execute sSQL
            End If
        Else
            sSQL = "UPDATE pedidos_itens SET ValorAcrescimo = 0 WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            dbData.Execute sSQL
        End If
End Sub

Private Sub RatearFreteItensPedido()
'aplica o frete (txtFrete, sempre R$, sem opcao de %) rateado proporcionalmente ao subtotal
'de cada item em pedidos_itens.ValorFrete, e ajusta o item de maior codigo pra bater o valor
'exato - mesmo padrao de RatearDescontoItensPedido/RatearAcrescimoItensPedido (alimenta
'TbNFCe_Itens.Valor_Frete / TbNFCe.Valor_Frete na NFCe)
Dim vFreteItensVenda As Currency
Dim vSomaFreteItens As Currency
Dim vValorFreteVenda As Currency
Dim vValorSobraFrete As Currency

        If varValorRealFrete <> 0 And CCur(txtSubtotal.Text) <> 0 Then
            vFreteItensVenda = FormatNumber((CCur(varValorRealFrete) / CCur(txtSubtotal.Text)) * 100, 2)

            'adiciona em cada item do pedido o valor do frete
            sSQL = "UPDATE pedidos_itens SET ValorFrete = (subtotal * " & Replace(CDbl(vFreteItensVenda), ",", ".") & " / 100) where (cod_pedido = " & txtCodPedido.Text & ")"
            dbData.Execute sSQL

            'soma todos os fretes dos itens da venda em real
            sSQL = "SELECT SUM(ValorFrete) AS varSomaFreteItens FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            Set r = dbData.OpenRecordset(sSQL)

            If Not r.EOF Then
                vSomaFreteItens = FormatNumber(ValidateNull(r("varSomaFreteItens")), 2)
            End If

            'consulto quanto e para ser o valor do frete em real
            sSQL = "SELECT ValorFreteReal FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            Set r = dbData.OpenRecordset(sSQL)

            If Not r.EOF Then
                vValorFreteVenda = FormatNumber(ValidateNull(r("ValorFreteReal")), 2)
            End If

            'se o valor total do frete for maior que a soma do frete dos itens da venda
            If vValorFreteVenda < vSomaFreteItens Then
                vValorSobraFrete = CCur(vSomaFreteItens - vValorFreteVenda)
                sSQL = "UPDATE pedidos_itens SET ValorFrete = ValorFrete - " & Replace(CCur(vValorSobraFrete), ",", ".") & " " & _
                        "WHERE (CODIGO = " & _
                "(SELECT MAX(CODIGO) FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")))"
                dbData.Execute sSQL
            ElseIf vValorFreteVenda > vSomaFreteItens Then
                vValorSobraFrete = CCur(vValorFreteVenda - vSomaFreteItens)
                sSQL = "UPDATE pedidos_itens SET ValorFrete = ValorFrete + " & Replace(CCur(vValorSobraFrete), ",", ".") & " " & _
                        "WHERE (CODIGO = " & _
                "(SELECT MAX(CODIGO) FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")))"
                dbData.Execute sSQL
            End If
        Else
            sSQL = "UPDATE pedidos_itens SET ValorFrete = 0 WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            dbData.Execute sSQL
        End If
End Sub

Private Sub BaixarEstoqueItensPedido()
'baixa o estoque dos itens do grid em lote (UNION ALL agregado) + guarda contra estoque negativo/corrida (mesma logica em A VISTA e A PRAZO)

        If Grid.Rows > 1 Then
            Dim sBaixaEstoque As String
            sBaixaEstoque = ""
            For i = 1 To Grid.Rows - 1
                If sBaixaEstoque <> "" Then sBaixaEstoque = sBaixaEstoque & " UNION ALL "
                sBaixaEstoque = sBaixaEstoque & "SELECT " & Grid.TextMatrix(i, 2) & " AS codigo, " & Replace(CDbl(Grid.TextMatrix(i, 5)), ",", ".") & " AS qtd"
            Next
            Dim vQtdCodigosEstoque As Long, vRegAfetadosEstoque As Long
            vQtdCodigosEstoque = SQLExecutaRetorno("SELECT COUNT(DISTINCT codigo) AS r FROM (" & sBaixaEstoque & ") t", "r", 0)
            dbData.Execute "UPDATE p SET p.quant_estoque = p.quant_estoque - agg.qtd FROM produtos p INNER JOIN (SELECT codigo, SUM(qtd) AS qtd FROM (" & sBaixaEstoque & ") t GROUP BY codigo) agg ON agg.codigo = p.codigo" & IIf(bEstNeg, "", " WHERE p.quant_estoque >= agg.qtd") & ";", vRegAfetadosEstoque
            If Not bEstNeg And vRegAfetadosEstoque < vQtdCodigosEstoque Then
                Dim rProdSemEstoque As ADODB.Recordset, vMsgProdSemEstoque As String
                Set rProdSemEstoque = dbData.OpenRecordset("SELECT p.descricao FROM produtos p INNER JOIN (SELECT codigo, SUM(qtd) AS qtd FROM (" & sBaixaEstoque & ") t GROUP BY codigo) agg ON agg.codigo = p.codigo WHERE p.quant_estoque < agg.qtd")
                Do While Not rProdSemEstoque.EOF
                    vMsgProdSemEstoque = vMsgProdSemEstoque & "- " & rProdSemEstoque!descricao & vbCrLf
                    rProdSemEstoque.MoveNext
                Loop
                Err.Raise vbObjectError + 1, "cmdFinalizar_Click", "Estoque insuficiente pra finalizar a venda. Remova o(s) produto(s) abaixo do carrinho e tente novamente:" & vbCrLf & vMsgProdSemEstoque
            End If
        End If
End Sub

Private Sub cmdUsarEscolhidos_Click()
   'soma so os cashbacks marcados no lstCashBack e guarda os CODIGOs pra baixa seletiva
   If frmVendaFechamento.Visible = False Then
      MsgBox "Inicie a finalização da venda (Venda à Vista ou Venda à Prazo) antes de usar o cashback.", vbExclamation, "Cashback"
      Exit Sub
   End If
   Dim dSomaCB As Double, dSubCB As Double
   Dim sCodsCB As String
   dSomaCB = 0
   sCodsCB = ""
   For i = 1 To lstCashBack.ListItems.Count
      If lstCashBack.ListItems(i).Checked Then
         dSomaCB = dSomaCB + Val(Replace(Replace(lstCashBack.ListItems(i).ListSubItems(3).Text, ".", ""), ",", "."))
         sCodsCB = sCodsCB & IIf(sCodsCB = "", "", ",") & lstCashBack.ListItems(i).Tag
      End If
   Next i

   If sCodsCB = "" Then
      MsgBox "Marque ao menos um cashback para usar.", vbExclamation, "Cashback"
      Exit Sub
   End If

   dSubCB = Val(Replace(Replace(txtSubtotal.Text, ".", ""), ",", "."))
   If dSubCB > 0 And dSomaCB > dSubCB Then
      MsgBox "Cashback marcado (" & FormatNumber(dSomaCB, 2) & ") maior que o valor da venda." & vbCrLf & _
             "Será abatido até o total da venda (" & FormatNumber(dSubCB, 2) & "); o saldo restante dos marcados será consumido.", vbInformation, "Cashback"
      dSomaCB = dSubCB
   End If

   optDescRS.Value = True
   txtDesc.Text = FormatNumber(dSomaCB, 2)
   Calcular_Desconto   'sem txtDesc_Change: recalcula txtTotalDesc na marra
   vUsandoCashBack = (dSomaCB > 0)
   vCashbackCodigosUsados = sCodsCB
   frmCashBack.Visible = False
End Sub

Private Sub cmdMarcarTodos_Click()
   Dim bTodas As Boolean
   If lstCashBack.ListItems.Count = 0 Then Exit Sub
   bTodas = True
   For i = 1 To lstCashBack.ListItems.Count
      If Not lstCashBack.ListItems(i).Checked Then bTodas = False: Exit For
   Next i
   For i = 1 To lstCashBack.ListItems.Count
      lstCashBack.ListItems(i).Checked = Not bTodas
   Next i
   If bTodas Then cmdMarcarTodos.Caption = "Marcar Todos" Else cmdMarcarTodos.Caption = "Desmarcar Todos"
End Sub

Private Sub lstCashBack_ItemCheck(ByVal item As MSComctlLib.ListItem)
   'mantem o caption do cmdMarcarTodos coerente quando o usuario marca/desmarca na mao
   Dim bTodas As Boolean
   bTodas = (lstCashBack.ListItems.Count > 0)
   For i = 1 To lstCashBack.ListItems.Count
      If Not lstCashBack.ListItems(i).Checked Then bTodas = False: Exit For
   Next i
   If bTodas Then cmdMarcarTodos.Caption = "Desmarcar Todos" Else cmdMarcarTodos.Caption = "Marcar Todos"
End Sub

Public Function GerarEImprimirNFCeParaPedido(ByVal pCodPedido As Long) As Boolean
'gera, transmite e imprime a NFCe de um pedido ja fechado, sem pedir confirmacao (chamado
'pelo Estonar - cmdNFCe). Mesmo procedimento fiscal de cmdFinalizar_Click, mas independente
'do estado da tela do PDV (nao mexe em txtCodPedido/txtCodCliente/cboTipoPgto).
On Error GoTo ErrHandlerGerarNFCe

Dim sSQL As String
Dim r As ADODB.Recordset, rNFCe As ADODB.Recordset, rNFCeItens As ADODB.Recordset
Dim bTrans As Boolean
Dim iRetorno As Boolean
Dim EncontroErroNFCe As Boolean
Dim vTipoPgtoPedido As String
Dim NFCeContingencia As Boolean

GerarEImprimirNFCeParaPedido = False

If NFCeJaExisteParaPedido(CStr(pCodPedido)) Then
    MsgBox "NFCe para esse pedido já foi criada.", vbInformation, "Aviso do Sistema"
    Exit Function
End If

sSQL = "SELECT tipo_pagamento FROM pedidos WHERE (cod_pedido = " & pCodPedido & ")"
Set r = dbData.OpenRecordset(sSQL)
If r.EOF Then
    MsgBox "Pedido não encontrado.", vbExclamation, "Aviso do Sistema"
    Exit Function
End If
vTipoPgtoPedido = ValidateNull(r("tipo_pagamento"))
If r.State <> 0 Then r.Close
Set r = Nothing

If vConfImprimeNFCeLocal <> "SIM" Then
    MsgBox "Essa máquina não está configurada para emitir NFCe localmente.", vbExclamation, "Aviso do Sistema"
    Exit Function
End If

If (vTipoPgtoPedido = "à Prazo" Or vTipoPgtoPedido = "à PRAZO") And vNFCeConfPrazo <> "SIM" Then
    MsgBox "A emissão de NFCe para vendas à Prazo está desativada nas configurações.", vbExclamation, "Aviso do Sistema"
    Exit Function
End If

Dim oIni As ini
Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"
var_ImpNFCe = oIni.LerTexto("IMPRESSORA_NFCE", "impressora")
Set oIni = Nothing

Dim Prt As Printer
For Each Prt In Printers
   If Prt.DeviceName = var_ImpNFCe Then
      Set Printer = Prt
      Exit For
   End If
Next

sSQL = "SELECT TOP 1 NFCeOffline FROM empresa ORDER BY fantasia;"
Set r = dbData.OpenRecordset(sSQL)
NFCeContingencia = r!NFCeOffline
If r.State <> 0 Then r.Close
Set r = Nothing

VerificarConexaoParaNFCe NFCeContingencia

dbData.Execute "BEGIN TRANSACTION"
bTrans = True

sSQL = "EXEC NFCeIncluir " & pCodPedido
dbData.Execute sSQL

sSQL = "SELECT IdNFProd FROM TbNFCe WHERE Num_OS_VD_Origem = " & pCodPedido
Set rNFCe = dbData.OpenRecordset(sSQL)

If rNFCe.RecordCount = 0 Then
    dbData.Execute "ROLLBACK TRANSACTION"
    bTrans = False
    MsgBox "Não foi possível gerar a NFCe para esse pedido.", vbExclamation, "Aviso do Sistema"
    Exit Function
End If

PreencherReformaTributariaNFCe CLng(rNFCe!IdNFProd), dbData.ActiveConnection

sSQL = "INSERT INTO [TbNFCe_Faturas] ([IdNFProd],[IDParcela],[TipoPgto],[Vencimento],[Valor],[IdBandeira],[CartaoNumeroAutorizacao]) " & _
       "SELECT " & rNFCe!IdNFProd & ", NUMERO, dbo.NFCeFormaPagto(FORMA_PGTO, TIPO_CARTAO), DATA, VALOR, '01', '' " & _
       "FROM [parcelas] WHERE COD_PEDIDO = " & pCodPedido
dbData.Execute sSQL

sSQL = "SELECT IdNFProd, IdNFProd_Item, IDProduto, CodBarras, DescricaoProduto, CodNcm, CFOP, Bc_Icms, ICMSCST, IPICST, COFINSCST, PISCST, UN " & _
       "FROM TbNFCe_Itens WHERE (IdNFProd = " & rNFCe!IdNFProd & ");"
Set rNFCeItens = dbData.OpenRecordset(sSQL)

EncontroErroNFCe = ValidarItensNFCe(rNFCeItens)

dbData.Execute "COMMIT TRANSACTION"
bTrans = False

If EncontroErroNFCe Then
    MsgBox "A NFCe foi criada, mas algum item tem dado fiscal incompleto (NCM/CFOP/CST). Corrija o cadastro do produto antes de transmitir.", vbExclamation, "Aviso do Sistema"
    Exit Function
End If

DoEvents
iRetorno = TransmitirNFCe(rNFCe!IdNFProd, "1", Not NFCeContingencia, "65", True)
If Not iRetorno And Not NFCeContingencia Then SugerirContingenciaSeSefazCaida

If iRetorno Then
    Dim sistNFe As snfe.Util
    Set sistNFe = New snfe.Util
    ConfiguraDLLNFeNFCe 65, "1", sistNFe
    If Not NFCeContingencia Then
       ImprimirDANFCeSeguro sistNFe, False
    Else
       ImprimirDANFCeSeguro sistNFe, True
    End If
    GerarEImprimirNFCeParaPedido = True
Else
    MsgBox "A NFCe foi criada mas não foi autorizada pela SEFAZ.", vbExclamation, "Aviso do Sistema"
End If

Exit Function

ErrHandlerGerarNFCe:
If bTrans Then
    dbData.Execute "ROLLBACK TRANSACTION"
End If
MsgBox "Erro ao gerar a NFCe: " & Err.Description, vbCritical, "Erro"
End Function

Private Sub ImprimirDANFCeSeguro(ByVal pSist As snfe.Util, ByVal pContingencia As Boolean)
'imprime o DANFCe sem derrubar o fechamento da venda: se a impressora do config.ini nao existir neste computador, ou a DLL falhar ao imprimir, avisa em linguagem simples (a NFCe ja foi autorizada)
Dim Prt As Printer
Dim bAchou As Boolean
Dim sErroImp As String

If Trim(var_ImpNFCe) <> "" Then
    For Each Prt In Printers
        If Prt.DeviceName = var_ImpNFCe Then bAchou = True: Exit For
    Next
    If Not bAchou Then
        MsgBox "A NFC-e foi autorizada, mas o cupom não foi impresso." & vbCrLf & vbCrLf & _
               "A impressora '" & var_ImpNFCe & "' não foi encontrada neste computador." & vbCrLf & vbCrLf & _
               "Confira se ela está instalada e ligada, ou se o nome em IMPRESSORA_NFCE no arquivo config.ini está igual ao nome da impressora no Windows." & vbCrLf & _
               "Depois, reimprima o cupom em Consultar NFC-e.", vbExclamation, "Impressora não encontrada"
        Exit Sub
    End If
End If

On Error Resume Next
If pContingencia Then
    Call pSist.DANFCeOFFImprimir(xCaminhoXML, True, var_ImpNFCe, True, xCaminhoPDF, 0, False, False, "")
Else
    Call pSist.DANFCeImprimir(xCaminhoXML, True, var_ImpNFCe, True, xCaminhoPDF, 0, False, False, "")
End If
If Err.Number <> 0 Then
    sErroImp = Err.Description
    Err.Clear
    On Error GoTo 0
    MsgBox "A NFC-e foi autorizada, mas não foi possível imprimir o cupom na impressora '" & var_ImpNFCe & "'." & vbCrLf & vbCrLf & _
           "Detalhe: " & sErroImp & vbCrLf & vbCrLf & _
           "Reimprima o cupom em Consultar NFC-e.", vbExclamation, "Falha na impressão"
End If
On Error GoTo 0
End Sub

Private Function NFCeJaExisteParaPedido(ByVal pCodPedido As String) As Boolean
'confere se ja existe uma NFCe emitida para esse pedido (mesma checagem em A VISTA e A PRAZO, so nomes de recordset diferiam)
Dim rChecaNFCe As ADODB.Recordset
Dim vSQLChecaNFCe As String
vSQLChecaNFCe = "SELECT Num_OS_VD_Origem FROM TbNFCe WHERE (Num_OS_VD_Origem = " & pCodPedido & ");"
Set rChecaNFCe = dbData.OpenRecordset(vSQLChecaNFCe)
NFCeJaExisteParaPedido = Not rChecaNFCe.BOF
End Function

Private Function ValidarItensNFCe(ByVal rItens As ADODB.Recordset) As Boolean
'valida NCM/CFOP/CST ICMS/PIS/COFINS/UN de cada item do pedido; para no primeiro item com erro (mesma logica em A VISTA e A PRAZO). Retorna True se encontrou erro.
Dim vEncontrouErro As Boolean
Dim vI As Long

vEncontrouErro = False

For vI = 1 To rItens.RecordCount
    'NCM (GTIN)..........
    If rItens!CodBarras <> "SEM GTIN" Then
        If Len(rItens!CodBarras) > 13 Or Len(rItens!CodBarras) < 8 Then
            vEncontrouErro = True
        End If
    End If
    If vEncontrouErro Then Exit For

    'CFOP..........
    If rItens!CFOP <> Empty Then
        If Len(rItens!CFOP) > 4 Or Len(rItens!CFOP) < 4 Then
            vEncontrouErro = True
        End If
    End If
    If vEncontrouErro Then Exit For

    'ICMS CST..........
    If rItens!ICMSCST <> Empty Then
        If Len(rItens!ICMSCST) > 3 Or Len(rItens!ICMSCST) < 3 Then
            vEncontrouErro = True
        End If
    End If
    If vEncontrouErro Then Exit For

    'PIS CST..........
    If rItens!PISCST <> Empty Then
        If Len(rItens!PISCST) > 2 Or Len(rItens!PISCST) < 2 Then
            vEncontrouErro = True
        End If
    End If
    If vEncontrouErro Then Exit For

    'COFINS CST..........
    If rItens!COFINSCST <> Empty Then
        If Len(rItens!COFINSCST) > 2 Or Len(rItens!COFINSCST) < 2 Then
            vEncontrouErro = True
        End If
    End If
    If vEncontrouErro Then Exit For

    'NCM..........
    If rItens!CodNcm <> Empty Then
        If Len(rItens!CodNcm) > 8 Or Len(rItens!CodNcm) < 8 Then
            vEncontrouErro = True
        End If
    End If
    If vEncontrouErro Then Exit For

    'UNIDADE DE MEDIDA..........
    If rItens!UN <> Empty Then
        If Len(rItens!UN) > 2 Or Len(rItens!UN) < 1 Then
            vEncontrouErro = True
        End If
    End If
    If vEncontrouErro Then Exit For

    rItens.MoveNext
Next

ValidarItensNFCe = vEncontrouErro
End Function

Private Sub AplicarCashbackVenda(ByVal pCashbackHabilitado As String, ByVal pCashbackPercentual As String)
'da baixa no cashback anterior (se usado na venda) e cria o cashback dessa venda; recebe a config de A VISTA (vCashbackAV/vCashbackValorAV) ou A PRAZO (vCashbackAP/vCashbackValorAP) como parametro
Dim vValorVenda As Currency
Dim ValorCash As Currency
Dim vCashbackValidade As Date

If txtCodCliente.Text <> "1" Then
    If pCashbackHabilitado = "SIM" Then
        'Cashback dar baixa
        If vUsandoCashBack = True Then
            Dim sFiltroCodCash As String
            If Trim(vCashbackCodigosUsados) <> "" Then sFiltroCodCash = " and CODIGO in (" & vCashbackCodigosUsados & ")" Else sFiltroCodCash = ""
            dbData.Execute "UPDATE Pedidos_Cashback SET VALOR_ABATIDO = VALOR_CASHBACK, ABATIDO = 1, DATA_ABATIDO = '" & Format$(Date, "yyyymmdd") & "', COD_PEDIDOABATIDO = " & txtCodPedido.Text & ", COD_FUNCIONARIO = " & txtCodFuncAP.Text & " WHERE (COD_CLIENTE = " & txtCodCliente.Text & ") and ABATIDO = 0 and INVALIDO = 0" & sFiltroCodCash & ";"
        End If
        
        'valor do cashback
        Dim dPercCash As Double
        dPercCash = Val(Replace(Trim(pCashbackPercentual), ",", "."))   'config vem como texto ("1,5")
        vValorVenda = CCur(txtTotalDesc.Text)
        ValorCash = (vValorVenda * dPercCash) / 100
        
        'validade do cashback (Date puro - sem roundtrip String->Date por locale)
        vCashbackValidade = DateAdd("d", Val(vCashbackLimite), Date)
        
        lNovoCod = Autonumeracao_Cashback
        sSQL = "INSERT INTO Pedidos_Cashback (CODIGO, COD_PEDIDO, VALOR_VENDA, VALOR_CASHBACK, VALOR_ABATIDO, ABATIDO, VALIDADE, INVALIDO, COD_FUNCIONARIO, COD_CLIENTE) VALUES (" & _
        lNovoCod & ", " & txtCodPedido.Text & ", " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & Replace(CCur(ValorCash), ",", ".") & ", 0, 0, '" & Format$(vCashbackValidade, "yyyymmdd") & "', 0, " & txtCodFuncAP.Text & ", " & txtCodCliente.Text & ");"
        dbData.Execute sSQL
    End If
End If
End Sub

Private Function ValidarCPFCNPJCliente(ByVal pPermitirClienteAvulso As Boolean) As String
'consulta e valida/formata o CPF ou CNPJ do cliente pra NFCe (mesma logica em A VISTA e A PRAZO). Preserva os GoTo/labels de retry originais
'de proposito (nao virou Do/Loop): dentro do Case 11, se o usuario digitar um CNPJ invalido, o GoTo pula pro label do Case 14 (CNPJDigitadoErrado2)
'e vice-versa - um Do/Loop separado por Case quebraria esse cruzamento. Preenche rCliente (module-level) igual o codigo original fazia.
'pPermitirClienteAvulso=True ativa o fluxo extra do cliente Codigo=1 (input de CPF na hora) - so existia no A VISTA; A PRAZO chama com False
'porque cliente Codigo=1 ja e bloqueado antes, no inicio de cmdFinalizar_Click.
Dim vCPF As String
Dim vJaTratadoAvulso As Boolean

sSQL2 = "SELECT CPF, CODIGO FROM cliente WHERE (codigo = " & txtCodCliente.Text & ");"
Set rCliente = dbData.OpenRecordset(sSQL2)

If Not rCliente.EOF Then
    If pPermitirClienteAvulso And rCliente!Codigo = 1 Then
        vJaTratadoAvulso = True
        If vNFCeConfCPF = "SIM" Then
            If ShowMsg("Deseja inserir o CPF no NFCe?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                vCPF = InputBox("Informe o CPF do cliente:", "EMISSÃO DE NFCe", "")
                If Not Vazio(vCPF) Then
                    If Len(vCPF) = 11 Then
                        If Validar_CPF(vCPF) = False Then
                            MsgBox "CPF Informado não é valido", vbInformation, "ATENÇÃO! AVISO IMPORTANTE!"
                            GoTo CPFDigitadoErrado2
                        Else
                            vCPF = RetirarMascaras(vCPF)
                            GoTo PularInserirCPF
                        End If
                    ElseIf Len(vCPF) = 14 Then
                        If Validar_CNPJ(vCPF) = False Then
                            MsgBox "CNPJ Informado não é valido", vbInformation, "ATENÇÃO! AVISO IMPORTANTE!"
                            GoTo CNPJDigitadoErrado2
                        Else
                            vCPF = RetirarMascaras(vCPF)
                            GoTo PularInserirCPF
                        End If
                    End If
                Else
                    vCPF = ""
                End If
            Else
                vCPF = ""
            End If
        End If
    Else
        vCPF = RetirarMascaras(ValidateNull(rCliente!CPF))
    End If
Else
    vCPF = ""
End If

'validar CPF
Select Case Len(vCPF)
    Case 0
        If Not vJaTratadoAvulso And vNFCeConfCPF = "SIM" Then
            If ShowMsg("Deseja inserir o CPF no NFCe?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                vCPF = InputBox("Informe o CPF do cliente:", "EMISSÃO DE NFCe", "")
                If Not Vazio(vCPF) Then
                    If Len(vCPF) = 11 Then
                        If Validar_CPF(vCPF) = False Then
                            MsgBox "CPF Informado não é valido", vbInformation, "ATENÇÃO! AVISO IMPORTANTE!"
                            GoTo CPFDigitadoErrado2
                        Else
                            vCPF = RetirarMascaras(vCPF)
                            GoTo PularInserirCPF
                        End If
                    ElseIf Len(vCPF) = 14 Then
                        If Validar_CNPJ(vCPF) = False Then
                            MsgBox "CNPJ Informado não é valido", vbInformation, "ATENÇÃO! AVISO IMPORTANTE!"
                            GoTo CNPJDigitadoErrado2
                        Else
                            vCPF = RetirarMascaras(vCPF)
                            GoTo PularInserirCPF
                        End If
                    Else
                        vCPF = ""
                    End If
                Else
                    vCPF = ""
                End If
            Else
                vCPF = ""
            End If
        Else
            vCPF = Empty
        End If
    Case 14
CNPJDigitadoErrado2:
        If Validar_CNPJ(vCPF) = False Then
            If vNFCeConfCPF = "SIM" Then
                If ShowMsg("Deseja inserir o CNPJ no NFCe?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                    vCPF = InputBox("Informe o CNPJ do cliente:", "EMISSÃO DE NFCe", "")
                    If Not Vazio(vCPF) Then
                        If Len(vCPF) = 11 Then
                            If Validar_CPF(vCPF) = False Then
                                MsgBox "CPF Informado não é valido", vbInformation, "ATENÇÃO! AVISO IMPORTANTE!"
                                GoTo CPFDigitadoErrado2
                            Else
                                vCPF = Format(vCPF, "000\.000\.000\-00")
                            End If
                        ElseIf Len(vCPF) = 14 Then
                            If Validar_CNPJ(vCPF) = False Then
                                MsgBox "CNPJ Informado não é valido", vbInformation, "ATENÇÃO! AVISO IMPORTANTE!"
                                GoTo CNPJDigitadoErrado2
                            Else
                                vCPF = Format(vCPF, "00\.000\.000\/0000\-00")
                            End If
                        End If
                    Else
                        vCPF = ""
                    End If
                Else
                    vCPF = ""
                End If
            End If
        End If
    Case 11
CPFDigitadoErrado2:
        If Validar_CPF(vCPF) = False Then
            If vNFCeConfCPF = "SIM" Then
                If ShowMsg("Deseja inserir o CPF no NFCe?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                    vCPF = InputBox("Informe o CPF do cliente:", "EMISSÃO DE NFCe", "")
                    If Not Vazio(vCPF) Then
                        If Len(vCPF) = 11 Then
                            If Validar_CPF(vCPF) = False Then
                                MsgBox "CPF Informado não é valido", vbInformation, "ATENÇÃO! AVISO IMPORTANTE!"
                                GoTo CPFDigitadoErrado2
                            Else
                                vCPF = Format(vCPF, "000\.000\.000\-00")
                            End If
                        ElseIf Len(vCPF) = 14 Then
                            If Validar_CNPJ(vCPF) = False Then
                                MsgBox "CNPJ Informado não é valido", vbInformation, "ATENÇÃO! AVISO IMPORTANTE!"
                                GoTo CNPJDigitadoErrado2
                            Else
                                vCPF = Format(vCPF, "00\.000\.000\/0000\-00")
                            End If
                        End If
                    Else
                        vCPF = ""
                    End If
                Else
                    vCPF = ""
                End If
            End If
        End If
    Case Is < 11
        'menos de 11 digitos - sem acao (mesmo do original)
End Select

PularInserirCPF:
If Len(vCPF) = 11 Then
    vCPF = Format(vCPF, "000\.000\.000\-00")
ElseIf Len(vCPF) = 14 Then
    vCPF = Format(vCPF, "00\.000\.000\/0000\-00")
Else
    vCPF = ""
End If

ValidarCPFCNPJCliente = vCPF
End Function

Private Function DecidirGeracaoNFCe(ByRef pNFCeContingencia As Boolean) As String
'decide se a venda vai gerar NFCe (mesma logica em A VISTA e A PRAZO, A PRAZO tem o gate extra vNFCeConfPrazo).
'retorna "OK" (NFCe_OK=True), "NAO_GERAR" (segue a venda sem NFCe) ou "ABORTAR" (PararFechamentoVenda=True -
'cmdFinalizar_Click deve dar Exit Sub, ainda antes do BEGIN TRANSACTION).
DecidirGeracaoNFCe = "NAO_GERAR"
vPerguntarImpressoraDepois = False
'o certificado pode ter vencido durante o expediente: confere de novo a cada venda (a DLL so e consultada uma vez por dia, depois usa a data guardada)
If Not vCertVencido And vConfImprimeNFCeLocal = "SIM" Then
    Dim nDiasCert As Long, dVencCert As Date
    If CertificadoDiasRestantes(nDiasCert, dVencCert) Then
        If nDiasCert < 0 Then MarcarCertificadoVencido MsgCertificadoVencido()
    ElseIf MsgCertificadoAusente() <> "" Then
        MarcarCertificadoAusente MsgCertificadoAusente()
    End If
End If
If vCertVencido Then NFCe_OK = False: Exit Function   'certificado vencido: sem NFCe

If cboTipoPgto.Text <> "ORÇAMENTO" And cboTipoPgto.Text <> "CONSIGNADO" Then
    If vConfImprimeNFCeLocal = "SIM" Then    'se essa maquina irá imprimir nfce localmente
        'definir a impressora da nfce
        'Dim oIni As Ini 'desativei aqui 09/11/22
        Set oIni = New ini
        oIni.arquivo = appPathApp & "config.ini"
        var_ImpNFCe = oIni.LerTexto("IMPRESSORA_NFCE", "impressora")
        Set oIni = Nothing
        
        Dim Prt As Printer
        Dim oldPrinter As String
        
        oldPrinter = Printer.DeviceName
        
        For Each Prt In Printers
           If Prt.DeviceName = var_ImpNFCe Then
              Set Printer = Prt
              Exit For
           End If
        Next
        
        If cboTipoPgto.Text = "À VISTA" Then    'vendas à vista
            If vNFCeConfImp = "SIM" Then
                If PerguntarImpressoraNFCe() Then
                    If PararFechamentoVenda = True Then
                        NFCe_OK = False
                        DecidirGeracaoNFCe = "ABORTAR"
                        Exit Function
                    Else
                        VerificarConexaoParaNFCe pNFCeContingencia
                        NFCe_OK = True
                        DecidirGeracaoNFCe = "OK"
                    End If
                Else
                    NFCe_OK = False
                End If
            Else
                If PararFechamentoVenda = True Then
                    NFCe_OK = False
                    DecidirGeracaoNFCe = "ABORTAR"
                    Exit Function
                Else
                    VerificarConexaoParaNFCe pNFCeContingencia
                    NFCe_OK = True
                    DecidirGeracaoNFCe = "OK"
                End If
            End If
        Else                                    'vendas à prazo
            If vNFCeConfPrazo = "SIM" Then
                If vNFCeConfImp = "SIM" Then
                    If PerguntarImpressoraNFCe() Then
                        If PararFechamentoVenda = True Then
                            NFCe_OK = False
                            DecidirGeracaoNFCe = "ABORTAR"
                            Exit Function
                        Else
                            VerificarConexaoParaNFCe pNFCeContingencia
                            NFCe_OK = True
                            DecidirGeracaoNFCe = "OK"
                        End If
                    Else
                        NFCe_OK = False
                    End If
                Else
                    If PararFechamentoVenda = True Then
                        NFCe_OK = False
                        DecidirGeracaoNFCe = "ABORTAR"
                        Exit Function
                    Else
                        VerificarConexaoParaNFCe pNFCeContingencia
                        NFCe_OK = True
                        DecidirGeracaoNFCe = "OK"
                    End If
                End If
            Else
                NFCe_OK = False
            End If
        End If
    Else
        NFCe_OK = False
    End If
End If
End Function

'Pix dinâmico (forma "11 - PIX DINÂMICO"): abre o QR Code do valor pago em Pix e espera o banco confirmar.
'True = pode gravar a venda (pago, ou a venda não tem Pix dinâmico); False = não pagou.
Private Function ReceberPixDinamico() As Boolean
   Dim Valor As Currency
   Dim f As PDV_PixVenda

   ReceberPixDinamico = True
   Valor = ValorPixDinamico()
   If Valor <= 0 Then Exit Function

   Set f = New PDV_PixVenda
   Load f
   f.Preparar Valor, txtCodPedido.Text, IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text)
   f.Show vbModal
   ReceberPixDinamico = f.pPago
   Unload f
   Set f = Nothing
End Function

'Valor da venda que sera pago em Pix dinâmico (0 = a venda não tem Pix dinâmico)
Private Function ValorPixDinamico() As Currency
   Dim Valor As Currency
   If cboQuantForma.Text = "2 - FORMAS" Or cboQuantForma.Text = "2 - COM ENTRADA" Or cboQuantForma.Text = "3 - FORMAS" Then
      If cboFormaPgtoEntrada.Text = "11 - PIX DINÂMICO" Then Valor = Valor + CCur(txtEntrada.Text)
   End If
   If cboQuantForma.Text = "3 - FORMAS" Then
      If cboformaPgtoTerceira.Text = "11 - PIX DINÂMICO" Then Valor = Valor + CCur(txtValorTerceira.Text)
   End If
   If cboTipoPgto.Text = "À VISTA" And cboFormaPgto.Text = "11 - PIX DINÂMICO" Then
      If cboQuantForma.Text = "2 - FORMAS" Or cboQuantForma.Text = "3 - FORMAS" Then
         Valor = Valor + CCur(txtValorRest.Text)
      Else
         Valor = Valor + CCur(txtTotalDesc.Text)
      End If
   End If
   ValorPixDinamico = Valor
End Function

'Pergunta "Impressora Pronta?" (True = sim, gera a NFCe). Com Pix dinâmico na venda a pergunta fica para depois do QR Code
'(ConfirmarImpressoraDepoisDoPix); aqui segue como "sim" para as demais verificações da NFCe (internet, parada do fechamento) acontecerem antes.
Private Function PerguntarImpressoraNFCe() As Boolean
If ValorPixDinamico() > 0 Then
    vPerguntarImpressoraDepois = True
    PerguntarImpressoraNFCe = True
Else
    PerguntarImpressoraNFCe = (MsgBox("Impressora Pronta?", vbQuestion + vbYesNo, "NFCe") = vbYes)
End If
End Function

'Chamado depois que o Pix dinâmico foi pago: faz a pergunta que ficou adiada; "não" = a venda segue sem NFCe
Private Sub ConfirmarImpressoraDepoisDoPix()
If Not vPerguntarImpressoraDepois Then Exit Sub
vPerguntarImpressoraDepois = False
If MsgBox("Impressora Pronta?", vbQuestion + vbYesNo, "NFCe") <> vbYes Then NFCe_OK = False
End Sub

'Trava de desconto em cartao (vLimitarDesc): usada no LostFocus dos combos de forma de pagamento e na escolha rapida por imagem/atalho
Private Sub ChecarDescontoCartao(oCbo As ComboBox)
If vLimitarDesc = 1 Then
    If oCbo.Text = "3 - CARTÃO - DÉBITO" Then
        If vDescCartaoDebito = "SIM" And txtDesc.Text <> "0,00" Then
            If ShowMsg("Não é permitido dar desconto para vendas com pagamento em cartão de débito!" & Chr(13) & "Deseja mudar a forma de pagamento ?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                oCbo.Text = ""
                oCbo.SetFocus
            Else
                MsgBox "O valor do desconto será zerado!", vbInformation, "Aviso do Sistema"
                txtDesc.Text = FormatNumber(0, 2)
                Calcular_Desconto
            End If
        End If
    ElseIf oCbo.Text = "4 - CARTÃO - CRÉDITO" Then
        If vDescCartaoCredito = "SIM" And txtDesc.Text <> "0,00" Then
            If ShowMsg("Não é permitido dar desconto para vendas com pagamento em cartão de crédito!" & Chr(13) & "Deseja mudar a forma de pagamento ?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                oCbo.Text = ""
                oCbo.SetFocus
            Else
                MsgBox "O valor do desconto será zerado!", vbInformation, "Aviso do Sistema"
                txtDesc.Text = FormatNumber(0, 2)
                Calcular_Desconto
            End If
        End If
    End If
End If
End Sub

'===== FORMA DE PAGAMENTO RAPIDA (imagens do frmFormaRapida + teclas F8 a F12) =====
'So preenche cboformaPgto / cboFormaPgtoEntrada (o resto do fechamento continua igual). Codigos: DIN, PIX, DEB, CRE, LOJ (credito loja = promissoria), OUT.

'Config PIX_DINAMICO: 1 = a imagem Pix escolhe "11 - PIX DINÂMICO"; 0 (padrao) ou linha inexistente = "10 - PIX ESTÁTICO"
Private Function PixDinamicoConfig() As Boolean
On Error Resume Next
PixDinamicoConfig = (CStr(sysConfig("PIX_DINAMICO").Value) = "1")
If Err.Number <> 0 Then PixDinamicoConfig = False
End Function

Private Function FormaRapidaDuasFormas() As Boolean
FormaRapidaDuasFormas = (cboQuantForma.Text = "2 - FORMAS" Or cboQuantForma.Text = "2 - COM ENTRADA" Or cboQuantForma.Text = "3 - FORMAS")
End Function

Private Function FormaRapidaTresFormas() As Boolean
FormaRapidaTresFormas = (cboQuantForma.Text = "3 - FORMAS")
End Function

'slot que esta recebendo a escolha: 1 = 1a forma (entrada), 3 = 3a forma, 2 = forma unica / 2a forma
Private Function FormaRapidaSlotAtivo() As Integer
If FormaRapidaTresFormas() And vSlotForma = 3 Then
    FormaRapidaSlotAtivo = 3
ElseIf FormaRapidaDuasFormas() And vSlotForma = 1 Then
    FormaRapidaSlotAtivo = 1
Else
    FormaRapidaSlotAtivo = 2
End If
End Function

'combo que recebe a escolha: com 2 formas e slot 1 = cboFormaPgtoEntrada; nos demais casos cboformaPgto
Private Function FormaRapidaCombo() As ComboBox
Select Case FormaRapidaSlotAtivo()
    Case 1: Set FormaRapidaCombo = cboFormaPgtoEntrada
    Case 3: Set FormaRapidaCombo = cboformaPgtoTerceira
    Case Else: Set FormaRapidaCombo = cboFormaPgto
End Select
End Function

Private Function FormaRapidaCodigo(ByVal sTexto As String) As String
Dim iPos As Integer, iNum As Integer
FormaRapidaCodigo = ""
sTexto = Trim(sTexto)
If sTexto = "" Then Exit Function
If InStr(UCase(sTexto), "PROMISS") > 0 Then FormaRapidaCodigo = "LOJ": Exit Function
iPos = InStr(sTexto, " - ")
If iPos = 0 Then FormaRapidaCodigo = "OUT": Exit Function
iNum = Val(Left(sTexto, iPos - 1))
Select Case iNum
    Case 1: FormaRapidaCodigo = "DIN"
    Case 2: FormaRapidaCodigo = "LOJ"
    Case 3: FormaRapidaCodigo = "DEB"
    Case 4: FormaRapidaCodigo = "CRE"
    Case 10, 11: FormaRapidaCodigo = "PIX"
    Case Else: FormaRapidaCodigo = "OUT"
End Select
End Function

'quais formas existem na lista do combo que esta recebendo a escolha (a prazo: so promissoria/cheque/boleto; entrada: sem promissoria)
Private Function FormaRapidaDisponivel(ByVal sCod As String) As Boolean
Dim bPrazo As Boolean, bEntrada As Boolean
bPrazo = (cboTipoPgto.Text = "À PRAZO")
bEntrada = (FormaRapidaDuasFormas() And vSlotForma = 1)
Select Case sCod
    Case "LOJ": FormaRapidaDisponivel = (bPrazo And Not bEntrada)
    Case "OUT": FormaRapidaDisponivel = True
    Case Else: FormaRapidaDisponivel = ((Not bPrazo) Or bEntrada)
End Select
End Function

Private Sub FormaRapidaImagem(oImg As Image, oImgSel As Image, oImgDesa As Image, ByVal bDisp As Boolean, ByVal bSel As Boolean)
oImgSel.Move oImg.Left, oImg.Top
oImgDesa.Move oImg.Left, oImg.Top
oImg.Visible = (Not bSel And bDisp)
oImgSel.Visible = bSel
oImgDesa.Visible = (Not bSel And Not bDisp)   'indisponivel para o combo ativo: fica na tela em cinza e nao responde ao clique
oImg.Enabled = bDisp
oImgSel.Enabled = bDisp
End Sub

'Mostra/oculta os campos do fechamento conforme o tipo de pagamento e a quantidade de formas
'A VISTA: sem parcelas; A PRAZO: com parcelas; entrada (1a forma) so aparece com 2 formas / com entrada
Private Sub AjustarVisibilidadeFechamento()
Dim bPrazo As Boolean, bVista As Boolean, bOrc As Boolean, bDuas As Boolean
On Error Resume Next
bPrazo = (cboTipoPgto.Text = "À PRAZO")
bVista = (cboTipoPgto.Text = "À VISTA")
bOrc = (cboTipoPgto.Text = "ORÇAMENTO")
If Not (bPrazo Or bVista Or bOrc) Then Exit Sub
bDuas = FormaRapidaDuasFormas()

lblQtdeParc.Visible = Not bVista
lblQuantParc.Visible = Not bVista
Label7.Visible = Not bVista
lblInicio.Visible = Not bVista
cboQuantParc.Visible = Not bVista
cboPrazo.Visible = Not bVista
txtValorParc.Visible = Not bVista
mskInicio.Visible = Not bVista
cmdCal1.Visible = Not bVista
If bVista Then
    lblTermino.Visible = False
    mskTermino.Visible = False
ElseIf bPrazo Then
    lblTermino.Visible = True
    mskTermino.Visible = True
End If

'(os rotulos antigos de entrada foram substituidos por lblPrimeiroPGTO / lblSegundoPGTO / lblTerceiroPGTO)
txtEntrada.Visible = (bDuas Or bOrc)
txtValorTerceira.Visible = (bVista And FormaRapidaTresFormas())    'so com "3 - FORMAS" (a vista)
End Sub

'Destaca (imagem *Sel) a(s) forma(s) ja escolhida(s): com 2 formas as duas ficam marcadas. Disponibilidade vale para o combo ativo (txtEntrada = entrada; txtValorRest = restante)
Private Sub AtualizarFormaRapida()
Dim sSel1 As String, sSel2 As String, sSel3 As String, bDuas As Boolean
On Error Resume Next
AjustarVisibilidadeFechamento
bDuas = FormaRapidaDuasFormas()
If bDuas <> vFormaRapida2Ant Then
    vFormaRapida2Ant = bDuas
    If bDuas Then vSlotForma = 1
End If
If vSlotForma < 1 Then vSlotForma = 2
If vSlotForma = 3 And Not FormaRapidaTresFormas() Then vSlotForma = 2
If vOutros2 Then sSel2 = "OUT" Else sSel2 = FormaRapidaCodigo(cboFormaPgto.Text)
sSel1 = ""
If bDuas Then
    If vOutros1 Then sSel1 = "OUT" Else sSel1 = FormaRapidaCodigo(cboFormaPgtoEntrada.Text)
End If
sSel3 = ""
If FormaRapidaTresFormas() Then
    If vOutros3 Then sSel3 = "OUT" Else sSel3 = FormaRapidaCodigo(cboformaPgtoTerceira.Text)
End If
FormaRapidaImagem imgDinheiro, imgDinheiroSel, imgDinheiroDesa, FormaRapidaDisponivel("DIN"), (sSel1 = "DIN" Or sSel2 = "DIN" Or sSel3 = "DIN")
FormaRapidaImagem imgPix, imgPixSel, imgPixDesa, FormaRapidaDisponivel("PIX"), (sSel1 = "PIX" Or sSel2 = "PIX" Or sSel3 = "PIX")
FormaRapidaImagem imgDebito, imgDebitoSel, imgDebitoDesa, FormaRapidaDisponivel("DEB"), (sSel1 = "DEB" Or sSel2 = "DEB" Or sSel3 = "DEB")
FormaRapidaImagem imgCredito, imgCreditoSel, imgCreditoDesa, FormaRapidaDisponivel("CRE"), (sSel1 = "CRE" Or sSel2 = "CRE" Or sSel3 = "CRE")
FormaRapidaImagem imgCredLoja, imgCredLojaSel, imgCredLojaDesa, FormaRapidaDisponivel("LOJ"), (sSel1 = "LOJ" Or sSel2 = "LOJ" Or sSel3 = "LOJ")
FormaRapidaImagem imgOutros, imgOutrosSel, imgOutrosDesa, FormaRapidaDisponivel("OUT"), (sSel1 = "OUT" Or sSel2 = "OUT" Or sSel3 = "OUT")
If bDuas Then
    Select Case FormaRapidaSlotAtivo()
        Case 1: frmFormaRapida.Caption = "Forma de Pagamentos: 1ª forma"
        Case 3: frmFormaRapida.Caption = "Forma de Pagamentos: 3ª forma"
        Case Else: frmFormaRapida.Caption = "Forma de Pagamentos: 2ª forma"
    End Select
Else
    frmFormaRapida.Caption = "Forma de Pagamentos:"
End If
AtualizarRotulosForma
End Sub

'Rotulo (nome da forma, sem o numero) e combo de cada pagamento. O rotulo aparece junto com o textbox de referencia;
'o combo so aparece com OUTROS marcado (senao so rotulo + textbox)
Private Sub AtualizarRotulosForma()
On Error Resume Next
FormaRapidaRotulo lblPrimeiroPGTO, txtEntrada, cboFormaPgtoEntrada, vOutros1
FormaRapidaRotulo lblSegundoPGTO, txtValorRest, cboFormaPgto, vOutros2
FormaRapidaRotulo lblTerceiroPGTO, txtValorTerceira, cboformaPgtoTerceira, vOutros3
'sublinha o rotulo da forma que esta sendo definida agora (slot ativo)
lblPrimeiroPGTO.Font.Underline = (FormaRapidaSlotAtivo() = 1)
lblSegundoPGTO.Font.Underline = (FormaRapidaSlotAtivo() = 2)
lblTerceiroPGTO.Font.Underline = (FormaRapidaSlotAtivo() = 3)
End Sub

Private Sub FormaRapidaRotulo(oLbl As Label, oTxt As TextBox, oCbo As ComboBox, ByVal bOutros As Boolean)
Dim st As String, iPos As Integer
st = Trim(oCbo.Text)
iPos = InStr(st, " - ")
If iPos > 0 Then
    If IsNumeric(Left(st, iPos - 1)) Then st = Mid(st, iPos + 3)
End If
iPos = InStrRev(st, " - ")          '"CARTAO - DEBITO" -> "DEBITO"
If iPos > 0 Then st = Mid(st, iPos + 3)
If st = "" Then
    If bOutros Then st = "OUTROS" Else st = "FORMA"
End If
oLbl.Caption = st & ":"
oLbl.Visible = oTxt.Visible
oCbo.Visible = (oTxt.Visible And (bOutros Or FormaRapidaCodigo(oCbo.Text) = "OUT"))
End Sub

Private Sub FormaRapidaEscolher(ByVal sCod As String)
Dim oCbo As ComboBox, sTxt As String, iSlotE As Integer
If Not frmVendaFechamento.Visible Then Exit Sub
If vSlotForma < 1 Then vSlotForma = 2
If Not FormaRapidaDisponivel(sCod) Then Beep: Exit Sub
Set oCbo = FormaRapidaCombo()
If Not oCbo.Enabled Then Beep: Exit Sub
iSlotE = FormaRapidaSlotAtivo()
Select Case iSlotE
    Case 1: vOutros1 = (sCod = "OUT")
    Case 3: vOutros3 = (sCod = "OUT")
    Case Else: vOutros2 = (sCod = "OUT")
End Select

If sCod = "OUT" Then       'cheque, boleto, transferencia, deposito, financeira...: mostra o combo e abre a lista
    If FormaRapidaCodigo(oCbo.Text) <> "OUT" Then oCbo.Text = ""
    AtualizarFormaRapida
    oCbo.SetFocus
    SendMessageForma oCbo.hwnd, CB_SHOWDROPDOWN_F, 1, 0
    Exit Sub
End If

Select Case sCod
    Case "DIN": sTxt = "1 - DINHEIRO"
    Case "PIX": If PixDinamicoConfig() Then sTxt = "11 - PIX DINÂMICO" Else sTxt = "10 - PIX ESTÁTICO"
    Case "DEB": sTxt = "3 - CARTÃO - DÉBITO"
    Case "CRE": sTxt = "4 - CARTÃO - CRÉDITO"
    Case "LOJ": sTxt = "2 - PROMISSÓRIA"
End Select
oCbo.Text = sTxt
ChecarDescontoCartao oCbo      'mesma trava de desconto do LostFocus (pode limpar a escolha)
AtualizarFormaRapida
If oCbo.Text = "" Then Exit Sub

On Error Resume Next
If iSlotE = 1 Then
    If txtEntrada.Enabled Then txtEntrada.SetFocus     'o slot da entrada continua ativo enquanto o foco estiver nela; para a 2a forma, va ao valor restante / forma restante
ElseIf iSlotE = 3 Then
    If txtValorTerceira.Enabled Then txtValorTerceira.SetFocus
ElseIf sCod = "DIN" Then
    If txtRecebido.Enabled Then txtRecebido.SetFocus
Else
    If cmdFinalizar.Enabled Then cmdFinalizar.SetFocus
End If
End Sub

Private Function FormaRapidaTecla(ByVal KeyCode As Integer) As Boolean
FormaRapidaTecla = True
Select Case KeyCode
    Case vbKeyF8: FormaRapidaEscolher "DIN"
    Case vbKeyF9: FormaRapidaEscolher "PIX"
    Case vbKeyF10: FormaRapidaEscolher "DEB"
    Case vbKeyF11: FormaRapidaEscolher "CRE"
    Case vbKeyF12: FormaRapidaEscolher "OUT"
    Case Else: FormaRapidaTecla = False
End Select
End Function

Private Sub imgDinheiro_Click()
FormaRapidaEscolher "DIN"
End Sub
Private Sub imgDinheiroSel_Click()
FormaRapidaEscolher "DIN"
End Sub
Private Sub imgPix_Click()
FormaRapidaEscolher "PIX"
End Sub
Private Sub imgPixSel_Click()
FormaRapidaEscolher "PIX"
End Sub
Private Sub imgDebito_Click()
FormaRapidaEscolher "DEB"
End Sub
Private Sub imgDebitoSel_Click()
FormaRapidaEscolher "DEB"
End Sub
Private Sub imgCredito_Click()
FormaRapidaEscolher "CRE"
End Sub
Private Sub imgCreditoSel_Click()
FormaRapidaEscolher "CRE"
End Sub
Private Sub imgCredLoja_Click()
FormaRapidaEscolher "LOJ"
End Sub
Private Sub imgCredLojaSel_Click()
FormaRapidaEscolher "LOJ"
End Sub
Private Sub imgOutros_Click()
FormaRapidaEscolher "OUT"
End Sub
Private Sub imgOutrosSel_Click()
FormaRapidaEscolher "OUT"
End Sub

Private Sub cmdFinalizar_Click()
Dim bTrans As Boolean
On Error GoTo ErrHandlerFinalizar

If txtTotalGeral.Text = "" Then Exit Sub
If txtCodPedido.Text = "" Then Exit Sub
If cboTipoPgto.Text = "" Then Exit Sub
If txtRecebido.Text = "" Then txtRecebido.Text = Format(0, ocMONEY)
If txtTroco.Text = "" Then txtTroco.Text = Format(0, ocMONEY)
If txtCodCliente.Text = "" Then cboCliente.Text = "": cboCliente.SetFocus: Exit Sub
If cboTipoPgto.Text = "À PRAZO" And txtCodCliente = "1" Then MsgBox "IDENTIFIQUE O CLIENTE DA COMPRA!", vbExclamation, "Aviso do sistema": cboCliente.SetFocus: Exit Sub
If txtFuncAP.Text = "" Then ShowMsg "Digite o código do funcionário!", vbInformation: txtCodFuncAP.SetFocus: Exit Sub
If txtCodPedido.Text = "" Then MsgBox "Cód. Pedido em Branco": Exit Sub
Dim vValorVenda As Currency
Dim ValorCash As Currency
Dim vCashbackValidade As Date

If cboQuantForma.Text = "2 - FORMAS" Or cboQuantForma.Text = "3 - FORMAS" Then
    If txtEntrada.Text = "" Or txtEntrada.Text = "0,00" Then
        ShowMsg "Você esqueceu de colocar um dos valores!", vbInformation: txtEntrada.SetFocus: Exit Sub
    End If
End If
If cboQuantForma.Text = "3 - FORMAS" Then
    If txtValorTerceira.Text = "" Or txtValorTerceira.Text = "0,00" Then
        ShowMsg "Você esqueceu de colocar um dos valores!", vbInformation: txtValorTerceira.SetFocus: Exit Sub
    End If
    If cboformaPgtoTerceira.Text = "" Or cboFormaPgto.Text = "" Or cboFormaPgtoEntrada.Text = "" Then
        ShowMsg "Escolha a forma de pagamento das três formas!", vbInformation: Exit Sub
    End If
    If CCur(txtValorRest.Text) <= 0 Then
        ShowMsg "A soma dos valores da 1ª e da 3ª forma é igual ou maior que o valor da venda!", vbInformation: txtEntrada.SetFocus: Exit Sub
    End If
End If

cmdFinalizar.Enabled = False

'Dim lNovoCod As Long
Dim varHora As String       'Saber a hora do pagamento da parcela

'Usando na NFCe
Dim vCPF As String
Dim sistNFe As snfe.Util
Dim NFCeContingencia As Boolean

'*****DESATIVEI DIA 29/01/24
''verificar se o caixa ainda está aberto
'sSQL = "SELECT * " & _
'       "FROM caixa_dia " & _
'       "WHERE (codcaixa = " & varCodCaixa & ") AND (caixa = '" & StatusBar1.Panels(3).Text & "');"
'Set r = dbData.OpenRecordset(sSQL)

'If Not r.EOF Then
'    If r("status") = 0 Then
'        'MsgBox "aberto"
'    Else
'        Verificar_Caixa
'        If CAIXA_FECHADO = True Then
'            MsgBox "Não existe nenhum caixa aberto para essa venda!", vbInformation, "Aviso do Sistema"
'            Exit Sub
'        End If
'    End If
'Else
'    Verificar_Caixa
'    If CAIXA_FECHADO = True Then
'        MsgBox "Não existe nenhum caixa aberto para essa venda!", vbInformation, "Aviso do Sistema"
'        Exit Sub
'    End If
'End If


'VERIFICAR SE EMITE NFCE =============================================
NFCe_OK = False
PararFechamentoVenda = False

sSQL = "SELECT TOP 1 * FROM empresa ORDER BY fantasia;"
Set r = dbData.OpenRecordset(sSQL)
NFCeContingencia = r!NFCeOffline


If DecidirGeracaoNFCe(NFCeContingencia) = "ABORTAR" Then Exit Sub

If NFCe_OK = True Then
    Dim EncontroErroNFCe As Boolean
End If


'TIPO DE CARTAO PARCELAS===========================================
Dim varTipoCartao As String
'varTipoCartao = "NULL" 'desativei em 29/01/2024
If cboFormaPgto.Text = "3 - CARTÃO - DÉBITO" Then
   varTipoCartao = "'D'"
ElseIf cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO" Then
   varTipoCartao = "'C'"
Else
    varTipoCartao = "NULL"
End If

'FORMA DE PAGAMENTO RESTANTE============================================
Dim var_PAGAMENTO As String
If cboFormaPgto.Text = "1 - DINHEIRO" Then
   var_PAGAMENTO = "DINHEIRO"
ElseIf cboFormaPgto.Text = "2 - PROMISSÓRIA" Then
   var_PAGAMENTO = "PROMISSORIA"
ElseIf cboFormaPgto.Text = "3 - CARTÃO - DÉBITO" Then
   var_PAGAMENTO = "CARTAO"
ElseIf cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO" Then
   var_PAGAMENTO = "CARTAO"
ElseIf cboFormaPgto.Text = "5 - CHEQUE" Then
   var_PAGAMENTO = "CHEQUE"
ElseIf cboFormaPgto.Text = "6 - BOLETO" Then
   var_PAGAMENTO = "BOLETO"
ElseIf cboFormaPgto.Text = "7 - TRANSFERÊNCIA" Then
   var_PAGAMENTO = "TRANSFERENCIA"
ElseIf cboFormaPgto.Text = "8 - DEPOSITO" Then
   var_PAGAMENTO = "DEPOSITO"
ElseIf cboFormaPgto.Text = "9 - FINANCEIRA" Then
   var_PAGAMENTO = "FINANCEIRA"
ElseIf cboFormaPgto.Text = "10 - PIX" Or cboFormaPgto.Text = "10 - PIX ESTÁTICO" Or cboFormaPgto.Text = "11 - PIX DINÂMICO" Then
   var_PAGAMENTO = "PIX"
End If

'se houver 2 opçoes de pagamento
If cboQuantForma.Text = "2 - FORMAS" Or cboQuantForma.Text = "2 - COM ENTRADA" Or cboQuantForma.Text = "3 - FORMAS" Then
    'TIPO DE CARTAO ENTRADA============================================
    Dim varTipoCartaoEntrada As String
    varTipoCartaoEntrada = "NULL"
    
    If cboFormaPgtoEntrada.Text = "3 - CARTÃO - DÉBITO" Then
       varTipoCartaoEntrada = "'D'"
    ElseIf cboFormaPgtoEntrada.Text = "4 - CARTÃO - CRÉDITO" Then
       varTipoCartaoEntrada = "'C'"
    Else
        varTipoCartaoEntrada = "NULL"
    End If
    
    'FORMA DE PAGAMENTO ENTRADA ===============================================
    Dim var_PGTO_Entrada As String
    If cboFormaPgtoEntrada.Text = "1 - DINHEIRO" Then
       var_PGTO_Entrada = "DINHEIRO"
    ElseIf cboFormaPgtoEntrada.Text = "2 - PROMISSÓRIA" Then
       var_PGTO_Entrada = "PROMISSORIA"
    ElseIf cboFormaPgtoEntrada.Text = "3 - CARTÃO - DÉBITO" Then
       var_PGTO_Entrada = "CARTAO"
    ElseIf cboFormaPgtoEntrada.Text = "4 - CARTÃO - CRÉDITO" Then
       var_PGTO_Entrada = "CARTAO"
    ElseIf cboFormaPgtoEntrada.Text = "5 - CHEQUE" Then
       var_PGTO_Entrada = "CHEQUE"
    ElseIf cboFormaPgtoEntrada.Text = "6 - BOLETO" Then
       var_PGTO_Entrada = "BOLETO"
    ElseIf cboFormaPgtoEntrada.Text = "7 - TRANSFERÊNCIA" Then
       var_PGTO_Entrada = "TRANSFERENCIA"
    ElseIf cboFormaPgtoEntrada.Text = "8 - DEPOSITO" Then
       var_PGTO_Entrada = "DEPOSITO"
    ElseIf cboFormaPgtoEntrada.Text = "9 - FINANCEIRA" Then
       var_PGTO_Entrada = "FINANCEIRA"
    ElseIf cboFormaPgtoEntrada.Text = "10 - PIX" Or cboFormaPgtoEntrada.Text = "10 - PIX ESTÁTICO" Or cboFormaPgtoEntrada.Text = "11 - PIX DINÂMICO" Then
       var_PGTO_Entrada = "PIX"
    Else
        var_PGTO_Entrada = "DINHEIRO"
    End If
End If

'3a forma de pagamento (so "3 - FORMAS")
Dim varTipoCartaoTerceira As String
Dim var_PGTO_Terceira As String
varTipoCartaoTerceira = "NULL"
var_PGTO_Terceira = "DINHEIRO"
If cboQuantForma.Text = "3 - FORMAS" Then
    If cboformaPgtoTerceira.Text = "3 - CARTÃO - DÉBITO" Then
        varTipoCartaoTerceira = "'D'"
    ElseIf cboformaPgtoTerceira.Text = "4 - CARTÃO - CRÉDITO" Then
        varTipoCartaoTerceira = "'C'"
    End If
    Select Case cboformaPgtoTerceira.Text
        Case "3 - CARTÃO - DÉBITO", "4 - CARTÃO - CRÉDITO": var_PGTO_Terceira = "CARTAO"
        Case "5 - CHEQUE": var_PGTO_Terceira = "CHEQUE"
        Case "6 - BOLETO": var_PGTO_Terceira = "BOLETO"
        Case "7 - TRANSFERÊNCIA": var_PGTO_Terceira = "TRANSFERENCIA"
        Case "8 - DEPOSITO": var_PGTO_Terceira = "DEPOSITO"
        Case "9 - FINANCEIRA": var_PGTO_Terceira = "FINANCEIRA"
        Case "10 - PIX", "10 - PIX ESTÁTICO", "11 - PIX DINÂMICO": var_PGTO_Terceira = "PIX"
        Case Else: var_PGTO_Terceira = "DINHEIRO"
    End Select
End If

'quantidade de formas de pagamento
Dim varDivisaoPgto As String
varDivisaoPgto = cboQuantForma.Text

'calcular desconto em dinheiro ===================================
If optDescRS.Value = True Then
    If txtDesc.Text = "0,00" Then
        varValorRealDesc = FormatNumber(0, 2)
    Else
        varValorRealDesc = FormatNumber(txtDesc.Text, 2)
    End If
ElseIf optDescPorc.Value = True Then
    If txtDesc.Text = "0,00" Then
        varValorRealDesc = FormatNumber(0, 2)
    Else
        varValorRealDesc = FormatNumber(((txtSubtotal.Text * txtDesc.Text) / 100), 2)
    End If
End If

'calcular acrescimo em dinheiro==========================================================
If optAscrescRS.Value = True Then
    If txtAcresc.Text = "0,00" Then
        varValorRealAcresc = FormatNumber(0, 2)
    Else
        varValorRealAcresc = FormatNumber(CCur(txtAcresc.Text), 2)
    End If
ElseIf optAscrescPorc.Value = True Then
    If txtAcresc.Text = "0,00" Then
        varValorRealAcresc = FormatNumber(0, 2)
    Else
        varValorRealAcresc = FormatNumber(((CCur(txtSubtotal.Text) * CCur(txtAcresc.Text)) / 100), 2)
    End If
End If

'calcular frete em dinheiro (txtFrete, sempre R$, sem opcao de %)==========================
If txtFrete.Text = "" Or txtFrete.Text = "0,00" Then
    varValorRealFrete = FormatNumber(0, 2)
Else
    varValorRealFrete = FormatNumber(CCur(txtFrete.Text), 2)
End If

'declarar quem receber os produtos
If vDeclararRecebedor = "SIM" Then
    Dim vRevebedor As String
    If ShowMsg("Deseja declarar o recebedor?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
        vRevebedor = InputBox("Informe o nome do recebedor:", "ENTREGA DAS MERCADORIAS", "")
    Else
        vRevebedor = cboCliente.Text
    End If
    
    dbData.Execute "INSERT INTO pedidos_recebedor (cod_pedido, recebedor) VALUES (" & txtCodPedido.Text & ", '" & vRevebedor & "');"
    vRevebedor = ""
End If

'valor de troco
If txtRecebido.Text < txtTotalDesc.Text Then
   vValorRececido = "0.00"
   vValorTroco = "0.00"
Else
   vValorRececido = txtRecebido.Text
   vValorTroco = txtTroco.Text
End If

'DESCONTO - VARIAVEIS
If vDescItensVenda <> "0,00" Then
    Dim vSomaDescItens As Currency      'soma todos os descontos dos itens da venda em real
    Dim vValorDescVenda As Currency     'consulto quanto é para ser o valor do desconto em real
    Dim vValorSobraDesc As Currency     'valor que sobrou ou faltou no desconto
End If

If cboTipoPgto.Text = "À PRAZO" Then
    Dim var_Vencimento As Date
    Dim Var_NumParc As Integer
    Dim arrayParc() As Currency
    If txtCodCliente = "1" Then MsgBox "IDENTIFIQUE O CLIENTE DA COMPRA!", vbExclamation, "Aviso do sistema": Exit Sub
    'tabela configurações
    
    If bFechAP Then
       If ShowMsg("Deseja finalizar essa compra?", vbQuestion + vbYesNo + vbDefaultButton1) = vbNo Then Exit Sub
    End If
    
    'função para checar o limite do cliente..
    If vLimitarCompra = "SIM" Then
        If txtCodCliente.Text <> "1" Then
             Verificar_Limite
        End If
    Else
        Passou_Limite = False
    End If
        'If Passou_Limite = True Then Exit Sub
           
    'Solicita autorização da gerência
    If txtCodCliente.Text <> "1" Then
         If Passou_Limite Or Cliente_Debito Then
            Dim fLib As LiberarVenda
            Dim bCancel As Boolean
            Dim lGerente As Long
            
            Set fLib = New LiberarVenda
            Load fLib
            
            fLib.Show vbModal
            bCancel = fLib.Cancelled
            lGerente = fLib.Gerente
                  
            Unload fLib
            Set fLib = Nothing
            
            If bCancel Then
               cboCliente.Text = ""
               txtCodCliente.Text = ""
               Exit Sub
            End If
            
            'Aqui voc seta o campo com o codigo do gerente que liberou
            'txtCodGerente = lGerente
            ''Else
            ''    varLiberarVendaDevedor = True
         End If
     End If
           
        ''If varLiberarVendaDevedor = True Then
        
    'colocar a data da Ultima compra de cada produro
    'For i = 1 To Grid.Rows - 1
    '   dbData.Execute "UPDATE produtos SET ult_compra = '" & Format$(Date, "yyyy-dd-MM") & "' WHERE (codigo = " & Grid.TextMatrix(i, 2) & ");"
    'Next
     
                 '"TROCO = " & Replace(CCur(txtTroco.Text), ",", ".") & ", " & _
                 '"RECEBIDO = " & Replace(CCur(txtRecebido.Text), ",", ".") & ", " & _

           'Pix dinâmico: recebe pelo QR Code antes de gravar; sem pagamento a venda continua aberta.
           If Not ReceberPixDinamico() Then cmdFinalizar.Enabled = True: Exit Sub
           ConfirmarImpressoraDepoisDoPix

           'ATUALIZANDO A TABELA PEDIDOS
            dbData.Execute "BEGIN TRANSACTION"
            bTrans = True
            sSQL = "UPDATE pedidos SET " & _
                 "cod_pedido = " & txtCodPedido.Text & ", " & _
                 "cod_cliente = " & txtCodCliente.Text & ", " & _
                 "data_compra = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                 "HORA_COMPRA = '" & Format(Now, ocHORA) & "', " & _
                 "tipo_desc = '" & IIf(optDescRS.Value = True, "R", "P") & "', " & _
                 "valor_desc = " & Replace(CCur(txtDesc.Text), ",", ".") & ", " & _
                 "ValorDescReal = " & Replace(CCur(varValorRealDesc), ",", ".") & ", " & _
                 "ValorAcrescReal = " & Replace(CCur(varValorRealAcresc), ",", ".") & ", " & _
                 "ValorFreteReal = " & Replace(CCur(varValorRealFrete), ",", ".") & ", " & _
                 "TIPO_ACRESCIMO = '" & IIf(optAscrescRS.Value = True, "R", "P") & "', " & _
                 "VALOR_ACRESCIMO = " & Replace(CCur(txtAcresc.Text), ",", ".") & ", " & _
                 "TROCO = " & Replace(CCur(vValorTroco), ",", ".") & ", " & _
                 "RECEBIDO = " & Replace(CCur(vValorRececido), ",", ".") & ", " & _
                 "entrada = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
                 "subtotal = " & Replace(CCur(txtSubtotal.Text), ",", ".") & ", " & _
                 "total = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
                 "tipo_pagamento = 'À Prazo', pagamento = '" & var_PAGAMENTO & "', tipo_cartao = " & varTipoCartao & ", " & _
                 "cod_funcionario = " & txtCodFuncAP.Text & ", " & _
                 "tipo_pedido = 'VENDA', " & _
                 "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', " & _
                 "MAQUINA = '" & IIf(StatusBar1.Panels(4).Text = "", "PDV01", StatusBar1.Panels(4).Text) & "', " & _
                 "codcaixa = " & varCodCaixa & ", " & _
                 "status_pedido = 1 " & _
                 "WHERE (cod_pedido = " & txtCodPedido.Text & ");"
              dbData.Execute sSQL
           
           
           '********PARCELAS***********
           
           'COM ENTRADA =========================================================================
           If txtEntrada.Text <> "0,00" And txtValorParc.Text <> "0,00" Then
             
                'criar a entrada
                lNovoCod = Autonumeracao_Parcelas
              
                dbData.Execute "INSERT INTO parcelas (codigo, cod_pedido, numero, data, valor, status, TIPO, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO, FORMA_PGTO) VALUES (" & _
                   lNovoCod & ", " & txtCodPedido.Text & ", 1, '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                   Replace(CCur(txtEntrada.Text), ",", ".") & ", 0, 'VENDA', 0, 0, 0, 0, " & txtCodFuncAP.Text & ", '" & var_PAGAMENTO & "');"
              
                'criar da segunda parcela em diante
                If vDataFlexivel = False Then
                  If cboPrazo.Text = "30" Then
                      var_Vencimento = Format(DateAdd("m", Val(1), mskInicio.Text), "dd/mm/yy")
                  Else
                      var_Vencimento = Format(DateAdd("d", Val(cboPrazo.Text), mskInicio.Text), "dd/mm/yy")
                  End If
                Else
                  var_Vencimento = Format(mskInicio.Text, "dd/mm/yy")
                End If
                
                Var_NumParc = 2
                
                CalcularParcelas (CCur(txtTotalDesc) - CCur(txtEntrada)), CInt(cboQuantParc), arrayParc
                
                For i = 1 To CInt(cboQuantParc)
                   lNovoCod = Autonumeracao_Parcelas
                   
                   dbData.Execute "INSERT INTO parcelas (codigo, cod_pedido, numero, data, valor, status, VALOR_FINAL, TIPO, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO, forma_pgto) VALUES (" & _
                      lNovoCod & ", " & txtCodPedido.Text & ", " & Var_NumParc & ", '" & Format$(var_Vencimento, "yyyy-dd-MM") & "', " & _
                      Replace(arrayParc(i), ",", ".") & ", 0, " & Replace(arrayParc(i), ",", ".") & ", 'VENDA', 0, 0, 0, 0, " & txtCodFuncAP.Text & ", '" & var_PAGAMENTO & "');"
                   
                  If cboPrazo.Text = "30" Then
                      var_Vencimento = Format(DateAdd("m", Val(1), var_Vencimento), "dd/mm/yy")
                  Else
                      var_Vencimento = Format(DateAdd("d", Val(cboPrazo.Text), var_Vencimento), "dd/mm/yy")
                  End If
                   
                   Var_NumParc = Var_NumParc + 1
                Next
              
            
            ElseIf txtEntrada.Text = "0,00" And txtValorParc.Text <> "0,00" Then     'SEM ENTRADA ==
                
                'parcelas
                var_Vencimento = CDate(mskInicio.Text)
                Var_NumParc = 1
                
                CalcularParcelas CCur(txtTotalDesc), CInt(cboQuantParc), arrayParc
                
                'criar as parcelas
                For i = 1 To CInt(cboQuantParc)
                   lNovoCod = Autonumeracao_Parcelas
                   
                   dbData.Execute "INSERT INTO parcelas (codigo, cod_pedido, numero, data, valor, status, VALOR_FINAL, TIPO, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO, FORMA_PGTO) VALUES (" & _
                      lNovoCod & ", " & txtCodPedido.Text & ", " & Var_NumParc & ", '" & Format$(var_Vencimento, "yyyy-dd-MM") & "', " & _
                      Replace(arrayParc(i), ",", ".") & ", 0, " & Replace(arrayParc(i), ",", ".") & ", 'VENDA', 0, 0, 0, 0, " & txtCodFuncAP.Text & ", '" & var_PAGAMENTO & "');"
                   
                   'var_Vencimento = Format(DateAdd("m", Val(1), var_Vencimento), "dd/mm/yy")
                  If cboPrazo.Text = "30" Then
                      var_Vencimento = Format(DateAdd("m", Val(1), var_Vencimento), "dd/mm/yy")
                  Else
                      'var_Vencimento = Format(DateAdd("m", Val(1), mskInicio.Text), "dd/mm/yy")
                      var_Vencimento = Format(DateAdd("d", Val(cboPrazo.Text), var_Vencimento), "dd/mm/yy")
                  End If
                  
                   Var_NumParc = Var_NumParc + 1
                Next
           End If
           
            RemoverParcelaDuplicadaNumero1
           
            'compra com estorno pega a data e hora do estorno
            If lblEstornar.Caption = "ESTORNO" Then
                If txtHoraCompra.Text = "00:00" Or txtHoraCompra.Text = "" Then
                    varHora = Format(Now, ocHORA)
                Else
                    varHora = Format(txtHoraCompra, ocHORA)
                End If
            Else
                varHora = Format(Now, ocHORA)
            End If

           'dar baixa na parcela de entrada ou compra à vista
           If lblEstornar.Caption = "ESTORNO" Then
                If txtEntrada.Text <> "0,00" Then
                   dbData.Execute "UPDATE parcelas SET " & _
                      "status = 1, valor_final = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
                      "pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                      "hora = '" & Format(varHora, ocHORA) & "', " & _
                      "forma_pgto = '" & var_PGTO_Entrada & "', " & _
                      "DIAS_ATRAZO = 0, " & _
                      "JUROS = 0, " & _
                      "MULTA = 0, " & _
                      "DESCONTO = 0, " & _
                      "tipo = 'PARCELA', tipo_cartao = " & varTipoCartaoEntrada & ", " & _
                      "CODCAIXA = " & varCodCaixa & ", " & _
                      "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', COD_FUNCIONARIO = " & txtCodFuncAP.Text & " " & _
                      "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
                End If
                    
                'dar baixa nas parcelas de de cartão
                If cboFormaPgto.Text = "3 - CARTÃO - DÉBITO" Or cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO" Then
                   dbData.Execute "update parcelas set pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', Status = 1, valor_final = VALOR, hora = '" & Format(varHora, ocHORA) & "', forma_pgto = 'CARTAO', caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', CODCAIXA = " & varCodCaixa & ", DIAS_ATRAZO = 0, JUROS = 0, MULTA = 0, DESCONTO = 0, COD_FUNCIONARIO = " & txtCodFuncAP.Text & "  WHERE (cod_pedido = " & txtCodPedido.Text & ")"
                End If
           Else
                If txtEntrada.Text <> "0,00" Then
                   dbData.Execute "UPDATE parcelas SET " & _
                      "status = 1, valor_final = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
                      "pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                      "hora = '" & Format(Now, ocHORA) & "', " & _
                      "forma_pgto = '" & var_PGTO_Entrada & "', " & _
                      "DIAS_ATRAZO = 0, " & _
                      "JUROS = 0, " & _
                      "MULTA = 0, " & _
                      "DESCONTO = 0, " & _
                      "tipo = 'PARCELA', tipo_cartao = " & varTipoCartaoEntrada & ", " & _
                      "CODCAIXA = " & varCodCaixa & ", " & _
                      "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', COD_FUNCIONARIO = " & txtCodFuncAP.Text & " " & _
                      "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
                End If
                
                'dar baixa nas parcelas de de cartão
                If cboFormaPgto.Text = "3 - CARTÃO - DÉBITO" Or cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO" Then
                   dbData.Execute "update parcelas set pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', Status = 1, valor_final = VALOR, hora = '" & Format(Now, ocHORA) & "', forma_pgto = 'CARTAO', caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', CODCAIXA = " & varCodCaixa & ", DIAS_ATRAZO = 0, JUROS = 0, MULTA = 0, DESCONTO = 0, COD_FUNCIONARIO = " & txtCodFuncAP.Text & " WHERE (cod_pedido = " & txtCodPedido.Text & ")"
                End If
           End If
           
           txtHoraCompra.Text = ""
           
           'Colocando a data da ultima compra
           'execSQL "UPDATE CLIENTE SET Ultima_Compra = #" & Format(Date, "MM/dd/yyyy") & "# WHERE CODIGO = " & txtCodCliente.Text

        'calcular subtotal de cada item
        'sSQL = "UPDATE pedidos_itens SET subtotal = preco * quantidade where (cod_pedido = " & txtCodPedido.Text & ")"
        'dbData.Execute sSQL
    
        'calcular desconto de cada item
        RatearDescontoItensPedido
        RatearAcrescimoItensPedido
        RatearFreteItensPedido
        
        'Retirar da tabela PRODUTOS as QUANTIDADES mencionadas no grid (lote unico - era loop item a item)
        BaixarEstoqueItensPedido
        
        'CASHBACK
        AplicarCashbackVenda vCashbackAP, vCashbackValorAP
        dbData.Execute "COMMIT TRANSACTION"
        bTrans = False
    
        'inicio do CUPOM FISCAL
        If vConfImprimeNFCeLocal = "SIM" Then
            If NFCe_OK = True Then
            
                    'verifica se já existe um cupom emitdo para esse pedido
                    If NFCeJaExisteParaPedido(txtCodPedido.Text) Then
                        MsgBox "NFCe para esse pedido já foi criada"
                        GoTo SemGerarNFCe
                    Else  'se nao existir nfce
           
                        vCPF = ValidarCPFCNPJCliente(False)
                        
                        'coloca o cpf correto no cliente
                        dbData.Execute "BEGIN TRANSACTION"
                        bTrans = True
                        dbData.Execute "UPDATE cliente SET cpf = '" & vCPF & "' WHERE (codigo = " & txtCodCliente.Text & ")"
                        
                        'preenche a tabela de itens da NFCe
                        sSQL = "EXEC NFCeIncluir " & txtCodPedido.Text
                        dbData.Execute sSQL
                    End If
                    
                    If rCliente!Codigo = 1 Then
                        dbData.Execute "UPDATE cliente SET cpf = '' WHERE (codigo = 1)"
                    End If
                    
                    If rCliente.State <> 0 Then rCliente.Close
                    Set rCliente = Nothing
                    
                    'criando as parcelas
                    sSQL = "SELECT IdNFProd FROM TbNFCe WHERE Num_OS_VD_Origem  = " & txtCodPedido.Text
                    Set rNFCe = dbData.OpenRecordset(sSQL)
                    
                    If rNFCe.RecordCount > 0 Then
                       PreencherReformaTributariaNFCe CLng(rNFCe!IdNFProd), dbData.ActiveConnection
                       sSQL = "INSERT INTO [TbNFCe_Faturas] " & _
                              "([IdNFProd] " & _
                              ",[IDParcela] " & _
                              ",[TipoPgto] " & _
                              ",[Vencimento] " & _
                              ",[Valor] " & _
                              ",[IdBandeira] " & _
                              ",[CartaoNumeroAutorizacao]) " & _
                              "SELECT " & rNFCe!IdNFProd & " " & _
                              "     ,NUMERO " & _
                              "     ,dbo.NFCeFormaPagto(FORMA_PGTO, TIPO_CARTAO) " & _
                              "     ,DATA " & _
                              "     ,VALOR " & _
                              "     ,'01' " & _
                              "     ,'' " & _
                              "FROM [parcelas] " & _
                              "WHERE COD_PEDIDO = " & txtCodPedido.Text
                       dbData.Execute sSQL
                       
                       'verificando os itens do pedido
                       sSQL = "SELECT IdNFProd, IdNFProd_Item, IDProduto, CodBarras, DescricaoProduto, CodNcm, CFOP, Bc_Icms, ICMSCST, IPICST, COFINSCST, PISCST, UN " & _
                              "FROM TbNFCe_Itens " & _
                              "WHERE (IdNFProd = " & rNFCe!IdNFProd & ");"
                       Set rNFCeItens = dbData.OpenRecordset(sSQL)
                       
                       'Dim EncontroErroNFCe As Boolean
                       EncontroErroNFCe = ValidarItensNFCe(rNFCeItens)
                dbData.Execute "COMMIT TRANSACTION"
                bTrans = False
                'transmitir o cupom fiscal - NFCe
                If EncontroErroNFCe = False Then
                       DoEvents
                       iRetorno = TransmitirNFCe(rNFCe!IdNFProd, "1", Not NFCeContingencia, "65", True)
                       If Not iRetorno And Not NFCeContingencia Then SugerirContingenciaSeSefazCaida
                       
                       If iRetorno Then
                          Set sistNFe = New snfe.Util
                          
                          iRetorno = ConfiguraDLLNFeNFCe(65, "1", sistNFe)
                            If vNFCeImprimir = "SIM" Then
                                If Not NFCeContingencia Then
                                   ImprimirDANFCeSeguro sistNFe, False
                                Else
                                   ImprimirDANFCeSeguro sistNFe, True
                                End If
                            End If
                       Else
                          'NFCe nao foi transmitida (rejeitada pela SEFAZ) - imprime o cupom NAO fiscal local, igual ja fazia quando o erro era encontrado antes de tentar transmitir
                          If vNFCeCombinarImp = "NÃO" Then
                             If NFCe_OK = True Then
                                ImprimirVendaAPsemPergunta
                             Else
                                ImprimirVendaAP
                             End If
                          End If
                       End If
                    'End If
                Else
                    If vNFCeCombinarImp = "NÃO" Then
                        If NFCe_OK = True Then
                            ImprimirVendaAPsemPergunta
                        Else
                            ImprimirVendaAP
                        End If
                        'ImprimirVendaAP
                    End If
                End If
                    
                    'dbData.Execute "UPDATE cliente SET cpf = '' WHERE (codigo = 1)"

                'If vConfImprimeNFCeLocal = "SIM" Then   'SE no arquivo ini tem SIM para imprimir NFCE
                        'If NFCe_OK = True Then              'SE dei SIM para imprimir NFCE
                            If vNFCeCombinarImp = "SIM" Then
                                 ImprimirVendaAP
                            End If              'final de vNFCeCombinarImp = "SIM"
                        Else                    'meio do NFCe_OK = false
                            ImprimirVendaAP
                        End If                  'fim do NFCe_OK = True
                Else                            'meio do vConfImprimeNFCeLocal = "SIM"
                    ImprimirVendaAP
                End If
    Else        'MEIO vConfImprimeNFCeLocal = "SIM"
SemGerarNFCe:
        ImprimirVendaAP
    End If      'FIM vConfImprimeNFCeLocal = "SIM"

           If txtCodPedido.Text <> "" Then dbData.Execute "UPDATE Pedidos_Reabertura SET STATUS_PEDIDO = 1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ") AND (DATA = (SELECT MAX(DATA) FROM Pedidos_Reabertura AS Pedidos_Reabertura_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & "))) AND (HORA = (SELECT MAX(HORA) FROM Pedidos_Reabertura AS Pedidos_Reabertura_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")));"

            LimparObjetos_Pedido
            txtTotalGeral.Text = ""
            LimparGrid_Pedido
            LimparObjetos_Prazo
            txtCodPedido.Text = ""
            lblEstornar.Caption = ""
            'frmVendaFechamento.Visible = False
            frmVendaFechamento.Visible = False
            txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
            CriarNovoPedido
            If varTipoValorVenda = 1 Then txtCodBarra.SetFocus

            
            
            
            
ElseIf cboTipoPgto.Text = "À VISTA" Then
           If bFechAV Then
              If ShowMsg("Deseja finalizar essa compra?", vbQuestion + vbYesNo + vbDefaultButton1) = vbNo Then Exit Sub
           End If
           
           'Pix dinâmico: recebe pelo QR Code antes de gravar; sem pagamento a venda continua aberta.
           If Not ReceberPixDinamico() Then cmdFinalizar.Enabled = True: Exit Sub
           ConfirmarImpressoraDepoisDoPix

           'ATUALIZANDO A TABELA PEDIDOS
           dbData.Execute "BEGIN TRANSACTION"
           bTrans = True
           sSQL = "UPDATE pedidos SET " & _
              "cod_pedido = " & txtCodPedido.Text & ", " & _
              "cod_cliente = " & txtCodCliente.Text & ", " & _
              "data_compra = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
              "HORA_COMPRA = '" & Format(Now, ocHORA) & "', " & _
              "tipo_desc = '" & IIf(optDescRS.Value = True, "R", "P") & "', " & _
              "valor_desc = " & Replace(CCur(txtDesc.Text), ",", ".") & ", " & _
              "ValorDescReal = " & Replace(CCur(varValorRealDesc), ",", ".") & ", " & _
              "ValorAcrescReal = " & Replace(CCur(varValorRealAcresc), ",", ".") & ", " & _
                 "ValorFreteReal = " & Replace(CCur(varValorRealFrete), ",", ".") & ", " & _
              "TIPO_ACRESCIMO = '" & IIf(optAscrescRS.Value = True, "R", "P") & "', " & _
              "VALOR_ACRESCIMO = " & Replace(CCur(txtAcresc.Text), ",", ".") & ", " & _
              "TROCO = " & Replace(CCur(vValorTroco), ",", ".") & ", " & _
              "RECEBIDO = " & Replace(CCur(vValorRececido), ",", ".") & ", " & _
              "subtotal = " & Replace(CCur(txtSubtotal.Text), ",", ".") & ", " & _
              "total = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
              "tipo_pagamento = 'À Vista', pagamento = '" & varDivisaoPgto & "', tipo_cartao = " & varTipoCartao & ", " & _
              "cod_funcionario = " & txtCodFuncAP.Text & ",  " & _
              "tipo_pedido = 'VENDA', caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', maquina = '" & IIf(StatusBar1.Panels(4).Text = "", "PDV01", StatusBar1.Panels(4).Text) & "', codcaixa = " & varCodCaixa & ", " & _
              "status_pedido = 1 " & _
              "WHERE (cod_pedido = " & txtCodPedido.Text & ");"
           dbData.Execute sSQL
           
           '===========================================CRIAR E DAR BAIXA EM PARCELAS ==========================================
                        If cboTipoPgto.Text = "À VISTA" And cboQuantForma.Text = "1 - FORMA" Then
                            'autonumeração das parcelas
                            lNovoCod = Autonumeracao_Parcelas
                            
                            'Criando as Parcelas
                            sSQL = "INSERT INTO parcelas (codigo, cod_pedido, numero, data, valor, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO) VALUES (" & _
                               lNovoCod & ", " & txtCodPedido.Text & ", 1, '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", 0, 0, 0, 0, " & txtCodFuncAP.Text & ");"
                            dbData.Execute sSQL
                            
                            'compra com estorno pega a data e hora do estorno
                            If lblEstornar.Caption = "ESTORNO" Then
                                If txtHoraCompra.Text = "00:00" Or txtHoraCompra.Text = "" Then
                                    varHora = Format(Now, ocHORA)
                                Else
                                    varHora = Format(txtHoraCompra, ocHORA)
                                End If
                            Else
                                varHora = Format(Now, ocHORA)
                            End If
                            
                            'DAR BAIXA NA PARCELA =====
                            sSQL = "UPDATE parcelas SET " & _
                            "status = 1, " & _
                            "valor_final = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
                            "pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                            "hora = '" & Format(varHora, ocHORA) & "', " & _
                            "forma_pgto = '" & var_PAGAMENTO & "', " & _
                            "DIAS_ATRAZO = 0, " & _
                            "JUROS = 0, " & _
                            "MULTA = 0, " & _
                            "DESCONTO = 0, " & _
                            "tipo = 'VENDA', " & _
                            "tipo_cartao = " & varTipoCartao & ", " & _
                            "CODCAIXA = " & varCodCaixa & ", " & _
                            "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', COD_FUNCIONARIO = " & txtCodFuncAP.Text & " " & _
                            "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
                               
                            dbData.Execute sSQL
                            txtHoraCompra.Text = ""
                        
                        ElseIf cboTipoPgto.Text = "À VISTA" And (cboQuantForma.Text = "2 - FORMAS" Or cboQuantForma.Text = "3 - FORMAS") Then
                            'compra com estorno pega a data e hora do estorno
                            If lblEstornar.Caption = "ESTORNO" Then
                                If txtHoraCompra.Text = "00:00" Or txtHoraCompra.Text = "" Then
                                    varHora = Format(Now, ocHORA)
                                Else
                                    varHora = Format(txtHoraCompra, ocHORA)
                                End If
                            Else
                                varHora = Format(Now, ocHORA)
                            End If
                            
                            'autonumeração das parcelas - PARCELA 1
                            lNovoCod = Autonumeracao_Parcelas
                            
                            'Criando as Parcelas - PARCELA 1
                            If txtEntrada.Text <> "0,00" Then
                                sSQL = "INSERT INTO parcelas (codigo, cod_pedido, numero, data, valor, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO, STATUS, valor_final, pagamento, hora ) VALUES (" & _
                                   lNovoCod & ", " & txtCodPedido.Text & ", 1, '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & Replace(CCur(txtEntrada.Text), ",", ".") & ", 0, 0, 0, 0, " & txtCodFuncAP.Text & ", 1, " & Replace(CCur(txtEntrada.Text), ",", ".") & ", '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', '" & Format(varHora, ocHORA) & "' );"
                                dbData.Execute sSQL
                            End If
                            
                                sSQL = "UPDATE parcelas SET " & _
                                "status = 1, " & _
                                "valor_final = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
                                "pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                                "hora = '" & Format(varHora, ocHORA) & "', " & _
                                "forma_pgto = '" & var_PGTO_Entrada & "', " & _
                                "DIAS_ATRAZO = 0, " & _
                                "JUROS = 0, " & _
                                "MULTA = 0, " & _
                                "DESCONTO = 0, " & _
                                "tipo = 'VENDA', " & _
                                "tipo_cartao = " & varTipoCartaoEntrada & ", " & _
                                "CODCAIXA = " & varCodCaixa & ", " & _
                                "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', COD_FUNCIONARIO = " & txtCodFuncAP.Text & " " & _
                                "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
                                dbData.Execute sSQL
                        
                            'autonumeração das parcelas- PARCELA 2
                            lNovoCod = Autonumeracao_Parcelas
                            
                            'Criando as Parcelas - PARCELA 2
                            If txtValorRest.Text <> "0,00" Then
                                sSQL = "INSERT INTO parcelas (codigo, cod_pedido, numero, data, valor, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO) VALUES (" & _
                                   lNovoCod & ", " & txtCodPedido.Text & ", 2, '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & Replace(CCur(txtValorRest.Text), ",", ".") & ", 0, 0, 0, 0, " & txtCodFuncAP.Text & ");"
                                dbData.Execute sSQL
                            End If
                                      

                            'DAR BAIXA NA PARCELA =====  'parcela 1
                            If txtEntrada.Text <> "0,00" Then
                                sSQL = "UPDATE parcelas SET " & _
                                "status = 1, " & _
                                "valor_final = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
                                "pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                                "hora = '" & Format(varHora, ocHORA) & "', " & _
                                "forma_pgto = '" & var_PGTO_Entrada & "', " & _
                                "DIAS_ATRAZO = 0, " & _
                                "JUROS = 0, " & _
                                "MULTA = 0, " & _
                                "DESCONTO = 0, " & _
                                "tipo = 'VENDA', " & _
                                "tipo_cartao = " & varTipoCartaoEntrada & ", " & _
                                "CODCAIXA = " & varCodCaixa & ", " & _
                                "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', COD_FUNCIONARIO = " & txtCodFuncAP.Text & " " & _
                                "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
                                dbData.Execute sSQL
                            End If
                        
                            'DAR BAIXA NA PARCELA =====  'parcela 2
                            If txtValorRest.Text <> "0,00" Then
                                sSQL = "UPDATE parcelas SET " & _
                                "status = 1, " & _
                                "valor_final = " & Replace(CCur(txtValorRest.Text), ",", ".") & ", " & _
                                "pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                                "hora = '" & Format(varHora, ocHORA) & "', " & _
                                "forma_pgto = '" & var_PAGAMENTO & "', " & _
                                "DIAS_ATRAZO = 0, " & _
                                "JUROS = 0, " & _
                                "MULTA = 0, " & _
                                "DESCONTO = 0, " & _
                                "tipo = 'VENDA', " & _
                                "tipo_cartao = " & varTipoCartao & ", " & _
                                "CODCAIXA = " & varCodCaixa & ", " & _
                                "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', COD_FUNCIONARIO = " & txtCodFuncAP.Text & " " & _
                                "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 2);"
                                dbData.Execute sSQL
                            End If
                            
                            'PARCELA 3 (terceira forma de pagamento)
                            If cboQuantForma.Text = "3 - FORMAS" Then
                                If txtValorTerceira.Text <> "0,00" Then
                                    lNovoCod = Autonumeracao_Parcelas
                                    sSQL = "INSERT INTO parcelas (codigo, cod_pedido, numero, data, valor, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO, STATUS, valor_final, pagamento, hora ) VALUES (" & _
                                       lNovoCod & ", " & txtCodPedido.Text & ", 3, '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & Replace(CCur(txtValorTerceira.Text), ",", ".") & ", 0, 0, 0, 0, " & txtCodFuncAP.Text & ", 1, " & Replace(CCur(txtValorTerceira.Text), ",", ".") & ", '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', '" & Format(varHora, ocHORA) & "' );"
                                    dbData.Execute sSQL

                                    sSQL = "UPDATE parcelas SET " & _
                                    "status = 1, " & _
                                    "valor_final = " & Replace(CCur(txtValorTerceira.Text), ",", ".") & ", " & _
                                    "pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                                    "hora = '" & Format(varHora, ocHORA) & "', " & _
                                    "forma_pgto = '" & var_PGTO_Terceira & "', " & _
                                    "DIAS_ATRAZO = 0, " & _
                                    "JUROS = 0, " & _
                                    "MULTA = 0, " & _
                                    "DESCONTO = 0, " & _
                                    "tipo = 'VENDA', " & _
                                    "tipo_cartao = " & varTipoCartaoTerceira & ", " & _
                                    "CODCAIXA = " & varCodCaixa & ", " & _
                                    "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', COD_FUNCIONARIO = " & txtCodFuncAP.Text & " " & _
                                    "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 3);"
                                    dbData.Execute sSQL
                                End If
                            End If

                            txtHoraCompra.Text = ""
                        End If      'fim das opções de 1 e 2 parcelas
                        
            RemoverParcelaDuplicadaNumero1
           
           'autonumeração das parcelas
        
        'calcular desconto de cada item
        RatearDescontoItensPedido
        RatearAcrescimoItensPedido
        RatearFreteItensPedido
        
        'Retirar da tabela PRODUTOS as QUANTIDADES mencionadas no grid (lote unico - era loop item a item)
        BaixarEstoqueItensPedido
        
        'CASHBACK
        AplicarCashbackVenda vCashbackAV, vCashbackValorAV
        dbData.Execute "COMMIT TRANSACTION"
        bTrans = False
        
        
        'Inicio do CUPOM FISCAL - NFCe
        If vConfImprimeNFCeLocal = "SIM" Then   'SE no arquivo ini tem SIM para imprimir NFCE
            If NFCe_OK = True Then              'SE dei SIM para imprimir NFCE
                
                    'verificar se o nfce foi gravado
                    If NFCeJaExisteParaPedido(txtCodPedido.Text) Then
                        MsgBox "NFCe para esse pedido já foi criada"
                        GoTo SemGerarNFCeAV
                    Else    'se nao existir nfce
                       
                        vCPF = ValidarCPFCNPJCliente(True)
                        
                        'coloca o cpf correto no cliente
                        dbData.Execute "BEGIN TRANSACTION"
                        bTrans = True
                        dbData.Execute "UPDATE cliente SET cpf = '" & vCPF & "' WHERE (codigo = " & txtCodCliente.Text & ")"

                        sSQL = "EXEC NFCeIncluir " & txtCodPedido.Text
                        dbData.Execute sSQL
                    End If
                    
                    If rCliente!Codigo = 1 Then
                        dbData.Execute "UPDATE cliente SET cpf = '' WHERE (codigo = 1)"
                    End If
                    
                    If rCliente.State <> 0 Then rCliente.Close
                    Set rCliente = Nothing
                    
                    'If r2.State <> 0 Then r2.Close
                    'Set r2 = Nothing
                    
                    'transmitir nfce
                    sSQL = "SELECT IdNFProd FROM TbNFCe WHERE Num_OS_VD_Origem  = " & txtCodPedido.Text
                    Set rNFCe = dbData.OpenRecordset(sSQL)
                    
                    If rNFCe.RecordCount > 0 Then
                       PreencherReformaTributariaNFCe CLng(rNFCe!IdNFProd), dbData.ActiveConnection
                       sSQL = "INSERT INTO [TbNFCe_Faturas] " & _
                              "([IdNFProd] " & _
                              ",[IDParcela] " & _
                              ",[TipoPgto] " & _
                              ",[Vencimento] " & _
                              ",[Valor] " & _
                              ",[IdBandeira] " & _
                              ",[CartaoNumeroAutorizacao]) " & _
                              "SELECT " & rNFCe!IdNFProd & " " & _
                              "     ,NUMERO " & _
                              "     ,dbo.NFCeFormaPagto(FORMA_PGTO, TIPO_CARTAO) " & _
                              "     ,DATA " & _
                              "     ,VALOR " & _
                              "     ,'01' " & _
                              "     ,'' " & _
                              "FROM [parcelas] " & _
                              "WHERE COD_PEDIDO = " & txtCodPedido.Text
                       dbData.Execute sSQL
                       DoEvents
                       
                    'verificando os itens do pedido
                       sSQL = "SELECT IdNFProd, IdNFProd_Item, IDProduto, CodBarras, DescricaoProduto, CodNcm, CFOP, Bc_Icms, ICMSCST, IPICST, COFINSCST, PISCST, UN " & _
                              "FROM TbNFCe_Itens " & _
                              "WHERE (IdNFProd = " & rNFCe!IdNFProd & ");"
                       Set rNFCeItens = dbData.OpenRecordset(sSQL)
                       'Debug.Print sSQL
                       
                       EncontroErroNFCe = ValidarItensNFCe(rNFCeItens)
                dbData.Execute "COMMIT TRANSACTION"
                bTrans = False
                       'transmitir o cupom fiscal - NFCe
                If EncontroErroNFCe = False Then
                       'transmitir o cupom NFCe
                       iRetorno = TransmitirNFCe(rNFCe!IdNFProd, "1", Not NFCeContingencia, "65", True)
                       If Not iRetorno And Not NFCeContingencia Then SugerirContingenciaSeSefazCaida
                       
                       'impressão da DANFe
                       If iRetorno Then
                          Set sistNFe = New snfe.Util
                          
                          iRetorno = ConfiguraDLLNFeNFCe(65, "1", sistNFe)
                          If vNFCeImprimir = "SIM" Then
                                If Not NFCeContingencia Then
                                   ImprimirDANFCeSeguro sistNFe, False
                                Else
                                   ImprimirDANFCeSeguro sistNFe, True
                                End If
                          End If
                       Else
                          'NFCe nao foi transmitida (rejeitada pela SEFAZ) - imprime o cupom NAO fiscal local, igual ja fazia quando o erro era encontrado antes de tentar transmitir
                          If vNFCeCombinarImp = "NÃO" Then
                             If NFCe_OK = True Then
                                ImprimirVendaAVsemPergunta
                             Else
                                ImprimirVendaAV
                             End If
                          End If
                       End If
                    'End If
                Else
                    If vNFCeCombinarImp = "NÃO" Then
                        If NFCe_OK = True Then
                            ImprimirVendaAVsemPergunta
                        Else
                            ImprimirVendaAV
                        End If
                    End If
                End If
                    
                    If vNFCeCombinarImp = "SIM" Then
                        ImprimirVendaAV
                    End If              'final de vNFCeCombinarImp = "SIM"
                    Else                'rNFCe.RecordCount <= 0: NFCe nao foi criada, imprime so o cupom
                        ImprimirVendaAV
                    End If              'fim do rNFCe.RecordCount > 0
                Else    'meio do NFCe_OK = false
                    ImprimirVendaAV
                End If
        Else        'meio do vConfImprimeNFCeLocal = "SIM"

SemGerarNFCeAV:
            ImprimirVendaAV
        End If      'fim do vConfImprimeNFCeLocal = "SIM"
        
        If txtCodPedido.Text <> "" Then dbData.Execute "UPDATE Pedidos_Reabertura SET STATUS_PEDIDO = 1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ") AND (DATA = (SELECT MAX(DATA) FROM Pedidos_Reabertura AS Pedidos_Reabertura_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & "))) AND (HORA = (SELECT MAX(HORA) FROM Pedidos_Reabertura AS Pedidos_Reabertura_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")));"
        LimparObjetos_Pedido
        LimparObjetos_Prazo
        LimparGrid_Pedido
        txtTotalGeral.Text = ""
        txtCodPedido.Text = ""
        lblEstornar.Caption = ""
        txtCodCliente.Text = ""
        cboCliente.Text = ""
        txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
        frmVendaFechamento.Visible = False
        CriarNovoPedido
        If varTipoValorVenda = 1 Then txtCodBarra.SetFocus
        
ElseIf cboTipoPgto.Text = "ORÇAMENTO" Or cboTipoPgto.Text = "CONSIGNADO" Then
  'Dim varValidade As Date
  'varValidade = Format(DateAdd("d", 30, Date), "dd/mm/yy")
  
  Dim vTipoOrcamento As String
  If cboTipoPgto.Text = "CONSIGNADO" Then
    vTipoOrcamento = "CONSIGNADO"
  Else
    vTipoOrcamento = "ORÇAMENTO"
  End If
  
  
  'tabela configurações
  If bFechORC Then
    If cboTipoPgto.Text = "CONSIGNADO" Then
     If ShowMsg("Deseja finalizar esse consignado?", vbQuestion + vbYesNo + vbDefaultButton1) = vbNo Then Exit Sub
    Else
     If ShowMsg("Deseja finalizar esse orçamento?", vbQuestion + vbYesNo + vbDefaultButton1) = vbNo Then Exit Sub
    End If
  End If
  
    'pedido criando o pedido
              dbData.Execute "BEGIN TRANSACTION"
              bTrans = True
              sSQL = "UPDATE pedidos SET " & _
                 "cod_pedido = " & txtCodPedido.Text & ", " & _
                 "cod_cliente = " & txtCodCliente.Text & ", " & _
                 "data_compra = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
                 "HORA_COMPRA = '" & Format(Now, ocHORA) & "', " & _
                 "DATA_ENTREGA = '" & Format$(mskInicio, "yyyy-dd-MM") & "', " & _
                 "tipo_desc = '" & IIf(optDescRS.Value = True, "R", "P") & "', " & _
                 "valor_desc = " & Replace(CCur(txtDesc.Text), ",", ".") & ", " & _
                 "ValorDescReal = " & Replace(CCur(varValorRealDesc), ",", ".") & ", " & _
                 "ValorAcrescReal = " & Replace(CCur(varValorRealAcresc), ",", ".") & ", " & _
                 "ValorFreteReal = " & Replace(CCur(varValorRealFrete), ",", ".") & ", " & _
                 "TIPO_ACRESCIMO = '" & IIf(optAscrescRS.Value = True, "R", "P") & "', " & _
                 "VALOR_ACRESCIMO = " & Replace(CCur(txtAcresc.Text), ",", ".") & ", " & _
                 "TROCO = " & Replace(CCur(vValorTroco), ",", ".") & ", " & _
                 "RECEBIDO = " & Replace(CCur(vValorRececido), ",", ".") & ", " & _
                 "subtotal = " & Replace(CCur(txtSubtotal.Text), ",", ".") & ", " & _
                 "total = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
                 "tipo_pagamento = 'À Prazo', pagamento = '" & var_PAGAMENTO & "', tipo_cartao = " & varTipoCartao & ", " & _
                 "cod_funcionario = " & txtCodFuncAP.Text & ", " & _
                 "tipo_pedido = '" & vTipoOrcamento & "', " & _
                 "caixa = '" & IIf(StatusBar1.Panels(3).Text = "", "CAIXA01", StatusBar1.Panels(3).Text) & "', " & _
                 "MAQUINA = '" & IIf(StatusBar1.Panels(4).Text = "", "PDV01", StatusBar1.Panels(4).Text) & "', " & _
                 "codcaixa = " & varCodCaixa & ", " & _
                 "status_pedido = 1 " & _
                 "WHERE (cod_pedido = " & txtCodPedido.Text & ");"
    dbData.Execute sSQL

        sSQL = "UPDATE pedidos_itens SET tipo_venda = '" & vTipoOrcamento & "' WHERE (cod_pedido = " & txtCodPedido.Text & ");"
        dbData.Execute sSQL
        
        If cboTipoPgto.Text = "CONSIGNADO" Then
            If Grid.Rows > 1 Then
                Dim sBaixaEstoqueCons As String
                sBaixaEstoqueCons = ""
                For i = 1 To Grid.Rows - 1
                    If sBaixaEstoqueCons <> "" Then sBaixaEstoqueCons = sBaixaEstoqueCons & " UNION ALL "
                    sBaixaEstoqueCons = sBaixaEstoqueCons & "SELECT " & Grid.TextMatrix(i, 2) & " AS codigo, " & Replace(CDbl(Grid.TextMatrix(i, 5)), ",", ".") & " AS qtd"
                Next
                Dim vQtdCodigosEstoqueCons As Long, vRegAfetadosEstoqueCons As Long
                vQtdCodigosEstoqueCons = SQLExecutaRetorno("SELECT COUNT(DISTINCT codigo) AS r FROM (" & sBaixaEstoqueCons & ") t", "r", 0)
                dbData.Execute "UPDATE p SET p.quant_estoque = p.quant_estoque - agg.qtd FROM produtos p INNER JOIN (SELECT codigo, SUM(qtd) AS qtd FROM (" & sBaixaEstoqueCons & ") t GROUP BY codigo) agg ON agg.codigo = p.codigo" & IIf(bEstNeg, "", " WHERE p.quant_estoque >= agg.qtd") & ";", vRegAfetadosEstoqueCons
                If Not bEstNeg And vRegAfetadosEstoqueCons < vQtdCodigosEstoqueCons Then
                    Dim rProdSemEstoqueCons As ADODB.Recordset, vMsgProdSemEstoqueCons As String
                    Set rProdSemEstoqueCons = dbData.OpenRecordset("SELECT p.descricao FROM produtos p INNER JOIN (SELECT codigo, SUM(qtd) AS qtd FROM (" & sBaixaEstoqueCons & ") t GROUP BY codigo) agg ON agg.codigo = p.codigo WHERE p.quant_estoque < agg.qtd")
                    Do While Not rProdSemEstoqueCons.EOF
                        vMsgProdSemEstoqueCons = vMsgProdSemEstoqueCons & "- " & rProdSemEstoqueCons!descricao & vbCrLf
                        rProdSemEstoqueCons.MoveNext
                    Loop
                    Err.Raise vbObjectError + 1, "cmdFinalizar_Click", "Estoque insuficiente pra finalizar a venda. Remova o(s) produto(s) abaixo do carrinho e tente novamente:" & vbCrLf & vMsgProdSemEstoqueCons
                End If
            End If
        End If
        
        If vDescItensVenda <> "0,00" Then
            'adiciona em cada item do pedido o valor do desconto
            sSQL = "UPDATE pedidos_itens SET desconto = ROUND(subtotal * " & Replace(CDbl(vDescItensVenda), ",", ".") & " / 100, 2), total = subtotal - ROUND(subtotal * " & Replace(CDbl(vDescItensVenda), ",", ".") & " / 100, 2), data = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "' where (cod_pedido = " & txtCodPedido.Text & ")"
            dbData.Execute sSQL
            
            'soma todos os descontos dos itens da venda em real
            sSQL = "SELECT SUM(Desconto) AS varSomaDescItens FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            Set r = dbData.OpenRecordset(sSQL)
            
            'Dim vSomaDescItens As Currency
            If Not r.EOF Then
                vSomaDescItens = FormatNumber(ValidateNull(r("varSomaDescItens")), 2)
            End If
            
            'consulto quanto é para ser o valor do desconto em real
            sSQL = "SELECT ValorDescReal FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ")"
            Set r = dbData.OpenRecordset(sSQL)
            
            'Dim vValorDescVenda As Currency
            If Not r.EOF Then
                vValorDescVenda = FormatNumber(ValidateNull(r("ValorDescReal")), 2)
            End If
            
            'se o valor total do desconto for maior que a soma dos desconto dos itens da venda
            If vValorDescVenda < vSomaDescItens Then
                vValorSobraDesc = CCur(vSomaDescItens - vValorDescVenda)
                sSQL = "UPDATE pedidos_itens SET Desconto = Desconto - " & Replace(CCur(vValorSobraDesc), ",", ".") & ", Total = Total + " & Replace(CCur(vValorSobraDesc), ",", ".") & " " & _
                        "WHERE (CODIGO = " & _
                "(SELECT MAX(CODIGO) FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")))"
                dbData.Execute sSQL
            ElseIf vValorDescVenda > vSomaDescItens Then
                vValorSobraDesc = CCur(vValorDescVenda - vSomaDescItens)
                sSQL = "UPDATE pedidos_itens SET Desconto = Desconto + " & Replace(CCur(vValorSobraDesc), ",", ".") & ", Total = Total - " & Replace(CCur(vValorSobraDesc), ",", ".") & " " & _
                        "WHERE (CODIGO = " & _
                "(SELECT MAX(CODIGO) FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")))"
                dbData.Execute sSQL
            End If
        End If
        dbData.Execute "COMMIT TRANSACTION"
        bTrans = False

    If iCopiasORC <> 0 Then  'saber a quantidade de copias
       If bEntregaORC Then
          If ShowMsg("Desesa Imprimir o pedido para ENTREGAR?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
             NumCopias = iCopiasORC + 1
          Else
             NumCopias = iCopiasORC
          End If
       Else
          NumCopias = iCopiasORC
       End If
    Else
       NumCopias = 1
    End If
          
        If vImprimirVendaAP Then       'Confirma se vai ter impressão
           If bConfImprORC Then
              If ShowMsg("Desesa Imprimir o pedido?", vbQuestion + vbYesNo + vbDefaultButton1) = vbYes Then
                 If iImprORC = 1 Then
                    For ii = 1 To NumCopias
                       Imprimir_Pedido
                    Next
                 ElseIf iImprORC = 2 Then
                    For ii = 1 To NumCopias
                       Imprimir_CupomSerrilha
                    Next
                 ElseIf iImprORC = 3 Then
                    For ii = 1 To NumCopias
                       Imprimir_CupomGuilhotina
                    Next
                 End If
              End If
           Else
              If iImprORC = 1 Then
                 For ii = 1 To NumCopias
                    Imprimir_Pedido
                 Next
              ElseIf iImprORC = 2 Then
                 For ii = 1 To NumCopias
                    Imprimir_CupomSerrilha
                 Next
              ElseIf iImprORC = 3 Then
                 For ii = 1 To NumCopias
                    Imprimir_CupomGuilhotina
                 Next
              End If
           End If
        End If
    End If

If txtCodPedido.Text <> "" Then dbData.Execute "UPDATE Pedidos_Reabertura SET STATUS_PEDIDO = 1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ") AND (DATA = (SELECT MAX(DATA) FROM Pedidos_Reabertura AS Pedidos_Reabertura_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & "))) AND (HORA = (SELECT MAX(HORA) FROM Pedidos_Reabertura AS Pedidos_Reabertura_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")));"

'COLOCAR O SUBTOTAL, DESCONTO E TOTAL DE CADA ITEM
  
LimparObjetos_Pedido
txtTotalGeral.Text = ""
LimparGrid_Pedido
LimparObjetos_Prazo
txtCodPedido.Text = ""
lblEstornar.Caption = ""
vDescItensVenda = "0,00"
frmVendaFechamento.Visible = False

If vBotaoOrcAtivo = True Then
    HabilitaObjetosVenda True
    vBotaoOrcamento = False
    vBotaoOrcAtivo = False
    Form_Load
Else
  CriarNovoPedido
  If varTipoValorVenda = 1 Then txtCodBarra.SetFocus
End If
'End If
cmdFinalizar.Enabled = True

If CAIXA_FECHADO = True Then
Else
    lblTipoPedido.Caption = ""
    cmdFinalizarAvista.Enabled = True
    cmdFinalizarPrazo.Enabled = True
    cmdOrçamento.Enabled = True
    cmdCancelarPedido.Enabled = True
    cmdRemover.Enabled = True
    cmdAvancado.Enabled = True
    cmdInfProduto.Enabled = True
    Grid.Enabled = True
    txtCodBarra.Enabled = True
    txtValor.Enabled = True
    txtQuant.Enabled = True
    txtTotal.Enabled = True
    vTipoEdicao = ""
End If

vUsandoCashBack = False
frmCashBack.Visible = False
vCashbackCodigosUsados = ""
Exit Sub

ErrHandlerFinalizar:
   If bTrans Then
      dbData.Execute "ROLLBACK TRANSACTION"
      bTrans = False
   End If
   MsgBox "Erro ao finalizar a venda: " & Err.Description, vbCritical, "Erro"
   
   'Reabilita os controles - sem isso, qualquer erro aqui deixava o PDV travado ate reiniciar
   cmdFinalizar.Enabled = True
   If CAIXA_FECHADO = True Then
   Else
       cmdFinalizarAvista.Enabled = True
       cmdFinalizarPrazo.Enabled = True
       cmdOrçamento.Enabled = True
       cmdCancelarPedido.Enabled = True
       cmdRemover.Enabled = True
       cmdAvancado.Enabled = True
       cmdInfProduto.Enabled = True
       Grid.Enabled = True
       txtCodBarra.Enabled = True
       txtValor.Enabled = True
       txtQuant.Enabled = True
       txtTotal.Enabled = True
   End If
End Sub
Private Sub Verificar_Limite()
'Dim sSQL As String
'Dim r As ADODB.Recordset

Dim Limite As Currency
Dim vSomaAbertoNovaCompra As Currency
Dim Parcelas_Abertas As Currency
Dim vValorCompraAtual As Currency
Dim vLimiteAtual As Currency

If txtCodCliente.Text = "" Then Exit Sub
If txtTotalGeral.Text = "" Then Exit Sub

Passou_Limite = False
vValorCompraAtual = CCur(txtTotalGeral.Text)

'ver o limite do cliente
sSQL = "SELECT codigo, limite_credito FROM cliente WHERE (codigo = " & txtCodCliente.Text & ");"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then Limite = r("limite_credito")
If r.State <> 0 Then r.Close
Set r = Nothing

If Limite = 0 Then
   Passou_Limite = False
   Exit Sub
End If

'ver as parcelas em aberto do cliente
Parcelas_Abertas = 0

sSQL = "SELECT pedidos.cod_cliente, ISNULL(SUM(parcelas.valor), 0) AS somas_parcelas " & _
   "FROM parcelas INNER JOIN pedidos ON parcelas.cod_pedido = pedidos.cod_pedido " & _
   "WHERE (pedidos.cod_cliente = " & txtCodCliente.Text & ") AND (parcelas.status = 0) " & _
   "GROUP BY pedidos.cod_cliente;"

Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then Parcelas_Abertas = r("somas_parcelas")
If r.State <> 0 Then r.Close
Set r = Nothing

vLimiteAtual = Limite - Parcelas_Abertas
vSomaAbertoNovaCompra = Parcelas_Abertas + vValorCompraAtual

If Limite <= vSomaAbertoNovaCompra Then
   MsgBox "O limite de compra do cliente foi ultrapassado! " & Chr(13) & " O cliente possui atualmente R$ " & Format(vLimiteAtual, ocMONEY) & " de limite disponível!", vbInformation, "Aviso do Sistema"
   Passou_Limite = True
Else
   Passou_Limite = False
End If
End Sub

Private Sub Imprimir_Pedido()
'DEFINIR IMPRESSORA
'abrindo arquivo .ini
Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"

'nome da maquina
If varImpPDF = True Then
    var_ImpNormal = "Impressora PDF"
Else
    var_ImpNormal = oIni.LerTexto("IMPRESSORA_NORMAL", "impressora")
End If

Dim Prt As Printer
Dim oldPrinter As String

'Armazena o nome da impressora atual
oldPrinter = Printer.DeviceName

' Find and use the printer just selected in the ListBox
For Each Prt In Printers
   If Prt.DeviceName = var_ImpNormal Then
      Set Printer = Prt
      Exit For
   End If
Next

If cboTipoPgto.Text = "À PRAZO" Then
    If vQuantItensVenda < 18 Then
        If vTipoParcelaImpressao = 1 Then
            REL_Pedido_Mod05.loadPedidos txtCodPedido.Text
        Else
            REL_Pedido_APrazo.loadPedidos txtCodPedido.Text
        End If
    Else
        codPedido = txtCodPedido.Text

        sSQL = "SELECT produtos.descricao as var_desc, produtos.fabricante as vFab, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") order by pedidos_itens.Codigo desc"
        Set r = dbData.OpenRecordset(sSQL)
        
        Me.Hide
        
        Set REL_Pedido_Completo.ReportMain1.Recordset = r
        
        REL_Pedido_Completo.txtDHead.Caption = "RELATÓRIO DO PEDIDO Nº " & txtCodPedido.Text
        REL_Pedido_Completo.Mostrar_Parcelas txtCodPedido.Text
        REL_Pedido_Completo.rfSubTotal.Caption = FormatNumber(txtSubtotal.Text, 2)
        REL_Pedido_Completo.txtDescontoRS.Caption = FormatNumber(varValorRealDesc, 2)
        REL_Pedido_Completo.rfTotal.Caption = FormatNumber(txtTotalDesc.Text, 2)
        REL_Pedido_Completo.rfDesc.Caption = FormatNumber(vDescItensVenda, 2)
        
        REL_Pedido_Completo.rfCliente.Caption = cboCliente.Text
        REL_Pedido_Completo.rfData.Caption = txtDataCompra.Text
        REL_Pedido_Completo.rfForma.Caption = cboTipoPgto.Text
        REL_Pedido_Completo.rfFunc.Caption = txtFuncAP.Text
        REL_Pedido_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_Pedido_Completo.ReportMain1.Ativar
        Unload REL_Pedido_Completo
    End If
   '
ElseIf cboTipoPgto.Text = "À VISTA" Then
   'If vTipoParcelaImpressao = 1 Then
    If vQuantItensVenda < 18 Then
        REL_Pedido_Mod06.loadPedidos txtCodPedido.Text
    Else
        codPedido = txtCodPedido.Text

        sSQL = "SELECT produtos.descricao as var_desc, produtos.fabricante as vFab, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") order by pedidos_itens.Codigo desc"
        Set r = dbData.OpenRecordset(sSQL)
        
        Me.Hide
        
        Set REL_Pedido_Completo.ReportMain1.Recordset = r
        
        REL_Pedido_Completo.txtDHead.Caption = "RELATÓRIO DO PEDIDO Nº " & txtCodPedido.Text
        REL_Pedido_Completo.Mostrar_Parcelas txtCodPedido.Text
        REL_Pedido_Completo.rfSubTotal.Caption = FormatNumber(txtSubtotal.Text, 2)
        REL_Pedido_Completo.rfDesc.Caption = FormatNumber(vDescItensVenda, 2)
        REL_Pedido_Completo.txtDescontoRS.Caption = FormatNumber(varValorRealDesc, 2)
        REL_Pedido_Completo.rfTotal.Caption = FormatNumber(txtTotalDesc.Text, 2)
        
        
        REL_Pedido_Completo.rfCliente.Caption = cboCliente.Text
        REL_Pedido_Completo.rfData.Caption = txtDataCompra.Text
        REL_Pedido_Completo.rfForma.Caption = cboTipoPgto.Text
        REL_Pedido_Completo.rfFunc.Caption = txtFuncAP.Text
        REL_Pedido_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_Pedido_Completo.ReportMain1.Ativar
        Unload REL_Pedido_Completo
    End If
    'Else
    '    REL_Pedido_AVista.loadPedidos txtCodPedido.Text
   'End If
ElseIf cboTipoPgto.Text = "ORÇAMENTO" Or cboTipoPgto.Text = "CONSIGNADO" Then
    If vQuantItensVenda < 18 Then
        REL_Pedido_Orcamento.loadPedidos txtCodPedido.Text
    Else
        codPedido = txtCodPedido.Text

        sSQL = "SELECT produtos.descricao as var_desc, produtos.fabricante as vFab, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") order by pedidos_itens.Codigo desc"
        Set r = dbData.OpenRecordset(sSQL)
        
        Me.Hide
        
        Set REL_Pedido_Completo.ReportMain1.Recordset = r
        
        REL_Pedido_Completo.txtDHead.Caption = "ORÇAMENTO Nº " & txtCodPedido.Text
        REL_Pedido_Completo.Mostrar_Parcelas txtCodPedido.Text
        REL_Pedido_Completo.rfSubTotal.Caption = FormatNumber(txtSubtotal.Text, 2)
        REL_Pedido_Completo.txtDescontoRS.Caption = FormatNumber(varValorRealDesc, 2)
        REL_Pedido_Completo.rfTotal.Caption = FormatNumber(txtTotalDesc.Text, 2)
        REL_Pedido_Completo.rfDesc.Caption = FormatNumber(vDescItensVenda, 2)
        
        REL_Pedido_Completo.rfCliente.Caption = cboCliente.Text
        REL_Pedido_Completo.rfData.Caption = txtDataCompra.Text
        REL_Pedido_Completo.rfForma.Caption = cboTipoPgto.Text
        REL_Pedido_Completo.rfFunc.Caption = txtFuncAP.Text
        REL_Pedido_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_Pedido_Completo.ReportMain1.Ativar
        Unload REL_Pedido_Completo
    End If
End If
Me.Show
End Sub

Private Sub cmdFinalizaravista_Click()
Dim sSQL As String
Dim r As ADODB.Recordset
Dim varTipoPgto As String
Dim varTipoCartao As String
vDataFlexivel = False
cmdCal1.Enabled = False

If CaixaAntigoVencido() Then
    MsgBox "Caixa antigo aberto (" & Format(vDataAberturaCaixa, "dd/mm/yy") & ")! Feche o caixa antigo antes de vender.", vbExclamation, "Aviso do Sistema"
    Exit Sub
End If

If Not RelogioConfere() Then Exit Sub

If txtTotalGeral.Text = "" Or txtTotalGeral.Text = "0,00" Then Exit Sub
cboTipoPgto.Text = "À VISTA"
frmVendaFechamento.Visible = True
LimparObjetos_Prazo
txtSubtotal.Text = txtTotalGeral.Text
txtAcresc.Text = FormatNumber(0, 2)
txtFrete.Text = FormatNumber(0, 2)

If lblEstornar.Caption = "ESTORNO" Then
    sSQL = "SELECT * FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)
    
    'If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
    'txtCodCliente.Text = ""
    
    If Not r.EOF Then

        
        If r("TIPO_PEDIDO") = "ORÇAMENTO" Then
            mskInicio.Text = Format(Date, "dd/mm/yy")
            mskTermino.Text = Format(Date, "dd/mm/yy")
            txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
        Else
            txtDataCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
            'txtHoraCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
            mskInicio.Text = Format(r("data_compra"), "dd/mm/yy")
            mskTermino.Text = Format(r("data_compra"), "dd/mm/yy")
        End If
        
        txtCodFuncAP.Text = ValidateNull(r("cod_funcionario"))
        txtCodCliente.Text = ValidateNull(r("COD_CLIENTE"))
        'lblTipoPedido.Caption = ValidateNull(r("tipo_pedido"))
        varTipoPgto = ValidateNull(r("pagamento"))
        varTipoCartao = ValidateNull(r("TIPO_CARTAO"))
        
        If r("TIPO_DESC") = "P" Then
            optDescPorc.Value = True
        Else
            optDescRS.Value = True
        End If
        
        txtDesc.Text = FormatNumber(r("VALOR_DESC"), 3)
        If r("TIPO_ACRESCIMO") = "R" Then
            optAscrescRS.Value = True
        Else
            optAscrescPorc.Value = True
        End If
        txtAcresc.Text = FormatNumber(ValidateNull(r("VALOR_ACRESCIMO")), 2)
        txtFrete.Text = FormatNumber(ValidateNull(r("ValorFreteReal")), 2)

         If varTipoPgto = "DINHEIRO" Then
             cboFormaPgto.Text = "1 - DINHEIRO"
         ElseIf varTipoPgto = "PROMISSORIA" Then
             cboFormaPgto.Text = "2 - PROMISSÓRIA"
         ElseIf varTipoPgto = "CARTAO" And varTipoCartao = "D" Then
             cboFormaPgto.Text = "3 - CARTÃO - DÉBITO"
         ElseIf varTipoPgto = "CARTAO" And varTipoCartao = "C" Then
             cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO"
         ElseIf varTipoPgto = "CHEQUE" Then
             cboFormaPgto.Text = "5 - CHEQUE"
         ElseIf varTipoPgto = "BOLETO" Then
             cboFormaPgto.Text = "6 - BOLETO"
         ElseIf varTipoPgto = "FINANCEIRA" Then
             cboFormaPgto.Text = "9 - FINANCEIRA"
         End If
         
        cboFormaPgto.Text = "1 - DINHEIRO"
        cboQuantForma.Text = "1 - FORMA"
        
        txtRecebido.SetFocus
    End If
        Calcular_Desconto
        'Calcular_Prazo
Else
    
    cboFormaPgto.Text = "1 - DINHEIRO"
    cboQuantForma.Text = "1 - FORMA"
    optDescPorc.Value = False
    optDescPorc.Value = True
    cboQuantForma_LostFocus
    
    'limpar campo funcionario
    'If varLoginFunc <> "" Then
       If varLoginFunc = "2" Then
          If lblEstornar.Caption <> "ESTORNO" Then
             txtCodFuncAP.Text = ""
             txtFuncAP.Text = ""
             txtCodFuncAP.SetFocus
          Else
             'cboCliente.SetFocus
          End If
       Else
          'cboCliente.SetFocus
       End If
    'End If
    
    'If lblEstornar.Caption = "ESTORNO" Then
    
        mskInicio.Text = Format(Date, "dd/mm/yy")
        mskTermino.Text = Format(Date, "dd/mm/yy")
        'optDescPorc.Value = True
        'cboCliente.Text = ""
        BuscarClienteConsumidor
        Mostrar_Desconto
        Calcular_Desconto
        'Calcular_Prazo
        If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
        If varLoginFunc = "2" Then txtFuncAP.Text = ""
        If varLoginFunc = "2" Then txtCodFuncAP.SetFocus Else txtRecebido.SetFocus
    
    'HabilitaObjetosVenda True
End If

cmdFinalizarAvista.Enabled = False
cmdFinalizarPrazo.Enabled = False
cmdOrçamento.Enabled = False
cmdCancelarPedido.Enabled = False
cmdRemover.Enabled = False
cmdAvancado.Enabled = False
cmdInfProduto.Enabled = False
Grid.Enabled = False
txtCodBarra.Enabled = False
txtValor.Enabled = False
txtQuant.Enabled = False
txtTotal.Enabled = False
cmdFinalizar.Enabled = True
vSlotForma = 2
vFormaRapida2Ant = False
vOutros1 = False: vOutros2 = False: vOutros3 = False
AtualizarFormaRapida
End Sub

Private Function AbreConexao()
On Error Resume Next
'Retorno = AbrePorta(Val(strPorta), Val(strVelocidade), Val(strDataBits), Val(strParidade))
Retorno = AbrePorta(1, 0, 0, 2)
If Retorno <> 1 Then
    MsgBox "erro ao abrir comunicação com a balança"
End If
End Function
Private Function PegarPesoToledo()
On Error Resume Next

Retorno = PegaPeso(0, peso, "C:")
If Retorno = 1 Then
    If peso = "SSSSS" Then
        MsgBox "SOBRE PESO NA BALANÇA", vbInformation
    ElseIf peso = "IIIII" Or peso = "00000" Then
        'PegarPesoToledo
        txtQuant.Text = Format(0, ocPESO)
    Else
        txtQuant.Text = Val(Mid(peso, 1, 2)) & "," & Mid(peso, 3)
    End If
End If

End Function
Private Function fechaConexao()
On Error Resume Next
Retorno = FechaPorta()

End Function




Private Sub cmdLicenca_Click()
'Pagar pelo Pix a mensalidade que ainda vai vencer, antes do bloqueio (Compartilhado\Modulos\LicencaOnline.bas).
LicPagarMensalidade
End Sub


Private Sub Form_Initialize()
'Dim Ver As String * 4       'balança toledo
'VersaoDLL (Ver)             'balança toledo
'Caption = "Toledo Easylink - P05_P05A: Exemplo em Visual Basic - V. " & Ver     'balança toledo
End Sub

Private Sub Form_Terminate()
If vFabBalanca = "TOLEDO" Then
    Call fechaConexao  'balança toledo
End If
End Sub



Private Sub MSComm1_OnComm()
If MSComm1.CommEvent = comEvReceive Then
    Delay (100)
    strRecebe = MSComm1.Input
    If strRecebe <> "" Then
     returnOfECF (strRecebe)
    End If
End If
End Sub
Private Sub cmdFinalizarPrazo_Click()
'BLOQUEIO_APRAZO = 1 exige liberacao de um usuario nivel = 1 antes
'de seguir com a venda a prazo - mesmo mecanismo ja usado em
'txtDesc_LostFocus pra liberacao de gerente (LiberarVenda.frm ja
'filtra so nivel=1 na lista e valida login+senha)
Dim oCfgBloqueioAPrazo As ConfigItem
Set oCfgBloqueioAPrazo = sysConfig("BLOQUEIO_APRAZO")
If CBool(oCfgBloqueioAPrazo.Value) = True Then
   Dim fLibAPrazo As LiberarVenda
   Dim bCancelAPrazo As Boolean

   Set fLibAPrazo = New LiberarVenda
   Load fLibAPrazo
   fLibAPrazo.Show vbModal
   bCancelAPrazo = fLibAPrazo.Cancelled
   Unload fLibAPrazo
   Set fLibAPrazo = Nothing

   If bCancelAPrazo Then
      ShowMsg "Venda a prazo bloqueada - liberação não concedida.", vbExclamation
      Set oCfgBloqueioAPrazo = Nothing
      Exit Sub
   End If
End If
Set oCfgBloqueioAPrazo = Nothing

vDataFlexivel = False
cmdCal1.Enabled = True

If CaixaAntigoVencido() Then
    MsgBox "Caixa antigo aberto (" & Format(vDataAberturaCaixa, "dd/mm/yy") & ")! Feche o caixa antigo antes de vender.", vbExclamation, "Aviso do Sistema"
    Exit Sub
End If

If Not RelogioConfere() Then Exit Sub

If txtTotalGeral.Text = "" Or txtTotalGeral.Text = "0,00" Then Exit Sub
cboTipoPgto.Text = "À PRAZO"
frmVendaFechamento.Visible = True
LimparObjetos_Prazo
txtSubtotal.Text = txtTotalGeral.Text
txtAcresc.Text = FormatNumber(0, 2)
txtFrete.Text = FormatNumber(0, 2)
HabilitaObjetosVenda True

If lblEstornar.Caption = "ESTORNO" Then
    'If r.State <> 0 Then r.Close
    'Set r = Nothing

    sSQL = "SELECT * FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)
    
    'If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
    'txtCodCliente.Text = ""
    
    'Debug.Print sSQL
    
    If Not r.EOF Then
        'MsgBox r("pagamento")
        varTipoPgto = ValidateNull(r("pagamento"))
        varTipoCartao = ValidateNull(r("TIPO_CARTAO"))
        If r("TIPO_DESC") = "P" Then
            optDescPorc.Value = True
        Else
            optDescRS.Value = True
        End If
        
        txtDesc.Text = FormatNumber(r("VALOR_DESC"), 2)
        If r("TIPO_ACRESCIMO") = "R" Then
            optAscrescRS.Value = True
        Else
            optAscrescPorc.Value = True
        End If
        txtAcresc.Text = FormatNumber(ValidateNull(r("VALOR_ACRESCIMO")), 2)
        txtFrete.Text = FormatNumber(ValidateNull(r("ValorFreteReal")), 2)
        
         If varTipoPgto = "DINHEIRO" Then
             cboFormaPgto.Text = "1 - DINHEIRO"
         ElseIf varTipoPgto = "PROMISSORIA" Then
             cboFormaPgto.Text = "2 - PROMISSÓRIA"
         ElseIf varTipoPgto = "CARTAO" And varTipoCartao = "D" Then
             cboFormaPgto.Text = "3 - CARTÃO - DÉBITO"
         ElseIf varTipoPgto = "CARTAO" And varTipoCartao = "C" Then
             cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO"
         ElseIf varTipoPgto = "CHEQUE" Then
             cboFormaPgto.Text = "5 - CHEQUE"
         ElseIf varTipoPgto = "BOLETO" Then
             cboFormaPgto.Text = "6 - BOLETO"
         ElseIf varTipoPgto = "FINANCEIRA" Then
             cboFormaPgto.Text = "9 - FINANCEIRA"
         End If
         
        cboFormaPgto.Text = "2 - PROMISSÓRIA"
        cboQuantForma.Text = "1 - SEM ENTRADA"
        
        If r("TIPO_PEDIDO") = "ORÇAMENTO" Then
            mskInicio.Text = Format(Date, "dd/mm/yy")
            mskTermino.Text = Format(Date, "dd/mm/yy")
            txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
        Else
            txtDataCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
            mskInicio.Text = Format(r("data_compra"), "dd/mm/yy")
            mskTermino.Text = Format(r("data_compra"), "dd/mm/yy")
        End If
        
        txtCodFuncAP.Text = ValidateNull(r("cod_funcionario"))
        txtCodCliente.Text = ValidateNull(r("COD_CLIENTE"))
        'lblTipoPedido.Caption = ValidateNull(r("tipo_pedido"))

        

        
        txtRecebido.SetFocus
        Calcular_Desconto
        Calcular_Parcelas
        Calcular_Prazo
    End If
Else
    cboFormaPgto.Text = "2 - PROMISSÓRIA"
    cboQuantForma.Text = "1 - SEM ENTRADA"
    'mskInicio.Text = Format(txtDataCompra, "dd/mm/yy")
    Mostrar_ValorRestante
    Calcular_Parcelas
    Calcular_Prazo
    optDescPorc.Value = False
    optDescPorc.Value = True
    
    'mostrar o DESCONTO
    'If vValorDescFixoAP <> "" Then
    '   txtDesc.Text = Format(0, ocMONEY)
    '   optDescPorc.Value = True
    '   txtDesc.Text = Format(vValorDescFixoAP, ocMONEY)
    'Else
    '   txtDesc.Text = Format(0, ocMONEY)
    'End If
    
    'txtAcresc.Text = Format(0, ocMONEY)
    
    
    'limpar campo funcionario
'    If varLoginFunc <> "" Then
       If varLoginFunc = "2" Then
          If lblEstornar.Caption <> "ESTORNO" Then
             txtCodFuncAP.Text = ""
             txtFuncAP.Text = ""
             txtCodFuncAP.SetFocus
          Else
             txtEntrada.SetFocus
          End If
       Else
          'cboCliente.SetFocus
       End If
 '   End If
    
    'Preencher_FormaPgto
    'cboformaPgto.ListIndex = 0
    Mostrar_Desconto
    Calcular_Desconto
    'Calcular_Prazo
    
    If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
    If varLoginFunc = "2" Then txtFuncAP.Text = ""
    If varLoginFunc = "2" Then txtCodFuncAP.SetFocus Else cboCliente.SetFocus
    
    'HabilitaObjetosVenda True
End If

If lblEstornar.Caption <> "ESTORNO" And lblEstornar.Caption <> "REIMPRESSÃO" Then
   cboCliente.Clear
End If

HabilitaObjetosVenda False

cmdFinalizarAvista.Enabled = False
cmdFinalizarPrazo.Enabled = False
cmdOrçamento.Enabled = False
cmdCancelarPedido.Enabled = False
cmdRemover.Enabled = False
cmdAvancado.Enabled = False
cmdInfProduto.Enabled = False
Grid.Enabled = False
txtCodBarra.Enabled = False
txtValor.Enabled = False
txtQuant.Enabled = False
txtTotal.Enabled = False
cmdFinalizar.Enabled = True
vSlotForma = 2
vFormaRapida2Ant = False
vOutros1 = False: vOutros2 = False: vOutros3 = False
AtualizarFormaRapida
End Sub

Private Sub cmdImpOrcamentoCompleto_Click()
'Dim sSQL As String
'Dim r As ADODB.Recordset

sSQL = "SELECT produtos.codigo as var_cod, produtos.descricao as var_desc, quantidade, preco, ISNULL((quantidade * preco), 0) AS total, produtos.codigo " & _
         "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
         "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
         "WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ") order by pedidos_itens.Codigo desc"
Set r = dbData.OpenRecordset(sSQL)
   
'colocar o nome da caixa na barra de status
Dim var_Impressora As String
'Dim oIni As Ini    'desativei aqui 09/11/22

Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"
var_Impressora = oIni.LerTexto("DADOS_IMPRESSORA", "impressora")
Set oIni = Nothing

Me.Hide

Set REL_Orcamento_Completo.ReportMain1.Recordset = r

REL_Orcamento_Completo.txtDHead.Caption = "ORÇAMENTO COMPLETO - PEDIDO " & txtCodPedido.Text
REL_Orcamento_Completo.txtData.Caption = "DATA: " & StatusBar1.Panels(8).Text
'REL_Orcamento_Completo.rfDesc.Caption = Format(txtTotalCartao.Text, "#,##0.00")
REL_Orcamento_Completo.rfTotal.Caption = Format(txtTotalGeral.Text, "#,##0.00")

'REL_Orcamento_Completo.Relatorio.NomeImpressora = var_Impressora
REL_Orcamento_Completo.ReportMain1.Ativar
Unload REL_Orcamento_Completo

Me.Show 1
End Sub

Private Sub cmdInfProduto_Click()
'On Error GoTo erro
If frmProduto.Visible = True Then
    frmProduto.Visible = False
Else
    frmProduto.Visible = True
End If

Dim sSQL As String
Dim r As ADODB.Recordset

If Grid.Rows >= 2 Then
    If Grid.TextMatrix(Grid.Row, 2) = "" Then Exit Sub
    
    sSQL = "SELECT * FROM produtos WHERE (codigo = " & Grid.TextMatrix(Grid.Row, 2) & ");"
    Set r = dbData.OpenRecordset(sSQL)
    
    txtInfCusto.Text = ""
    txtInfVenda.Text = ""
    txtInfMargem.Text = ""
    txtInfDesc.Text = ""
    txtInfQuant.Text = ""
    
    If Not r.EOF Then
        txtInfDesc.Text = ValidateNull(r("descricao"))
        txtInfQuant.Text = ValidateNull(r("quant_estoque"))
    End If
    
    sSQL = "SELECT TOP 1 * FROM Produtos_Precos WHERE (COD_PRODUTO = " & Grid.TextMatrix(Grid.Row, 2) & ") order by CODIGO desc;"
    Set r = dbData.OpenRecordset(sSQL)
    
    If Not r.EOF Then
        txtInfCusto.Text = Format$(r("CUSTO"), ocMONEY)
        txtInfVenda.Text = Format$(r("VALOR_VV"), ocMONEY)
        txtInfMargem.Text = FormatNumber(r("MARGEM_VV"), 2) & "%"
    End If
    
    If r.State <> 0 Then r.Close
    Set r = Nothing
Else
    Exit Sub
End If
   
'erro:
'   ShowMsg "Não existe nenhum produto para ser excluido!", vbExclamation
'   Exit Sub
End Sub

Private Sub cmdMaqOK_Click()
StatusBar1.Panels(3).Text = cboMaquina.Text
HabilitaObjetosVenda False
frmMaquina.Visible = False
txtCodBarra.SetFocus
End Sub

Private Sub cmdMinimizar_Click()
'CloseWindow (hwnd)
Me.WindowState = 1
End Sub



Private Sub cmdNaoCadastrar_Click()
frmProdutoNaoCadastrado.Visible = False
txtCodBarra.Enabled = True
txtQuant.Enabled = True
txtQuant.Text = ""
txtCodBarra.Text = ""
txtCodBarra.SetFocus
End Sub

Private Sub cmdOKProdAvulso_Click()
frmProdutoAvulso.Visible = False
txtCodBarra.Enabled = True
txtQuant.Enabled = True
txtCodBarra.Text = "00001"
txtCodBarra.SetFocus
SendKey ocKEYENTER
End Sub

Private Sub cmdOrcamento_Click()
HabilitaObjetosVenda True
vBotaoOrcAtivo = True
Form_Load
End Sub

Private Sub cmdOrçamento_Click()
If lblEstornar.Caption = "REIMPRESSÃO" Then Exit Sub
If txtTotalGeral.Text = "" Or txtTotalGeral.Text = "0,00" Then Exit Sub

If tipoEmpresa = 4 Then
    cboTipoPgto.Text = "CONSIGNADO"
Else
    cboTipoPgto.Text = "ORÇAMENTO"
End If

frmVendaFechamento.Visible = True
LimparObjetos_Prazo
txtSubtotal.Text = txtTotalGeral.Text
txtAcresc.Text = FormatNumber(0, 2)
txtFrete.Text = FormatNumber(0, 2)
HabilitaObjetosVenda True

If vTipoEdicao <> "EDITAR" Then
    'frmVendaFechamento.Visible = True
    'LimparObjetos_Prazo
    'txtSubTotal.Text = txtTotalGeral.Text
    optDescPorc.Value = True
    txtAcresc.Text = FormatNumber(0, 2)
    txtFrete.Text = FormatNumber(0, 2)
    txtDesc.Text = FormatNumber(0, 2)
    cboFormaPgto.Text = "1 - DINHEIRO"
    cboQuantForma.Text = "1 - FORMA"
    cboFormaPgtoEntrada.Enabled = False

    mskInicio.Text = Format(Date, "dd/mm/yy")
    mskTermino.Text = Format(Date, "dd/mm/yy")
    'optDescPorc.Value = True
    'cboCliente.Text = ""
    If tipoEmpresa = 4 Then
        txtCodCliente.Text = ""
    Else
        BuscarClienteConsumidor
    End If
    If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
    If varLoginFunc = "2" Then txtFuncAP.Text = ""
    If varLoginFunc = "2" Then txtCodFuncAP.SetFocus Else txtRecebido.SetFocus
    Calcular_Desconto
Else
    sSQL = "SELECT * FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)
            
    If Not r.EOF Then
        If r("TIPO_PEDIDO") = "ORÇAMENTO" Then
            mskInicio.Text = Format(Date, "dd/mm/yy")
            mskTermino.Text = Format(Date, "dd/mm/yy")
            txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
        Else
            txtDataCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
            mskInicio.Text = Format(r("data_compra"), "dd/mm/yy")
            mskTermino.Text = Format(r("data_compra"), "dd/mm/yy")
        End If
        
        varTipoPgto = ValidateNull(r("pagamento"))
        varTipoCartao = ValidateNull(r("TIPO_CARTAO"))
        
        If r("TIPO_DESC") = "P" Then
            optDescPorc.Value = True
        Else
            optDescRS.Value = True
        End If
        
        txtDesc.Text = FormatNumber(r("VALOR_DESC"), 2)
        If r("TIPO_ACRESCIMO") = "R" Then
            optAscrescRS.Value = True
        Else
            optAscrescPorc.Value = True
        End If
        txtAcresc.Text = FormatNumber(ValidateNull(r("VALOR_ACRESCIMO")), 2)
        txtFrete.Text = FormatNumber(ValidateNull(r("ValorFreteReal")), 2)
        
        txtCodFuncAP.Text = ValidateNull(r("cod_funcionario"))
        txtCodCliente.Text = ValidateNull(r("COD_CLIENTE"))
         
        cboFormaPgto.Text = "1 - DINHEIRO"
        cboQuantForma.Text = "1 - FORMA"
        
        'txtRecebido.SetFocus
        Calcular_Desconto
        'Calcular_Parcelas
        'Calcular_Prazo
    End If
End If

cmdFinalizarAvista.Enabled = False
cmdFinalizarPrazo.Enabled = False
cmdOrçamento.Enabled = False
cmdCancelarPedido.Enabled = False
cmdRemover.Enabled = False
cmdAvancado.Enabled = False
cmdInfProduto.Enabled = False
Grid.Enabled = False
txtCodBarra.Enabled = False
txtValor.Enabled = False
txtQuant.Enabled = False
txtTotal.Enabled = False
End Sub

Private Sub cmdRemover_Click()
On Error GoTo erro

If Grid.Rows > 1 Then
   If Grid.TextMatrix(Grid.Row, 1) = "" Then GoSub erro
   If ShowMsg("Deseja remover o produto: " & Grid.TextMatrix(Grid.Row, 3) & " ?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub
   
   dbData.Execute "DELETE FROM pedidos_itens WHERE (codigo = " & Grid.TextMatrix(Grid.Row, 1) & ") AND (cod_produto = " & Grid.TextMatrix(Grid.Row, 2) & ");"
   
   MostrarGrid_Produtos
   'Calcular_Valor_Geral
   Calcular_Troco
   If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
   Exit Sub
Else
    Exit Sub
End If
   
erro:
   ShowMsg "Não existe nenhum produto para ser excluido!", vbExclamation
   Exit Sub
End Sub

Private Function EA(ByVal s As String) As String
    EA = Replace(s, "'", "''")
End Function

Private Sub cmdSenha_Click()
Dim sSQL As String
Dim r As ADODB.Recordset

If txtSenha.Text = "" Then ShowMsg "ACESSO NEGADO!" & vbCrLf & "Senha obrigatória", vbInformation: Exit Sub

'If Liberar = True Then
   'chkLiberarVenda.Enabled = True
   'chkLiberarVenda.Value = Checked
'   txtSenha.Text = ""
'Else

    Set oCfg = sysConfig("TIPOLOGIN")
    
    If oCfg.Value = "NOME" Then
        If txtCodUsuario.Text = "" Then ShowMsg "ACESSO NEGADO!" & vbCrLf & "Usuário obrigatório", vbInformation: Exit Sub
        sSQL = "SELECT codigo, password, nivel, login FROM Usuario WHERE (password = '" & EA(txtSenha.Text) & "') AND (codigo = " & Val(txtCodUsuario.Text) & ");"
    Else
        sSQL = "SELECT codigo, password, nivel, cpf FROM Usuario WHERE (password = '" & EA(txtSenha.Text) & "') AND (cpf = '" & mskCPF.Text & "');"
    End If
    
   Set r = dbData.OpenRecordset(sSQL)
   
    If Not r.EOF Then
        LimparGrid_Pedido
        If varNomeBotao = "Pedidos" Then
            'Load Estonar
            Estonar.PegarCodUsuario (r("codigo"))
            cboUsuario.Text = ""
            txtCodUsuario.Text = ""
            txtSenha.Text = ""
            Estonar.Hide
                Estonar.lblCodUser1.Visible = True
                Estonar.lblCodUser2.Visible = True
                Estonar.lblUser1.Visible = True
                Estonar.lblUser2.Visible = True
                Estonar.lblCodUser2.Caption = Format(r("codigo"))
                Estonar.lblUser2.Caption = r("login")
            vCodFunc = Format(r("codigo"))
            'vCodUsuario = vCodFunc
            Estonar.Show 1
        ElseIf varNomeBotao = "Financeiro" Then
            'vChamouCaixa = "PDV"
            'Me.Hide
            vCodFunc = Format(r("codigo"))
            'Principal_Caixa.Show 1
            vChamouCaixa = "PDV"
            Me.Hide
            Principal_Caixa.Show 1
        ElseIf varNomeBotao = "NFCe" Then
            NFCe_Consultar.Show 1
        ElseIf varNomeBotao = "Cliente" Then
            Clientes_Cadastro.Show 1
        ElseIf varNomeBotao = "Produtos" Then
            Produtos_Cadastro.Show 1
        ''ElseIf varNomeBotao = "ClienteDebito" Then
        ''    varLiberarVendaDevedor = True
        End If
      
      txtSenha.Text = ""
      frmSenha.Visible = False
      frmAvancado.Visible = False
      HabilitaObjetosVenda False
   Else
      ShowMsg "ACESSO NEGADO!" & vbCrLf & "Você não tem nivel de acesso a esse recurso", vbInformation
      txtSenha.Text = ""
      frmSenha.Visible = False
      frmAvancado.Visible = False
      HabilitaObjetosVenda False
      If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
      ''varLiberarVendaDevedor = False
  End If
'End If
End Sub

Private Sub cmdUsarCadastrado_Click()
frmProdutoNaoCadastrado.Visible = False
frmProdutoAvulso.Visible = True
txtCodBarra.Enabled = True
txtQuant.Enabled = True
txtValorProdAvulso.SetFocus
End Sub

Private Sub cmdVP_Click()
TipoValorVenda = "VP"
frmTipoVenda.Visible = False
'verificar se o pedido está livre
Dim var_NroPedido As Long
var_NroPedido = ExistePedidoLivre

Dim bTrans As Boolean
On Error GoTo ErrHandlerNovoPedido

'Nenhum pedido livre
If var_NroPedido = -1 Then
   dbData.Execute "BEGIN TRANSACTION"
   bTrans = True
   txtCodPedido = AutoNumeracao_Pedido
   dbData.Execute "INSERT INTO pedidos (cod_pedido, data_compra, status_pedido, caixa, codcaixa, maquina, reaberto, cancelado, orcamento) VALUES (" & txtCodPedido.Text & ", '" & Format$(Now, "yyyy-dd-MM") & "', 0, '" & var_Caixa & "', " & varCodCaixa & ", '" & var_Maquina & "', 0, 0, 0);"
   dbData.Execute "COMMIT TRANSACTION"
   bTrans = False
Else
   txtCodPedido = var_NroPedido
End If

HabilitaObjetosVenda False
txtCodBarra.SetFocus
Exit Sub

ErrHandlerNovoPedido:
   If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
   MsgBox "Erro ao criar o novo pedido: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub cmdVV_Click()
TipoValorVenda = "VV"
frmTipoVenda.Visible = False
    'verificar se o pedido está livre
    Dim var_NroPedido As Long
    var_NroPedido = ExistePedidoLivre
    
    Dim bTrans As Boolean
    On Error GoTo ErrHandlerNovoPedido
    
    'Nenhum pedido livre
    If var_NroPedido = -1 Then
       dbData.Execute "BEGIN TRANSACTION"
       bTrans = True
       txtCodPedido = AutoNumeracao_Pedido
       dbData.Execute "INSERT INTO pedidos (cod_pedido, data_compra, status_pedido, caixa, codcaixa, maquina, reaberto, cancelado, orcamento) VALUES (" & txtCodPedido.Text & ", '" & Format$(Now, "yyyy-dd-MM") & "', 0, '" & var_Caixa & "', " & varCodCaixa & ", '" & var_Maquina & "', 0, 0, 0);"
       dbData.Execute "COMMIT TRANSACTION"
       bTrans = False
    Else
       txtCodPedido = var_NroPedido
    End If

HabilitaObjetosVenda False
txtCodBarra.SetFocus
Exit Sub

ErrHandlerNovoPedido:
   If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
   MsgBox "Erro ao criar o novo pedido: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub Command1_Click()
'HabilitaObjetosVenda False
'LimparObjetos_Prazo
'frmVendaFechamento.Visible = False
'txtTotalGeral.Text = Format(txtSubTotal.Text, ocMONEY)
'Calcular_Valor_Geral
cmdCancelar_Click
End Sub


Private Sub Form_Activate()
If frmProdutoNaoCadastrado.Visible = False And frmVendaFechamento.Visible = False And frmTipoVenda.Visible = False And frmAvancado.Visible = False Then
    If txtCodBarra.Enabled = False Then
        HabilitaObjetosVenda False
    End If
End If

If vPedirPeso = False Then
    If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
End If

If txtCodPedido.Text = "" Then
    If varTipoValorVenda = 2 Then
      If CAIXA_FECHADO = False Then frmTipoVenda.Visible = True
      HabilitaObjetosVenda True
    End If
End If

Verificar_Caixa
Verificar_NFCe
End Sub
Private Sub Calcular_Prazo()
If cboPrazo.Text = "" Then Exit Sub
Dim vDataInicialCerta As Date

If txtDataCompra.Text = "" Then txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
If mskInicio.Text = "" Then mskInicio.Text = Format(txtDataCompra, "dd/mm/yy")

If vDataFlexivel = True Then
    vDataInicialCerta = Format(mskInicio.Text, "dd/mm/yy")
Else
    vDataInicialCerta = Format(txtDataCompra.Text, "dd/mm/yy")
End If

If cboPrazo.Text = "30" Then
    If txtEntrada.Text = "0,00" Or txtEntrada.Text = "" Then
        If vDataFlexivel = False Then
            mskInicio.Text = Format(DateAdd("m", Val(1), vDataInicialCerta), "dd/mm/yy")
        Else
            mskInicio.Text = Format(vDataInicialCerta, "dd/mm/yy")
        End If
        
        mskTermino.Text = Format(DateAdd("m", Val(cboQuantParc.Text) - 1, mskInicio.Text), "dd/mm/yy")
    Else
            mskInicio.Text = Format(vDataInicialCerta, "dd/mm/yy")
            If vDataFlexivel = False Then
                mskTermino.Text = Format(DateAdd("m", Val(cboQuantParc.Text), mskInicio.Text), "dd/mm/yy")
            Else
                mskTermino.Text = Format(DateAdd("m", Val(cboQuantParc.Text) - 1, mskInicio.Text), "dd/mm/yy")
            End If
    End If
Else
    If txtEntrada.Text = "0,00" Or txtEntrada.Text = "" Then
       mskInicio.Text = Format(DateAdd("d", Val(cboPrazo.Text), txtDataCompra), "dd/mm/yy")
       If cboQuantParc.Text = "1" Then
            mskTermino.Mask = ""
            mskTermino.Text = ""
        Else
            'mskTermino.Text = Format(DateAdd("d", Val(cboPrazo.Text) - 1, mskInicio.Text), "dd/mm/yy")
            mskTermino.Text = Format(DateAdd("d", Val(cboPrazo.Text), mskInicio.Text), "dd/mm/yy")
        End If
    Else
       mskInicio.Text = Format(txtDataCompra, "dd/mm/yy")
       Dim vDataFim As Date
       'vDataFim = Format(DateAdd("d", Val(cboPrazo.Text) - 1, mskInicio.Text), "dd/mm/yy")
       vDataFim = Format(DateAdd("d", Val(cboPrazo.Text), mskInicio.Text), "dd/mm/yy")
       mskTermino.Text = Format(DateAdd("m", Val(cboQuantParc.Text), vDataFim), "dd/mm/yy")
    End If
End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
'com o fechamento da venda aberto, F8 a F12 escolhem a forma de pagamento (F10/F12 so finalizam a venda fora do fechamento)
If frmVendaFechamento.Visible Then
    If FormaRapidaTecla(KeyCode) Then KeyCode = 0: Exit Sub
End If
If KeyCode = vbKeyF10 Then
   cmdFinalizaravista_Click
ElseIf KeyCode = vbKeyF12 Then
   cmdFinalizarPrazo_Click
ElseIf KeyCode = vbKeyF5 Then
    Parcelas_Consulta.Show
ElseIf KeyCode = vbKeyF6 Then
    If txtCodCliente <> "1" And txtCodCliente.Text <> "" Then
    If vCashbackAV = "SIM" Or vCashbackAP = "SIM" Then
        If frmCashBack.Visible = False Then
            dbData.Execute "UPDATE Pedidos_Cashback SET INVALIDO = 1 WHERE (COD_CLIENTE = " & txtCodCliente.Text & ") and ABATIDO = 0 and INVALIDO = 0 and VALIDADE < CONVERT(DATETIME, CONVERT(date, GETDATE()));"

            frmCashBack.Visible = True
            frmCashBack.ZOrder 0
            lstCashBack.Visible = True
            Dim ListaCash As ListItem
            lstCashBack.FullRowSelect = True
            lstCashBack.LabelEdit = lvwManual
            lstCashBack.View = lvwReport
            lstCashBack.HideSelection = False
            lstCashBack.ListItems.Clear
            
            lstCashBack.ColumnHeaders.Clear
            lstCashBack.ColumnHeaders.Add , , "", 400
            lstCashBack.ColumnHeaders.Add , , "CÓD.VENDA", 1000
            lstCashBack.ColumnHeaders.Add , , "VLR.VENDA", 1000
            lstCashBack.ColumnHeaders.Add , , "CASHBACK", 1000
            lstCashBack.ColumnHeaders.Add , , "VALIDADE", 1200
            cmdMarcarTodos.Caption = "Marcar Todos"
            
            sSQL = "SELECT CODIGO, COD_PEDIDO, VALOR_VENDA, VALOR_CASHBACK, VALIDADE " & _
                    "From Pedidos_Cashback " & _
                    "Where (COD_CLIENTE = " & txtCodCliente.Text & " ) and ABATIDO = 0 and INVALIDO = 0 " & _
                    "ORDER BY VALIDADE;"
            
            Set r = dbData.OpenRecordset(sSQL)
            
            If Not r Is Nothing Then
               Do While Not r.EOF
                  'primeira coluna
                  Set ListaCash = lstCashBack.ListItems.Add(, , "")
                  ListaCash.Tag = ValidateNull(r("CODIGO"))
                  'segunda e terceira coluna, que são sub itens da coluna 1
                    ListaCash.SubItems(1) = ValidateNull(r("COD_PEDIDO"))
                    ListaCash.SubItems(2) = FormatNumber(ValidateNull(r("VALOR_VENDA")), 2)
                    ListaCash.SubItems(3) = FormatNumber(ValidateNull(r("VALOR_CASHBACK")), 2)
                    ListaCash.SubItems(4) = ValidateNull(r("VALIDADE"))
                  r.MoveNext
               Loop
               
               If r.State <> 0 Then r.Close
               Set r = Nothing
            End If
            
            With lstCashBack
                For i = 1 To .ListItems.Count
                    .ListItems(i).ListSubItems(3).Bold = True
                    .ListItems(i).ListSubItems(3).ForeColor = vbRed
                Next i
            End With
        Else
            frmCashBack.Visible = False
        End If
    End If
    End If
ElseIf KeyCode = vbKeyF7 Then
    vCashbackCodigosUsados = ""   'F7 = usar todo o saldo disponivel
    If txtCodCliente <> "1" And txtCodCliente.Text <> "" Then
    If vCashbackAV = "SIM" Or vCashbackAP = "SIM" Then
        If frmVendaFechamento.Visible = False Then
            MsgBox "Inicie a finalização da venda (Venda à Vista ou Venda à Prazo) antes de usar o cashback.", vbExclamation, "Cashback"
            Exit Sub
        End If
        dbData.Execute "UPDATE Pedidos_Cashback SET INVALIDO = 1 WHERE (COD_CLIENTE = " & txtCodCliente.Text & ") and ABATIDO = 0 and INVALIDO = 0 and VALIDADE < CONVERT(DATETIME, CONVERT(date, GETDATE()));"

        sSQL = "SELECT Sum(VALOR_CASHBACK) as vValorSomaCash " & _
                "From Pedidos_Cashback " & _
                "Where (COD_CLIENTE = " & txtCodCliente.Text & " ) and ABATIDO = 0 and INVALIDO = 0 "
        
        Set r = dbData.OpenRecordset(sSQL)
        
        If Not r Is Nothing Then
            Dim dCashSoma As Double, dCashSub As Double
            If IsNull(r("vValorSomaCash")) Then dCashSoma = 0 Else dCashSoma = CDbl(r("vValorSomaCash"))
            dCashSub = Val(Replace(Replace(txtSubtotal.Text, ".", ""), ",", "."))
            If dCashSub > 0 And dCashSoma > dCashSub Then
                MsgBox "Saldo de cashback (" & FormatNumber(dCashSoma, 2) & ") maior que o valor da venda." & vbCrLf & _
                       "Será abatido até o total da venda (" & FormatNumber(dCashSub, 2) & "); o saldo restante será consumido.", vbInformation, "Cashback"
                dCashSoma = dCashSub
            End If
            optDescRS.Value = True
            txtDesc.Text = FormatNumber(dCashSoma, 2)
            Calcular_Desconto   'sem txtDesc_Change: recalcula txtTotalDesc na marra
            If dCashSoma > 0 Then vUsandoCashBack = True Else vUsandoCashBack = False
           If r.State <> 0 Then r.Close
           Set r = Nothing
        Else
            vUsandoCashBack = False
        End If
    End If
    End If
ElseIf KeyCode = vbKeyF1 Then
    If frmProdutoNaoCadastrado.Visible = True Then
        cmdUsarCadastrado_Click
    Else
        Parcelas.Show 1
    End If
ElseIf KeyCode = vbKeyF2 Then
    If frmProdutoNaoCadastrado.Visible = True Then
        cmdCadastarProduto_Click
    Else
        cmdInfProduto_Click
    End If
ElseIf KeyCode = vbKeyF3 Then
    If frmProdutoNaoCadastrado.Visible = True Then
        cmdNaoCadastrar_Click
        txtQuant.Text = ""
    Else
        Grid_DblClick
    End If
ElseIf KeyCode = vbKeyF4 Then
    If vUsarBalanca = "SIM" Then
        If txtCodProduto.Text = "" Then Exit Sub
        If vFabBalanca = "URANO" Then
            Call PegarPesoUrano
        ElseIf vFabBalanca = "TOLEDO" Then
            Call PegarPesoToledo
        ElseIf vFabBalanca = "BALMAK" Then
            Call PegarPesoToledo
        End If
        'txtQuant.Text = " 0,683"
        PesoF4 = True
    End If
ElseIf KeyCode = vbKeyDelete Then
   If frmVendaFechamento.Visible = False Then
      cmdRemover_Click
   End If
ElseIf KeyCode = vbKey1 Then
    If frmTipoVenda.Visible = True Then
        cmdVV_Click
   End If
ElseIf KeyCode = vbKey2 Then
    If frmTipoVenda.Visible = True Then
        cmdVP_Click
    End If
ElseIf KeyCode = vbKey3 Then
    If frmTipoVenda.Visible = True Then
        cmdAV_Click
    End If
ElseIf KeyCode = vbKey4 Then
    If frmTipoVenda.Visible = True Then
        cmdAP_Click
    End If
End If
End Sub

Private Sub Form_Load()
'On Error GoTo Tratar_Erro

If vBotaoOrcAtivo = True Then
    vBotaoOrcamento = True
Else
    vBotaoOrcamento = False
End If

LimparGrid_Pedido

'varTipoValorVenda = 0 'coloquei no dia que criar os caixas multiplos por causa dos erros apos abrir avançado

CAIXA_FECHADO = False

frmTipoVenda.Visible = False
vDataFlexivel = False

varNomeBotao = "" 'variavel usando para saber qual botao acionou a senha

'===========================SETANDO ARQUIVO .INI
'abrindo arquivo .ini
Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"

'Balança
vUsarBalanca = oIni.LerTexto("USAR_BALANCA", "resposta")

'nome da caixa
var_Caixa = oIni.LerTexto("DADOS_CAIXA", "caixa")
StatusBar1.Panels(3).Text = var_Caixa

'nome da Maquina
var_Maquina = oIni.LerTexto("DADOS_MAQUINA", "maquina")
StatusBar1.Panels(4).Text = var_Maquina

'var_ImpTermica = oIni.LerTexto("IMPRESSORA_TERMICA", "impressora")
'var_ImpNormal = oIni.LerTexto("IMPRESSORA_NORMAL", "impressora")
'var_ImpNFCe = oIni.LerTexto("IMPRESSORA_NFCE", "impressora")    'desativei aqui 09/11/22
vConfImprimeNFCeLocal = oIni.LerTexto("IMPRIMIR_NFCE", "resposta")
Set oIni = Nothing

'=========================== TABELA CONFIGURAÇÕES
'mostrar fundo do pdv
Dim sFundo As String
Set oCfg = sysConfig("FUNDO_PDV")
sFundo = oCfg.Value
Set oCfg = Nothing

If existe(sFundo) Then
    If Dir$(sFundo) <> "" Then Set Picture = LoadPicture(sFundo)
    'logomarca impressa do cupom
    Dim sLogo As String
    Set oCfg = sysConfig("LOGO_CUPOM")
    sLogo = oCfg.Value
    Set oCfg = Nothing
    If Dir$(sLogo) <> "" Then Set imLogoCupom.Picture = LoadPicture(sLogo)
End If

'tipo de venda = 1 simples e 2 multiplus preços
Set cCfg = sysConfig("TIPOVALORVENDA")
varTipoValorVenda = cCfg.Value
Set cCfg = Nothing

'============================= VERIFICAR CAIXA
Verificar_Caixa

'If CAIXA_FECHADO = True Then
'    If vBotaoOrcamento = False Then
'        txtCodBarra.Enabled = False
'        txtValor.Enabled = False
'        txtQuant.Enabled = False
'        txtTotal.Enabled = False
'        txtTotalGeral.Enabled = False
'        cmdAlterar.Enabled = False
'        cmdFinalizarAvista.Enabled = False
'        cmdFinalizarPrazo.Enabled = False
'        cmdOrçamento.Enabled = False
'        cmdCancelarPedido.Enabled = False
'        cmdRemover.Enabled = False
'        cmdAvancado.Enabled = False
'        cmdInfProduto.Enabled = False
'        Grid.Enabled = False
'        frmCaixaFechado.Visible = True
'        Exit Sub
'    Else
'        txtCodBarra.Enabled = True
'        txtValor.Enabled = True
'        txtQuant.Enabled = True
'        txtTotal.Enabled = True
'        txtTotalGeral.Enabled = True
'        cmdAlterar.Enabled = True
'        cmdFinalizarAvista.Enabled = False
'        cmdFinalizarPrazo.Enabled = False
'        cmdOrçamento.Enabled = True
'        cmdCancelarPedido.Enabled = True
'        cmdRemover.Enabled = True
'        cmdAvancado.Enabled = False
'        cmdInfProduto.Enabled = False
'        frmCaixaFechado.Visible = False
'        Grid.Enabled = True
'        StatusBar1.Panels(5).Text = Format(0, "0000")
'    End If
'Else
'    If varTipoValorVenda = 2 Then
'        If lblEstornar.Caption <> "ESTORNO" Then
'            txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
'            CriarNovoPedido
'        End If
'    Else
'        HabilitaObjetosVenda False
'   End If
'End If

'===========================SETANDO TABELA CONFIGURAÇÕES
If vUsarBalanca = "SIM" Then
    
    'pegar fabricante da balança
    Set oIni = New ini
    oIni.arquivo = appPathApp & "config.ini"
    vFabBalanca = oIni.LerTexto("FAB_BALANCA", "resposta")

    If vFabBalanca = "URANO" Then
        'abrir a porta serial da balança
        Set cCfg = sysConfig("PDV_BALANCA_PORTA")
        vPortaBalanca = cCfg.Value
        Set cCfg = Nothing
        
        If vPortaBalanca = "COM1" Then abrePortaSerial (1)
        If vPortaBalanca = "COM2" Then abrePortaSerial (2)
        If vPortaBalanca = "COM3" Then abrePortaSerial (3)
        If vPortaBalanca = "COM4" Then abrePortaSerial (4)
        If vPortaBalanca = "COM5" Then abrePortaSerial (5)
        If vPortaBalanca = "COM6" Then abrePortaSerial (6)
        If vPortaBalanca = "COM7" Then abrePortaSerial (7)
        If vPortaBalanca = "COM8" Then abrePortaSerial (8)
        If vPortaBalanca = "COM9" Then abrePortaSerial (9)
    ElseIf vFabBalanca = "TOLEDO" Then
        Call AbreConexao
    ElseIf vFabBalanca = "BALMAK" Then
        Call AbreConexao
    End If
    
    'pegar digito inicial
    Set cCfg = sysConfig("INICIAISBALANCA")
    vDigitoInicial = cCfg.Value
    Set cCfg = Nothing
    
    'pegar a quantidade de digitos
    Set cCfg = sysConfig("QTDEDIGITOSBALANCA")
    vQuantDigitos = cCfg.Value
    Set cCfg = Nothing
End If

Set cCfg = sysConfig("NOME_IMP_NFCE")
var_ImpNFCe = cCfg.Value
Set cCfg = Nothing

'se precisa pedi senha nas opções do menu avançado
Set cCfg = sysConfig("SEGURANCAAVANCADA")
varSegurancaAvancada = cCfg.Value
Set cCfg = Nothing

'usar o limite de compra do cliente
Set cCfg = sysConfig("LIMITARCOMPRA")
vLimitarCompra = cCfg.Value
Set cCfg = Nothing

'Cashback À Vista
Set cCfg = sysConfig("CASHBACKAV")
vCashbackAV = cCfg.Value
Set cCfg = Nothing

If vCashbackAV = "SIM" Then
    Set cCfg = sysConfig("CASHBACKVALORAV")
    vCashbackValorAV = cCfg.Value
    Set cCfg = Nothing
End If

'Cashback À Prazo
Set cCfg = sysConfig("CASHBACKAP")
vCashbackAP = cCfg.Value
Set cCfg = Nothing

If vCashbackAP = "SIM" Then
    Set cCfg = sysConfig("CASHBACKVALORAP")
    vCashbackValorAP = cCfg.Value
    Set cCfg = Nothing
End If

'Cashback validade
Set cCfg = sysConfig("CASHBACKVALIDADE")
vCashbackLimite = cCfg.Value
Set cCfg = Nothing


'se precisa pedi senha nas opções do menu avançado
Set cCfg = sysConfig("DECLARARRECEBEDOR")
vDeclararRecebedor = cCfg.Value
Set cCfg = Nothing

Set oCfg = sysConfig("CONF_FECHAMENTO_AV")
bFechAV = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("COPIAS_AV")
iCopiasAV = CInt(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("ENTREGA_AV")
bEntregaAV = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("IMP_AV")
vImprimirVendaAV = CBool(oCfg.Value)
Set oCfg = Nothing

If vImprimirVendaAV = True Then
    Set oCfg = sysConfig("CONF_IMPRESSAO_AV")
    vConfImprimirVendaAV = CBool(oCfg.Value)
    Set oCfg = Nothing

    Set oCfg = sysConfig("IMPRIMIR_AV")
    vTipoImpressaoVendaAV = CInt(oCfg.Value)
    Set oCfg = Nothing
    
'    If vTipoImpressaoVendaAV = 1 Then
'        varTipoImpressaoAV = Imprimir_Pedido
'    ElseIf vTipoImpressaoVendaAV = 2 Then
'        varTipoImpressaoAV = Imprimir_CupomSerrilha
'    ElseIf vTipoImpressaoVendaAV = 3 Then
'        varTipoImpressaoAV = Imprimir_CupomGuilhotina
'    End If
End If

Set oCfg = sysConfig("CONF_FECHAMENTO_AP")
bFechAP = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("COPIAS_AP")
iCopiasAP = CInt(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("ENTREGA_AP")
bEntregaAP = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("IMP_AP")
vImprimirVendaAP = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("CONF_IMPRESSAO_AP")
vConfImprimirVendaAP = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("IMPRIMIR_AP")
vTipoImpressaoVendaAP = CInt(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("CONF_FECHAMENTO_ORC")
bFechORC = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("COPIAS_ORC")
iCopiasORC = CInt(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("ENTREGA_ORC")
bEntregaORC = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("IMP_ORC")
bImprORC = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("CONF_IMPRESSAO_ORC")
bConfImprORC = CBool(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("IMPRIMIR_ORC")
iImprORC = CInt(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("TIPOIMPRESSAOPARCELAS")
vTipoParcelaImpressao = CInt(oCfg.Value)
Set oCfg = Nothing



If vConfImprimeNFCeLocal = "SIM" Then
    Set oCfg = sysConfig("CONFIMPNFCE")
    vNFCeConfImp = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("IMPRIMINFCE")
    vNFCeImprimir = oCfg.Value
    Set oCfg = Nothing

    Set oCfg = sysConfig("CONFCPFNFCE")
    vNFCeConfCPF = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("CONFPRAZONFCE")
    vNFCeConfPrazo = oCfg.Value
    Set oCfg = Nothing

    Set oCfg = sysConfig("COMBINARIMPNFCE")
    vNFCeCombinarImp = oCfg.Value
    Set oCfg = Nothing
End If


'tipo de empresa
Set cCfg = sysConfig("TIPO_EMPRESA")
tipoEmpresa = cCfg.Value
Set cCfg = Nothing

'se tem acrescimo vendendo no cartão a debito
Set cCfg = sysConfig("ACRESC_DEBITO")
varConfCartaodebito = cCfg.Value
Set cCfg = Nothing

'se tem acrescimo vendendo no cartão a Credito
Set cCfg = sysConfig("ACRESC_CREDITO")
varConfCartaoCredito = cCfg.Value
Set cCfg = Nothing

'Limitar os descontos aos clientes
Set oCfg = sysConfig("LIMITEDESCONTO")
vLimitarDesc = oCfg.Value
Set oCfg = Nothing

If vLimitarDesc = 1 Then
    'ativar a permissão da senha do gerente para liberar um valor de desconto maior
    Set oCfg = sysConfig("LIMITEGERENTE")
    vLiberacaoGerente = oCfg.Value
    Set oCfg = Nothing
    
    'Não aceitar desconto em vendas com cartão de débito
    Set oCfg = sysConfig("DESCCARTAODEDITO")
    vDescCartaoDebito = oCfg.Value
    Set oCfg = Nothing
    
    'Não aceitar desconto em vendas com cartão de crédito
    Set oCfg = sysConfig("DESCCARTAOCREDITO")
    vDescCartaoCredito = oCfg.Value
    Set oCfg = Nothing
    
End If
    
Set oCfg = sysConfig("TIPODESCONTO")
vTipoDesc = oCfg.Value
Set oCfg = Nothing
    
If vTipoDesc = "1" Then
    Set oCfg = sysConfig("DESC_AV")
    vValorDescFixoAV = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_AP")
    vValorDescFixoAP = oCfg.Value
    Set oCfg = Nothing
ElseIf vTipoDesc = "2" Then
    Set oCfg = sysConfig("DESC_AV")
    vValorDescFixoAV = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_AP")
    vValorDescFixoAP = oCfg.Value
    Set oCfg = Nothing
ElseIf vTipoDesc = "3" Then
    Set oCfg = sysConfig("DESC_MARGEM_AV1")
    vMargemDescGradual1 = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_MARGEM_AV2")
    vMargemDescGradual2 = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_MARGEM_AV3")
    vMargemDescGradual3 = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_AV1")
    vValorDescGradualAV1 = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_AV2")
    vValorDescGradualAV2 = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_AV3")
    vValorDescGradualAV3 = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_AP1")
    vValorDescGradualAP1 = oCfg.Value
    Set oCfg = Nothing
    
    Set oCfg = sysConfig("DESC_AP2")
    vValorDescGradualAP2 = oCfg.Value
    Set oCfg = Nothing

    Set oCfg = sysConfig("DESC_AP3")
    vValorDescGradualAP3 = oCfg.Value
    Set oCfg = Nothing
End If

Set oCfg = sysConfig("IDENT_PDV") 'tipo de login - ver se precisa se indentificar ao abrir o PDV
varLoginFunc = CInt(oCfg.Value)
Set oCfg = Nothing

Set oCfg = sysConfig("INICIAISETIQUETAS")
varTipoEtiqueta = oCfg.Value
Set oCfg = Nothing

Set oCfg = sysConfig("TIPOLOGIN")
varTipoLogin = oCfg.Value
Set oCfg = Nothing

'Não vender produtos zerados
Set oCfg = sysConfig("ESTOQUE_NEGATIVO")
bEstNeg = CBool(oCfg.Value)
Set oCfg = Nothing
  
If StatusBar1.Panels(2).Text = "" Then
   If varLoginFunc = 1 Then
      PDV.Hide
      PDV_Senha.Show vbModal
   Else
      If Not VerificarBloqueioPDV() Then
         End
      End If
      PDV.Show
   End If
End If

vLoginConcluido = True   'a partir daqui o aviso de caixa antigo pode aparecer (Form_Activate -> Verificar_Caixa)

VerificarCertificadoPDV

If Not EhServidorLocal() Then RegistrarTarefaExportarXMLTerminal

'pegar a data de venda correta do pedido
If lblEstornar.Caption <> "ESTORNO" Then
    txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
    LimparGrid_Pedido
    If varTipoValorVenda = 1 Then     'aqui
        CriarNovoPedido
    Else                               'aqui
        frmTipoVenda.Visible = True    'aqui
    End If                             'aqui
ElseIf lblEstornar.Caption = "ESTORNO" Then
    frmTipoVenda.Visible = False
End If

'IDENTIFICAR A caixa, saber que caixa vendeu
Set oCfg = sysConfig("IDENT_MAQ")
bIdentMaq = CBool(oCfg.Value)
Set oCfg = Nothing

If bIdentMaq Then
   If StatusBar1.Panels(3).Text = "" Then
        HabilitaObjetosVenda True
        frmMaquina.Visible = True
        'cboMaquina.SetFocus
        Exit Sub
   End If
End If

'IDENTIFICAR O VENDEDOR... limpar campo funcionario
'If sIdentPDV <> "" Then
'   If sIdentPDV = "2" Then
'      If lblEstornar.Caption <> "ESTORNO" Then
'         txtCodFuncAP.Text = ""
'         txtFuncAP.Text = ""
         'txtCodFuncAV.SetFocus
'      Else
'         txtRecebido.SetFocus   'VER DEPOIS
'      End If
'   Else
'      txtRecebido.SetFocus
'   End If
'End If

'variados - configurações de layout
lblInfoBusca.FontName = "Arial"
lblInfoBusca.FontSize = 10
lblInfoBusca.FontBold = True

lblInfoDebito.FontName = "Arial"
lblInfoDebito.FontSize = 10
lblInfoDebito.FontBold = True
lblInfoDebito.ForeColor = RGB(225, 0, 0)

frmAvancado.Visible = False
frmSenha.Visible = False
frmProdutoNaoCadastrado.Visible = False
frmProdutoAvulso.Visible = False
PesoF4 = False
vUsandoCashBack = False
frmCashBack.Visible = False
vCashbackCodigosUsados = ""

If tipoEmpresa = 4 Then
    cmdOrçamento.Caption = "Consignado"
    'VerificarConsignado
Else
    cmdOrçamento.Caption = "Orçamento"
End If


'Liberar = False

'Tratar_Erro:
'   If Err.Number = 53 Then
'      MsgBox "Logomarca Inexistente!", vbInformation, "Aviso do Sistema"
'      Exit Sub
'   End If
Verificar_NFCe
'vFim = Format(Now, "HH:MM:SS")
'vTempo = vInicio - vFim
'MsgBox vTempo

Randomize Timer   'ver depois, peguei do form de pegar peso da balança

If TemConexaoInternet() Then
    dbData.Execute "UPDATE Empresa SET NFCeOffline = 0"   'evita flag de contingência travada de sessao anterior quando a internet ja esta ok no load
End If

AtualizarLabelConexaoInternet   'estado inicial do lblConexaoInternet, sem esperar o primeiro tick do TimerInternet

AplicarAliquotasReforma   'aplica as aliquotas CBS/IBS vigentes hoje (virada de vigencia, mesmo sem emitir nota)
'as aliquotas CBS/IBS da nuvem sao baixadas so pelo Online Commerce do servidor (ficam no banco); o PDV so aplica as vigentes
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT * " & _
       "FROM caixa_dia " & _
       "WHERE (caixa = '" & StatusBar1.Panels(3).Text & "') and codcaixa = " & StatusBar1.Panels(5).Text & " and caixa_dia.status = 0;"
Set r = dbData.OpenRecordset(sSQL)

If r.RecordCount <> 0 Then
    MsgBox "Seu Caixa ainda encontra-se aberto!", vbInformation, "Aviso do Sistema"
End If



'If txtCodPedido.Text = "" Then Exit Sub

'If lblEstornar.Caption <> "ESTORNO" Or lblEstornar.Caption <> "REIMPRESSÃO" Then
'   If txtTotalGeral <> "" And CCur(Val(txtTotalGeral)) <> 0 Then
      'Solicita confirmação do usuário
'      If ShowMsg("Existe uma compra em aberto. Deseja sair e cancelar a compra?", vbQuestion + vbYesNo + vbDefaultButton2) = vbNo Then
'         Cancel = 1
'         Exit Sub
'      End If
      
      'Apaga os itens se houver
'      If Grid.Rows > 1 Then
'         dbData.Execute "DELETE FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ");"
'      End If
      
      'Apaga o pedido atual
'      dbData.Execute "DELETE FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
'   End If
'End If

'Set moCombo = Nothing

'tirar o sistema da memoria
'fechaPortaSerial
KillProcess "PDV" ''DESATIVEI 22/06/2024
''ExitProcess 1
End Sub

Private Sub Grid_DblClick()
If Grid.Rows >= 2 Then
    'item vendido por caixa fechada: a quantidade e a da caixa e nao pode ser alterada (remova o item e leia de novo)
    If TemColVendaCaixa() Then
        If InStr(CodigosLinhasCaixa(), "," & Grid.TextMatrix(Grid.Row, 1) & ",") > 0 Then
            ShowMsg "Este item foi vendido por caixa fechada: a quantidade nao pode ser alterada." & vbCrLf & "Para mudar, remova o item (Delete) e leia o codigo novamente.", vbInformation
            Exit Sub
        End If
    End If
    cmdAlterar.Enabled = True
    txtCodItem.Text = ""
    txtCodItem.Text = (Grid.TextMatrix(Grid.Row, 1))
    txtCodProduto.Text = ""
    txtCodProduto.Text = (Grid.TextMatrix(Grid.Row, 2))
Else
    Exit Sub
End If
End Sub

Private Sub Label8_Click()
frmProduto.Visible = False
End Sub

Private Sub lblEstornar_Change()
If lblEstornar.Caption = "ESTORNO" Then
    If vTipoEdicao = "EDITAR" Then
        cmdOrçamento.Enabled = True
        cmdFinalizarPrazo.Enabled = False
        cmdFinalizarAvista.Enabled = False
    Else
        cmdOrçamento.Enabled = False
        cmdFinalizarPrazo.Enabled = True
        cmdFinalizarAvista.Enabled = True
    End If
Else
    cmdOrçamento.Enabled = True
End If
End Sub

Private Sub lstBusca_ItemClick(ByVal item As MSComctlLib.ListItem)
If item Is Nothing Then Exit Sub
item.Selected = True
item.EnsureVisible
End Sub

Private Sub lstBusca_KeyPress(KeyAscii As Integer)
txtCodProduto.Text = lstBusca.SelectedItem
txtCodBarra.Text = Format(lstBusca.SelectedItem.ListSubItems.item(1).Text, "0000")
lblDesc.Caption = lstBusca.SelectedItem.ListSubItems.item(2).Text
lstBusca.Visible = False
txtCodBarra_Validate False
End Sub

Private Sub lstBusca_KeyUp(KeyCode As Integer, Shift As Integer)
   'If KeyCode = 13 Then
   '   txtCodProduto.Text = lstBusca.SelectedItem
   '   txtCodBarra.Text = lstBusca.SelectedItem.ListSubItems.Item(1).Text
   '   lblDesc.Caption = lstBusca.SelectedItem.ListSubItems.Item(2).Text
      'If txtCodBarra.Text <> "" Then txtCodBarra_Change
   'End If
End Sub

Private Sub mskCPF_GotFocus()
mskCPF.SelStart = 0
mskCPF.SelLength = Len(mskCPF.Text)
End Sub



Private Sub mskInicio_LostFocus()
If cboPrazo.Text = "" Then Exit Sub

If txtEntrada.Text = "0,00" Or txtEntrada.Text = "" Or Not IsDate(mskInicio) = True Then
   mskTermino.Text = Format(DateAdd("m", Val(cboQuantParc.Text) - 1, mskInicio.Text), "dd/mm/yy")
Else
   mskTermino.Text = Format(DateAdd("m", Val(cboQuantParc.Text), mskInicio.Text), "dd/mm/yy")
End If
End Sub

Private Sub mskInicio_GotFocus()
Calcular_Prazo
SelectControl mskInicio
End Sub

Private Sub mskInicio_KeyPress(KeyAscii As Integer)
If Not IsDate(mskInicio.Text) Then Exit Sub
mskInicio.Mask = "##/##/##"
End Sub

Private Sub mskTermino_Change()
   If Not IsDate(mskTermino.Text) Then Exit Sub
   mskTermino.Mask = "##/##/##"
End Sub

Private Sub mskTermino_GotFocus()
SelectControl mskTermino
End Sub

Private Sub optAscrescPorc_Click()
Calcular_Desconto
If txtAcresc.Enabled = True Then txtAcresc.SetFocus
End Sub

Private Sub optAscrescRS_Click()
Calcular_Desconto
txtAcresc.SetFocus
End Sub

Private Sub optDescPorc_Click()
Calcular_Desconto
If lblEstornar.Caption <> "REIMPRESSÃO" Then
    If frmVendaFechamento.Visible = True Then txtDesc.SetFocus
End If
End Sub

Private Sub optDescRS_Click()
Calcular_Desconto
If txtDesc.Enabled = True Then txtDesc.SetFocus
End Sub

Private Sub StatusBar1_PanelDblClick(ByVal Panel As MSComctlLib.Panel)
   Select Case Panel.Index
      Case 1
         Exit Sub
      Case 3
         frmMaquina.Visible = True
         cboMaquina.SetFocus
   End Select
End Sub






Private Sub Timer2_Timer()
Verificar_Caixa
If Not dbData.FalhouPorConexao Then
    Timer2.Enabled = False
    MostrarGrid_Produtos   'restaura o grid com o estado real assim que a conexao volta
End If
End Sub

Private Sub TimerInternet_Timer()
Dim vTinhaInternet As Boolean

'primeiro tick (abertura do PDV, inclusive durante o Form_Load): so registra o estado da internet. NFC-e pendente
'nao e reenviada no login - so quando a internet cai e volta com o PDV aberto.
If StatusBar1.Panels(7).Text <> "CONECTADO" And StatusBar1.Panels(7).Text <> "DESCONECTADO" Then
    AtualizarLabelConexaoInternet
    Exit Sub
End If

vTinhaInternet = (StatusBar1.Panels(7).Text = "CONECTADO")

AtualizarLabelConexaoInternet

If StatusBar1.Panels(7).Text = "DESCONECTADO" And vTinhaInternet Then
    dbData.Execute "UPDATE Empresa SET NFCeOffline = 1"   'internet acabou de cair - liga o modo offline pra valer no banco
End If

If StatusBar1.Panels(7).Text = "CONECTADO" And Not vTinhaInternet Then
    vAguardandoEnvioNFCeAuto = True
End If

If vAguardandoEnvioNFCeAuto And StatusBar1.Panels(7).Text = "CONECTADO" Then
    If Not VendaEmAndamentoComProdutos() Then
        vAguardandoEnvioNFCeAuto = False
        EnviarNFCePendentesAutomatico
    End If
End If
End Sub


Private Sub tmrDebito_Timer()
   FlashColor
End Sub

Private Sub txtAcresc_GotFocus()
   SelectControl txtAcresc
End Sub

Private Sub txtAcresc_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
   
If KeyAscii = 13 Then
'      txtDescDinheiro.Visible = True
'      txtDescDinheiro.Text = ""
      txtRecebido.SetFocus
End If
End Sub

Private Sub txtAcresc_LostFocus()
On Error GoTo erro
   
If txtAcresc.Text = "" Or txtSubtotal.Text = "" Then
   txtAcresc.Text = FormatNumber(0, 2)
   SelectControl txtAcresc
   Exit Sub
End If

Calcular_Desconto
txtAcresc.Text = FormatNumber(txtAcresc.Text, 2)
Exit Sub
   
erro:
   MsgBox "O valor digitado é inválido!", vbExclamation, "Aviso do Sistema"
   txtAcresc.Text = 0
End Sub

Private Sub txtFrete_GotFocus()
   SelectControl txtFrete
End Sub

Private Sub txtFrete_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)

If KeyAscii = 13 Then
      txtRecebido.SetFocus
End If
End Sub

Private Sub txtFrete_LostFocus()
On Error GoTo erro

If txtFrete.Text = "" Or txtSubtotal.Text = "" Then
   txtFrete.Text = FormatNumber(0, 2)
   SelectControl txtFrete
   Exit Sub
End If

Calcular_Desconto
txtFrete.Text = FormatNumber(txtFrete.Text, 2)
Exit Sub

erro:
   MsgBox "O valor digitado é inválido!", vbExclamation, "Aviso do Sistema"
   txtFrete.Text = 0
End Sub

Public Function VerificaValor(vTecla As Integer) As Integer
   ' Função para permitir apenas a digitação de valores
   Select Case vTecla
      Case 8, 44, 48 To 57
         VerificaValor = vTecla
      Case 46
         VerificaValor = 44
      Case Else
         VerificaValor = 0
   End Select
End Function

Private Sub txtAcrescDinheiro_GotFocus()
SelectControl txtAcrescDinheiro
End Sub


Private Sub txtAcrescDinheiro_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
If KeyAscii = 13 Then
    txtAcrescDinheiro_LostFocus
End If
End Sub


Private Sub txtAcrescDinheiro_LostFocus()
Dim ValueTotal As Double
Dim ValueDiscount As Double
Dim Percent As Double

ValueTotal = txtSubtotal.Text

If txtAcrescDinheiro.Text = "" Then
    ValueDiscount = 0
Else
    ValueDiscount = txtAcrescDinheiro.Text
End If

Percent = (ValueDiscount / ValueTotal) * 100
txtAcresc.Text = FormatNumber(Percent, 2)
txtAcrescDinheiro.Visible = False
txtAcresc_LostFocus
If frmVendaFechamento.Visible = True Then txtRecebido.SetFocus
End Sub

Private Sub txtCodBarra_GotFocus()
If txtCodProduto.Text = "" Then
    txtTotal.Text = Format(0, ocMONEY)
    txtQuant.Text = "0"
    txtValor.Text = Format(0, ocMONEY)
End If
End Sub

Private Sub txtCodBarra_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then lstBusca.Visible = False
End Sub


Private Sub txtCodBarra_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      SendKey ocKEYTAB
End If
End Sub

Private Sub txtCodBarra_Validate(Cancel As Boolean)
Dim sSQL As String
Dim r As ADODB.Recordset

If txtCodPedido.Text = "" Then Exit Sub

lstBusca.Visible = False
mVendaCaixa = False: mFatorCaixa = 1

Dim varSeVendeNegativo As String
If bEstNeg = False Then
    varSeVendeNegativo = " AND (produtos.quant_estoque > 0)"
Else
    varSeVendeNegativo = " "
End If

ValidarBusca:
If txtCodBarra.Text <> "" And IsNumeric(txtCodBarra.Text) = True Then          'código de barra
    
    If Left(txtCodBarra.Text, 1) = "2" And Len(txtCodBarra.Text) = 13 Then      'código de barra de peso ou inicia com 2
    
        sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, " & _
            "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda " & _
            "FROM produtos WHERE produtos.cod_barra = '" & txtCodBarra.Text & "'  " & varSeVendeNegativo & " " & _
            "ORDER BY produtos.codigo;"
        Set r = dbData.OpenRecordset(sSQL)
    
        If Not r.BOF Then
            txtCodProduto.Text = r("vCodProduto")
            'txtUnidMed.Text = r("vUnid")
            varCodBarra = txtCodBarra.Text
        Else
            'codigo da balança===========
            If varTipoEtiqueta = "5" Then
                varCodBarra = Format(Mid(txtCodBarra, 2, 5), "00000")
                'varPeso = Mid(txtCodBarra, 9, 12)
            ElseIf varTipoEtiqueta = "4" Then
                varCodBarra = Format(Mid(txtCodBarra, 2, 4), "00000")
                'varPeso = Mid(txtCodBarra, 8, 5)
            ElseIf varTipoEtiqueta = "7" Then
                varCodBarra = Format(Mid(txtCodBarra, 4, 4), "00000")
                'varPeso = Mid(txtCodBarra, 8, 5)
            ElseIf varTipoEtiqueta = "2" Then
                varCodBarra = Format(Mid(txtCodBarra, 2, 4), "00000")
            End If
            '================================

            
            sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, " & _
                "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda " & _
                "FROM produtos WHERE produtos.cod_barra = '" & varCodBarra & "' AND (produtos.ativo = 1) " & varSeVendeNegativo & " " & _
                "ORDER BY produtos.codigo;"
                
            Set r = dbData.OpenRecordset(sSQL)
    
            If dbData.FalhouPorConexao Then
                Verificar_Caixa   'aplica na hora o bloqueio da queda de conexao
                Exit Sub
            End If
    
            If Not r.BOF Then
                txtCodProduto.Text = r("vCodProduto")
                'txtUnidMed.Text = r("vUnid")
            Else
                frmProdutoNaoCadastrado.Visible = True
                
                For i = 1 To 3  'aviso sonoro
                    Beep
                Next
                
                txtCodBarra.Enabled = False
                txtQuant.Enabled = False
                'MsgBox "Produto não localizado!", vbInformation, "Aviso do Sistema"
                'txtCodBarra.Text = ""
                'If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
                Exit Sub
            End If
        End If
    Else                                                                        'produto cod_barra normal
    
        If Len(txtCodBarra.Text) < 13 Then
            If Len(txtCodBarra.Text) < 6 Then
                txtCodBarra.Text = Format(txtCodBarra.Text, "00000")
            Else
                txtCodBarra.Text = txtCodBarra.Text
            End If
        End If
        
        sSQL = "SELECT DISTINCT produtos.codigo AS vCodProduto, produtos.cod_barra, produtos.quant_estoque as vQuant, produtos.UNID_MEDIDA as vUnid, " & _
            "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda " & _
            "FROM produtos WHERE produtos.cod_barra = '" & txtCodBarra.Text & "' AND (ATIVO = 1) " & _
            "ORDER BY produtos.codigo;"
            '" & varSeVendeNegativo & "
            'Debug.Print sSQL
        Set r = dbData.OpenRecordset(sSQL)
        
            If dbData.FalhouPorConexao Then
                Verificar_Caixa   'aplica na hora o bloqueio da queda de conexao
                Exit Sub
            End If
        
            If r.BOF Then
                'nao e codigo de barras de unidade: tenta o EAN da caixa fechada (Produtos.EANCaixa)
                Dim rCx As ADODB.Recordset
                Set rCx = LocalizarPorEANCaixa(txtCodBarra.Text)
                If Not rCx Is Nothing Then Set r = rCx
            End If

            If Not r.BOF Then
                If r("vCodProduto") <> 1 Then
                    If bEstNeg = False Then         'não vende com estoque negativo
                        If r("vQuant") <= 0 Or (mVendaCaixa And (r("vQuant") - QuantNoCarrinho(r("vCodProduto"))) < mFatorCaixa) Then
                            'txtQuant.Enabled = False
                            MsgBox "PRODUTO COM ESTOQUE INSUFICIENTE", vbInformation, "Aviso do Sistema"
                            txtCodBarra.Text = ""
                            If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
                            'txtQuant.Enabled = True
                            Exit Sub
                        End If
                    End If
                End If
            
                txtCodProduto.Text = r("vCodProduto")
                'txtUnidMed.Text = r("vUnid")
                varCodBarra = txtCodBarra.Text
            Else
                frmProdutoNaoCadastrado.Visible = True
                txtCodBarra.Enabled = False
                txtQuant.Enabled = False
                'MsgBox "Produto não localizado!", vbInformation, "Aviso do Sistema"
                'txtCodBarra.Text = ""
                'If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
                If frmProdutoNaoCadastrado.Visible = True Then Exit Sub
            End If
    End If
    
    Adicionar_Produto
    MostrarGrid_Produtos
    
'    If Grid.Rows >= 2 Then
'        If Not r.EOF Then
'            vPedirPeso = Abs(CBool(r("PEDIRPESO")))
'        Else
'            vPedirPeso = False
'        End If
'    End If

    If vPedirPeso = True Then
        If frmVendaFechamento.Visible = False Then
            If frmProdutoNaoCadastrado.Visible = False Then Grid_DblClick
        End If
    End If
    
    
    If vPedirPeso = False Then txtCodBarra.Text = ""
Else                                                                            'produtos digitados sem codigo de barra
      
    Dim ItemLst As ListItem
    Dim fGrid As Object
    Dim bCancel As Boolean
    Dim vProd() As String
    Dim rPos As RECT
    Dim lLft As Long, lTop As Long
            
  If txtCodBarra.Text <> "" Then
    'carrega o label
    DoEvents
    lblInfoBusca.Visible = True
    lblInfoBusca.Refresh
    Screen.MousePointer = vbHourglass
    
    Dim vUltimoValorVenda As String     '===================TER QUE COLOCAR DEPOIS PARA TODOS OS TIPOS DE VENDAS
    vUltimoValorVenda = " (SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) "
         
    'carrega a consulta
    If varTipoValorVenda = 1 Then
        sSQL = "SELECT DISTINCT produtos.codigo AS var_cod, produtos.ref AS var_ref, produtos.tamanho AS var_tam, " & _
        "produtos.fabricante AS var_fab, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, " & _
        "produtos.quant_estoque AS var_quant, produtos.PRATELEIRA AS var_Local, " & _
        "" & vUltimoValorVenda & " AS venda " & _
        "FROM produtos WHERE (descricao LIKE '%" & txtCodBarra.Text & "%') AND (produtos.ativo = 1) and " & vUltimoValorVenda & " > 0 " & varSeVendeNegativo & " " & _
        "ORDER BY descricao;"
    ElseIf varTipoValorVenda = 2 Then
        If TipoValorVenda = "VV" Then
            sSQL = "SELECT DISTINCT produtos.codigo AS var_cod, produtos.ref AS var_ref, produtos.tamanho AS var_tam, " & _
            "produtos.fabricante AS var_fab, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, " & _
            "produtos.quant_estoque AS var_quant, produtos.PRATELEIRA AS var_Local,  " & _
            "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda " & _
            "FROM produtos WHERE (descricao LIKE '%" & txtCodBarra.Text & "%') AND (produtos.ativo = 1) " & varSeVendeNegativo & "" & _
            "ORDER BY descricao;"
        ElseIf TipoValorVenda = "VP" Then
            sSQL = "SELECT DISTINCT produtos.codigo AS var_cod, produtos.ref AS var_ref, produtos.tamanho AS var_tam, " & _
            "produtos.fabricante AS var_fab, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, " & _
            "produtos.quant_estoque AS var_quant, produtos.PRATELEIRA AS var_Local,  " & _
            "(SELECT TOP 1 Produtos_Precos.VALOR_VP FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda " & _
            "FROM produtos WHERE (descricao LIKE '%" & txtCodBarra.Text & "%') AND (produtos.ativo = 1) " & varSeVendeNegativo & "" & _
            "ORDER BY descricao;"
        ElseIf TipoValorVenda = "AV" Then
            sSQL = "SELECT DISTINCT produtos.codigo AS var_cod, produtos.ref AS var_ref, produtos.tamanho AS var_tam, " & _
            "produtos.fabricante AS var_fab, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, " & _
            "produtos.quant_estoque AS var_quant, produtos.PRATELEIRA AS var_Local,  " & _
            "(SELECT TOP 1 Produtos_Precos.VALOR_AV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda " & _
            "FROM produtos WHERE (descricao LIKE '%" & txtCodBarra.Text & "%') AND (produtos.ativo = 1) " & varSeVendeNegativo & "" & _
            "ORDER BY descricao;"
        ElseIf TipoValorVenda = "AP" Then
            sSQL = "SELECT DISTINCT produtos.codigo AS var_cod, produtos.ref AS var_ref, produtos.tamanho AS var_tam, " & _
            "produtos.fabricante AS var_fab, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, " & _
            "produtos.quant_estoque AS var_quant, produtos.PRATELEIRA AS var_Local,  " & _
            "(SELECT TOP 1 Produtos_Precos.VALOR_AP FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda " & _
            "FROM produtos WHERE (descricao LIKE '%" & txtCodBarra.Text & "%') AND (produtos.ativo = 1) " & varSeVendeNegativo & "" & _
            "ORDER BY descricao;"
        Else
            sSQL = "SELECT DISTINCT produtos.codigo AS var_cod, produtos.ref AS var_ref, produtos.tamanho AS var_tam, " & _
            "produtos.fabricante AS var_fab, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, " & _
            "produtos.quant_estoque AS var_quant, produtos.PRATELEIRA AS var_Local,  " & _
            "(SELECT TOP 1 Produtos_Precos.VALOR_VP FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda " & _
            "FROM produtos WHERE (descricao LIKE '%" & txtCodBarra.Text & "%') AND (produtos.ativo = 1) " & varSeVendeNegativo & "" & _
            "ORDER BY descricao;"
        End If
    End If
            Set r = dbData.OpenRecordset(sSQL)

            If dbData.FalhouPorConexao Then
               lblInfoBusca.Visible = False   'sem isso, fica preso em PESQUISANDO PRODUTOS... para sempre
               Screen.MousePointer = vbDefault
               Verificar_Caixa   'aplica na hora o bloqueio da queda de conexao (desabilita botoes, atualiza lblConexao), sem esperar o Form_Activate
               Exit Sub
            End If
            
            If r.EOF Then
               vPedirPeso = False
            End If
            
            Dim dictComp As Object
            Dim sSQL_Comp As String
            Dim rS2 As ADODB.Recordset
            'Exibe compatibilidade de veiculos so p/ Autopeca/Motopeca com a config ligada
            'e tipo de OS Automoveis/Motocicletas ("veiculos" no vocabulario do usuario - exclui Recapadora)
            Dim bMostrarCompVeic As Boolean
            bMostrarCompVeic = (tipoEmpresa = 5) And CBool(sysConfig("HABILITAR_COMP").Value) And _
                (sysConfig("TIPO_OS").Value = "Automóveis" Or sysConfig("TIPO_OS").Value = "Motocicletas")
            If bMostrarCompVeic Then
                'compatibilidade veicular pre-buscada de uma vez so (era 1 consulta por linha do resultado)
                Set dictComp = CreateObject("Scripting.Dictionary")
                sSQL_Comp = "SELECT pc.COD_PRODUTO, pc.MODELO, pc.ANO FROM PRODUTOS_COMP pc INNER JOIN produtos p ON p.codigo = pc.COD_PRODUTO WHERE (p.descricao LIKE '%" & txtCodBarra.Text & "%') AND (p.ativo = 1)"
                Set rS2 = dbData.OpenRecordset(sSQL_Comp)
                Dim vChaveComp As String
                Do While Not rS2.EOF
                    vChaveComp = CStr(rS2("COD_PRODUTO"))
                    If dictComp.Exists(vChaveComp) Then
                        dictComp(vChaveComp) = dictComp(vChaveComp) & rS2("MODELO") & "(" & rS2("ANO") & "),  "
                    Else
                        dictComp.Add vChaveComp, rS2("MODELO") & "(" & rS2("ANO") & "),  "
                    End If
                    rS2.MoveNext
                Loop
                If rS2.State <> 0 Then rS2.Close
                Set rS2 = Nothing
            End If
      
  'End If
      'TIPO_VENDA (Configuracao_Geral): ATACAREJO/ATACADO mostram tambem CAIXA (UnidMedCX c/ Fracionamento) e VALOR CX no lstBusca.
      'So exibicao; so para os tipos de empresa que usam BuscaGrid_Comum (nao 4 nem 5). VAREJO = como antes.
      Dim sTipoVenda As String, dictCx As Object, rCxBusca As ADODB.Recordset, sCxVal As String
      sTipoVenda = "VAREJO"
      On Error Resume Next
      sTipoVenda = UCase(Trim(CStr(sysConfig("TIPO_VENDA").Value)))
      On Error GoTo 0
      If tipoEmpresa = 4 Or tipoEmpresa = 5 Or (sTipoVenda <> "ATACAREJO" And sTipoVenda <> "ATACADO") Then sTipoVenda = "VAREJO"
      If sTipoVenda <> "VAREJO" Then
         Set dictCx = CreateObject("Scripting.Dictionary")
         sCxVal = "0"
         If TemColValorCX() Then sCxVal = "ISNULL((SELECT TOP 1 pcx.VALOR_CX FROM Produtos_Precos pcx WHERE pcx.COD_PRODUTO = produtos.codigo AND pcx.VALOR_CX > 0 ORDER BY pcx.CODIGO DESC), 0)"
         Set rCxBusca = dbData.OpenRecordset("SELECT produtos.codigo AS cx_cod, ISNULL(produtos.UnidMedCX, 'CX') AS cx_un, ISNULL(produtos.Fracionamento, 1) AS cx_fr, " & sCxVal & " AS cx_val FROM produtos WHERE (produtos.descricao LIKE '%" & txtCodBarra.Text & "%') AND (produtos.ativo = 1)")
         If Not rCxBusca Is Nothing Then
            Do While Not rCxBusca.EOF
               If CDbl(rCxBusca("cx_fr")) > 1 Then
                  dictCx(CStr(rCxBusca("cx_cod"))) = Trim(CStr(rCxBusca("cx_un"))) & " (" & CStr(CDbl(rCxBusca("cx_fr"))) & ")" & vbTab & IIf(CDbl(rCxBusca("cx_val")) > 0, Format(CDbl(rCxBusca("cx_val")), ocMONEY), "")
               End If
               rCxBusca.MoveNext
            Loop
            If rCxBusca.State <> 0 Then rCxBusca.Close
            Set rCxBusca = Nothing
         End If
      End If

      'carrega a caixa de buscar
         GetWindowRect txtCodBarra.hwnd, rPos
         lLft = rPos.Left * Screen.TwipsPerPixelX - 160
         lTop = rPos.Top * Screen.TwipsPerPixelY + txtCodBarra.Height
       
       'tipos de empresa os itens exibidos no grid mudam
         If tipoEmpresa = 4 Then
            Set fGrid = New BuscaGrid
         ElseIf tipoEmpresa = 5 Then
            Set fGrid = New BuscaGrid_Automoveis
         Else
            Set fGrid = New BuscaGrid_Comum
         End If
         
         Load fGrid
         'Sem a config ligada, esconde a coluna inteira (nao so deixa vazia) e alarga DESCRICAO
         If tipoEmpresa = 5 Then
            If Not bMostrarCompVeic Then
               fGrid.lstBusca.ColumnHeaders(5).Width = 0
               fGrid.lstBusca.ColumnHeaders(3).Width = 6800
            Else
               fGrid.lstBusca.ColumnHeaders(3).Width = 3800
            End If
         End If
         'ATACAREJO/ATACADO: colunas CAIXA e VALOR CX (ATACADO esconde o VALOR unitario)
         If sTipoVenda <> "VAREJO" Then
            fGrid.lstBusca.ColumnHeaders.Add , , "CAIXA", 900, 1
            fGrid.lstBusca.ColumnHeaders.Add , , "VALOR CX", 1000, 1
            If sTipoVenda = "ATACADO" Then
               fGrid.lstBusca.ColumnHeaders(5).Width = 0
               fGrid.lstBusca.ColumnHeaders(3).Width = 5500
            Else
               fGrid.lstBusca.ColumnHeaders(3).Width = 4500
            End If
         End If
         LockWindowUpdate fGrid.lstBusca.hwnd
         
      'If txtCodBarra.Text <> "" Then
         If Not r Is Nothing Then
            Do While Not r.EOF
               'primeira coluna
               Set ItemLst = fGrid.lstBusca.ListItems.Add(, , r("var_cod"))
               'segunda e terceira coluna, que são sub itens da coluna 1
               ItemLst.SubItems(1) = ValidateNull(r("var_codbarra"))
               
               If tipoEmpresa = 4 Then   'sapataria/vestuario
                  ItemLst.SubItems(2) = ValidateNull(r("var_desc"))
                  ItemLst.SubItems(3) = ValidateNull(r("var_ref"))
                  ItemLst.SubItems(4) = ValidateNull(r("var_tam"))
                  ItemLst.SubItems(5) = ValidateNull(r("var_fab"))
                  If Not IsNull(r("var_quant")) Then ItemLst.SubItems(6) = ValidateNull(r("var_quant"))
                  If Not IsNull(r("venda")) Then ItemLst.SubItems(7) = Format(ValidateNull(r("venda")), ocMONEY)
               ElseIf tipoEmpresa = 5 Then   'autopeças
                  ItemLst.SubItems(2) = ValidateNull(r("var_desc")) & " /  " & ValidateNull(r("var_fab"))
                  If Not IsNull(r("var_quant")) Then ItemLst.SubItems(3) = ValidateNull(r("var_quant"))
                  If Not IsNull(r("venda")) Then ItemLst.SubItems(6) = Format(ValidateNull(r("venda")), ocMONEY)
                  If Not IsNull(r("var_local")) Then ItemLst.SubItems(5) = ValidateNull(r("var_local"))
                      'Compartibilidade (pre-buscada em lote antes do loop, evita 1 consulta por linha)
                      If bMostrarCompVeic Then
                        If dictComp.Exists(CStr(r("var_cod"))) Then
                            ItemLst.SubItems(4) = dictComp(CStr(r("var_cod")))
                        End If
                      End If
                  
               Else     'outros tipos de empresas
                  ItemLst.SubItems(2) = ValidateNull(r("var_desc")) & " /  " & ValidateNull(r("var_fab"))
                  If Not IsNull(r("var_quant")) Then ItemLst.SubItems(3) = ValidateNull(r("var_quant"))
                  If Not IsNull(r("venda")) Then ItemLst.SubItems(4) = Format(ValidateNull(r("venda")), ocMONEY)
                  If sTipoVenda <> "VAREJO" Then
                     ItemLst.SubItems(5) = ""
                     ItemLst.SubItems(6) = ""
                     If sTipoVenda = "ATACAREJO" Then ItemLst.ListSubItems(4).Bold = True
                     If dictCx.Exists(CStr(r("var_cod"))) Then
                        ItemLst.SubItems(5) = Split(dictCx(CStr(r("var_cod"))), vbTab)(0)
                        ItemLst.SubItems(6) = Split(dictCx(CStr(r("var_cod"))), vbTab)(1)
                     End If
                  End If
               End If
               
               r.MoveNext
            Loop
            
            If r.State <> 0 Then r.Close
            Set r = Nothing
         End If
      'End If
      
         lblInfoBusca.Visible = False
         Screen.MousePointer = vbDefault
         
         LockWindowUpdate 0
         fGrid.Move lLft, lTop
         fGrid.Show vbModal
         
         bCancel = fGrid.Cancelled
         vProd = fGrid.InfoProduct
         
         Unload fGrid
         Set fGrid = Nothing
         
         If Not bCancel Then
            txtCodProduto.Text = vProd(1) 'lstBusca.SelectedItem
            txtCodBarra.Text = vProd(2)   'lstBusca.SelectedItem.ListSubItems.Item(1).Text
            lblDesc.Caption = vProd(3)    'lstBusca.SelectedItem.ListSubItems.Item(2).Text
            
            Cancel = True
            GoTo ValidarBusca
         End If
      'End If
   'End If
  Else
    Adicionar_Produto
    MostrarGrid_Produtos
    
    If vPedirPeso = True Then
        If frmVendaFechamento.Visible = False Then
            If frmProdutoNaoCadastrado.Visible = False Then Grid_DblClick
        End If
    End If
    
End If
End If

If vPedirPeso = False Then
   txtCodBarra = ""
   lblDesc.Caption = ""
   txtQuant.Text = "0"
   If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
   Cancel = True
   Exit Sub
Else
    txtCodBarra.Enabled = False
    If frmProdutoNaoCadastrado.Visible = False Then txtQuant.SetFocus
    SelectControl txtQuant
End If
End Sub

Private Sub TxtCodCliente_Change()
'--- cashback: so em troca REAL de cliente, invalida painel + selecao ---
'(nao dava pra fazer no CboCliente_LostFocus: dispara so por perder o foco do combo,
' ex. clicar num checkbox do lstCashBack, e ele ainda re-atribui txtCodCliente com o mesmo cod)
If txtCodCliente.Text <> vCashbackClienteAtual Then
   vCashbackClienteAtual = txtCodCliente.Text
   frmCashBack.Visible = False
   vCashbackCodigosUsados = ""
End If
'---
'Dim sSQL As String
'Dim r As ADODB.Recordset

Dim oCfg As ConfigItem
Dim bBloq As Boolean
Dim iDiasBloq As Integer

tmrDebito.Enabled = False
lblInfoDebito.Visible = False
Cliente_Debito = False

If lblEstornar.Caption = "ESTORNO" Or lblEstornar.Caption = "REIMPRESSÃO" Then
    If txtCodCliente.Text = "" Then Exit Sub

   sSQL = "SELECT codigo, nome FROM cliente WHERE (codigo = " & txtCodCliente.Text & ");"
   Set r = dbData.OpenRecordset(sSQL)
   
   If Not r.BOF Then
      cboCliente.Text = r("nome")
      txtCodCliente.Text = r("codigo")
   End If
   
   If r.State <> 0 Then r.Close
   Set r = Nothing
End If

Set oCfg = sysConfig("BLOQUEIAR_CLIENTE")
bBloq = CBool(oCfg.Value)
Set oCfg = Nothing

If bBloq Then
    'ver quantos dias apos vencimento é para bloqueiar
    Set oCfg = sysConfig("DIAS_BLOQUEIO")
    If oCfg.Value = "" Then
        iDiasBloq = 0
    Else
        iDiasBloq = CInt(oCfg.Value)
    End If
    
    If txtCodCliente.Text <> "1" Then
           Dim var_Venc As Date
           Dim var_SomaDatas As Long
           Dim var_Dias As Integer
           
           var_Dias = iDiasBloq
           var_SomaDatas = 0
            
            If txtCodCliente.Text = "" Then Exit Sub
        
           sSQL = "SELECT TOP 1 parcelas.data, parcelas.cod_pedido, pedidos.cod_pedido, cliente.codigo, pedidos.cod_cliente, parcelas.status " & _
              "FROM cliente INNER JOIN pedidos ON cliente.codigo = pedidos.cod_cliente INNER JOIN parcelas ON parcelas.cod_pedido = pedidos.cod_pedido " & _
              "WHERE (cliente.codigo = " & txtCodCliente.Text & ") AND (parcelas.status = 0) ORDER BY parcelas.data;"
           
           Set r = dbData.OpenRecordset(sSQL)
           
           Do While Not r.EOF       'desabilitei para teste
              var_Venc = r("data")
              var_SomaDatas = DateDiff("d", var_Venc, Date)
              r.MoveNext
           Loop
           
           If r.State <> 0 Then r.Close
           Set r = Nothing
           
         If var_SomaDatas >= var_Dias Then
             'ShowMsg "Favor encaminhar o cliente a gerencia!", vbInformation
             'MsgBox ("ESTE CLIENTE POSSUI PARCELA(S) VENCIDA(S) COM " & var_SomaDatas & " DIAS " & vbCrLf & "O LIMITE É DE " & var_Dias & " DIAS"), vbInformation
             
             lblInfoDebito.Visible = True
             tmrDebito.Enabled = True
             Cliente_Debito = True      'Atribui o cliente em débito
         Else
             Cliente_Debito = False
         End If
    Else
        Cliente_Debito = False
    End If
End If

Set oCfg = Nothing
End Sub
Private Sub txtCodFuncAP_Change()
Dim sSQL As String
Dim r As ADODB.Recordset
If txtCodFuncAP.Text <> "" Then txtCodFunc.Text = txtCodFuncAP.Text Else txtFuncAP.Text = ""
If txtCodFuncAP.Text = "" Then Exit Sub

If varLoginFunc = "2" Then txtFuncAP.Text = ""
sSQL = "SELECT codigo, nome, sobrenome FROM funcionario WHERE (codigo = " & txtCodFuncAP.Text & ");"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then
    txtFuncAP.Text = r("nome")
    'txtFuncAP.Text = r("nome") & " " & r("sobrenome")
Else
    txtFuncAP.Text = ""
End If
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub txtCodFuncAP_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
If KeyAscii = 13 Then
      cmdFinalizar_Click
End If
End Sub

Private Sub txtCodItem_Change()
Mostrar_Produto_Alterar
End Sub

Private Sub txtCodPedido_Change()
Dim bTrans As Boolean
If lblEstornar.Caption = "ESTORNO" Then
    'Dim varHoraParc As String

    'abre o caixa
    'Abrir_Caixa
    
    On Error GoTo ErrHandlerReabrirEstorno
    dbData.Execute "BEGIN TRANSACTION"
    bTrans = True
    
    'mudar status do pedido
    MudarPedidoReaberto
    
    'Mostra os produtos do pedido
    MostrarGrid_Produtos
    
    'Retornar a quantidade de produtos ao estoque
    Retorna_Produtos_Estoque
    
    'Apaga as parcelas do pedido
    If lblTipoPedido.Caption <> "ORÇAMENTO" Then
        sSQL = "SELECT TOP 1 HORA FROM parcelas WHERE (cod_pedido = " & txtCodPedido.Text & ") ORDER BY CODIGO;"
        Set r = dbData.OpenRecordset(sSQL)
        
        If Not r.EOF Then
            txtHoraCompra.Text = Format(ValidateNull(r("HORA")), ocHRMN)
        End If
        
        dbData.Execute "DELETE FROM parcelas WHERE (cod_pedido = " & txtCodPedido.Text & ");"
    End If
    
    dbData.Execute "COMMIT TRANSACTION"
    bTrans = False
    On Error GoTo 0
    'criar log
    'Autonumeracao_LOG
    'execSQL "INSERT INTO LOG (CODIGO, COD_PEDIDO, JANELA, ACAO, DATA, HORA, FUNCIONARIO) VALUES(" & X & ", " & txtCodPedido.Text & ", 'PDV', 'EXCLUIR', #" & Format(Date, "dd/mm/yy") & "#, #" & Format(Now, "hh:mm") & "#, 'maria' )"
    
    'cmdAbrirVenda.Visible = False
    'cmdExcluirVenda.Visible = False
    'cmdCancelarEstorno.Visible = False
    If vTipoEdicao = "EDITAR" Then
        cmdFinalizarAvista.Enabled = False
        cmdFinalizarPrazo.Enabled = False
        cmdOrçamento.Enabled = True
    Else
        cmdFinalizarAvista.Enabled = True
        cmdFinalizarPrazo.Enabled = True
        cmdOrçamento.Enabled = False
    End If
    cmdRemover.Enabled = True
    cmdAvancado.Enabled = False
    cmdCancelarPedido.Enabled = False
    cmdFechar.Enabled = True
    HabilitaObjetosVenda False
    'txtCodBarra.SetFocus
ElseIf lblEstornar.Caption = "REIMPRESSÃO" Then
   MostrarGrid_Produtos
   'If lblEstornar.Caption = "REIMPRESSÃO" Then
        cboTipoPgto.Text = ""
        Abrir_Pedido_Reimpressao
   'End If
End If
Exit Sub

ErrHandlerReabrirEstorno:
   If bTrans Then
      dbData.Execute "ROLLBACK TRANSACTION"
      bTrans = False
   End If
   MsgBox "Erro ao reabrir o pedido: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub txtCodProduto_Change()
If txtCodProduto.Text = "" Then Exit Sub
If cmdAlterar.Enabled = True Then Exit Sub
End Sub

Private Sub txtCodUsuario_Change()
Dim sSQL As String
Dim r As ADODB.Recordset

If txtCodUsuario.Text = "" Then Exit Sub

sSQL = "SELECT codigo, nivel FROM usuario WHERE (codigo = " & txtCodUsuario.Text & ");"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    vCodUsuario = r("codigo")
Else
    vCodUsuario = 0
End If

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub txtDesc_GotFocus()
SelectControl txtDesc
End Sub

Private Sub txtDesc_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)

If KeyAscii = 13 Then
'      txtDescDinheiro.Visible = True
'      txtDescDinheiro.Text = ""
      txtRecebido.SetFocus
End If
End Sub

Private Sub txtDesc_LostFocus()
'On Error GoTo erro
Dim vDesc As Double
   
If txtDesc.Text = "" Or txtSubtotal.Text = "" Then
    txtDesc.Text = FormatNumber(0, 2)
    vDesc = 0
Else
    If optDescRS.Value = True Then
        Dim ValueTotal As Double
        Dim ValueDiscount As Double
        Dim Percent As Double
        
        ValueTotal = txtSubtotal.Text
        
        If txtDesc.Text = "" Then
            ValueDiscount = 0
        Else
            ValueDiscount = txtDesc.Text
        End If
        
        Percent = (ValueDiscount * 100) / ValueTotal
        vDesc = FormatNumber(Percent, 2)
    ElseIf optDescPorc.Value = True Then
        vDesc = txtDesc.Text
    End If
End If

If vLiberacaoGerente = "SIM" Then
    Dim fLib As LiberarVenda
    Dim bCancel As Boolean
    Dim lGerente As Long
End If


If vTipoDesc = "1" Then     'desconto manual
    If vLimitarDesc = 1 Then    'se o ckeck de limitar o desconto estiver ativo
        If cboTipoPgto.Text = "À VISTA" Then
            If vDesc > vValorDescFixoAV Then
                If vUsandoCashBack = False Then
                    If vLiberacaoGerente = "SIM" Then
                        Set fLib = New LiberarVenda
                        Load fLib
                        
                        fLib.Show vbModal
                        bCancel = fLib.Cancelled
                        lGerente = fLib.Gerente
                              
                        Unload fLib
                        Set fLib = Nothing
                        
                        If bCancel Then
                            txtDesc.Text = "0,00"
                            txtDesc.SetFocus
                            Exit Sub
                        Else
                            txtRecebido.SetFocus
                        End If
                    Else
                        MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
                        txtDesc.Text = FormatNumber(0, 2)
                    End If
                Else
                    txtRecebido.SetFocus
                End If
            End If
        ElseIf cboTipoPgto.Text = "À PRAZO" Then
            If vDesc > vValorDescFixoAP Then
                If vUsandoCashBack = False Then
                    If vLiberacaoGerente = "SIM" Then
                        Set fLib = New LiberarVenda
                        Load fLib
                        
                        fLib.Show vbModal
                        bCancel = fLib.Cancelled
                        lGerente = fLib.Gerente
                              
                        Unload fLib
                        Set fLib = Nothing
                        
                        If bCancel Then
                            'Unload LiberarVenda
                            txtDesc.Text = "0,00"
                            txtDesc.SetFocus
                            Exit Sub
                        Else
                            txtRecebido.SetFocus
                        End If
                    Else
                        MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
                        txtDesc.Text = FormatNumber(0, 2)
                    End If
                Else
                    txtRecebido.SetFocus
                End If
            End If
        Else
            If frmVendaFechamento.Visible = True Then txtRecebido.SetFocus
        End If
    Else
    End If
ElseIf vTipoDesc = "2" Then     'desconto fixo
    If vLimitarDesc = 1 Then    'se o ckeck de limitar o desconto estiver ativo
        If cboTipoPgto.Text = "À VISTA" Then
            If vDesc > vValorDescFixoAV Then
                If vUsandoCashBack = False Then
                    If vLiberacaoGerente = "SIM" Then
                        Set fLib = New LiberarVenda
                        Load fLib
                        
                        fLib.Show vbModal
                        bCancel = fLib.Cancelled
                        lGerente = fLib.Gerente
                              
                        Unload fLib
                        Set fLib = Nothing
                        
                        If bCancel Then
                            'Unload LiberarVenda
                            txtDesc.Text = "0,00"
                            txtDesc.SetFocus
                            Exit Sub
                        Else
                            txtRecebido.SetFocus
                        End If
                    Else
                        MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
                        txtDesc.Text = FormatNumber(0, 2)
                    End If
                Else
                    txtRecebido.SetFocus
                End If
            End If
        ElseIf cboTipoPgto.Text = "À PRAZO" Then
            If vDesc > vValorDescFixoAP Then
                If vUsandoCashBack = False Then
                        If vLiberacaoGerente = "SIM" Then
                            Set fLib = New LiberarVenda
                            Load fLib
                            
                            fLib.Show vbModal
                            bCancel = fLib.Cancelled
                            lGerente = fLib.Gerente
                                  
                            Unload fLib
                            Set fLib = Nothing
                            
                            If bCancel Then
                                'Unload LiberarVenda
                                txtDesc.Text = "0,00"
                                txtDesc.SetFocus
                                Exit Sub
                            Else
                                txtRecebido.SetFocus
                            End If
                        Else
                            MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
                            txtDesc.Text = FormatNumber(0, 2)
                        End If
                    Else
                        txtRecebido.SetFocus
                    End If
            End If
        Else
         txtRecebido.SetFocus
        End If
    Else
    End If
ElseIf vTipoDesc = "3" Then     'desconto gradativo
    Dim vValorDescGradual As Currency
    If cboTipoPgto.Text = "À VISTA" Then
        If vEtapa = 1 Then
            vValorDescGradual = vValorDescGradualAV1
        ElseIf vEtapa = 2 Then
            vValorDescGradual = vValorDescGradualAV2
        ElseIf vEtapa = 3 Then
            vValorDescGradual = vValorDescGradualAV3
        End If
    Else
        If vEtapa = 1 Then
            vValorDescGradual = vValorDescGradualAP1
        ElseIf vEtapa = 2 Then
            vValorDescGradual = vValorDescGradualAP2
        ElseIf vEtapa = 3 Then
            vValorDescGradual = vValorDescGradualAP3
        End If
    End If

    If vLimitarDesc = 1 Then
        If vDesc > vValorDescGradual Then
        MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
        txtDesc.Text = FormatNumber(vValorDescGradual, 2)
        End If
    End If
End If

'não dar desconto para vendas no cartão de débito
If vDescCartaoDebito = "SIM" And txtDesc.Text <> "0,00" Then
    If cboFormaPgto.Text = "3 - CARTÃO - DÉBITO" Or cboFormaPgtoEntrada.Text = "3 - CARTÃO - DÉBITO" Or (cboQuantForma.Text = "3 - FORMAS" And cboformaPgtoTerceira.Text = "3 - CARTÃO - DÉBITO") Then
        MsgBox "Não é permitido dar desconto para vendas com pagamento em cartão de débito!" & Chr(13) & "Mude a forma de pagamento!", vbInformation, "Aviso do Sistema"
        txtDesc.Text = FormatNumber(0, 2)
    End If
End If

'não dar desconto para vendas no cartão de crédito
If vDescCartaoCredito = "SIM" And txtDesc.Text <> "0,00" Then
    If cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO" Or cboFormaPgtoEntrada.Text = "4 - CARTÃO - CRÉDITO" Or (cboQuantForma.Text = "3 - FORMAS" And cboformaPgtoTerceira.Text = "4 - CARTÃO - CRÉDITO") Then
        MsgBox "Não é permitido dar desconto para vendas com pagamento em cartão de crédito!" & Chr(13) & "Mude a forma de pagamento!", vbInformation, "Aviso do Sistema"
        txtDesc.Text = FormatNumber(0, 2)
    End If
End If

Calcular_Desconto

txtDesc.Text = FormatNumber(txtDesc.Text, 2)

Exit Sub
   
'erro:
'   ShowMsg "O valor digitado é inválido!", vbExclamation
'   txtDesc.Text = 0
End Sub

Private Sub txtDescDinheiro_GotFocus()
SelectControl txtDescDinheiro
End Sub

Private Sub txtDescDinheiro_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
If KeyAscii = 13 Then
    txtDescDinheiro_LostFocus
End If
End Sub

Private Sub txtDescDinheiro_LostFocus()
Dim ValueTotal As Double
Dim ValueDiscount As Double
Dim Percent As Double

ValueTotal = txtSubtotal.Text

If txtDescDinheiro.Text = "" Then
    ValueDiscount = 0
Else
    ValueDiscount = txtDescDinheiro.Text
End If

Percent = (ValueDiscount / ValueTotal) * 100
txtDesc.Text = FormatNumber(Percent, 2)
txtDescDinheiro.Visible = False
txtDesc_LostFocus
If frmVendaFechamento.Visible = True Then txtRecebido.SetFocus
End Sub


Private Sub txtEntrada_Change()
Mostrar_ValorRestanteDigitando txtEntrada
End Sub

Private Sub txtEntrada_Click()
'If txtTotalGeral.Text = "" Then
'   Exit Sub
'Else
'   Mostrar_ValorRestante
'   Calcular_Parcelas
 '  Calcular_Prazo
'End If
End Sub

Private Sub txtValorTerceira_Change()
Mostrar_ValorRestanteDigitando txtValorTerceira
End Sub

Private Sub txtValorTerceira_GotFocus()
SelectControl txtValorTerceira
vSlotForma = 3
AtualizarFormaRapida
End Sub

Private Sub txtValorTerceira_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub

Private Sub txtValorTerceira_LostFocus()
If txtValorTerceira = "" Then txtValorTerceira = Format(0, ocMONEY) Else txtValorTerceira = Format(txtValorTerceira, ocMONEY)
If txtTotalGeral.Text = "" Then Exit Sub
Mostrar_ValorRestante
End Sub

Private Sub txtEntrada_GotFocus()
SelectControl txtEntrada
vSlotForma = 1
AtualizarFormaRapida
End Sub

Private Sub txtEntrada_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub

Private Sub txtEntrada_LostFocus()
'txtEntrada_Click
If txtEntrada = "" Then txtEntrada = Format(0, ocMONEY) Else txtEntrada = Format(txtEntrada, ocMONEY)
If txtTotalGeral.Text = "" Then
   Exit Sub
Else
   Mostrar_ValorRestante
   Calcular_Parcelas
   Calcular_Prazo
End If
End Sub

Private Sub txtQuant_Change()
If txtQuant.Text = "" Or txtQuant.Text = "0" Then Exit Sub
Calcular_Total
End Sub
Private Sub txtQuant_GotFocus()
SelectControl txtQuant
If Left(txtCodBarraPeso.Text, 1) = "2" Then SendKeys "{ENTER}"
End Sub
Private Sub txtQuant_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 194 Or KeyCode = 190 Then
   SendKeys "{BKSP}"
   SendKeys ","
End If
End Sub
Private Sub txtQuant_KeyPress(KeyAscii As Integer)
'Dim lNovoCod As Long
'saber se pode vender negagivo
Dim oCfg As ConfigItem
Dim bEstNeg As Boolean

'Recupera a configuração do estoque
Set oCfg = sysConfig("ESTOQUE_NEGATIVO")
bEstNeg = CBool(oCfg.Value)
Set oCfg = Nothing

 'variaveis de add produto
 Dim sSQL As String
 Dim itemVenda As Long
 
 'variaveis de verificar quant.
 Dim r As ADODB.Recordset
 Dim vCodProduto As Long
 
 'ADICIONAR O PRODUTO
 If txtCodProduto.Text = "" Then Exit Sub
 If txtValor.Text = "" Then Exit Sub

If txtCodProduto.Text = "" Then txtQuant.Locked = True Else txtQuant.Locked = False
KeyAscii = aNumeros(KeyAscii, True)

If KeyAscii = 13 Then
    'ADICIONAR O PRODUTO
    If txtQuant.Text = "" Then txtQuant.Text = 1
    If Not IsNumeric(txtQuant.Text) Then
        KeyAscii = 0
        ShowMsg "Informe uma quantidade valida.", vbInformation
        SelectControl txtQuant
        Exit Sub
    ElseIf CDbl(txtQuant.Text) <= 0 Then
        KeyAscii = 0
        ShowMsg "A quantidade deve ser maior que zero. Para tirar o item da venda, use o botao Remover (Delete).", vbInformation
        SelectControl txtQuant
        Exit Sub
    End If
     
     'verificar quantidade
     vCodProduto = txtCodProduto.Text
     
    Dim vQtde As Double
   
   'Consulta os saldos
   sSQL = "SELECT quant_estoque, codigo FROM produtos WHERE (codigo = " & vCodProduto & ");"
   Set r = dbData.OpenRecordset(sSQL)
   
   If Not r.BOF Then vQtde = ValidateNull(r("quant_estoque"))
    'If r.State <> 0 Then r.Close
    'Set r = Nothing

    'Verifica se o produto foi vendido
    itemVenda = existeVenda(txtCodProduto.Text)
        
    If vQtde <= 0 Then
       
       If r("codigo") <> 1 Then
        If Not bEstNeg Then
           ShowMsg "A quantidade em estoque é insuficiente.", vbExclamation
           LimparObjetos_Produto
           txtCodBarra.SetFocus
           Exit Sub
        End If
      End If
       
        dbData.Execute "UPDATE pedidos_itens SET quantidade = " & Replace(txtQuant.Text, ",", ".") & ", preco = " & Replace(CCur(txtValor.Text), ",", ".") & ", subtotal = (" & Replace(CCur(txtValor.Text), ",", ".") & ") * (" & Replace(txtQuant.Text, ",", ".") & "), total = (" & Replace(CCur(txtValor.Text), ",", ".") & ") * (" & Replace(txtQuant.Text, ",", ".") & ") WHERE (codigo = " & txtCodItem.Text & ");"
        cmdAlterar.Enabled = False
    
    ElseIf vQtde > 0 Then
        
        If itemVenda <> -1 Then
            Dim varQuantGrid As Double
            Dim varQuantAdicionada As Double
            Dim varQuantSobrando As Double
            
            'verificar quantidade no grid
            For i = 1 To Grid.Rows - 1
                If Grid.TextMatrix(i, 2) = txtCodProduto.Text Then
                    varQuantGrid = Grid.TextMatrix(i, 5)
                    'Exit Function
                End If
            Next
        End If
   
    varQuantSobrando = vQtde - varQuantGrid
    varQuantAdicionada = txtQuant.Text
    Dim varQuantOutras As Double
    varQuantOutras = QuantNoCarrinho(CLng(txtCodProduto.Text), Val(txtCodItem.Text))   'outras linhas do mesmo produto (unidade e caixa)
        
        If r("codigo") <> 1 Then
            If Not bEstNeg Then
                If varQuantAdicionada + varQuantOutras > vQtde Then
                    MsgBox "Quantidade não disponivel!", vbInformation, "Aviso do Sistema"
                    LimparObjetos_Produto
                    txtQuant.BackColor = &H80000005
                    cmdAlterar.Enabled = False
                    txtCodBarra.Enabled = True
                    cmdFinalizarAvista.Enabled = True
                    cmdFinalizarPrazo.Enabled = True
                    cmdOrçamento.Enabled = True
                    cmdCancelarPedido.Enabled = True
                    cmdRemover.Enabled = True
                    cmdAvancado.Enabled = True
                    cmdInfProduto.Enabled = True
                    txtCodBarra.SetFocus
                    Exit Sub
                End If
            End If
        End If
        
        dbData.Execute "UPDATE pedidos_itens SET quantidade = " & Replace(txtQuant.Text, ",", ".") & ", preco = " & Replace(CCur(txtValor.Text), ",", ".") & ", subtotal = (" & Replace(CCur(txtValor.Text), ",", ".") & ") * (" & Replace(txtQuant.Text, ",", ".") & "), total = (" & Replace(CCur(txtValor.Text), ",", ".") & ") * (" & Replace(txtQuant.Text, ",", ".") & ") WHERE (codigo = " & txtCodItem.Text & ");"
        cmdAlterar.Enabled = False
        lblDesc.Caption = ""
      End If
      
      'MOSTRAR NA GRADE
      MostrarGrid_Produtos
      
        LimparObjetos_Produto
        txtQuant.BackColor = &H80000005
        cmdAlterar.Enabled = False
        txtCodBarra.Enabled = True
        cmdFinalizarAvista.Enabled = True
        cmdFinalizarPrazo.Enabled = True
        cmdOrçamento.Enabled = True
        cmdCancelarPedido.Enabled = True
        cmdRemover.Enabled = True
        cmdAvancado.Enabled = True
        cmdInfProduto.Enabled = True
        If txtCodProduto.Text = "" Then txtQuant.BackColor = &H80000005: txtQuant.Text = "0": txtCodBarra.Enabled = True: txtCodBarra.SetFocus
        If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
End If
   
PesoF4 = False

End Sub

Private Sub txtQuant_LostFocus()
'If txtQuant.BackColor = &HC0FFC0 Then txtQuant.SetFocus
End Sub

Private Sub txtRecebido_Change()
Calcular_Troco
End Sub

Private Sub txtRecebido_GotFocus()
   SelectControl txtRecebido
End Sub

Private Sub txtRecebido_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
If KeyAscii = 13 Then
      cmdFinalizar_Click
End If
End Sub

Private Sub txtRecebido_LostFocus()
If txtRecebido.Text = "" Then
    txtRecebido.Text = Format(0, ocMONEY)
    txtTroco.Text = Format(0, ocMONEY)
Else
    txtRecebido.Text = Format(txtRecebido.Text, ocMONEY)
End If
Calcular_Troco
End Sub

Private Sub txtSenha_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then cmdSenha_Click
End Sub


Private Sub txtSubTotal_Validate(Cancel As Boolean)
Calcular_Desconto
End Sub


Private Sub txtTotal_Change()
If txtTotal.Text <> "0,00" Then Exit Sub

'If PesoF4 = True Then
'    txtQuant.SetFocus
'    SendKeys "{ENTER}"
'End If
End Sub

Private Sub txtTotalGeral_Change()
   txtRecebido_Change
End Sub





Private Sub txtValor_Change()
Calcular_Total
End Sub

Private Sub txtValor_GotFocus()
SelectControl txtValor
End Sub


Private Sub txtValor_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
If LTrim(txtValor) = "," Then txtValor.Text = "0,"
Calcular_Total
If KeyAscii = 13 Then
    txtQuant.SetFocus
    Beep
End If
End Sub


Private Sub txtValor_LostFocus()
txtValor.Text = Format(txtValor, ocMONEY)
End Sub

Private Sub txtValorParc_GotFocus()
If txtTotalGeral.Text = "" Then
   Exit Sub
Else
   Mostrar_ValorRestante
End If

SelectControl txtValorParc
End Sub

Private Sub txtValorParc_LostFocus()
   If txtValorParc = "" Then txtValorParc = Format(0, ocMONEY) Else txtValorParc = Format(txtValorParc, ocMONEY)
End Sub

Private Sub txtValorProdAvulso_GotFocus()
SelectControl txtValorProdAvulso
End Sub

Private Sub txtValorProdAvulso_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdOKProdAvulso_Click
End If
End Sub


Private Sub txtValorProdAvulso_LostFocus()
If txtValorProdAvulso.Text = "" Then txtValorProdAvulso.Text = Format(0, ocMONEY) Else txtValorProdAvulso.Text = Format(txtValorProdAvulso.Text, ocMONEY)
End Sub


Private Sub txtValorRest_Change()
   Calcular_Parcelas
End Sub

Private Sub txtValorRest_GotFocus()
SelectControl txtValorRest
vSlotForma = 2
AtualizarFormaRapida
End Sub


Private Sub txtValorRest_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


