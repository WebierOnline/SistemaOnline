VERSION 5.00
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.4#0"; "ReportX.Ocx"
Begin VB.Form Rel_Fatura_Consulta 
   Caption         =   "Relatórios"
   ClientHeight    =   5640
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11970
   Icon            =   "Rel_Fatura_Consulta.frx":0000
   LinkTopic       =   "Form2"
   Picture         =   "Rel_Fatura_Consulta.frx":030A
   ScaleHeight     =   99.483
   ScaleMode       =   6  'Millimeter
   ScaleWidth      =   211.138
   StartUpPosition =   2  'CenterScreen
   Begin ReportX.ReportMain Relatorio 
      Height          =   480
      Left            =   60
      TabIndex        =   0
      Top             =   5400
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Regua           =   -1  'True
      MargemEsquerda  =   10
      MargemSuperior  =   10
      Titulo          =   ""
      PaginaReal      =   -1  'True
      Registrado      =   0   'False
   End
   Begin ReportX.ReportSection rptMae 
      Align           =   1  'Align Top
      Height          =   5535
      Left            =   0
      Top             =   0
      Width           =   11970
      _ExtentX        =   21114
      _ExtentY        =   9763
      Ordem           =   1
      Begin ReportX.ReportField ReportField21 
         Height          =   210
         Left            =   150
         TabIndex        =   83
         Top             =   1440
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   370
         Caption         =   "PROPRIETÁRIO:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField rptTotal 
         Height          =   375
         Left            =   8370
         TabIndex        =   80
         Top             =   4680
         Width           =   2745
         _ExtentX        =   4842
         _ExtentY        =   661
         Caption         =   ""
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField22 
         Height          =   210
         Left            =   6510
         TabIndex        =   1
         Top             =   1425
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   370
         Caption         =   "DATA DA LEITURA"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField ReportField23 
         Height          =   210
         Left            =   8220
         TabIndex        =   2
         Top             =   1425
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   370
         Caption         =   "LEIT. ANTERIOR"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField ReportField24 
         Height          =   210
         Left            =   9855
         TabIndex        =   3
         Top             =   1425
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   370
         Caption         =   "LEIT. ATUAL"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField rptData 
         Height          =   210
         Left            =   6510
         TabIndex        =   4
         Top             =   1665
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLAnterior 
         Height          =   210
         Left            =   8220
         TabIndex        =   5
         Top             =   1665
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   370
         Formato         =   "000000"
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLFinal 
         Height          =   210
         Left            =   9855
         TabIndex        =   6
         Top             =   1635
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   370
         Formato         =   "000000"
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField29 
         Height          =   210
         Left            =   6510
         TabIndex        =   7
         Top             =   1920
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   370
         Caption         =   "CONSUMO (M³)"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField ReportField30 
         Height          =   210
         Left            =   8220
         TabIndex        =   8
         Top             =   1920
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   370
         Caption         =   "REFERENTE"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField ReportField31 
         Height          =   210
         Left            =   9855
         TabIndex        =   9
         Top             =   1920
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   370
         Caption         =   "VENCIMENTO"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField rptConsumo 
         Height          =   210
         Left            =   6510
         TabIndex        =   10
         Top             =   2160
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptReferente 
         Height          =   210
         Left            =   8220
         TabIndex        =   11
         Top             =   2160
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptVencimento 
         Height          =   210
         Left            =   9855
         TabIndex        =   12
         Top             =   2160
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField20 
         Height          =   210
         Left            =   150
         TabIndex        =   13
         Top             =   1725
         Width           =   2070
         _ExtentX        =   3651
         _ExtentY        =   370
         Caption         =   "LOCATÁRIO/ENDEREÇO:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField rptNome 
         Height          =   210
         Left            =   150
         TabIndex        =   14
         Top             =   1965
         Width           =   6240
         _ExtentX        =   11007
         _ExtentY        =   370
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
      End
      Begin ReportX.ReportField rptEnd 
         Height          =   210
         Left            =   150
         TabIndex        =   15
         Top             =   2190
         Width           =   6240
         _ExtentX        =   11007
         _ExtentY        =   370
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
      End
      Begin ReportX.ReportField ReportField1 
         Height          =   330
         Left            =   2025
         TabIndex        =   16
         Top             =   75
         Width           =   9120
         _ExtentX        =   16087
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
         Left            =   2025
         TabIndex        =   17
         Top             =   390
         Width           =   9120
         _ExtentX        =   16087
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
         Left            =   2025
         TabIndex        =   18
         Top             =   705
         Width           =   9120
         _ExtentX        =   16087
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
      Begin ReportX.ReportField ReportField4 
         Height          =   330
         Left            =   2025
         TabIndex        =   19
         Top             =   1020
         Width           =   9120
         _ExtentX        =   16087
         _ExtentY        =   582
         Linhas          =   2
         Caption         =   "FATURA MENSAL"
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
      Begin ReportX.ReportField ReportField5 
         Height          =   210
         Left            =   105
         TabIndex        =   20
         Top             =   2445
         Width           =   3210
         _ExtentX        =   5662
         _ExtentY        =   370
         Caption         =   "AUTENTIFICAÇÃO(CARIMBO)"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField6 
         Height          =   1335
         Left            =   60
         TabIndex        =   21
         Top             =   45
         Width           =   11160
         _ExtentX        =   19685
         _ExtentY        =   2355
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField9 
         Height          =   555
         Left            =   6480
         TabIndex        =   23
         Top             =   1365
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   979
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField10 
         Height          =   525
         Left            =   6480
         TabIndex        =   24
         Top             =   1905
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   926
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField11 
         Height          =   555
         Left            =   8190
         TabIndex        =   25
         Top             =   1365
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   979
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField12 
         Height          =   525
         Left            =   8190
         TabIndex        =   26
         Top             =   1905
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   926
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField13 
         Height          =   555
         Left            =   9795
         TabIndex        =   27
         Top             =   1365
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   979
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField14 
         Height          =   525
         Left            =   9795
         TabIndex        =   28
         Top             =   1905
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   926
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   15
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField15 
         Height          =   2790
         Left            =   60
         TabIndex        =   29
         Top             =   2415
         Width           =   3300
         _ExtentX        =   5821
         _ExtentY        =   4921
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   14
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField8 
         Height          =   210
         Left            =   3435
         TabIndex        =   31
         Top             =   2445
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "HISTÓRICO DE CONSUMO"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField17 
         Height          =   210
         Left            =   3465
         TabIndex        =   32
         Top             =   2655
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   370
         Caption         =   "MÊS/ANO"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField18 
         Height          =   210
         Left            =   4440
         TabIndex        =   33
         Top             =   2655
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   370
         Caption         =   "LEITURA"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField19 
         Height          =   210
         Left            =   5475
         TabIndex        =   34
         Top             =   2655
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   370
         Caption         =   "CONSUMO"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptAno 
         Height          =   210
         Index           =   0
         Left            =   3465
         TabIndex        =   35
         Top             =   2880
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptAno 
         Height          =   210
         Index           =   1
         Left            =   3465
         TabIndex        =   36
         Top             =   3075
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptAno 
         Height          =   210
         Index           =   2
         Left            =   3465
         TabIndex        =   37
         Top             =   3270
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptAno 
         Height          =   210
         Index           =   3
         Left            =   3465
         TabIndex        =   38
         Top             =   3465
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptAno 
         Height          =   210
         Index           =   4
         Left            =   3465
         TabIndex        =   39
         Top             =   3660
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptAno 
         Height          =   210
         Index           =   5
         Left            =   3465
         TabIndex        =   40
         Top             =   3855
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLeitura 
         Height          =   210
         Index           =   0
         Left            =   4440
         TabIndex        =   41
         Top             =   2880
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLeitura 
         Height          =   210
         Index           =   1
         Left            =   4440
         TabIndex        =   42
         Top             =   3075
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLeitura 
         Height          =   210
         Index           =   2
         Left            =   4440
         TabIndex        =   43
         Top             =   3270
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLeitura 
         Height          =   210
         Index           =   3
         Left            =   4440
         TabIndex        =   44
         Top             =   3465
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLeitura 
         Height          =   210
         Index           =   4
         Left            =   4440
         TabIndex        =   45
         Top             =   3660
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLeitura 
         Height          =   210
         Index           =   5
         Left            =   4440
         TabIndex        =   46
         Top             =   3855
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptConsumos 
         Height          =   210
         Index           =   0
         Left            =   5475
         TabIndex        =   47
         Top             =   2880
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptConsumos 
         Height          =   210
         Index           =   1
         Left            =   5475
         TabIndex        =   48
         Top             =   3075
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptConsumos 
         Height          =   210
         Index           =   2
         Left            =   5475
         TabIndex        =   49
         Top             =   3270
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptConsumos 
         Height          =   210
         Index           =   3
         Left            =   5475
         TabIndex        =   50
         Top             =   3465
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptConsumos 
         Height          =   210
         Index           =   4
         Left            =   5475
         TabIndex        =   51
         Top             =   3660
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptConsumos 
         Height          =   210
         Index           =   5
         Left            =   5475
         TabIndex        =   52
         Top             =   3855
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField35 
         Height          =   210
         Left            =   6525
         TabIndex        =   53
         Top             =   2445
         Width           =   4665
         _ExtentX        =   8229
         _ExtentY        =   370
         Caption         =   "DESCRIMINAÇÃO DA FATURA"
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField36 
         Height          =   210
         Left            =   6555
         TabIndex        =   54
         Top             =   2655
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "SERVIÇOS"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField37 
         Height          =   210
         Left            =   9840
         TabIndex        =   55
         Top             =   2655
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   370
         Caption         =   "VALOR"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportX.ReportField ReportField38 
         Height          =   210
         Left            =   6555
         TabIndex        =   56
         Top             =   2880
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "CONSUMO ATUAL"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField39 
         Height          =   210
         Left            =   6555
         TabIndex        =   57
         Top             =   3075
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "MULTA POR ATRASO"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField40 
         Height          =   210
         Left            =   6555
         TabIndex        =   58
         Top             =   3270
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "JUROS DE MORA"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField41 
         Height          =   210
         Left            =   6555
         TabIndex        =   59
         Top             =   3465
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "TAXA DE SERVIÇOS "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField42 
         Height          =   210
         Left            =   6555
         TabIndex        =   60
         Top             =   3660
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "TAXA DE HIDROMETRO "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField43 
         Height          =   210
         Left            =   6555
         TabIndex        =   61
         Top             =   3855
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "TAXA DE DESLIGAMENTO"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField44 
         Height          =   210
         Left            =   6555
         TabIndex        =   62
         Top             =   4050
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   370
         Caption         =   "TAXA DE RELIGAÇÃO"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptVal1 
         Height          =   210
         Left            =   9840
         TabIndex        =   63
         Top             =   2880
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   370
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
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptVal2 
         Height          =   210
         Left            =   9840
         TabIndex        =   64
         Top             =   3075
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   370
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
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptVal3 
         Height          =   210
         Left            =   9840
         TabIndex        =   65
         Top             =   3270
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   370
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
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptVal4 
         Height          =   210
         Left            =   9840
         TabIndex        =   66
         Top             =   3465
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   370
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
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptVal5 
         Height          =   210
         Left            =   9840
         TabIndex        =   67
         Top             =   3660
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   370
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
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptVal6 
         Height          =   210
         Left            =   9840
         TabIndex        =   68
         Top             =   3855
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   370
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
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptVal7 
         Height          =   210
         Left            =   9840
         TabIndex        =   69
         Top             =   4050
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   370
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
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptAno 
         Height          =   210
         Index           =   6
         Left            =   3465
         TabIndex        =   70
         Top             =   4050
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptLeitura 
         Height          =   210
         Index           =   6
         Left            =   4440
         TabIndex        =   71
         Top             =   4050
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField rptConsumos 
         Height          =   210
         Index           =   6
         Left            =   5475
         TabIndex        =   72
         Top             =   4050
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   370
         Caption         =   ""
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField16 
         Height          =   1905
         Left            =   3345
         TabIndex        =   30
         Top             =   2415
         Width           =   3150
         _ExtentX        =   5556
         _ExtentY        =   3360
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   14
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField52 
         Height          =   1905
         Left            =   6480
         TabIndex        =   73
         Top             =   2415
         Width           =   4740
         _ExtentX        =   8361
         _ExtentY        =   3360
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   14
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField54 
         Height          =   210
         Left            =   3390
         TabIndex        =   75
         Top             =   4350
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   370
         Caption         =   "OBSERVAÇÕES:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField55 
         Height          =   210
         Left            =   3390
         TabIndex        =   76
         Top             =   4560
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   370
         Caption         =   "- Após 30 dias em atraso, sujeito a corte."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField56 
         Height          =   210
         Left            =   3390
         TabIndex        =   77
         Top             =   4770
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   370
         Caption         =   "- Pagamento após o vencimento será cobrado na próxima fatura"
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
      Begin ReportX.ReportField ReportField57 
         Height          =   210
         Left            =   3390
         TabIndex        =   78
         Top             =   4965
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   370
         Caption         =   "   multa de 2% e juros ao dia de 0,2%."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField ReportField53 
         Height          =   885
         Left            =   3345
         TabIndex        =   74
         Top             =   4320
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   1561
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   14
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField58 
         Height          =   330
         Left            =   8370
         TabIndex        =   79
         Top             =   4335
         Width           =   2745
         _ExtentX        =   4842
         _ExtentY        =   582
         Linhas          =   2
         Caption         =   "TOTAL A PAGAR"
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
      Begin ReportX.ReportField ReportField60 
         Height          =   885
         Left            =   8310
         TabIndex        =   81
         Top             =   4320
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   1561
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   14
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField rptProprietario 
         Height          =   210
         Left            =   1620
         TabIndex        =   82
         Top             =   1440
         Width           =   4740
         _ExtentX        =   8361
         _ExtentY        =   370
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
      End
      Begin ReportX.ReportField ReportField7 
         Height          =   1050
         Left            =   60
         TabIndex        =   22
         Top             =   1380
         Width           =   6435
         _ExtentX        =   11351
         _ExtentY        =   1852
         Linhas          =   7
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Borda           =   14
         AlturaLivre     =   -1  'True
      End
      Begin ReportX.ReportField ReportField25 
         Height          =   150
         Left            =   60
         TabIndex        =   84
         Top             =   5205
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   265
         Caption         =   "Desenvolvido: ONLINE.INFO -  (89) 9 9427-5280"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin VB.Image Image1 
         Height          =   1185
         Left            =   105
         Picture         =   "Rel_Fatura_Consulta.frx":064C
         Stretch         =   -1  'True
         Top             =   105
         Width           =   1860
      End
   End
End
Attribute VB_Name = "Rel_Fatura_Consulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Private DBF As DAO.Database
Public rsFatura As ADODB.Recordset
Private rsBusca As ADODB.Recordset
Dim sSQL As String

Private Sub Relatorio_Erro(ByVal Numero As Long)
'Rpx_MsgErro Numero
MsgBox "Erro no relatório de faturas (código " & Numero & ").", vbExclamation, "Impressão"
End Sub
Private Sub Relatorio_IniciarSecao(ByVal Secao As ReportX.TSecao, ByVal Ordem As Byte)
Dim DATA_ANTERIOR As Date
If rsFatura.EOF Then Exit Sub
If Not IsNull(rsFatura!Nome) Then rptNome.Caption = UCase(rsFatura!Nome) Else rptNome.Caption = ""
If Not IsNull(rsFatura!PROPRIETARIO) Then rptProprietario.Caption = UCase(rsFatura!PROPRIETARIO) Else rptProprietario.Caption = ""
rptEnd.Caption = UCase(rsFatura!Rua & " , " & rsFatura!Num & " - " & rsFatura!Bairro)
rptData.Caption = Format(rsFatura!DATA_LEITURA, "dd/mm/yy")
rptLAnterior.Caption = rsFatura!LEITURA_INICIAL
rptLFinal.Caption = rsFatura!LEITURA_FINAL
rptConsumo.Caption = rsFatura!CONSUMO
rptReferente.Caption = UCase(MonthName(Month(DateAdd("m", -1, rsFatura!DATA_LEITURA)))) & "/" & Year(DateAdd("m", -1, rsFatura!DATA_LEITURA))
'rptReferente.Caption = UCase(MonthName(Month(rsFatura!DATA_LEITURA) - 1)) & "/" & Year(rsFatura!DATA_LEITURA)
'esse aqui foi vc que fez...> rptReferente.Caption = UCase(MonthName(Month(rsFatura!DATA_LEITURA))) & "/" & Year(rsFatura!DATA_LEITURA)
rptVencimento.Caption = Format(rsFatura!VENCIMENTO, "dd/mm/yy")

rptVal1.Caption = "R$ " & Format(rsFatura!VALOR_NORMAL, "##,##0.00")
rptVal2.Caption = "R$ " & Format(rsFatura!Multa, "##,##0.00")
rptVal3.Caption = "R$ " & Format(rsFatura!Juros, "##,##0.00")
rptVal4.Caption = "R$ " & Format(rsFatura!TAXA_SERVICO, "##,##0.00")
rptVal5.Caption = "R$ " & Format(rsFatura!TAXA_HIDROMETRO, "##,##0.00")
rptVal6.Caption = "R$ " & Format(rsFatura!TAXA_DESLIGAMENTO, "##,##0.00")
rptVal7.Caption = "R$ " & Format(rsFatura!TAXA_RELIGACAO, "##,##0.00")
rptTotal.Caption = "R$ " & Format(rsFatura!VALOR_TOTAL, "##,##0.00")
ReportField57.Caption = Tarifa_TextoMultaJuros()

sSQL = "Select top 8 * from FATURA WHERE COD_LOCATARIO = " & rsFatura!COD_LOCATARIO & " ORDER BY DATA_LEITURA DESC"
Set rsBusca = dbData.OpenRecordset(sSQL)

'Set DBF = OpenDatabase(App.path & "\Cyberbase.mdb")
'Set rsBusca = DBF.OpenRecordset("Select top 8 * from FATURA WHERE COD_LOCATARIO = " & rsFatura!COD_LOCATARIO & " ORDER BY DATA_LEITURA DESC")

For i = 0 To 6
rptAno(i).Caption = ""
rptLeitura(i).Caption = ""
rptConsumos(i).Caption = ""
Next

For i = 0 To 6
If rsBusca.EOF Then Exit For

rptAno(i).Caption = Format(IIf(IsNull(rsBusca!DATA_LEITURA) = True, "", rsBusca!DATA_LEITURA), "MM/YYYY")
rptLeitura(i).Caption = IIf(IsNull(rsBusca!LEITURA_INICIAL) = True, "", rsBusca!LEITURA_INICIAL)
rptConsumos(i).Caption = IIf(IsNull(rsBusca!CONSUMO) = True, "", rsBusca!CONSUMO)

rsBusca.MoveNext
Next

Set rsBusca = Nothing

rsFatura.MoveNext

End Sub

Private Sub Rpx_MsgErro(Numero As Long)

    Dim Msg$
    
    If Numero < 0 Then
    
        ' Mensagens de erro previstas
        Select Case Numero - vbObjectError
            Case 1001: Msg = "É necessário existir uma impressora instalada no Windows"
            Case 1002: Msg = "Não há registros a imprimir"
            Case 1003: Msg = "Não foi definida a seção de detalhe do relatório"
            Case 1004: Msg = "A configuração das seções de grupos está incorreta"
            Case 1005: Msg = "Foi definido um cursor do tipo Forward-Only para o recordset do relatório."
            Case 1006: Msg = "A página configurada para o relatório não possuí espaço suficiente para a impressão"
            Case 1007: Msg = "Já existe um relatório em andamento"
        End Select
        
        MsgBox Msg, vbInformation, "Impressão"
    Else
        ' Mensagens não previstas. Isso pode significar um erro
        ' interno no ReportX. Se isso acontecer, por favor reporte isso
        ' através de e-mail para ser corrigido.
        MsgBox "Erro não previsto:" & Numero & vbCrLf & Error(Numero) & _
            IIf(Err.Number <> 0, vbCrLf + Err.Description, ""), vbCritical, "Impressão"
    End If
End Sub

