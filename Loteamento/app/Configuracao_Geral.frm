VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "ChamaleonBtn.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form Configuracao_Geral 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "CONFIGURAÇÕES"
   ClientHeight    =   10200
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9060
   Icon            =   "Configuracao_Geral.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10200
   ScaleWidth      =   9060
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   60
      ScaleHeight     =   945
      ScaleWidth      =   8865
      TabIndex        =   1
      Top             =   60
      Width           =   8895
      Begin VB.Label Label33 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "CONFIGURAÇÕES GERAIS"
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
         Left            =   1380
         TabIndex        =   2
         Top             =   300
         Width           =   4005
      End
      Begin VB.Image Image1 
         Height          =   900
         Left            =   300
         Picture         =   "Configuracao_Geral.frx":23D2
         Top             =   0
         Width           =   900
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   0
      Top             =   9930
      Width           =   9060
      _ExtentX        =   15981
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   11642
            Text            =   "Online.Info - Informática"
            TextSave        =   "Online.Info - Informática"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "22:06"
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
   Begin TabDlg.SSTab SSTab1 
      Height          =   8775
      Left            =   60
      TabIndex        =   3
      Top             =   1140
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   15478
      _Version        =   393216
      Tabs            =   5
      Tab             =   4
      TabsPerRow      =   5
      TabHeight       =   520
      TabMaxWidth     =   2999
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "GERAL"
      TabPicture(0)   =   "Configuracao_Geral.frx":28A9
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(1)=   "FrameBackup"
      Tab(0).Control(2)=   "cmdSalvarGeral"
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "PDV"
      TabPicture(1)   =   "Configuracao_Geral.frx":28C5
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame4"
      Tab(1).Control(1)=   "cmdSalvarPDV"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "BALANÇA"
      TabPicture(2)   =   "Configuracao_Geral.frx":28E1
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "cmdSalvarBalanca"
      Tab(2).Control(1)=   "FraConfiguracao"
      Tab(2).ControlCount=   2
      TabCaption(3)   =   "IMPRESSÃO"
      TabPicture(3)   =   "Configuracao_Geral.frx":28FD
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "cmdSalvarImpressao"
      Tab(3).Control(1)=   "Frame2"
      Tab(3).Control(2)=   "Frame17"
      Tab(3).Control(3)=   "Frame8"
      Tab(3).ControlCount=   4
      TabCaption(4)   =   "PROGRAMADOR"
      TabPicture(4)   =   "Configuracao_Geral.frx":2919
      Tab(4).ControlEnabled=   -1  'True
      Tab(4).Control(0)=   "chameleonButton1"
      Tab(4).Control(0).Enabled=   0   'False
      Tab(4).Control(1)=   "Command4"
      Tab(4).Control(1).Enabled=   0   'False
      Tab(4).Control(2)=   "Command3"
      Tab(4).Control(2).Enabled=   0   'False
      Tab(4).Control(3)=   "Command11"
      Tab(4).Control(3).Enabled=   0   'False
      Tab(4).Control(4)=   "UNID"
      Tab(4).Control(4).Enabled=   0   'False
      Tab(4).Control(5)=   "Command1"
      Tab(4).Control(5).Enabled=   0   'False
      Tab(4).Control(6)=   "Command7"
      Tab(4).Control(6).Enabled=   0   'False
      Tab(4).Control(7)=   "Command2"
      Tab(4).Control(7).Enabled=   0   'False
      Tab(4).ControlCount=   8
      Begin VB.Frame Frame1 
         Caption         =   "Configuração"
         Height          =   4695
         Left            =   -74820
         TabIndex        =   91
         Top             =   480
         Width           =   8535
         Begin VB.ComboBox cboImpNFCe 
            Height          =   315
            Left            =   3945
            TabIndex        =   105
            Top             =   4200
            Width           =   3675
         End
         Begin VB.ComboBox cboImpNFiscal 
            Height          =   315
            Left            =   3945
            TabIndex        =   104
            Top             =   3840
            Width           =   3675
         End
         Begin VB.ComboBox cboImpMat 
            Height          =   315
            Left            =   3945
            TabIndex        =   103
            Top             =   3480
            Width           =   3675
         End
         Begin VB.ComboBox cboImpGeral 
            Height          =   315
            Left            =   3945
            TabIndex        =   102
            Top             =   3120
            Width           =   3675
         End
         Begin VB.ComboBox cboUsaNFCe 
            Height          =   315
            Left            =   3960
            TabIndex        =   101
            Top             =   2760
            Width           =   3675
         End
         Begin VB.ComboBox cboValorVenda 
            Height          =   315
            Left            =   3960
            TabIndex        =   100
            Top             =   2400
            Width           =   3675
         End
         Begin VB.TextBox txtValorVenda 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   7665
            TabIndex        =   99
            Top             =   2400
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtJuroDia 
            Height          =   315
            Left            =   3945
            Locked          =   -1  'True
            TabIndex        =   98
            Top             =   2040
            Width           =   3675
         End
         Begin VB.TextBox txtJurosMes 
            Height          =   315
            Left            =   3945
            TabIndex        =   97
            Top             =   1680
            Width           =   3675
         End
         Begin VB.TextBox txtTipoCadastroProduto 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   7725
            TabIndex        =   96
            Top             =   240
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.ComboBox cboTipoEmpresa 
            Height          =   315
            Left            =   3945
            TabIndex        =   95
            Top             =   240
            Width           =   3675
         End
         Begin VB.ComboBox cboHabilitarOS 
            Height          =   315
            Left            =   3945
            TabIndex        =   94
            Top             =   600
            Width           =   3675
         End
         Begin VB.ComboBox cboTipoOS 
            Height          =   315
            Left            =   3945
            TabIndex        =   93
            Top             =   960
            Width           =   3675
         End
         Begin VB.ComboBox cboIncluirPrecos 
            Height          =   315
            Left            =   3930
            TabIndex        =   92
            Top             =   1320
            Width           =   3675
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Impressora NFCe:"
            Height          =   315
            Left            =   2610
            TabIndex        =   117
            Top             =   4200
            Width           =   1260
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Impressora Cupom Não-Fiscal:"
            Height          =   315
            Left            =   1740
            TabIndex        =   116
            Top             =   3840
            Width           =   2145
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Impressora Matricial:"
            Height          =   315
            Left            =   2445
            TabIndex        =   115
            Top             =   3480
            Width           =   1440
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Impressora Geral:"
            Height          =   315
            Left            =   2655
            TabIndex        =   114
            Top             =   3120
            Width           =   1230
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Usa NFCe ?:"
            Height          =   195
            Left            =   2970
            TabIndex        =   113
            Top             =   2760
            Width           =   915
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tipo de Valor de Venda:"
            Height          =   195
            Left            =   2175
            TabIndex        =   112
            Top             =   2400
            Width           =   1725
         End
         Begin VB.Label Label38 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Juros ao Dia:"
            Height          =   195
            Left            =   2970
            TabIndex        =   111
            Top             =   2040
            Width           =   930
         End
         Begin VB.Label Label39 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Juros ao mês:"
            Height          =   195
            Left            =   2925
            TabIndex        =   110
            Top             =   1680
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tipo de empresa:"
            Height          =   195
            Left            =   2685
            TabIndex        =   109
            Top             =   240
            Width           =   1230
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Habilitar Ordem de Serviços:"
            Height          =   195
            Left            =   1890
            TabIndex        =   108
            Top             =   600
            Width           =   2010
         End
         Begin VB.Label Label40 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tipos de Ordem de Serviços:"
            Height          =   195
            Left            =   1860
            TabIndex        =   107
            Top             =   1020
            Width           =   2055
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Aceitar entrada de preço e quantidade no cadastro:"
            Height          =   195
            Left            =   240
            TabIndex        =   106
            Top             =   1380
            Width           =   3660
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Principal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5535
         Left            =   -74820
         TabIndex        =   66
         Top             =   600
         Width           =   8535
         Begin VB.TextBox txtCaminho 
            Height          =   315
            Left            =   2700
            TabIndex        =   77
            Top             =   420
            Width           =   4335
         End
         Begin VB.TextBox txtCaminhoCupom 
            Height          =   315
            Left            =   2700
            TabIndex        =   76
            Top             =   780
            Width           =   4335
         End
         Begin VB.TextBox txtTipoIndPDV 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   5145
            TabIndex        =   75
            Top             =   2580
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.ComboBox cboIdentVendedor 
            Height          =   315
            Left            =   2700
            TabIndex        =   74
            Top             =   2580
            Width           =   2415
         End
         Begin VB.ComboBox cboEstoqueNegativo 
            Height          =   315
            Left            =   2700
            TabIndex        =   73
            Top             =   1140
            Width           =   2415
         End
         Begin VB.ComboBox cboClienteDebito 
            Height          =   315
            Left            =   2700
            TabIndex        =   72
            Top             =   1500
            Width           =   2415
         End
         Begin VB.ComboBox cboIdentificarMaquina 
            Height          =   315
            Left            =   2700
            TabIndex        =   71
            Top             =   2220
            Width           =   2415
         End
         Begin VB.TextBox txtQuantDiasBloqueiar 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   2700
            TabIndex        =   70
            Top             =   1860
            Width           =   2415
         End
         Begin VB.ComboBox cboConfFerchamentoAV 
            Height          =   315
            Left            =   2685
            TabIndex        =   69
            Top             =   2940
            Width           =   2415
         End
         Begin VB.ComboBox cboConfFerchamentoAP 
            Height          =   315
            Left            =   2685
            TabIndex        =   68
            Top             =   3300
            Width           =   2415
         End
         Begin VB.ComboBox cboConfFerchamentoORC 
            Height          =   315
            Left            =   2685
            TabIndex        =   67
            Top             =   3660
            Width           =   2415
         End
         Begin MSComDlg.CommonDialog CommonDialog1 
            Left            =   6435
            Top             =   60
            _ExtentX        =   847
            _ExtentY        =   847
            _Version        =   393216
         End
         Begin ChamaleonBtn.chameleonButton cmdBuscarPlano 
            Height          =   315
            Left            =   7095
            TabIndex        =   78
            Top             =   420
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Busca"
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
            MICON           =   "Configuracao_Geral.frx":2935
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdBuscarLogo 
            Height          =   315
            Left            =   7095
            TabIndex        =   79
            Top             =   780
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Busca"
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
            MICON           =   "Configuracao_Geral.frx":2951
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
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Plano de Fundo:"
            Height          =   195
            Left            =   1455
            TabIndex        =   89
            Top             =   420
            Width           =   1170
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Logomarca (Cupom):"
            Height          =   195
            Left            =   1155
            TabIndex        =   88
            Top             =   780
            Width           =   1470
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Identificação do vendedor:"
            Height          =   195
            Left            =   735
            TabIndex        =   87
            Top             =   2580
            Width           =   1905
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Venda (estoque negativo):"
            Height          =   195
            Left            =   765
            TabIndex        =   86
            Top             =   1140
            Width           =   1875
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Bloquear Clientes em Débito:"
            Height          =   195
            Left            =   570
            TabIndex        =   85
            Top             =   1500
            Width           =   2040
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Identificação da Maquina:"
            Height          =   195
            Left            =   765
            TabIndex        =   84
            Top             =   2220
            Width           =   1845
         End
         Begin VB.Label lblDiasBloqueio 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Quant. dias (Bloqueio):"
            Enabled         =   0   'False
            Height          =   195
            Left            =   1035
            TabIndex        =   83
            Top             =   1860
            Width           =   1605
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Confirmar fechamendo à Vista :"
            Height          =   195
            Left            =   390
            TabIndex        =   82
            Top             =   2940
            Width           =   2205
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Confirmar fechamendo à Prazo:"
            Height          =   195
            Left            =   375
            TabIndex        =   81
            Top             =   3300
            Width           =   2220
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Confirmar fechamendo Orçamento:"
            Height          =   195
            Left            =   135
            TabIndex        =   80
            Top             =   3660
            Width           =   2460
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "PDV - Orçamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2535
         Left            =   -74820
         TabIndex        =   52
         Top             =   5640
         Width           =   5055
         Begin VB.ComboBox cboConfirmaImpressaoORC 
            Height          =   315
            Left            =   1995
            TabIndex        =   64
            Top             =   660
            Width           =   2415
         End
         Begin VB.ComboBox cboImprimirORC 
            Height          =   315
            Left            =   1995
            TabIndex        =   57
            Top             =   300
            Width           =   2415
         End
         Begin VB.ComboBox cboTipoImpressaoORC 
            Height          =   315
            Left            =   1995
            TabIndex        =   56
            Top             =   1380
            Width           =   2415
         End
         Begin VB.TextBox txtValorDescORC 
            Height          =   315
            Left            =   1995
            TabIndex        =   55
            Top             =   1740
            Width           =   2415
         End
         Begin VB.TextBox txtNumCopiaORC 
            Height          =   315
            Left            =   1995
            TabIndex        =   54
            Top             =   2100
            Width           =   2415
         End
         Begin VB.TextBox txtTipoImpressaoORC 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4440
            TabIndex        =   53
            Top             =   1380
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Imprimir?:"
            Height          =   195
            Left            =   1275
            TabIndex        =   62
            Top             =   300
            Width           =   660
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Confirmar Impressão?:"
            Height          =   195
            Left            =   375
            TabIndex        =   61
            Top             =   660
            Width           =   1560
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tipos de Impressão:"
            Height          =   195
            Left            =   510
            TabIndex        =   60
            Top             =   1380
            Width           =   1425
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Desconto Automático:"
            Height          =   195
            Left            =   330
            TabIndex        =   59
            Top             =   1740
            Width           =   1575
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Número de Copias:"
            Height          =   195
            Left            =   555
            TabIndex        =   58
            Top             =   2100
            Width           =   1350
         End
      End
      Begin VB.Frame Frame17 
         Caption         =   "PDV - Vendas à Prazo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2535
         Left            =   -74820
         TabIndex        =   38
         Top             =   3060
         Width           =   5055
         Begin VB.ComboBox cboImprimirAP 
            Height          =   315
            Left            =   1995
            TabIndex        =   45
            Top             =   300
            Width           =   2415
         End
         Begin VB.ComboBox cboConfirmaImpressaoAP 
            Height          =   315
            Left            =   1995
            TabIndex        =   44
            Top             =   660
            Width           =   2415
         End
         Begin VB.ComboBox cboNotaEntregaAP 
            Height          =   315
            Left            =   1995
            TabIndex        =   43
            Top             =   1020
            Width           =   2415
         End
         Begin VB.ComboBox cboTipoImpressaoAP 
            Height          =   315
            Left            =   1995
            TabIndex        =   42
            Top             =   1380
            Width           =   2415
         End
         Begin VB.TextBox txtValorDescAP 
            Height          =   315
            Left            =   1995
            TabIndex        =   41
            Top             =   1740
            Width           =   2415
         End
         Begin VB.TextBox txtNumCopiaAP 
            Height          =   315
            Left            =   1995
            TabIndex        =   40
            Top             =   2100
            Width           =   2415
         End
         Begin VB.TextBox txtTipoImpressaoAP 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4440
            TabIndex        =   39
            Top             =   1380
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Imprimir?:"
            Height          =   195
            Left            =   1275
            TabIndex        =   51
            Top             =   300
            Width           =   660
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Confirmar Impressão?:"
            Height          =   195
            Left            =   375
            TabIndex        =   50
            Top             =   660
            Width           =   1560
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nota de Entrega:"
            Height          =   195
            Left            =   720
            TabIndex        =   49
            Top             =   1020
            Width           =   1215
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tipos de Impressão:"
            Height          =   195
            Left            =   510
            TabIndex        =   48
            Top             =   1380
            Width           =   1425
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Desconto Automático:"
            Height          =   195
            Left            =   330
            TabIndex        =   47
            Top             =   1740
            Width           =   1575
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Número de Copias:"
            Height          =   195
            Left            =   555
            TabIndex        =   46
            Top             =   2100
            Width           =   1350
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "PDV - Vendas à Vista"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2535
         Left            =   -74820
         TabIndex        =   24
         Top             =   480
         Width           =   5055
         Begin VB.TextBox txtTipoImpressaoAV 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4440
            TabIndex        =   31
            Top             =   1380
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtNumCopia 
            Height          =   315
            Left            =   1995
            TabIndex        =   30
            Top             =   2100
            Width           =   2415
         End
         Begin VB.TextBox txtValorDescAV 
            Height          =   315
            Left            =   1995
            TabIndex        =   29
            Top             =   1740
            Width           =   2415
         End
         Begin VB.ComboBox cboTipoImpressaoAV 
            Height          =   315
            Left            =   1995
            TabIndex        =   28
            Top             =   1380
            Width           =   2415
         End
         Begin VB.ComboBox cboNotaEntregaAV 
            Height          =   315
            Left            =   1995
            TabIndex        =   27
            Top             =   1020
            Width           =   2415
         End
         Begin VB.ComboBox cboConfirmaImpressaoAV 
            Height          =   315
            Left            =   1995
            TabIndex        =   26
            Top             =   660
            Width           =   2415
         End
         Begin VB.ComboBox cboImprimirAV 
            Height          =   315
            Left            =   1995
            TabIndex        =   25
            Top             =   300
            Width           =   2415
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Número de Copias:"
            Height          =   195
            Left            =   555
            TabIndex        =   37
            Top             =   2100
            Width           =   1350
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Desconto Automático:"
            Height          =   195
            Left            =   330
            TabIndex        =   36
            Top             =   1740
            Width           =   1575
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tipos de Impressão:"
            Height          =   195
            Left            =   510
            TabIndex        =   35
            Top             =   1380
            Width           =   1425
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nota de Entrega:"
            Height          =   195
            Left            =   720
            TabIndex        =   34
            Top             =   1020
            Width           =   1215
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Confirmar Impressão?:"
            Height          =   195
            Left            =   375
            TabIndex        =   33
            Top             =   660
            Width           =   1560
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Imprimir?:"
            Height          =   195
            Left            =   1275
            TabIndex        =   32
            Top             =   300
            Width           =   660
         End
      End
      Begin VB.CommandButton Command2 
         Caption         =   "INSERT INTO USUARIO (CODIGO, LOGIN) SELECT CODIGO, APELIDO FROM FUNCIONARIO"
         Height          =   555
         Left            =   120
         TabIndex        =   22
         ToolTipText     =   "transferir funcionarios para usuario"
         Top             =   1140
         Width           =   8055
      End
      Begin VB.CommandButton Command7 
         Caption         =   $"Configuracao_Geral.frx":296D
         Height          =   675
         Left            =   120
         TabIndex        =   21
         ToolTipText     =   "DAR BAIXO EM TODAS A VENDAS FEITAS EM CARTAO"
         Top             =   1980
         Visible         =   0   'False
         Width           =   8115
      End
      Begin VB.CommandButton Command1 
         Caption         =   "IBGE CFOP ICMS"
         Height          =   555
         Left            =   120
         TabIndex        =   20
         ToolTipText     =   """UPDATE caixa_entrada SET MAQUINA = 'CAIXA01'"""
         Top             =   480
         Width           =   1935
      End
      Begin VB.CommandButton UNID 
         Caption         =   "UNID"
         Height          =   555
         Left            =   2160
         TabIndex        =   19
         ToolTipText     =   "UPDATE PRODUTOS SET UNID_MEDIDA = 'UN' WHERE UNID_MEDIDA = 'UNID'"
         Top             =   480
         Width           =   1935
      End
      Begin VB.CommandButton Command11 
         Caption         =   "UPDATE cliente SET IE = ''"
         Height          =   555
         Left            =   4200
         TabIndex        =   18
         ToolTipText     =   "UPDATE cliente SET IE = ''"
         Top             =   480
         Width           =   1935
      End
      Begin VB.CommandButton Command3 
         Caption         =   "UPDATE PEDIDOS SET PEDIDOS.ORCAMENTO = 0 FROM PEDIDOS"
         Height          =   555
         Left            =   60
         TabIndex        =   17
         ToolTipText     =   "UPDATE cliente SET IE = ''"
         Top             =   3420
         Width           =   8115
      End
      Begin VB.CommandButton Command4 
         Caption         =   "QUANT = 1000"
         Height          =   555
         Left            =   6180
         TabIndex        =   16
         ToolTipText     =   """UPDATE caixa_entrada SET MAQUINA = 'CAIXA01'"""
         Top             =   480
         Width           =   1935
      End
      Begin VB.Frame FrameBackup 
         Caption         =   "Configuração de Backup"
         Height          =   1335
         Left            =   -74820
         TabIndex        =   9
         Top             =   5220
         Width           =   8535
         Begin VB.TextBox txtPastaBackup 
            Height          =   315
            Left            =   1200
            TabIndex        =   12
            Top             =   360
            Width           =   7155
         End
         Begin VB.CheckBox chkBackupAutomatico 
            Caption         =   "Backup Automático"
            Height          =   195
            Left            =   2760
            TabIndex        =   10
            Top             =   880
            Width           =   1935
         End
         Begin MSMask.MaskEdBox txtBackupHorario 
            Height          =   315
            Left            =   1200
            TabIndex        =   11
            Top             =   840
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   5
            Mask            =   "99:99"
            PromptChar      =   "_"
         End
         Begin VB.Label lblPastaBackup 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Pasta Backup"
            Height          =   195
            Left            =   120
            TabIndex        =   15
            Top             =   360
            Width           =   1005
         End
         Begin VB.Label lblPROCURARPastaBackup 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "[ &PROCURAR ]"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   210
            Left            =   7260
            TabIndex        =   14
            Top             =   720
            Width           =   1095
         End
         Begin VB.Label lblHorario 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Horário"
            Height          =   195
            Left            =   120
            TabIndex        =   13
            Top             =   840
            Width           =   510
         End
      End
      Begin VB.Frame FraConfiguracao 
         Caption         =   "Configuração"
         Height          =   1335
         Left            =   -74880
         TabIndex        =   4
         Top             =   480
         Width           =   8595
         Begin VB.ComboBox ComBalancaModelo 
            Height          =   315
            ItemData        =   "Configuracao_Geral.frx":2A72
            Left            =   960
            List            =   "Configuracao_Geral.frx":2A94
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   360
            Width           =   7455
         End
         Begin VB.ComboBox cboBalancaPorta 
            Height          =   315
            ItemData        =   "Configuracao_Geral.frx":2AF4
            Left            =   960
            List            =   "Configuracao_Geral.frx":2B1C
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   840
            Width           =   1815
         End
         Begin VB.Label lblModelo 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Modelo:"
            Height          =   195
            Left            =   300
            TabIndex        =   8
            Top             =   360
            Width           =   570
         End
         Begin VB.Label lblPorta 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Porta:"
            Height          =   195
            Left            =   420
            TabIndex        =   7
            Top             =   840
            Width           =   420
         End
      End
      Begin ChamaleonBtn.chameleonButton chameleonButton1 
         Height          =   555
         Left            =   -120
         TabIndex        =   23
         ToolTipText     =   "UPDATE PEDIDOS SET PEDIDOS.ORCAMENTO = 0 FROM PEDIDOS"
         Top             =   2700
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   979
         BTYPE           =   2
         TX              =   "UPDATE PEDIDOS SET PEDIDOS.ORCAMENTO = 0 FROM PEDIDOS"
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
         MICON           =   "Configuracao_Geral.frx":2B6A
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdSalvarImpressao 
         Height          =   615
         Left            =   -68460
         TabIndex        =   63
         Top             =   7980
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Salvar"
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
         MICON           =   "Configuracao_Geral.frx":2B86
         PICN            =   "Configuracao_Geral.frx":2BA2
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdSalvarGeral 
         Height          =   615
         Left            =   -68460
         TabIndex        =   90
         Top             =   7980
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Salvar"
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
         MICON           =   "Configuracao_Geral.frx":4934
         PICN            =   "Configuracao_Geral.frx":4950
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdSalvarPDV 
         Height          =   615
         Left            =   -68460
         TabIndex        =   118
         Top             =   7980
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Salvar"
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
         MICON           =   "Configuracao_Geral.frx":66E2
         PICN            =   "Configuracao_Geral.frx":66FE
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdSalvarBalanca 
         Height          =   615
         Left            =   -68520
         TabIndex        =   119
         Top             =   7980
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Salvar"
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
         MICON           =   "Configuracao_Geral.frx":8490
         PICN            =   "Configuracao_Geral.frx":84AC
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
   Begin VB.Label Label35 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Confirmar fechamendo da venda:"
      Height          =   195
      Left            =   540
      TabIndex        =   65
      Top             =   5040
      Width           =   2355
   End
End
Attribute VB_Name = "Configuracao_Geral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private moCombo As cComboHelper
Private Caminho As String

Dim oCfg As ConfigItem

Private Sub AtualizarBackup()
Dim sSQL As String
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtPastaBackup.Text & "' WHERE (config_nome = 'BACKUP_PASTA');"
   dbData.Execute sSQL
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtBackupHorario.Text & "' WHERE (config_nome = 'BACKUP_HORARIO');"
   dbData.Execute sSQL
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(chkBackupAutomatico.Value) & "' WHERE (config_nome = 'BACKUP_AUTOMATICO');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("BACKUP_PASTA").Value = txtPastaBackup.Text
   sysConfig("BACKUP_HORARIO").Value = txtBackupHorario.Text
   sysConfig("BACKUP_AUTOMATICO").Value = Abs(chkBackupAutomatico.Value)
End Sub

Private Sub AtualizarBalanca()
Dim sSQL As String
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & ComBalancaModelo.Text & "' WHERE (config_nome = 'PDV_BALANCA_MODELO');"
   dbData.Execute sSQL
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & cboBalancaPorta.Text & "' WHERE (config_nome = 'PDV_BALANCA_PORTA');"
   dbData.Execute sSQL
      
   'Atualiza a configuração carregada na memória
   sysConfig("PDV_BALANCA_MODELO").Value = ComBalancaModelo.Text
   sysConfig("PDV_BALANCA_PORTA").Value = cboBalancaPorta.Text
End Sub

Private Sub AtualizarHabilitarOS()
Dim sSQL As String, bOpt As Boolean

If cboHabilitarOS.Text = "SIM" Then
    bOpt = True
ElseIf cboHabilitarOS.Text = "NÃO" Then
    bOpt = False
End If

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'OS');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("OS").Value = Abs(bOpt)
End Sub

Private Sub Mostrar_ImpNomeGeral()
   Set oCfg = sysConfig("NOME_IMP_GERAL")
   
      If Not IsNull(oCfg.Value) Then cboImpGeral.Text = oCfg.Value
   
   Set oCfg = Nothing
End Sub
Private Sub AP_Mostrar_Copia()
   Set oCfg = sysConfig("COPIAS_AP")
   txtNumCopiaAP.Text = oCfg.Value
   Set oCfg = Nothing
End Sub

Private Sub AtualizaFundoPDV()
   Dim sSQL As String
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtCaminho.Text & "' WHERE (config_nome = 'FUNDO_PDV');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("FUNDO_PDV").Value = txtCaminho.Text

End Sub

Private Sub AtualizarAPConfImpressao()
   Dim sSQL As String, bOpt As Boolean
   
   If cboConfirmaImpressaoAP.Text = "SIM" Then
       bOpt = True
   ElseIf cboConfirmaImpressaoAP.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'CONF_IMPRESSAO_AP');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("CONF_IMPRESSAO_AP").Value = Abs(bOpt)
End Sub

Private Sub AtualizarAPEntregar()
Dim sSQL As String, bOpt As Boolean

If cboNotaEntregaAP.Text = "SIM" Then
    bOpt = True
ElseIf cboNotaEntregaAP.Text = "NÃO" Then
    bOpt = False
End If

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'ENTREGA_AP');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("ENTREGA_AP").Value = Abs(bOpt)
End Sub

Private Sub AtualizarAPImprimir()
   Dim sSQL As String, bOpt As Boolean
   
   If cboImprimirAP.Text = "SIM" Then
       bOpt = True
   ElseIf cboImprimirAP.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'IMP_AP');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("IMP_AP").Value = Abs(bOpt)
End Sub

Private Sub AtualizarAPDesc()
Dim sSQL As String

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & txtValorDescAP.Text & "' WHERE (config_nome = 'DESC_AP');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("DESC_AP").Value = txtValorDescAP.Text
End Sub

Private Sub AtualizarAPNumCopias()
   Dim sSQL As String
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtNumCopiaAP.Text & "' WHERE (config_nome = 'COPIAS_AP');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("COPIAS_AP").Value = txtNumCopiaAP.Text
End Sub

Private Sub AtualizarAPTipoImpressao()
   Dim sSQL As String
   
   If txtTipoImpressaoAP.Text = "" Then Exit Sub
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtTipoImpressaoAP.Text & "' WHERE (config_nome = 'IMPRIMIR_AP');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("IMPRIMIR_AP").Value = txtTipoImpressaoAP.Text
End Sub

Private Sub AtualizarAVConfImpressao()
   Dim sSQL As String, bOpt As Boolean
   
   If cboConfirmaImpressaoAV.Text = "SIM" Then
       bOpt = True
   ElseIf cboConfirmaImpressaoAV.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'CONF_IMPRESSAO_AV');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("CONF_IMPRESSAO_AV").Value = Abs(bOpt)
End Sub

Private Sub AtualizarAVEntregar()
   Dim sSQL As String, bOpt As Boolean
   
   If cboNotaEntregaAV.Text = "SIM" Then
       bOpt = True
   ElseIf cboNotaEntregaAV.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'ENTREGA_AV');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("ENTREGA_AV").Value = Abs(bOpt)
End Sub

Private Sub AtualizarAVImprimir()
   Dim sSQL As String, bOpt As Boolean
   
   If cboImprimirAV.Text = "SIM" Then
       bOpt = True
   ElseIf cboImprimirAV.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'IMP_AV');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("IMP_AV").Value = Abs(bOpt)
End Sub

Private Sub AtualizarAVDesc()
   Dim sSQL As String
    
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtValorDescAV.Text & "' WHERE (config_nome = 'DESC_AV');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("DESC_AV").Value = txtValorDescAV.Text
End Sub

Private Sub AtualizarValorVenda()
Dim sSQL As String

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & txtValorVenda.Text & "' WHERE (config_nome = 'TIPOVALORVENDA');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("TIPOVALORVENDA").Value = txtValorVenda.Text
End Sub

Private Sub AtualizarAVNumCopias()
Dim sSQL As String

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & txtNumCopia.Text & "' WHERE (config_nome = 'COPIAS_AV');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("COPIAS_AV").Value = txtNumCopia.Text
End Sub
Private Sub AtualizarAVTipoImpressao()
   Dim sSQL As String
   
   If txtTipoCadastroProduto.Text = "" Then Exit Sub
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtTipoImpressaoAV.Text & "' WHERE (config_nome = 'IMPRIMIR_AV');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("IMPRIMIR_AV").Value = txtTipoImpressaoAV.Text
End Sub

Private Sub AtualizarBloquearCliente()
   Dim sSQL As String, bOpt As Boolean
   
   If cboClienteDebito.Text = "SIM" Then
       bOpt = True
   ElseIf cboClienteDebito.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'BLOQUEIAR_CLIENTE');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("BLOQUEIAR_CLIENTE").Value = Abs(bOpt)
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtQuantDiasBloqueiar.Text & "' WHERE (config_nome = 'DIAS_BLOQUEIO');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("DIAS_BLOQUEIO").Value = txtQuantDiasBloqueiar.Text
   
   txtQuantDiasBloqueiar.Enabled = False
End Sub

Private Sub AtualizarConfFechamentoAP()
   Dim sSQL As String, bOpt As Boolean
   
   If cboConfFerchamentoAP.Text = "SIM" Then
       bOpt = True
   ElseIf cboConfFerchamentoAP.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'CONF_FECHAMENTO_AP');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("CONF_FECHAMENTO_AP").Value = Abs(bOpt)
End Sub
Private Sub AtualizarConfFechamentoORC()
   Dim sSQL As String, bOpt As Boolean
   
   If cboConfFerchamentoORC.Text = "SIM" Then
       bOpt = True
   ElseIf cboConfFerchamentoORC.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'CONF_FECHAMENTO_ORC');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("CONF_FECHAMENTO_ORC").Value = Abs(bOpt)
End Sub

Private Sub AtualizarConfFechamentoAV()
   Dim sSQL As String, bOpt As Boolean
   
   If cboConfFerchamentoAV.Text = "SIM" Then
       bOpt = True
   ElseIf cboConfFerchamentoAV.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'CONF_FECHAMENTO_AV');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("CONF_FECHAMENTO_AV").Value = Abs(bOpt)
End Sub

Private Sub AtualizarIndentPDV()
   Dim sSQL As String, bOpt As Boolean
   
   If txtTipoIndPDV.Text = "" Then Exit Sub
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtTipoIndPDV.Text & "' WHERE (config_nome = 'IDENT_PDV');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("IDENT_PDV").Value = txtTipoIndPDV.Text
End Sub

Private Sub AtualizarIdentMaquina()
   Dim sSQL As String, bOpt As Boolean
   
   If cboIdentificarMaquina.Text = "SIM" Then
       bOpt = True
   ElseIf cboIdentificarMaquina.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'IDENT_MAQ');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("IDENT_MAQ").Value = Abs(bOpt)
End Sub

Private Sub AtualizarImgCupom()
   Dim sSQL As String
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtCaminhoCupom.Text & "' WHERE (config_nome = 'LOGO_CUPOM');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("LOGO_CUPOM").Value = txtCaminhoCupom.Text
End Sub

Private Sub AtualizarIncluirPreco()
Dim sSQL As String, bOpt As Boolean

If cboIncluirPrecos.Text = "SIM" Then
    bOpt = True
ElseIf cboIncluirPrecos.Text = "NÃO" Then
    bOpt = False
End If

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'INCLUIR_PRECO');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("INCLUIR_PRECO").Value = Abs(bOpt)
End Sub

Private Sub AtualizarJuros()
Dim sSQL As String
    
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtJurosMes.Text & "' WHERE (config_nome = 'JUROS_MES');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("JUROS_MES").Value = txtJurosMes.Text
    
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtJuroDia.Text & "' WHERE (config_nome = 'JUROS_DIA');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("JUROS_DIA").Value = txtJuroDia.Text
End Sub

Private Sub AtualizarORCConfImpressao()
   Dim sSQL As String, bOpt As Boolean
   
   If cboConfirmaImpressaoORC.Text = "SIM" Then
       bOpt = True
   ElseIf cboConfirmaImpressaoORC.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'CONF_IMPRESSAO_ORC');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("CONF_IMPRESSAO_ORC").Value = Abs(bOpt)
End Sub

Private Sub AtualizarORCImprimir()
   Dim sSQL As String, bOpt As Boolean
   
   If cboImprimirORC.Text = "SIM" Then
       bOpt = True
   ElseIf cboImprimirORC.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'IMP_ORC');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("IMP_ORC").Value = Abs(bOpt)
End Sub

Private Sub AtualizarOrcDesc()
   Dim sSQL As String
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtValorDescORC.Text & "' WHERE (config_nome = 'DESC_ORC');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("DESC_ORC").Value = txtValorDescORC.Text
End Sub

Private Sub AtualizarORCNumCopias()
   Dim sSQL As String
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtNumCopiaORC.Text & "' WHERE (config_nome = 'COPIAS_ORC');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("COPIAS_ORC").Value = txtNumCopiaORC.Text
End Sub

Private Sub AtualizarORCTipoImpressao()
   Dim sSQL As String
   
   If txtTipoImpressaoORC.Text = "" Then Exit Sub
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & txtTipoImpressaoORC.Text & "' WHERE (config_nome = 'IMPRIMIR_ORC');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("IMPRIMIR_ORC").Value = txtTipoImpressaoORC.Text
End Sub

Private Sub AtualizarUsarNFCe()
Dim sSQL As String

If cboUsaNFCe.Text = "" Then Exit Sub

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & cboUsaNFCe.Text & "' WHERE (config_nome = 'USAR_NFCE');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("USAR_NFCE").Value = cboUsaNFCe.Text
End Sub

Private Sub AtualizarNomeImpNFCe()
Dim sSQL As String

If cboImpNFCe.Text = "" Then Exit Sub

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & cboImpNFCe.Text & "' WHERE (config_nome = 'NOME_IMP_NFCE');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("NOME_IMP_NFCE").Value = cboImpNFCe.Text
End Sub
Private Sub AtualizarNomeImpNFiscal()
Dim sSQL As String

If cboImpNFiscal.Text = "" Then Exit Sub

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & cboImpNFiscal.Text & "' WHERE (config_nome = 'NOME_IMP_NFISCAL');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("NOME_IMP_NFISCAL").Value = cboImpNFiscal.Text
End Sub
Private Sub AtualizarNomeImpMat()
Dim sSQL As String

If cboImpMat.Text = "" Then Exit Sub

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & cboImpMat.Text & "' WHERE (config_nome = 'NOME_IMP_MAT');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("NOME_IMP_MAT").Value = cboImpMat.Text
End Sub
Private Sub AtualizarNomeImpGeral()
Dim sSQL As String

If cboImpGeral.Text = "" Then Exit Sub

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & cboImpGeral.Text & "' WHERE (config_nome = 'NOME_IMP_GERAL');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("NOME_IMP_GERAL").Value = cboImpGeral.Text
End Sub

Private Sub AtualizarTipoEmpresa()
Dim sSQL As String

If txtTipoCadastroProduto.Text = "" Then Exit Sub

'Atualiza a base de dados
sSQL = "UPDATE configuracao SET config_valor = '" & txtTipoCadastroProduto.Text & "' WHERE (config_nome = 'TIPO_EMPRESA');"
dbData.Execute sSQL

'Atualiza a configuração carregada na memória
sysConfig("TIPO_EMPRESA").Value = txtTipoCadastroProduto.Text
End Sub
Private Sub AtualizarTipoOS()
Dim sSQL As String
If cboTipoOS.Text = "" Then Exit Sub
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & cboTipoOS.Text & "' WHERE (config_nome = 'TIPO_OS');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("TIPO_OS").Value = cboTipoOS.Text
End Sub

Private Sub AtualizarVenderNegativo()
   Dim sSQL As String, bOpt As Boolean
   
   If cboEstoqueNegativo.Text = "SIM" Then
       bOpt = True
   ElseIf cboEstoqueNegativo.Text = "NÃO" Then
       bOpt = False
   End If
   
   'Atualiza a base de dados
   sSQL = "UPDATE configuracao SET config_valor = '" & Abs(bOpt) & "' WHERE (config_nome = 'ESTOQUE_NEGATIVO');"
   dbData.Execute sSQL
   
   'Atualiza a configuração carregada na memória
   sysConfig("ESTOQUE_NEGATIVO").Value = Abs(bOpt)
End Sub

Private Sub ORC_Mostrar_Copia()
   Set oCfg = sysConfig("COPIAS_ORC")
   txtNumCopiaORC.Text = oCfg.Value
   Set oCfg = Nothing
End Sub

Private Sub Mostrar_TipoValorVenda()
Set oCfg = sysConfig("TIPOVALORVENDA")
txtValorVenda.Text = oCfg.Value
Set oCfg = Nothing

If txtValorVenda.Text = 1 Then
   cboValorVenda.Text = "1 - Único"
ElseIf txtValorVenda.Text = 2 Then
   cboValorVenda.Text = "2 - Multiplus"
End If
End Sub

Private Sub AV_Mostrar_Copia()
   Set oCfg = sysConfig("COPIAS_AV")
   txtNumCopia.Text = oCfg.Value
   Set oCfg = Nothing
End Sub

Private Sub Mostrar_LogoCupom()
   Set oCfg = sysConfig("LOGO_CUPOM")
   txtCaminhoCupom.Text = oCfg.Value
   Set oCfg = Nothing
End Sub

Private Sub Mostrar_Fundo()
   Set oCfg = sysConfig("FUNDO_PDV")
   txtCaminho.Text = oCfg.Value
   Set oCfg = Nothing
End Sub

Private Sub Mostrar_OS()
   Set oCfg = sysConfig("OS")
   
   If CBool(oCfg.Value) = True Then
        cboHabilitarOS.Text = "SIM"
    Else
        cboHabilitarOS.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub Mostrar_Tipo_Identificacao()
   Set oCfg = sysConfig("IDENT_PDV")
   
   txtTipoIndPDV.Text = oCfg.Value
   If txtTipoIndPDV.Text = 1 Then
      cboIdentVendedor.Text = "LOGIN"
   ElseIf txtTipoIndPDV.Text = 2 Then
      cboIdentVendedor.Text = "CÓD. FUNC."
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub Mostrar_ImpNomeMat()
   Set oCfg = sysConfig("NOME_IMP_MAT")
   
   If Not IsNull(oCfg.Value) Then cboImpMat.Text = oCfg.Value
   
   Set oCfg = Nothing
End Sub

Private Sub Mostrar_ImpNomeNFiscal()
   Set oCfg = sysConfig("NOME_IMP_NFISCAL")
   
   If Not IsNull(oCfg.Value) Then cboImpNFiscal.Text = oCfg.Value
   
   Set oCfg = Nothing
End Sub
Private Sub Mostrar_UsarNFCe()
Set oCfg = sysConfig("USAR_NFCE")

If Not IsNull(oCfg.Value) Then cboUsaNFCe.Text = oCfg.Value

Set oCfg = Nothing
End Sub
Private Sub Mostrar_ImpNomeNFCe()
Set oCfg = sysConfig("NOME_IMP_NFCE")

If Not IsNull(oCfg.Value) Then cboImpNFCe.Text = oCfg.Value

Set oCfg = Nothing
End Sub

Private Sub Mostrar_Tipo_OS()
   Set oCfg = sysConfig("TIPO_OS")
   
   cboTipoOS.Text = oCfg.Value
   
   Set oCfg = Nothing
End Sub
Private Sub Mostrar_Tipo_Empresa()
   Set oCfg = sysConfig("TIPO_EMPRESA")
   
   txtTipoCadastroProduto.Text = oCfg.Value
   If txtTipoCadastroProduto.Text = 1 Then
      cboTipoEmpresa.Text = "Varejo"
   ElseIf txtTipoCadastroProduto.Text = 2 Then
      cboTipoEmpresa.Text = "Farmacia"
   ElseIf txtTipoCadastroProduto.Text = 3 Then
      cboTipoEmpresa.Text = "Restaurante/Lannchonete"
   ElseIf txtTipoCadastroProduto.Text = 4 Then
      cboTipoEmpresa.Text = "Sapataria/Vestuário"
   ElseIf txtTipoCadastroProduto.Text = 5 Then
      cboTipoEmpresa.Text = "Autopeça/Motopeça"
   ElseIf txtTipoCadastroProduto.Text = 6 Then
      cboTipoEmpresa.Text = "Academia"
   ElseIf txtTipoCadastroProduto.Text = 7 Then
      cboTipoEmpresa.Text = "Escola"
   ElseIf txtTipoCadastroProduto.Text = 8 Then
      cboTipoEmpresa.Text = "Consultorio"
   Else
      Exit Sub
   End If
   
   Set oCfg = Nothing
End Sub
Private Sub MostrarIdentMaquina()
   Set oCfg = sysConfig("IDENT_MAQ")
   
   If CBool(oCfg.Value) = True Then
      cboIdentificarMaquina.Text = "SIM"
   Else
      cboIdentificarMaquina.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub MostrarIncluirPreco()
   Set oCfg = sysConfig("INCLUIR_PRECO")
   
   If CBool(oCfg.Value) = True Then
        cboIncluirPrecos.Text = "SIM"
   Else
        cboIncluirPrecos.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub MostrarEstoqueNegativo()
   Set oCfg = sysConfig("ESTOQUE_NEGATIVO")
   
   If CBool(oCfg.Value) = True Then
      cboEstoqueNegativo.Text = "SIM"
   Else
      cboEstoqueNegativo.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub
Private Sub AP_MostrarEntrega()
   Set oCfg = sysConfig("ENTREGA_AP")
    
   If CBool(oCfg.Value) = True Then
      cboNotaEntregaAP.Text = "SIM"
   Else
      cboNotaEntregaAP.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub AV_MostrarEntrega()
Set oCfg = sysConfig("ENTREGA_AV")

If CBool(oCfg.Value) = True Then
   cboNotaEntregaAV.Text = "SIM"
Else
   cboNotaEntregaAV.Text = "NÃO"
End If

Set oCfg = Nothing
End Sub

Private Sub AP_MostrarImp()
   Set oCfg = sysConfig("IMP_AP")
   
   If CBool(oCfg.Value) = True Then
      cboImprimirAP.Text = "SIM"
   Else
      cboImprimirAP.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub ORC_MostrarImp()
   Set oCfg = sysConfig("IMP_ORC")
      
   If CBool(oCfg.Value) = True Then
      cboImprimirORC.Text = "SIM"
   Else
      cboImprimirORC.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub AV_MostrarImp()
   Set oCfg = sysConfig("IMP_AV")
   
   If CBool(oCfg.Value) = True Then
      cboImprimirAV.Text = "SIM"
   Else
      cboImprimirAV.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub AP_MostrarConfImpressao()
   Set oCfg = sysConfig("CONF_IMPRESSAO_AP")
   
   If CBool(oCfg.Value) = True Then
      cboConfirmaImpressaoAP.Text = "SIM"
   Else
      cboConfirmaImpressaoAP.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub MostrarConfBloqueioCliente()
   Set oCfg = sysConfig("BLOQUEIAR_CLIENTE")
   
   If CBool(oCfg.Value) = True Then
      Set oCfg = sysConfig("DIAS_BLOQUEIO")
      txtQuantDiasBloqueiar.Text = oCfg.Value
      cboClienteDebito.Text = "SIM"
   Else
      cboClienteDebito.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub ORC_MostrarConfImpressao()
   Set oCfg = sysConfig("CONF_IMPRESSAO_ORC")
   
   If CBool(oCfg.Value) = True Then
      cboConfirmaImpressaoORC.Text = "SIM"
   Else
      cboConfirmaImpressaoORC.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub AV_MostrarConfImpressao()
   Set oCfg = sysConfig("CONF_IMPRESSAO_AV")
   
   If CBool(oCfg.Value) = True Then
      cboConfirmaImpressaoAV.Text = "SIM"
   Else
      cboConfirmaImpressaoAV.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub MostrarFechamentoAP()
   Set oCfg = sysConfig("CONF_FECHAMENTO_AP")
   
   If CBool(oCfg.Value) = True Then
      cboConfFerchamentoAP.Text = "SIM"
   Else
      cboConfFerchamentoAP.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub MostrarFechamentoORC()
   Set oCfg = sysConfig("CONF_FECHAMENTO_ORC")
   
   If CBool(oCfg.Value) = True Then
      cboConfFerchamentoORC.Text = "SIM"
   Else
      cboConfFerchamentoORC.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub MostrarFechamentoAV()
   Set oCfg = sysConfig("CONF_FECHAMENTO_AV")
   
   If CBool(oCfg.Value) = True Then
      cboConfFerchamentoAV.Text = "SIM"
   Else
      cboConfFerchamentoAV.Text = "NÃO"
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub ORC_MostrarImp2()
   'Set oCfg = sysConfig("IMP2_MAQ_ORC")
   'cboAVMaqCupGuiORC.Text = oCfg.Value
   'Set oCfg = sysConfig("IMP2_COMPART_ORC")
   'cboAVImpCupGuiORC.Text = oCfg.Value
   'Set oCfg = Nothing
End Sub

Private Sub AV_MostrarImp2()
   'Set oCfg = sysConfig("IMP2_MAQ_AV")
   'cboAVMaqCupGui.Text = oCfg.Value
   'Set oCfg = sysConfig("IMP2_COMPART_AV")
   'cboAVImpCupGui.Text = oCfg.Value
   'Set oCfg = Nothing
End Sub

Private Sub AP_MostrarImp2()
   'Set oCfg = sysConfig("IMP2_MAQ_AP")
   'cboAVMaqCupGuiAP.Text = oCfg.Value
   'Set oCfg = sysConfig("IMP2_COMPART_AP")
   'cboAVImpCupGuiAP.Text = oCfg.Value
End Sub

Private Sub AP_MostrarImp3()
   'Set oCfg = sysConfig("IMP3_MAQ_AP")
   'cboAVMaqCupSerAP.Text = oCfg.Value
   'Set oCfg = sysConfig("IMP3_COMPART_AP")
   'cboAVImpCupSerAP.Text = oCfg.Value
   'Set oCfg = Nothing
End Sub

Private Sub ORC_MostrarImp3()
   'Set oCfg = sysConfig("IMP3_MAQ_ORC")
   'cboAVMaqCupSerORC.Text = oCfg.Value
   'Set oCfg = sysConfig("IMP3_COMPART_ORC")
   'cboAVImpCupSerORC.Text = oCfg.Value
   'Set oCfg = Nothing
End Sub

Private Sub AV_MostrarImp3()
   'Set oCfg = sysConfig("IMP3_MAQ_AV")
   'cboAVMaqCupSer.Text = oCfg.Value
   'Set oCfg = sysConfig("IMP3_COMPART_AV")
   'cboAVImpCupSer.Text = oCfg.Value
   'Set oCfg = Nothing
End Sub

Private Sub AP_MostrarTipoImpressao()
   Set oCfg = sysConfig("IMPRIMIR_AP")
   
   txtTipoImpressaoAP.Text = oCfg.Value
   If txtTipoImpressaoAP.Text = 1 Then
      cboTipoImpressaoAP.Text = "FOLHA"
   ElseIf txtTipoImpressaoAP.Text = 2 Then
      cboTipoImpressaoAP.Text = "FOLHA"
   ElseIf txtTipoImpressaoAP.Text = 3 Then
      cboTipoImpressaoAP.Text = "CUPOM"
   Else
      Exit Sub
   End If
   
   Set oCfg = Nothing
End Sub

Private Sub ORC_MostrarTipoImpressao()
   Set oCfg = sysConfig("IMPRIMIR_ORC")
   
   txtTipoImpressaoORC.Text = oCfg.Value
   If txtTipoImpressaoORC.Text = 1 Then
      cboTipoImpressaoORC.Text = "FOLHA"
   ElseIf txtTipoImpressaoORC.Text = 2 Then
      cboTipoImpressaoORC.Text = "FOLHA"
   ElseIf txtTipoImpressaoORC.Text = 3 Then
      cboTipoImpressaoORC.Text = "CUPOM"
   Else
      Exit Sub
   End If
End Sub

Private Sub AV_MostrarTipoImpressao()
   Set oCfg = sysConfig("IMPRIMIR_AV")
   
   txtTipoImpressaoAV.Text = oCfg.Value
    If txtTipoImpressaoAV.Text = 1 Then
        cboTipoImpressaoAV.Text = "FOLHA"
    ElseIf txtTipoImpressaoAV.Text = 2 Then
        cboTipoImpressaoAV.Text = "FOLHA"
    ElseIf txtTipoImpressaoAV.Text = 3 Then
        cboTipoImpressaoAV.Text = "CUPOM"
    Else
        Exit Sub
    End If
End Sub

Private Sub cboClienteDebito_Change()
If cboClienteDebito.Text = "SIM" Then
    lblDiasBloqueio.Enabled = True
    txtQuantDiasBloqueiar.Enabled = True
Else
    lblDiasBloqueio.Enabled = False
    txtQuantDiasBloqueiar.Enabled = False
End If
End Sub

Private Sub cboClienteDebito_GotFocus()
Dim var_Texto As String
var_Texto = cboClienteDebito.Text
   cboClienteDebito.Clear
   cboClienteDebito.AddItem "SIM"
   cboClienteDebito.AddItem "NÃO"
cboClienteDebito.Text = var_Texto
End Sub


Private Sub cboConfFerchamentoAP_GotFocus()
Dim var_Texto As String
var_Texto = cboConfFerchamentoAP.Text
   cboConfFerchamentoAP.Clear
   cboConfFerchamentoAP.AddItem "SIM"
   cboConfFerchamentoAP.AddItem "NÃO"
cboConfFerchamentoAP.Text = var_Texto
End Sub


Private Sub cboConfFerchamentoAV_GotFocus()
Dim var_Texto As String
var_Texto = cboConfFerchamentoAV.Text
   cboConfFerchamentoAV.Clear
   cboConfFerchamentoAV.AddItem "SIM"
   cboConfFerchamentoAV.AddItem "NÃO"
cboConfFerchamentoAV.Text = var_Texto
End Sub


Private Sub cboConfFerchamentoORC_GotFocus()
Dim var_Texto As String
var_Texto = cboConfFerchamentoORC.Text
   cboConfFerchamentoORC.Clear
   cboConfFerchamentoORC.AddItem "SIM"
   cboConfFerchamentoORC.AddItem "NÃO"
cboConfFerchamentoORC.Text = var_Texto
End Sub


Private Sub cboConfirmaImpressaoAP_GotFocus()
Dim var_Texto As String
var_Texto = cboConfirmaImpressaoAP.Text
   cboConfirmaImpressaoAP.Clear
   cboConfirmaImpressaoAP.AddItem "SIM"
   cboConfirmaImpressaoAP.AddItem "NÃO"
cboConfirmaImpressaoAP.Text = var_Texto
End Sub


Private Sub cboConfirmaImpressaoAV_GotFocus()
Dim var_Texto As String
var_Texto = cboConfirmaImpressaoAV.Text
   cboConfirmaImpressaoAV.Clear
   cboConfirmaImpressaoAV.AddItem "SIM"
   cboConfirmaImpressaoAV.AddItem "NÃO"
cboConfirmaImpressaoAV.Text = var_Texto
End Sub


Private Sub cboConfirmaImpressaoORC_GotFocus()
Dim var_Texto As String
var_Texto = cboConfirmaImpressaoORC.Text
   cboConfirmaImpressaoORC.Clear
   cboConfirmaImpressaoORC.AddItem "SIM"
   cboConfirmaImpressaoORC.AddItem "NÃO"
cboConfirmaImpressaoORC.Text = var_Texto
End Sub


Private Sub cboEstoqueNegativo_GotFocus()
Dim var_Texto As String
var_Texto = cboEstoqueNegativo.Text
   cboEstoqueNegativo.Clear
   cboEstoqueNegativo.AddItem "SIM"
   cboEstoqueNegativo.AddItem "NÃO"
cboEstoqueNegativo.Text = var_Texto
End Sub


Private Sub cboHabilitarOS_GotFocus()
Dim var_Texto As String
var_Texto = cboHabilitarOS.Text
   cboHabilitarOS.Clear
   cboHabilitarOS.AddItem "SIM"
   cboHabilitarOS.AddItem "NÃO"
cboHabilitarOS.Text = var_Texto
End Sub


Private Sub cboIdentificarMaquina_GotFocus()
Dim var_Texto As String
var_Texto = cboIdentificarMaquina.Text
   cboIdentificarMaquina.Clear
   cboIdentificarMaquina.AddItem "SIM"
   cboIdentificarMaquina.AddItem "NÃO"
cboIdentificarMaquina.Text = var_Texto
End Sub


Private Sub cboIdentVendedor_GotFocus()
Dim var_Texto As String
var_Texto = cboIdentVendedor.Text
   cboIdentVendedor.Clear
   cboIdentVendedor.AddItem "LOGIN"
   cboIdentVendedor.AddItem "CÓD. FUNC."
cboIdentVendedor.Text = var_Texto
End Sub


Private Sub cboIdentVendedor_LostFocus()
If cboIdentVendedor.Text = "LOGIN" Then
   txtTipoIndPDV.Text = "1"
ElseIf cboIdentVendedor.Text = "CÓD. FUNC." Then
   txtTipoIndPDV.Text = "2"
End If
End Sub


Private Sub cboImpGeral_GotFocus()
Dim prtImpressora As Printer

  On Error GoTo PreencheImpressora_Error

cboImpGeral.Clear

For Each prtImpressora In Printers
  cboImpGeral.AddItem prtImpressora.DeviceName
Next

Set prtImpressora = Nothing

  On Error GoTo 0
  Exit Sub

PreencheImpressora_Error:
    MsgBox "Erro número : " & Str$(Err.Number) & "  --> Selecione uma impressora !!! "
  'MsgBox  Error   & Err.Number &   (  & Err.Description &  ) in procedure PreencheImpressora of Módulo basImprimeDoctos
  Err.Clear
End Sub


Private Sub cboImpMat_GotFocus()
Dim prtImpressora As Printer

  On Error GoTo PreencheImpressora_Error

cboImpMat.Clear

For Each prtImpressora In Printers
  cboImpMat.AddItem prtImpressora.DeviceName
Next

Set prtImpressora = Nothing

  On Error GoTo 0
  Exit Sub

PreencheImpressora_Error:
    MsgBox "Erro número : " & Str$(Err.Number) & "  --> Selecione uma impressora !!! "
  'MsgBox  Error   & Err.Number &   (  & Err.Description &  ) in procedure PreencheImpressora of Módulo basImprimeDoctos
  Err.Clear
End Sub


Private Sub cboImpNFCe_GotFocus()
Dim prtImpressora As Printer

  On Error GoTo PreencheImpressora_Error

cboImpNFCe.Clear

For Each prtImpressora In Printers
  cboImpNFCe.AddItem prtImpressora.DeviceName
Next

Set prtImpressora = Nothing

  On Error GoTo 0
  Exit Sub

PreencheImpressora_Error:
    MsgBox "Erro número : " & Str$(Err.Number) & "  --> Selecione uma impressora !!! "
  'MsgBox  Error   & Err.Number &   (  & Err.Description &  ) in procedure PreencheImpressora of Módulo basImprimeDoctos
  Err.Clear
End Sub


Private Sub cboImpNFiscal_GotFocus()
Dim prtImpressora As Printer

  On Error GoTo PreencheImpressora_Error

cboImpNFiscal.Clear

For Each prtImpressora In Printers
  cboImpNFiscal.AddItem prtImpressora.DeviceName
Next

Set prtImpressora = Nothing

  On Error GoTo 0
  Exit Sub

PreencheImpressora_Error:
    MsgBox "Erro número : " & Str$(Err.Number) & "  --> Selecione uma impressora !!! "
  'MsgBox  Error   & Err.Number &   (  & Err.Description &  ) in procedure PreencheImpressora of Módulo basImprimeDoctos
  Err.Clear
End Sub


Private Sub cboImprimirAP_GotFocus()
Dim var_Texto As String
var_Texto = cboImprimirAP.Text
   cboImprimirAP.Clear
   cboImprimirAP.AddItem "SIM"
   cboImprimirAP.AddItem "NÃO"
cboImprimirAP.Text = var_Texto
End Sub


Private Sub cboImprimirAV_GotFocus()
Dim var_Texto As String
var_Texto = cboImprimirAV.Text
   cboImprimirAV.Clear
   cboImprimirAV.AddItem "SIM"
   cboImprimirAV.AddItem "NÃO"
cboImprimirAV.Text = var_Texto
End Sub


Private Sub cboImprimirORC_GotFocus()
Dim var_Texto As String
var_Texto = cboImprimirORC.Text
   cboImprimirORC.Clear
   cboImprimirORC.AddItem "SIM"
   cboImprimirORC.AddItem "NÃO"
cboImprimirORC.Text = var_Texto
End Sub


Private Sub cboIncluirPrecos_GotFocus()
Dim var_Texto As String
var_Texto = cboIncluirPrecos.Text
   cboIncluirPrecos.Clear
   cboIncluirPrecos.AddItem "SIM"
   cboIncluirPrecos.AddItem "NÃO"
cboIncluirPrecos.Text = var_Texto
End Sub


Private Sub cboNotaEntregaAP_GotFocus()
Dim var_Texto As String
var_Texto = cboNotaEntregaAP.Text
   cboNotaEntregaAP.Clear
   cboNotaEntregaAP.AddItem "SIM"
   cboNotaEntregaAP.AddItem "NÃO"
cboNotaEntregaAP.Text = var_Texto
End Sub


Private Sub cboNotaEntregaAV_GotFocus()
Dim var_Texto As String
var_Texto = cboNotaEntregaAV.Text
   cboNotaEntregaAV.Clear
   cboNotaEntregaAV.AddItem "SIM"
   cboNotaEntregaAV.AddItem "NÃO"
cboNotaEntregaAV.Text = var_Texto
End Sub


Private Sub cboTipoEmpresa_GotFocus()
Dim var_Texto As String
var_Texto = cboTipoEmpresa.Text
   cboTipoEmpresa.Clear
   cboTipoEmpresa.AddItem "Varejo"
   cboTipoEmpresa.AddItem "Farmacia"
   cboTipoEmpresa.AddItem "Restaurante/Lannchonete"
   cboTipoEmpresa.AddItem "Sapataria/Vestuário"
   cboTipoEmpresa.AddItem "Autopeça/Motopeça"
   cboTipoEmpresa.AddItem "Academia"
   cboTipoEmpresa.AddItem "Escola"
   cboTipoEmpresa.AddItem "Consultorio"
cboTipoEmpresa.Text = var_Texto
End Sub


Private Sub cboTipoEmpresa_Validate(Cancel As Boolean)
If cboTipoEmpresa.Text = "Varejo" Then
   txtTipoCadastroProduto.Text = "1"
ElseIf cboTipoEmpresa.Text = "Farmacia" Then
   txtTipoCadastroProduto.Text = "2"
ElseIf cboTipoEmpresa.Text = "Restaurante/Lannchonete" Then
   txtTipoCadastroProduto.Text = "3"
ElseIf cboTipoEmpresa.Text = "Sapataria/Vestuário" Then
   txtTipoCadastroProduto.Text = "4"
ElseIf cboTipoEmpresa.Text = "Autopeça/Motopeça" Then
   txtTipoCadastroProduto.Text = "5"
ElseIf cboTipoEmpresa.Text = "Academia" Then
   txtTipoCadastroProduto.Text = "6"
ElseIf cboTipoEmpresa.Text = "Escola" Then
   txtTipoCadastroProduto.Text = "7"
ElseIf cboTipoEmpresa.Text = "Consultorio" Then
   txtTipoCadastroProduto.Text = "8"
Else
   txtTipoCadastroProduto.Text = "1"
End If
End Sub


Private Sub cboTipoImpressaoAP_GotFocus()
Dim var_Texto As String
var_Texto = cboTipoImpressaoAP.Text
   cboTipoImpressaoAP.Clear
   cboTipoImpressaoAP.AddItem "FOLHA"
   cboTipoImpressaoAP.AddItem "CUPOM"
cboTipoImpressaoAP.Text = var_Texto
End Sub


Private Sub cboTipoImpressaoAP_LostFocus()
If cboTipoImpressaoAP.Text = "FOLHA" Then
   txtTipoImpressaoAP.Text = "1"
ElseIf cboTipoImpressaoAP.Text = "CUPOM" Then
   txtTipoImpressaoAP.Text = "3"
End If
End Sub


Private Sub cboTipoImpressaoAV_GotFocus()
Dim var_Texto As String
var_Texto = cboTipoImpressaoAV.Text
   cboTipoImpressaoAV.Clear
   cboTipoImpressaoAV.AddItem "FOLHA"
   cboTipoImpressaoAV.AddItem "CUPOM"
cboTipoImpressaoAV.Text = var_Texto
End Sub


Private Sub cboTipoImpressaoAV_LostFocus()
If cboTipoImpressaoAV.Text = "FOLHA" Then
   txtTipoImpressaoAV.Text = "1"
ElseIf cboTipoImpressaoAV.Text = "CUPOM" Then
   txtTipoImpressaoAV.Text = "3"
End If
End Sub


Private Sub cboTipoImpressaoORC_GotFocus()
Dim var_Texto As String
var_Texto = cboTipoImpressaoORC.Text
   cboTipoImpressaoORC.Clear
   cboTipoImpressaoORC.AddItem "FOLHA"
   cboTipoImpressaoORC.AddItem "CUPOM"
cboTipoImpressaoORC.Text = var_Texto
End Sub


Private Sub cboTipoImpressaoORC_LostFocus()
If cboTipoImpressaoORC.Text = "FOLHA" Then
   txtTipoImpressaoORC.Text = "1"
ElseIf cboTipoImpressaoORC.Text = "CUPOM" Then
   txtTipoImpressaoORC.Text = "3"
End If
End Sub


Private Sub cboTipoOS_GotFocus()
Dim var_Texto As String
var_Texto = cboTipoOS.Text
   cboTipoOS.Clear
   cboTipoOS.AddItem "Automóveis"
   cboTipoOS.AddItem "Motocicletas"
   cboTipoOS.AddItem "Motores"
   cboTipoOS.AddItem "Comunicação Visual"
   cboTipoOS.AddItem "Informática"
cboTipoOS.Text = var_Texto
End Sub


Private Sub BKP_Mostrar()
   
   On Error Resume Next
   
   Set oCfg = sysConfig("BACKUP_PASTA")
   txtPastaBackup.Text = oCfg.Value
   
   Set oCfg = sysConfig("BACKUP_HORARIO")
   txtBackupHorario.Text = oCfg.Value
   
   Set oCfg = sysConfig("BACKUP_AUTOMATICO")
   chkBackupAutomatico.Value = Abs(oCfg.Value)
   
   Set oCfg = Nothing

End Sub

Private Sub cboUsaNFCe_GotFocus()
Dim var_Texto As String
var_Texto = cboUsaNFCe.Text
   cboUsaNFCe.Clear
   cboUsaNFCe.AddItem "SIM"
   cboUsaNFCe.AddItem "NÃO"
cboUsaNFCe.Text = var_Texto
End Sub


Private Sub cboValorVenda_GotFocus()
Dim var_Texto As String
var_Texto = cboValorVenda.Text
   cboValorVenda.Clear
   cboValorVenda.AddItem "1 - Único"
   cboValorVenda.AddItem "2 - Multiplus"
cboValorVenda.Text = var_Texto
End Sub


Private Sub cboValorVenda_LostFocus()
If cboValorVenda.Text = "1 - Único" Then
    txtValorVenda.Text = 1
ElseIf cboValorVenda.Text = "2 - Multiplus" Then
    txtValorVenda.Text = 2
Else
    txtValorVenda.Text = 0
End If
End Sub


Private Sub Balanca_Mostrar()
   On Error Resume Next
   
   Set oCfg = sysConfig("PDV_BALANCA_MODELO")
   ComBalancaModelo.Text = oCfg.Value
   
   Set oCfg = sysConfig("PDV_BALANCA_PORTA")
   cboBalancaPorta.Text = oCfg.Value
   
   Set oCfg = Nothing
End Sub

Private Sub chameleonButton1_Click()
Dim sSQL As String
'sSQL = "UPDATE PEDIDOS SET PEDIDOS.ENTRADA = PARCELAS.VALOR_FINAL FROM PEDIDOS INNER JOIN PARCELAS ON PEDIDOS.COD_PEDIDO = PARCELAS.COD_PEDIDO WHERE PEDIDOS.TIPO_PAGAMENTO = 'À PRAZO' AND PEDIDOS.DATA_COMPRA = PARCELAS.PAGAMENTO AND PARCELAS.NUMERO = 1"
'dbData.Execute sSQL

sSQL = "UPDATE PEDIDOS SET PEDIDOS.ORCAMENTO = 0 FROM PEDIDOS"
dbData.Execute sSQL

sSQL = "UPDATE PEDIDOS SET PEDIDOS.REABERTO = 0 FROM PEDIDOS"
dbData.Execute sSQL
End Sub


Private Sub cmdBuscarLogo_Click()
CommonDialog1.Filter = "Imagens JPG(*.jpg)|*.jpg"
CommonDialog1.ShowOpen
txtCaminhoCupom.Text = CommonDialog1.FileName
End Sub

Private Sub cmdBuscarPlano_Click()
CommonDialog1.Filter = "Imagens JPG(*.jpg)|*.jpg"
CommonDialog1.ShowOpen
txtCaminho.Text = CommonDialog1.FileName
End Sub

Private Sub cmdSalvarBalanca_Click()
AtualizarBalanca
End Sub

Private Sub cmdSalvarGeral_Click()
AtualizarJuros
AtualizarTipoEmpresa
AtualizarHabilitarOS
AtualizarTipoOS
AtualizarIncluirPreco
AtualizarNomeImpGeral
AtualizarNomeImpMat
AtualizarNomeImpNFiscal
AtualizarNomeImpNFCe
AtualizarUsarNFCe
AtualizarValorVenda
AtualizarBackup
End Sub

Private Sub cmdSalvarImpressao_Click()
AtualizarAPDesc
AtualizarAPImprimir
AtualizarAPConfImpressao
AtualizarAPEntregar
AtualizarAPNumCopias
AtualizarAPTipoImpressao

AtualizarAVDesc
AtualizarAVImprimir
AtualizarAVConfImpressao
AtualizarAVEntregar
AtualizarAVNumCopias
AtualizarAVTipoImpressao

AtualizarORCImprimir
AtualizarORCConfImpressao
AtualizarORCTipoImpressao
AtualizarORCNumCopias
AtualizarOrcDesc
End Sub


Private Sub cmdSalvarPDV_Click()
AtualizaFundoPDV
AtualizarImgCupom
AtualizarIndentPDV
AtualizarIdentMaquina
AtualizarBloquearCliente
AtualizarVenderNegativo
AtualizarConfFechamentoAV
AtualizarConfFechamentoAP
AtualizarConfFechamentoORC
End Sub


Private Sub Command1_Click()
Dim sSQL As String

'Atualiza a base de dados
sSQL = "UPDATE cliente SET CodigoIBGE = '2211209'"
dbData.Execute sSQL

'Atualiza a base de dados
sSQL = "UPDATE produtos SET ICMSCST = '102'"
dbData.Execute sSQL

'Atualiza a base de dados
sSQL = "UPDATE produtos SET CFOP = '5102'"
dbData.Execute sSQL

'Atualiza a base de dados
sSQL = "UPDATE produtos SET COFINSCST = '08'"
dbData.Execute sSQL

'Atualiza a base de dados
sSQL = "UPDATE produtos SET PISCST = '08'"
dbData.Execute sSQL
End Sub

Private Sub Command11_Click()
Dim sSQL As String

'Atualiza a base de dados
sSQL = "UPDATE cliente SET IE = ''"
dbData.Execute sSQL
End Sub

Private Sub Command2_Click()
Dim sSQL As String
sSQL = "INSERT INTO USUARIO (CODIGO, LOGIN) SELECT CODIGO, APELIDO FROM FUNCIONARIO"
dbData.Execute sSQL
End Sub

Private Sub Command3_Click()
Dim sSQL As String
sSQL = "UPDATE PEDIDOS SET PEDIDOS.ORCAMENTO = 0 FROM PEDIDOS"
dbData.Execute sSQL
End Sub

Private Sub Command4_Click()
Dim sSQL As String
sSQL = "UPDATE produtos SET QUANT_ESTOQUE = 1000"
dbData.Execute sSQL
End Sub

Private Sub Command7_Click()
Dim sSQL As String
sSQL = "update parcelas set pagamento = data, Status = 1, valor_final = valor, hora = '" & Format(Now, ocHORA) & "', forma_pgto = 'DINHEIRO', maquina = 'CAIXA01' Where (select pedidos.pagamento from pedidos where pedidos.cod_pedido = parcelas.cod_pedido) = 'CARTAO'"
dbData.Execute sSQL
End Sub


Private Sub Form_Load()
   Set moCombo = New cComboHelper

'GUIA: GERAL
Mostrar_Tipo_Empresa
Mostrar_Dados_Juros
Mostrar_OS
Mostrar_Tipo_OS
BKP_Mostrar
MostrarIncluirPreco
Mostrar_ImpNomeGeral
Mostrar_ImpNomeMat
Mostrar_ImpNomeNFiscal
Mostrar_ImpNomeNFCe
Mostrar_TipoValorVenda
Mostrar_UsarNFCe
 
'GUIA: BALANÇA
   Balanca_Mostrar

'GUIA: PDV
Mostrar_Fundo
Mostrar_LogoCupom
MostrarConfBloqueioCliente
MostrarEstoqueNegativo
Mostrar_Tipo_Identificacao
MostrarIdentMaquina
MostrarFechamentoAV
MostrarFechamentoAP
MostrarFechamentoORC
   
'GUIA: IMPRESSÃO
AV_MostrarImp
AV_MostrarConfImpressao
AV_MostrarEntrega
AV_MostrarTipoImpressao
AV_Mostrar_Desc
AV_Mostrar_Copia

AP_MostrarImp
AP_MostrarConfImpressao
AP_MostrarEntrega
AP_MostrarTipoImpressao
AP_Mostrar_Desc
AP_Mostrar_Copia

ORC_MostrarImp
ORC_MostrarConfImpressao
ORC_MostrarTipoImpressao
ORC_Mostrar_Desc
ORC_Mostrar_Copia
   
'MOSTRAR FORM
   SSTab1.Tab = 0
   StatusBar1.Panels(3).Text = Format(Date, "dd/mm/yy")
   Caminho = appPathApp
End Sub

Private Sub ORC_Mostrar_Desc()
   Set oCfg = sysConfig("DESC_ORC")
   txtValorDescORC.Text = Format(oCfg.Value, "##,##0.00")
   Set oCfg = Nothing
End Sub

Private Sub AV_Mostrar_Desc()
   Set oCfg = sysConfig("DESC_AV")
   txtValorDescAV.Text = Format(oCfg.Value, "##,##0.00")
   Set oCfg = Nothing
End Sub

Private Sub AP_Mostrar_Desc()
   Set oCfg = sysConfig("DESC_AP")
   txtValorDescAP.Text = Format(oCfg.Value, "##,##0.00")
   Set oCfg = Nothing
End Sub

Private Sub Mostrar_Dados_Juros()
Set oCfg = sysConfig("JUROS_MES")
txtJurosMes.Text = Format(oCfg.Value, "##,##0.00")
Set oCfg = sysConfig("JUROS_DIA")
txtJuroDia.Text = Format(oCfg.Value, "##,##0.00")
Set oCfg = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set moCombo = Nothing
End Sub


Private Sub lblPROCURARPastaBackup_Click()
Dim bi As BrowseInfo 'declara as variaveis
Dim rtn&
Dim pidl&
Dim path As String
Dim pos As Integer
Dim t As Long, SpecIn As String, saida As String

    bi.hOwner = Me.hwnd 'centraliza o dialogo na tela
    bi.lpszTitle = "Procura destino do Backup..." 'define o titulo do texto
    bi.ulFlags = BIF_RETURNONLYFSDIRS 'o tipo de pasta para retornar
    pidl& = SHBrowseForFolder(bi) 'exibe o dialogo
    
    path = Space(512) 'define o tamanho maximo
    t = SHGetPathFromIDList(ByVal pidl&, ByVal path) 'obtem o caminho selecionado
    
    pos% = InStr(path$, Chr$(0)) 'extrai o caminho da string
    SpecIn = Left(path$, pos - 1) 'define o caminho extraido
    
    If Right$(SpecIn, 1) = "\" Then 'esteja certo de que a barra "\" esta no fim do caminho
       saida = SpecIn 'se nao estiver , nao faça nada
    Else 'senao
       saida = SpecIn + "\" 'inclui a barra "\" no fim do caminho
    End If
    
    txtPastaBackup.Text = saida
End Sub


Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 4 Then
    If Tela_Principal.StatusBar1.Panels(2).Text <> "PROGRAMADOR" Then MsgBox "Somento o programador por executar essa tarefa!", vbInformation, "Aviso do Sistema": SSTab1.Tab = 0: Exit Sub
End If
End Sub

Private Sub txtJuroDia_GotFocus()
   SelectControl txtJuroDia
End Sub

Private Sub txtJurosMes_GotFocus()
   SelectControl txtJurosMes
End Sub

Private Sub txtJurosMes_LostFocus()
   If txtJurosMes.Text = "" Then Exit Sub
   txtJurosMes.Text = Format(txtJurosMes, "##,##0.00")
   txtJuroDia.Text = Format((txtJurosMes / 30), "##,##0.00")
End Sub

Private Sub txtNumCopia_GotFocus()
   SelectControl txtNumCopia
End Sub

Private Sub txtNumCopiaAP_GotFocus()
   SelectControl txtNumCopiaAP
End Sub

Private Sub txtNumCopiaORC_GotFocus()
   SelectControl txtNumCopiaORC
End Sub

Private Sub txtValorDescAP_GotFocus()
   SelectControl txtValorDescAP
End Sub

Private Sub txtValorDescAP_LostFocus()
   If txtValorDescAP.Text = "" Then Exit Sub
   txtValorDescAP.Text = Format(txtValorDescAP, "##,##0.00")
End Sub

Private Sub txtValorDescAV_GotFocus()
   SelectControl txtValorDescAV
End Sub

Private Sub txtValorDescAV_LostFocus()
   If txtValorDescAV.Text = "" Then Exit Sub
   txtValorDescAV.Text = Format(txtValorDescAV, "##,##0.00")
End Sub

Private Sub txtValorDescORC_GotFocus()
   SelectControl txtValorDescORC
End Sub

Private Sub txtValorDescORC_LostFocus()
   If txtValorDescORC.Text = "" Then Exit Sub
   txtValorDescORC.Text = Format(txtValorDescORC, "##,##0.00")
End Sub

Private Sub UNID_Click()
Dim sSQL As String

'Atualiza a base de dados
sSQL = "UPDATE PRODUTOS SET UNID_MEDIDA = 'UN' WHERE UNID_MEDIDA = 'UNID'"
dbData.Execute sSQL
End Sub


