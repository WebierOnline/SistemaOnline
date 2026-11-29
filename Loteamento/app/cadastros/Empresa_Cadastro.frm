VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "ChamaleonBtn.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form Empresa_Cadastro 
   Caption         =   "LICENÇA"
   ClientHeight    =   7725
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10890
   Icon            =   "Empresa_Cadastro.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7725
   ScaleWidth      =   10890
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   915
      Left            =   60
      ScaleHeight     =   885
      ScaleWidth      =   10725
      TabIndex        =   64
      Top             =   60
      Width           =   10755
      Begin VB.TextBox txtCodPedido 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Left            =   8940
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   120
         Width           =   855
      End
      Begin VB.Image Image1 
         Height          =   900
         Left            =   480
         Picture         =   "Empresa_Cadastro.frx":23D2
         Top             =   60
         Width           =   615
      End
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "LICENÇA"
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
         Left            =   1320
         TabIndex        =   66
         Top             =   240
         Width           =   1380
      End
   End
   Begin VB.Frame FraConfiguraçãoFiscal 
      Caption         =   "Configuração Fiscal"
      Height          =   3495
      Left            =   4560
      TabIndex        =   44
      Top             =   1080
      Width           =   6255
      Begin ChamaleonBtn.chameleonButton ChaConfigurarDLL 
         Height          =   615
         Left            =   3960
         TabIndex        =   59
         Top             =   2640
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Configurar DLL"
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
         MICON           =   "Empresa_Cadastro.frx":30DC
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.TextBox txtAmbienteNF 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3000
         TabIndex        =   17
         Top             =   360
         Width           =   375
      End
      Begin VB.TextBox txtpICMSSN 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5280
         TabIndex        =   18
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtNFCeCSC 
         Height          =   315
         Left            =   2520
         TabIndex        =   24
         Top             =   2160
         Width           =   3615
      End
      Begin VB.TextBox txtNFCeIDToken 
         Height          =   315
         Left            =   1080
         MaxLength       =   6
         TabIndex        =   23
         Top             =   2160
         Width           =   975
      End
      Begin VB.TextBox txtLicencaDLL 
         Height          =   315
         Left            =   1080
         TabIndex        =   22
         Top             =   1800
         Width           =   5055
      End
      Begin VB.CommandButton cmdCertificadoDigital 
         Caption         =   "..."
         Height          =   315
         Left            =   5850
         TabIndex        =   49
         Top             =   1440
         Width           =   315
      End
      Begin VB.TextBox txtCertificadoDigital 
         Height          =   315
         Left            =   1080
         TabIndex        =   21
         Top             =   1440
         Width           =   4695
      End
      Begin VB.CommandButton cmdDiretorioXML 
         Caption         =   "..."
         Height          =   315
         Left            =   5850
         TabIndex        =   47
         Top             =   1080
         Width           =   315
      End
      Begin VB.TextBox txtDiretorioXML 
         Height          =   315
         Left            =   1080
         TabIndex        =   20
         Top             =   1080
         Width           =   4695
      End
      Begin VB.TextBox txtCRT 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1080
         MaxLength       =   1
         TabIndex        =   19
         Top             =   720
         Width           =   375
      End
      Begin VB.TextBox txtCodigoIBGE 
         Height          =   315
         Left            =   1080
         MaxLength       =   7
         TabIndex        =   16
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lblAmbienteStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ambiente"
         Height          =   195
         Left            =   3480
         TabIndex        =   57
         Top             =   400
         Width           =   660
      End
      Begin VB.Label lblAmbiente 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ambiente"
         Height          =   195
         Left            =   2280
         TabIndex        =   56
         Top             =   400
         Width           =   660
      End
      Begin VB.Label lblAliqSN 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "% Aliq SN"
         Height          =   195
         Left            =   4560
         TabIndex        =   55
         Top             =   405
         Width           =   690
      End
      Begin VB.Label lblCRTNome 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CRT"
         Height          =   195
         Left            =   1560
         TabIndex        =   54
         Top             =   760
         Width           =   330
      End
      Begin VB.Label lblCSC 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CSC"
         Height          =   195
         Left            =   2160
         TabIndex        =   53
         Top             =   2205
         Width           =   315
      End
      Begin VB.Label lblIDToken 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID Token"
         Height          =   195
         Left            =   120
         TabIndex        =   52
         Top             =   2200
         Width           =   675
      End
      Begin VB.Label lblLicençaDLL 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Licença DLL"
         Height          =   195
         Left            =   120
         TabIndex        =   51
         Top             =   1840
         Width           =   915
      End
      Begin VB.Label lblCertDigital 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cert. Digital"
         Height          =   195
         Left            =   120
         TabIndex        =   50
         Top             =   1480
         Width           =   810
      End
      Begin VB.Label lblDirXML 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dir. XML"
         Height          =   195
         Left            =   120
         TabIndex        =   48
         Top             =   1120
         Width           =   615
      End
      Begin VB.Label lblCRT 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CRT"
         Height          =   195
         Left            =   120
         TabIndex        =   46
         Top             =   760
         Width           =   330
      End
      Begin VB.Label lblCódigoIBGE 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código IBGE"
         Height          =   195
         Left            =   120
         TabIndex        =   45
         Top             =   400
         Width           =   915
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5100
      Top             =   5340
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ChamaleonBtn.chameleonButton cmdSalvar 
      Height          =   675
      Left            =   4980
      TabIndex        =   26
      Top             =   4680
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   1191
      BTYPE           =   3
      TX              =   "&Salvar"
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
      BCOL            =   12632256
      BCOLO           =   12632256
      FCOL            =   0
      FCOLO           =   0
      MCOL            =   12632256
      MPTR            =   1
      MICON           =   "Empresa_Cadastro.frx":30F8
      PICN            =   "Empresa_Cadastro.frx":3114
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin VB.PictureBox Picture1 
      Height          =   6255
      Left            =   60
      ScaleHeight     =   6195
      ScaleWidth      =   4395
      TabIndex        =   30
      Top             =   1080
      Width           =   4455
      Begin VB.TextBox txtCodUF 
         Height          =   345
         Left            =   2100
         TabIndex        =   63
         Top             =   2460
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.TextBox txtCodCid 
         Height          =   345
         Left            =   4020
         TabIndex        =   62
         Top             =   2520
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.ComboBox cboCidade 
         Height          =   315
         Left            =   1320
         TabIndex        =   9
         Top             =   2850
         Width           =   2955
      End
      Begin VB.ComboBox cboEstado 
         Height          =   315
         Left            =   1320
         TabIndex        =   8
         Top             =   2520
         Width           =   795
      End
      Begin VB.TextBox txtNum 
         Height          =   285
         Left            =   1320
         MaxLength       =   40
         TabIndex        =   6
         Top             =   1920
         Width           =   675
      End
      Begin VB.TextBox txtIM 
         Height          =   285
         Left            =   1320
         MaxLength       =   40
         TabIndex        =   4
         Top             =   1320
         Width           =   1635
      End
      Begin VB.TextBox txtBairro 
         Height          =   285
         Left            =   1320
         TabIndex        =   7
         Top             =   2220
         Width           =   2895
      End
      Begin VB.TextBox txtCaminho 
         Height          =   285
         Left            =   1320
         MaxLength       =   200
         TabIndex        =   14
         Top             =   4380
         Width           =   2895
      End
      Begin VB.PictureBox picLogo 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1095
         Left            =   1320
         ScaleHeight     =   1065
         ScaleWidth      =   2865
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   4740
         Width           =   2895
      End
      Begin VB.TextBox txtEmail 
         Height          =   285
         Left            =   1320
         MaxLength       =   40
         TabIndex        =   13
         Top             =   4080
         Width           =   2895
      End
      Begin VB.TextBox txtIE 
         Height          =   285
         Left            =   1320
         MaxLength       =   40
         TabIndex        =   3
         Top             =   1020
         Width           =   1635
      End
      Begin VB.TextBox txtEndereco 
         Height          =   285
         Left            =   1320
         MaxLength       =   40
         TabIndex        =   5
         Top             =   1620
         Width           =   2895
      End
      Begin VB.TextBox txtFantasia 
         Height          =   285
         Left            =   1320
         MaxLength       =   40
         TabIndex        =   0
         Top             =   120
         Width           =   2895
      End
      Begin VB.TextBox txtRazao 
         Height          =   285
         Left            =   1320
         MaxLength       =   40
         TabIndex        =   1
         Top             =   420
         Width           =   2895
      End
      Begin MSMask.MaskEdBox mskCep 
         Height          =   285
         Left            =   1320
         TabIndex        =   12
         Top             =   3780
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskCNPJ 
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Top             =   720
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   503
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.ComboBox cboTipoDoc
         Height          =   315
         Left            =   3270
         Style           =   2  'Dropdown List
         TabIndex        =   99
         ToolTipText     =   "Escolha CNPJ (empresa) ou CPF (pessoa fisica)"
         Top             =   700
         Width           =   1000
      End
      Begin MSMask.MaskEdBox mskTelefone 
         Height          =   285
         Left            =   1320
         TabIndex        =   10
         Top             =   3180
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   503
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskCelular 
         Height          =   285
         Left            =   1320
         TabIndex        =   11
         Top             =   3480
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   503
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Num.:"
         Height          =   195
         Left            =   900
         TabIndex        =   61
         Top             =   1920
         Width           =   420
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Insc. Municipal:"
         Height          =   195
         Left            =   120
         TabIndex        =   60
         Top             =   1320
         Width           =   1110
      End
      Begin VB.Label lblBairro 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bairro:"
         Height          =   195
         Left            =   780
         TabIndex        =   58
         Top             =   2220
         Width           =   450
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Celular:"
         Height          =   195
         Left            =   720
         TabIndex        =   43
         Top             =   3480
         Width           =   525
      End
      Begin VB.Label lblProcurar 
         AutoSize        =   -1  'True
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
         Left            =   3120
         TabIndex        =   25
         Top             =   5880
         Width           =   1095
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Logomarca:"
         Height          =   285
         Left            =   420
         TabIndex        =   41
         Top             =   4380
         Width           =   840
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cep:"
         Height          =   285
         Left            =   900
         TabIndex        =   40
         Top             =   3780
         Width           =   330
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "E-mail:"
         Height          =   285
         Left            =   780
         TabIndex        =   39
         Top             =   4080
         Width           =   465
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
         Height          =   285
         Left            =   720
         TabIndex        =   38
         Top             =   2520
         Width           =   540
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fixo:"
         Height          =   195
         Left            =   900
         TabIndex        =   37
         Top             =   3180
         Width           =   330
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço:"
         Height          =   285
         Left            =   540
         TabIndex        =   36
         Top             =   1620
         Width           =   735
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
         Height          =   285
         Left            =   705
         TabIndex        =   35
         Top             =   2850
         Width           =   540
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CNPJ:"
         Height          =   285
         Left            =   795
         TabIndex        =   34
         Top             =   720
         Width           =   450
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Insc. Estadual:"
         Height          =   195
         Left            =   180
         TabIndex        =   33
         Top             =   1020
         Width           =   1050
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Razão:"
         Height          =   285
         Left            =   735
         TabIndex        =   32
         Top             =   420
         Width           =   510
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fantasia:"
         Height          =   285
         Left            =   600
         TabIndex        =   31
         Top             =   120
         Width           =   645
      End
   End
   Begin ChamaleonBtn.chameleonButton cmdAlterar 
      Height          =   675
      Left            =   6420
      TabIndex        =   27
      Top             =   4680
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   1191
      BTYPE           =   3
      TX              =   "&Alterar"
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
      BCOL            =   12632256
      BCOLO           =   12632256
      FCOL            =   0
      FCOLO           =   0
      MCOL            =   12632256
      MPTR            =   1
      MICON           =   "Empresa_Cadastro.frx":425E
      PICN            =   "Empresa_Cadastro.frx":427A
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdExcluir 
      Height          =   675
      Left            =   7860
      TabIndex        =   28
      Top             =   4680
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   1191
      BTYPE           =   3
      TX              =   "&Excluir"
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
      BCOL            =   12632256
      BCOLO           =   12632256
      FCOL            =   0
      FCOLO           =   0
      MCOL            =   12632256
      MPTR            =   1
      MICON           =   "Empresa_Cadastro.frx":4B54
      PICN            =   "Empresa_Cadastro.frx":4B70
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdFechar 
      Height          =   675
      Left            =   9300
      TabIndex        =   29
      Top             =   4680
      Width           =   1395
      _ExtentX        =   2461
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
      MICON           =   "Empresa_Cadastro.frx":4E8A
      PICN            =   "Empresa_Cadastro.frx":4EA6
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
      TabIndex        =   42
      Top             =   7455
      Width           =   10890
      _ExtentX        =   19209
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   14393
            Text            =   "Online.Info - Informática"
            TextSave        =   "Online.Info - Informática"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "18:38"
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
Attribute VB_Name = "Empresa_Cadastro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const BIF_RETURNONLYFSDIRS = 1
Private Const BIF_DONTGOBELOWDOMAIN = 2
Private Const MAX_PATH = 260

Private Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long
Private Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long
Private Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long

Private Type BrowseInfo
  hwndOwner As Long
  pIDLRoot As Long
  pszDisplayName As Long
  lpszTitle As Long
  ulFlags As Long
  lpfnCallback As Long
  lParam As Long
  iImage As Long
End Type

Private moCombo As cComboHelper
Private Caminho As String
Private mTipoDoc As String            'CNPJ ou CPF (cboTipoDoc)
Private mCarregandoDoc As Boolean     'True enquanto o campo e preenchido por codigo

Private Function Inserir_Dados() As Boolean
Dim sSQL As String

If txtCodigoIBGE.Text = "" Then txtCodigoIBGE.Text = 0
If txtCRT.Text = "" Then txtCRT.Text = 0
If txtAmbienteNF.Text = "" Then txtAmbienteNF.Text = 2
If txtpICMSSN.Text = "" Then txtpICMSSN.Text = 0

'Comando de inclusão
sSQL = "INSERT INTO empresa (" & _
   "fantasia, razao, cnpj, ie, endereco, cidade, estado, telefone, celular, cep, email, caminho, CodigoIBGE, CRT, DiretorioXML, CertificadoDigital, NFCeIDToken, NFCeCSC, LicencaDLL, BAIRRO, AmbienteNF, pCreditoICMSSimplesNacional, numero, InscricaoMunicipal) VALUES ('" & _
   txtFantasia.Text & "', '" & txtRazao.Text & "', '" & DocParaGravar() & "', '" & txtIE.Text & "', '" & _
   txtEndereco.Text & "', '" & cboCidade.Text & "', '" & cboEstado.Text & "', '" & mskTelefone.Text & "', '" & mskCelular.Text & "','" & _
   mskCep.Text & "', '" & txtEmail.Text & "', '" & txtCaminho.Text & "', " & txtCodigoIBGE.Text & ", " & txtCRT.Text & ", '" & txtDiretorioXML.Text & "', '" & txtCertificadoDigital.Text & "', '" & LPad(txtNFCeIDToken.Text, 6, "0") & "', '" & txtNFCeCSC.Text & "', '" & txtLicencaDLL.Text & "', '" & txtBairro.Text & "', " & txtAmbienteNF.Text & ", " & FSQL(txtpICMSSN.Text, 2) & ", " & txtNum.Text & ", '" & txtIM.Text & "')"

   'sSQL = "INSERT INTO empresa (" & _
      "fantasia = '" & txtFantasia.Text & "', " & _
      "razao = '" & txtRazao.Text & "', " & _
      "cnpj = '" & mskCNPJ.Text & "', " & _
      "ie = '" & txtIE.Text & "', " & _
      "endereco = '" & txtEndereco.Text & "', " & _
      "bairro = '" & txtBairro.Text & "', " & _
      "cidade = '" & cboCidade.Text & "', " & _
      "estado = '" & cboEstado.Text & "', " & _
      "telefone = '" & mskTelefone.Text & "', " & _
      "celular = '" & mskCelular.Text & "', " & _
      "cep = '" & mskCEP.Text & "', " & _
      "email = '" & txtEmail.Text & "', " & _
      "caminho = '" & txtCaminho.Text & "', " & _
      "CodigoIBGE = " & txtCodigoIBGE.Text & ", " & _
      "CRT = " & txtCRT.Text & ", " & _
      "DiretorioXML = '" & txtDiretorioXML.Text & "', " & _
      "CertificadoDigital = '" & txtCertificadoDigital.Text & "', " & _
      "NFCeIDToken = '" & LPad(txtNFCeIDToken.Text, 6, "0") & "', " & _
      "NFCeCSC = '" & txtNFCeCSC.Text & "', " & _
      "LicencaDLL = '" & txtLicencaDLL.Text & "', " & _
      "AmbienteNF = " & txtAmbienteNF.Text & ", " & _
      "pCreditoICMSSimplesNacional = " & FSQL(txtpICMSSN.Text, 2) & ", " & _
      "Numero = " & txtNum.Text & ", " & _
      "InscricaoMunicipal = '" & txtIM.Text & "' )"
'Retorna o resultado da atualização
Inserir_Dados = dbData.Execute(sSQL)
End Function

Private Function Atualizar_Dados() As Boolean
   'A atualização deve ser feita utilizando o comando UPDATE do sql
   'e não mais usando o método .Update do Recordset
   
   'Não se deve comparar se o campo está vazio ou não, pois dessa forma não
   'haverá atualização quando for necessário apagar alguma informação
   
   Dim sSQL As String
   
   If txtCodigoIBGE.Text = "" Then txtCodigoIBGE.Text = 0
   If txtCRT.Text = "" Then txtCRT.Text = 0
   If txtAmbienteNF.Text = "" Then txtAmbienteNF.Text = 2
   If txtpICMSSN.Text = "" Then txtpICMSSN.Text = 0
   
   'Comando de atualização
   sSQL = "UPDATE empresa SET " & _
      "fantasia = '" & txtFantasia.Text & "', " & _
      "razao = '" & txtRazao.Text & "', " & _
      "cnpj = '" & DocParaGravar() & "', " & _
      "ie = '" & txtIE.Text & "', " & _
      "endereco = '" & txtEndereco.Text & "', " & _
      "bairro = '" & txtBairro.Text & "', " & _
      "cidade = '" & cboCidade.Text & "', " & _
      "estado = '" & cboEstado.Text & "', " & _
      "telefone = '" & mskTelefone.Text & "', " & _
      "celular = '" & mskCelular.Text & "', " & _
      "cep = '" & mskCep.Text & "', " & _
      "email = '" & txtEmail.Text & "', " & _
      "caminho = '" & txtCaminho.Text & "', " & _
      "CodigoIBGE = " & txtCodigoIBGE.Text & ", " & _
      "CRT = " & txtCRT.Text & ", " & _
      "DiretorioXML = '" & txtDiretorioXML.Text & "', " & _
      "CertificadoDigital = '" & txtCertificadoDigital.Text & "', " & _
      "NFCeIDToken = '" & LPad(txtNFCeIDToken.Text, 6, "0") & "', " & _
      "NFCeCSC = '" & txtNFCeCSC.Text & "', " & _
      "LicencaDLL = '" & txtLicencaDLL.Text & "', " & _
      "AmbienteNF = " & txtAmbienteNF.Text & ", " & _
      "pCreditoICMSSimplesNacional = " & FSQL(txtpICMSSN.Text, 2) & ", " & _
      "Numero = " & txtNum.Text & ", " & _
      "InscricaoMunicipal = '" & txtIM.Text & "'"
   'Retorna o resultado da atualização
   Atualizar_Dados = dbData.Execute(sSQL)
End Function

Private Function CRT(sCRT As Integer) As String
Select Case sCRT
    Case 1
        CRT$ = "Simples Nacional"
    Case 2
        CRT$ = "Simples Nacional, excesso sublimite de receita bruta"
    Case 3
        CRT$ = "Regime Normal"
End Select
End Function

Private Sub Limpar_Objetos()
   txtFantasia.Text = ""
   txtRazao.Text = ""
   AplicarTipoDoc "CNPJ", ""
   txtIE.Text = ""
   txtEndereco.Text = ""
   txtBairro.Text = ""
   cboCidade.Text = ""
   cboEstado.Text = ""
   mskTelefone.Mask = ""
   mskTelefone.Text = ""
   mskCelular.Mask = ""
   mskCelular.Text = ""
   mskCep.Mask = ""
   mskCep.Text = ""
   txtEmail.Text = ""
   txtCaminho.Text = ""
   txtCodigoIBGE.Text = ""
   txtCRT.Text = ""
   txtCertificadoDigital.Text = ""
   txtDiretorioXML.Text = ""
   txtNFCeIDToken.Text = ""
   txtNFCeCSC.Text = ""
   txtLicencaDLL.Text = ""
   txtAmbienteNF.Text = ""
   txtpICMSSN.Text = ""
End Sub

Private Sub Mostrar_Dados(rTabela As ADODB.Recordset)
   Dim nroReg As Long
   
   If Not rTabela Is Nothing Then
      txtFantasia.Text = rTabela("fantasia")
      txtRazao.Text = rTabela("razao")
      MostrarDoc ValidateNull(rTabela("cnpj"))
      txtIE.Text = ValidateNull(rTabela("ie"))
      txtEndereco.Text = rTabela("endereco")
      txtBairro.Text = rTabela("bairro")
      cboCidade.Text = rTabela("cidade")
      cboEstado.Text = rTabela("estado")
      mskTelefone.Text = rTabela("telefone")
      mskCelular.Text = ValidateNull(rTabela("celular"))
      mskCep.Text = rTabela("cep")
      txtEmail.Text = ValidateNull(rTabela("email"))
      txtCaminho.Text = ValidateNull(rTabela("caminho"))
      txtCodigoIBGE.Text = rTabela("CodigoIBGE")
      txtCRT.Text = rTabela("CRT")
      txtDiretorioXML.Text = rTabela("DiretorioXML")
      txtCertificadoDigital.Text = rTabela("CertificadoDigital")
      txtNFCeIDToken.Text = rTabela("NFCeIDToken")
      txtNFCeCSC.Text = rTabela("NFCeCSC")
      txtLicencaDLL.Text = rTabela("LicencaDLL")
      txtAmbienteNF.Text = rTabela("AmbienteNF")
      txtpICMSSN.Text = Format(rTabela("pCreditoICMSSimplesNacional"), "#0.00")
      txtNum.Text = rTabela("Numero")
      txtIM.Text = rTabela("InscricaoMunicipal")
      nroReg = rTabela.RecordCount
   Else
      nroReg = 0
   End If
   
   On Local Error Resume Next
   If Not IsNull(rTabela("caminho")) Then Set picLogo.Picture = LoadPicture(rTabela("caminho"))
   lblCRTNome.Caption = CRT(txtCRT.Text)
   If Not Vazio(txtAmbienteNF.Text) Then
      If Val(txtAmbienteNF.Text) = 1 Then lblAmbienteStatus.Caption = "Produção"
      If Val(txtAmbienteNF.Text) = 2 Then lblAmbienteStatus.Caption = "Homologação"
   End If
   
   cmdSalvar.Enabled = Not (nroReg >= 1)
   cmdAlterar.Enabled = (nroReg >= 1)
   cmdExcluir.Enabled = (nroReg >= 1)
End Sub

Private Sub Verificar_Registro()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   sSQL = "SELECT * FROM empresa"
   Set r = dbData.OpenRecordset(sSQL)
   
   If r.RecordCount = 1 Then
      Mostrar_Dados r
      MsgBox "Não é possivel cadastrar mais de uma empresa", vbInformation, "Aviso do Sistema"
   End If
   
   If r.State <> 0 Then r.Close
   Set r = Nothing
End Sub

Private Sub cboCidade_Click()
cboCidade_LostFocus
End Sub

Private Sub cboCidade_GotFocus()
Dim sSQL As String
Dim r As ADODB.Recordset

If txtCodUF.Text <> "" Then
    'Limpa a lista
    cboCidade.Clear
    
    If txtCodUF.Text = "" Then Exit Sub
    
    sSQL = "SELECT DISTINCT NOME, IdEstado, ID FROM CIDADE WHERE (IdEstado = " & txtCodUF.Text & ") ORDER BY NOME"
    Set r = dbData.OpenRecordset(sSQL)
    
    Do While Not r.EOF
       cboCidade.AddItem ValidateNull(r("NOME"))
       cboCidade.ItemData(cboCidade.NewIndex) = r("ID")
       r.MoveNext
    Loop
    
    If r.State <> 0 Then r.Close
    Set r = Nothing
End If

moCombo.AttachTo cboCidade
End Sub

Private Sub cboCidade_LostFocus()
On Error GoTo TrataErro

If txtCodUF.Text <> "" Then
    If cboCidade.Text = "" Then txtCodCid.Text = "": txtCodigoIBGE.Text = "": Exit Sub
    If cboCidade.ListIndex = -1 Then txtCodCid.Text = "": Exit Sub
    
    txtCodCid = cboCidade.ItemData(cboCidade.ListIndex)
End If

TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub


Private Sub cboEstado_Click()
cboEstado_LostFocus
End Sub

Private Sub cboEstado_GotFocus()
Dim sSQL As String
Dim r As ADODB.Recordset
Dim varTexto As String

'varTexto = cboEstado.Text

'Limpa a lista
cboEstado.Clear

sSQL = "SELECT DISTINCT UF, IdEstado FROM CIDADE UF ORDER BY UF"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboEstado.AddItem ValidateNull(r("UF"))
   cboEstado.ItemData(cboEstado.NewIndex) = r("IdEstado")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

'cboEstado.Text = varTexto

moCombo.AttachTo cboEstado
End Sub

Private Sub cboEstado_LostFocus()
On Error GoTo TrataErro

If cboEstado.Text = "" Then txtCodUF.Text = "": Exit Sub
If cboEstado.ListIndex = -1 Then txtCodUF.Text = "": Exit Sub

txtCodUF = cboEstado.ItemData(cboEstado.ListIndex)

TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub


Private Sub ChaConfigurarDLL_Click()
'Dim sistNFe As snfe.Util
   On Error GoTo deuErro
   
'   Set sistNFe = New snfe.Util
   
'   If Not Vazio(txtCodigoIBGE.Text) And Existe(App.path & "\configuracao.xml") = True Then
'      'Call sistNFe.AtualizaConfiguracao(txtCodigoIBGE.Text, Retira(mskCNPJ.Text, "./-", UM_A_UM), txtRazao.Text, cboEstado.Text, Val(txtCRT.Text), txtFantasia.Text, txtEmail.Text, txtNFCeIDToken.Text, txtNFCeCSC.Text, txtCertificadoDigital.Text, txtDiretorioXML.Text, txtLicencaDLL.Text, "02.382.419/0001-80", "OnLine Sistemas", "", "", "")
'   End If
   
'   'Call sistNFe.ConfigurarDLL
   
   Exit Sub
   
deuErro:
   MsgBox Err.Description, vbCritical
   Err.Clear
End Sub

Private Sub cmdAlterar_Click()
   If txtFantasia.Text = "" Or txtRazao.Text = "" Or cboCidade.Text = "" Then Exit Sub
   If Not ValidarDoc Then Exit Sub
   
   'Não é necessário consulta o registro antes de atualiza-lo
   'sSQL = "SELECT * FROM empresa ORDER BY fantasia;"
   'Set r = dbData.OpenRecordset(sSQL)
   
   'Faz a atualização de forma direta e verifica se houve algum erro
   If Not Atualizar_Dados Then
      ShowMsg "Não foi possível atualizar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
      Exit Sub
   End If
   
   Limpar_Objetos
   Form_Load
End Sub

Private Sub cmdCertificadoDigital_Click()
'Dim cStat As Integer, NFeMotivo As String, nomeCertificado As String, NroSerie As String, CNPJ As String, InicioValidade As String, FimValidade As String
'Dim sistCertificado As snfe.CertDigital
'Set sistCertificado = New snfe.CertDigital

' On Error GoTo deuErro
    
'    iRetorno = sistCertificado.Seleciona
    
'    If iRetorno Then
'       nomeCertificado = sistCertificado.retCertDigital.nomeCertificado
'       CNPJ = sistCertificado.retCertDigital.CNPJ
'       NroSerie = sistCertificado.retCertDigital.NumeroSerie
'       InicioValidade = sistCertificado.retCertDigital.DataInicio
'       FimValidade = sistCertificado.retCertDigital.DataExpira
        
       'MsgBox "Subject Name: " & nomeCertificado & vbNewLine & "CNPJ: " & CNPJ & vbNewLine & "Número de Série: " & NroSerie & vbNewLine & "Validade: " & FimValidade, vbInformation
'    Else
'       nomeCertificado = "Operação cancelada!"
'    End If
    
'    If Not Vazio(NroSerie) Then txtCertificadoDigital.Text = NroSerie
    
'    Set sistCertificado = Nothing
'    Exit Sub
    
'deuErro:
'    MsgBox Err.Description, vbExclamation + vbOKOnly, "ERRO"
'    Set sistCertificado = Nothing
End Sub

Private Sub cmdDiretorioXML_Click()
  'Opens a Treeview control that displays the directories in a computer
  Dim lpIDList As Long
  Dim sBuffer As String
  Dim szTitle As String
  Dim tBrowseInfo As BrowseInfo
  
  szTitle = vbCr & vbCr & "Selecione a Pasta Desejada:"
  
  With tBrowseInfo
    .hwndOwner = Me.hwnd
    .lpszTitle = lstrcat(szTitle, "")
    .ulFlags = BIF_RETURNONLYFSDIRS + BIF_DONTGOBELOWDOMAIN
  End With
  
  lpIDList = SHBrowseForFolder(tBrowseInfo)
  
  If (lpIDList) Then
    sBuffer = Space(MAX_PATH)
    SHGetPathFromIDList lpIDList, sBuffer
    sBuffer = Left(sBuffer, InStr(sBuffer, vbNullChar) - 1)
    txtDiretorioXML.Text = sBuffer
  End If
End Sub

Private Sub cmdExcluir_Click()
   Dim sSQL As String
   Dim bRet As Boolean
   
   If txtFantasia.Text = "" Or txtRazao.Text = "" Or cboCidade.Text = "" Then Exit Sub
   
   'Solicita ao usuário confirmação da exclusão
   If ShowMsg("Deseja excluir essa empresa?", vbInformation + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub
   
   'Não é necessário consulta o registro antes de exclui-lo
   'sSQL = "SELECT TOP 1 * FROM empresa ORDER BY fantasia;"
   'Set r = dbData.OpenRecordset(sSQL)
   
   'Faz a exclusão usando o comando DELETE do SQL
   sSQL = "DELETE FROM empresa;"
   bRet = dbData.Execute(sSQL)
    
   If Not bRet Then
      ShowMsg "Não foi possível excluir o registro.", vbCritical
      Exit Sub
   End If
   
   Limpar_Objetos
   Form_Load
End Sub

Private Sub cmdFechar_Click()
   Unload Me
End Sub

Private Sub cmdSalvar_Click()
Dim sSQL As String
Dim r As ADODB.Recordset

'Se os dados não foram informados, sai da rotina
If txtFantasia.Text = "" Or txtRazao.Text = "" Or cboCidade.Text = "" Then Exit Sub
If Not ValidarDoc Then Exit Sub

'Faz a inserção de forma direta e verifica se houve algum erro
If Not Inserir_Dados Then
   ShowMsg "Não foi possível cadastrar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
   Exit Sub
End If

Limpar_Objetos
Form_Load
End Sub

Private Sub Form_Load()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   Dim totalRegistros As Long
   
   Set moCombo = New cComboHelper

   If cboTipoDoc.ListCount = 0 Then
      cboTipoDoc.AddItem "CNPJ"
      cboTipoDoc.AddItem "CPF"
   End If
   AplicarTipoDoc "CNPJ", ""
   
   Caminho = appPathApp
   
   sSQL = "SELECT * FROM empresa"
   Set r = dbData.OpenRecordset(sSQL, totalRegistros)
   
   If totalRegistros >= 1 Then
      Mostrar_Dados r
   Else
      cmdSalvar.Enabled = True
      cmdAlterar.Enabled = False
      cmdExcluir.Enabled = False
      Limpar_Objetos
   End If
   
   If Tela_Principal.StatusBar1.Panels(2).Text <> "PROGRAMADOR" Then
      cmdAlterar.Enabled = False
      cmdExcluir.Enabled = False
      Exit Sub
   End If
   
   StatusBar1.Panels(3).Text = Format(Date, "dd/mm/yy")
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set moCombo = Nothing
End Sub

Private Sub lblProcurar_Click()
   Dim FSys As FileSystemObject 'referencia que nao deixa copiar arquivos duplicados (PROJECT / REFERENCES e selecionar MICROSOFT SCRIPTING RUNTIME)
   Set FSys = New FileSystemObject
   
   CommonDialog1.Filter = "Imagens JPG(*.jpg)|*.jpg"
   CommonDialog1.ShowOpen
   txtCaminho.Text = CommonDialog1.FileName
   
   If (CommonDialog1.FileName = "") Then Exit Sub
   
   If Not FSys.FileExists(Caminho & CommonDialog1.FileTitle) Then  'se o arquivo nao existir na pasta ele copia
      FileCopy txtCaminho.Text, Caminho & CommonDialog1.FileTitle
   End If
      txtCaminho.Text = Caminho & CommonDialog1.FileTitle
      picLogo.Picture = LoadPicture(txtCaminho.Text) 'mostrar a imagem
   Set FSys = Nothing
End Sub

Private Sub mskCelular_KeyPress(KeyAscii As Integer)
mskCelular.Mask = "(##) #####-####"
End Sub

Private Sub mskCelular_LostFocus()
If mskCelular.Text = "(__) _____-____" Then
   mskCelular.Mask = ""
   mskCelular.Text = ""
End If
End Sub

Private Sub mskCep_KeyPress(KeyAscii As Integer)
   mskCep.Mask = "##.###-###"
End Sub

Private Sub mskCep_LostFocus()
   If mskCep.Text = "__.___-___" Then
      mskCep.Mask = ""
      mskCep.Text = ""
   End If
End Sub

'------------------------------------------------------------ CNPJ / CPF
'O usuario escolhe o tipo (cboTipoDoc) e o campo mskCNPJ troca o rotulo e a mascara.
'Grava na coluna CNPJ, formatado (CNPJ: 18 caracteres, CPF: 14). O modulo de licenca usa so os digitos (11 ou 14).
Private Function SoDigitosDoc(ByVal s As String) As String
   Dim i As Long
   Dim c As String
   For i = 1 To Len(s)
      c = Mid$(s, i, 1)
      If c >= "0" And c <= "9" Then SoDigitosDoc = SoDigitosDoc & c
   Next
End Function

Private Function FormatarDoc(ByVal sDig As String, ByVal sTipo As String) As String
   If sTipo = "CPF" Then
      FormatarDoc = Left$(sDig, 3) & "." & Mid$(sDig, 4, 3) & "." & Mid$(sDig, 7, 3) & "-" & Mid$(sDig, 10, 2)
   Else
      FormatarDoc = Left$(sDig, 2) & "." & Mid$(sDig, 3, 3) & "." & Mid$(sDig, 6, 3) & "/" & Mid$(sDig, 9, 4) & "-" & Mid$(sDig, 13, 2)
   End If
End Function

Private Sub AplicarTipoDoc(ByVal sTipo As String, ByVal sDigitos As String)
   'ajusta o combo, o rotulo e a mascara ao tipo; sDigitos = numero a mostrar ("" = campo vazio)
   Dim lTam As Long
   mCarregandoDoc = True
   mTipoDoc = sTipo
   If sTipo = "CPF" Then lTam = 11 Else lTam = 14
   Label3.Caption = sTipo & ":"
   If cboTipoDoc.ListCount >= 2 Then
      If sTipo = "CPF" Then cboTipoDoc.ListIndex = 1 Else cboTipoDoc.ListIndex = 0
   End If
   'sem mascara enquanto digita: o numero e formatado ao sair do campo (mskCNPJ_LostFocus)
   mskCNPJ.Mask = ""
   mskCNPJ.Text = ""
   If Len(sDigitos) = lTam Then mskCNPJ.Text = FormatarDoc(sDigitos, sTipo)
   mCarregandoDoc = False
End Sub

Private Sub MostrarDoc(ByVal sValor As String)
   'mostra o numero gravado, escolhendo CPF ou CNPJ pela quantidade de digitos
   Dim sDig As String
   sDig = SoDigitosDoc(sValor)
   If Len(sDig) = 11 Then
      AplicarTipoDoc "CPF", sDig
   ElseIf Len(sDig) = 14 Then
      AplicarTipoDoc "CNPJ", sDig
   Else
      'valor antigo fora do padrao: mostra como esta (sem mascara) para nao perder o conteudo
      AplicarTipoDoc "CNPJ", ""
      mskCNPJ.Mask = ""
      mskCNPJ.Text = sValor
   End If
End Sub

Private Function TamanhoDoc() As Long
   If mTipoDoc = "CPF" Then TamanhoDoc = 11 Else TamanhoDoc = 14
End Function

Private Function DocParaGravar() As String
   'digitos completos: grava formatado; vazio: grava vazio; valor fora do padrao (antigo): grava como esta
   Dim sDig As String
   sDig = SoDigitosDoc(mskCNPJ.Text)
   If Len(sDig) = 0 Then
      DocParaGravar = ""
   ElseIf Len(sDig) = TamanhoDoc() Then
      DocParaGravar = FormatarDoc(sDig, mTipoDoc)
   Else
      DocParaGravar = mskCNPJ.Text
   End If
End Function

Private Function CpfValido(ByVal d As String) As Boolean
   Dim i As Long, s As Long, r As Long
   s = 0
   For i = 1 To 9
      s = s + Val(Mid$(d, i, 1)) * (11 - i)
   Next
   r = (s * 10) Mod 11
   If r = 10 Then r = 0
   If r <> Val(Mid$(d, 10, 1)) Then Exit Function
   s = 0
   For i = 1 To 10
      s = s + Val(Mid$(d, i, 1)) * (12 - i)
   Next
   r = (s * 10) Mod 11
   If r = 10 Then r = 0
   CpfValido = (r = Val(Mid$(d, 11, 1)))
End Function

Private Function CnpjValido(ByVal d As String) As Boolean
   Dim p1 As Variant, p2 As Variant
   Dim i As Long, s As Long, r As Long
   p1 = Array(5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2)
   p2 = Array(6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2)
   s = 0
   For i = 0 To 11
      s = s + Val(Mid$(d, i + 1, 1)) * p1(i)
   Next
   r = s Mod 11
   If r < 2 Then r = 0 Else r = 11 - r
   If r <> Val(Mid$(d, 13, 1)) Then Exit Function
   s = 0
   For i = 0 To 12
      s = s + Val(Mid$(d, i + 1, 1)) * p2(i)
   Next
   r = s Mod 11
   If r < 2 Then r = 0 Else r = 11 - r
   CnpjValido = (r = Val(Mid$(d, 14, 1)))
End Function

Private Function ValidarDoc() As Boolean
   'campo vazio passa; preenchido precisa estar completo e com os digitos verificadores certos
   Dim sDig As String
   Dim lTam As Long
   ValidarDoc = True
   sDig = SoDigitosDoc(mskCNPJ.Text)
   If Len(sDig) = 0 Then Exit Function
   If mTipoDoc = "CPF" Then lTam = 11 Else lTam = 14
   If Len(sDig) <> lTam Then
      MsgBox "Informe o " & mTipoDoc & " completo (" & lTam & " digitos).", vbInformation, "Cadastro da Empresa"
      ValidarDoc = False
   ElseIf mTipoDoc = "CPF" And Not CpfValido(sDig) Then
      MsgBox "CPF invalido: confira os numeros digitados.", vbInformation, "Cadastro da Empresa"
      ValidarDoc = False
   ElseIf mTipoDoc <> "CPF" And Not CnpjValido(sDig) Then
      MsgBox "CNPJ invalido: confira os numeros digitados.", vbInformation, "Cadastro da Empresa"
      ValidarDoc = False
   End If
   If Not ValidarDoc Then mskCNPJ.SetFocus
End Function

Private Sub mskCNPJ_GotFocus()
   'ao entrar no campo mostra so os digitos (mais facil de corrigir) e seleciona tudo
   Dim sDig As String
   sDig = SoDigitosDoc(mskCNPJ.Text)
   If Len(sDig) = TamanhoDoc() Then mskCNPJ.Text = sDig
   mskCNPJ.SelStart = 0
   mskCNPJ.SelLength = Len(mskCNPJ.Text)
End Sub

Private Sub mskCNPJ_KeyPress(KeyAscii As Integer)
   'so numeros, ate o tamanho do tipo escolhido (CNPJ 14, CPF 11)
   If KeyAscii = 8 Then Exit Sub
   If KeyAscii < 48 Or KeyAscii > 57 Then
      KeyAscii = 0
   ElseIf mskCNPJ.SelLength = 0 And Len(SoDigitosDoc(mskCNPJ.Text)) >= TamanhoDoc() Then
      KeyAscii = 0
   End If
End Sub

Private Sub mskCNPJ_LostFocus()
   'ao perder o foco, formata o numero (CNPJ 00.000.000/0000-00 ou CPF 000.000.000-00)
   Dim sDig As String
   If mCarregandoDoc Then Exit Sub
   sDig = SoDigitosDoc(mskCNPJ.Text)
   If Len(sDig) = TamanhoDoc() Then mskCNPJ.Text = FormatarDoc(sDig, mTipoDoc)
End Sub

Private Sub cboTipoDoc_Click()
   If mCarregandoDoc Then Exit Sub
   If cboTipoDoc.ListIndex < 0 Then Exit Sub
   If cboTipoDoc.Text = mTipoDoc Then Exit Sub
   AplicarTipoDoc cboTipoDoc.Text, ""
   mskCNPJ.SetFocus
End Sub

Private Sub mskTelefone_KeyPress(KeyAscii As Integer)
mskTelefone.Mask = "(##) ####-####"
End Sub

Private Sub mskTelefone_LostFocus()
If mskTelefone.Text = "(__) ____-____" Then
   mskTelefone.Mask = ""
   mskTelefone.Text = ""
End If
End Sub

Private Sub txtAmbienteNF_Change()
   If Not Vazio(txtAmbienteNF.Text) Then
      If Val(txtAmbienteNF.Text) = 1 Then lblAmbienteStatus.Caption = "Produção"
      If Val(txtAmbienteNF.Text) = 2 Then lblAmbienteStatus.Caption = "Homologação"
   End If
End Sub

Private Sub txtAmbienteNF_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("2") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "EkklesiaSoft": Exit Sub
End Sub

Private Sub txtBairro_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboCidade_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtCodCid_Change()
Dim sSQL As String
Dim r As ADODB.Recordset

If txtCodCid.Text = "" Then txtCodigoIBGE.Text = "": Exit Sub

sSQL = "SELECT CodigoMunicipio, ID FROM CIDADE WHERE (id = " & txtCodCid.Text & ")"
Set r = dbData.OpenRecordset(sSQL)

   If Not r.BOF Then
    txtCodigoIBGE.Text = ValidateNull(r("CodigoMunicipio"))
   End If
   
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub txtCodigoIBGE_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "EkklesiaSoft": Exit Sub
End Sub

Private Sub txtCRT_Change()
    If Not Vazio(txtCRT.Text) Then
       lblCRTNome.Caption = CRT(txtCRT.Text)
    End If
End Sub

Private Sub txtCRT_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "EkklesiaSoft": Exit Sub
End Sub

Private Sub txtCRT_LostFocus()
    lblCRTNome.Caption = CRT(txtCRT.Text)
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(LCase(Chr(KeyAscii)))
End Sub

Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboEstado_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtFantasia_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtNFCeIDToken_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "EkklesiaSoft": Exit Sub
End Sub

Private Sub txtpICMSSN_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii = Asc(".") Then
        KeyAscii = Asc(",")
    ElseIf KeyAscii = Asc(",") Then
        KeyAscii = Asc(",")
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "EkklesiaSoft": Exit Sub
End Sub

Private Sub txtpICMSSN_LostFocus()
    If txtpICMSSN.Text = "" Then txtpICMSSN.Text = "0"
    Moeda txtpICMSSN
End Sub

Private Sub txtRazao_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub
