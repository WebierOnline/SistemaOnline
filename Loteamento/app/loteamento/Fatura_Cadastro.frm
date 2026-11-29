VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.4#0"; "comctl32.ocx"
Begin VB.Form Fatura_Cadastro 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Fatura"
   ClientHeight    =   6840
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10905
   Icon            =   "Fatura_Cadastro.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6840
   ScaleWidth      =   10905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   675
      Left            =   60
      ScaleHeight     =   645
      ScaleWidth      =   10725
      TabIndex        =   64
      Top             =   60
      Width           =   10755
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "System"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   360
         Left            =   9480
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label Label23 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CADASTRO DA FATURA"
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
         Left            =   3735
         TabIndex        =   67
         Top             =   120
         Width           =   3690
      End
      Begin VB.Image Image1 
         Height          =   600
         Left            =   3120
         Picture         =   "Fatura_Cadastro.frx":000C
         Top             =   0
         Width           =   600
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "No:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9000
         TabIndex        =   66
         Top             =   120
         Width           =   420
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5715
      Left            =   60
      TabIndex        =   31
      Top             =   780
      Width           =   10755
      _ExtentX        =   18971
      _ExtentY        =   10081
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabMaxWidth     =   3528
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "CADASTRO"
      TabPicture(0)   =   "Fatura_Cadastro.frx":06AF
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "cmdNovo"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "cmdSalvar"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "cmdExcluir"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cmdAlterar"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "cmdCancelar"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "cmdImprimir"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Picture1"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "frmTaxas"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "frmFatura"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "frmLocatario"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).ControlCount=   10
      TabCaption(1)   =   "CONSULTA"
      TabPicture(1)   =   "Fatura_Cadastro.frx":06CB
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame3"
      Tab(1).Control(1)=   "Frame2"
      Tab(1).Control(2)=   "Frame1"
      Tab(1).Control(3)=   "grid_Ver_Horario"
      Tab(1).Control(4)=   "cmdIMPFatura"
      Tab(1).Control(5)=   "cmdExibir"
      Tab(1).Control(6)=   "lblTotalGrid"
      Tab(1).Control(7)=   "Label21"
      Tab(1).Control(8)=   "Label20"
      Tab(1).Control(9)=   "lblLocQuant"
      Tab(1).Control(10)=   "lblLocTotal"
      Tab(1).ControlCount=   11
      Begin VB.Frame Frame3 
         Caption         =   "Critérios"
         Height          =   795
         Left            =   -71160
         TabIndex        =   74
         Top             =   420
         Width           =   6795
         Begin VB.TextBox txtCodLocLocatario 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   5460
            TabIndex        =   81
            Top             =   180
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.ComboBox cboLocLocatario 
            Height          =   315
            Left            =   1320
            TabIndex        =   79
            Top             =   300
            Width           =   5355
         End
         Begin VB.ComboBox cboMES 
            Height          =   315
            ItemData        =   "Fatura_Cadastro.frx":06E7
            Left            =   780
            List            =   "Fatura_Cadastro.frx":06E9
            TabIndex        =   76
            Top             =   300
            Visible         =   0   'False
            Width           =   2115
         End
         Begin VB.ComboBox cboAno 
            Height          =   315
            Left            =   3420
            Sorted          =   -1  'True
            TabIndex        =   75
            Top             =   300
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.Label lblLocatario 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Locatário:"
            Height          =   195
            Left            =   300
            TabIndex        =   80
            Top             =   300
            Width           =   705
         End
         Begin VB.Label lblMes 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Mês:"
            Height          =   195
            Left            =   420
            TabIndex        =   78
            Top             =   300
            Width           =   345
         End
         Begin VB.Label lblAno 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Ano:"
            Height          =   195
            Left            =   3060
            TabIndex        =   77
            Top             =   300
            Width           =   330
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Situação"
         Height          =   795
         Left            =   -72840
         TabIndex        =   72
         Top             =   420
         Width           =   1635
         Begin VB.ComboBox cboSituacao 
            Height          =   315
            Left            =   120
            TabIndex        =   73
            Top             =   300
            Width           =   1395
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Tipo"
         Height          =   795
         Left            =   -74880
         TabIndex        =   70
         Top             =   420
         Width           =   1995
         Begin VB.ComboBox cboTipo 
            Height          =   315
            Left            =   120
            TabIndex        =   71
            Top             =   300
            Width           =   1755
         End
      End
      Begin MSFlexGridLib.MSFlexGrid grid_Ver_Horario 
         Height          =   3675
         Left            =   -74880
         TabIndex        =   63
         Top             =   1620
         Width           =   10515
         _ExtentX        =   18547
         _ExtentY        =   6482
         _Version        =   393216
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin VB.Frame frmLocatario 
         Caption         =   "Locatário"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   120
         TabIndex        =   53
         Top             =   480
         Width           =   8175
         Begin VB.TextBox txtTipo 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            Height          =   315
            Left            =   120
            TabIndex        =   68
            TabStop         =   0   'False
            ToolTipText     =   "Tipo"
            Top             =   900
            Width           =   1395
         End
         Begin VB.TextBox txtCodLocatario 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   540
            Width           =   795
         End
         Begin VB.ComboBox cboLocatario 
            Height          =   315
            Left            =   960
            TabIndex        =   1
            Top             =   540
            Width           =   7095
         End
         Begin VB.TextBox txtRua 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   840
            TabIndex        =   20
            TabStop         =   0   'False
            ToolTipText     =   "Rua"
            Top             =   1275
            Width           =   3735
         End
         Begin VB.TextBox txtNum 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   4620
            TabIndex        =   21
            TabStop         =   0   'False
            ToolTipText     =   "Nº da casa"
            Top             =   1275
            Width           =   1155
         End
         Begin VB.TextBox txtBairro 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   5820
            TabIndex        =   22
            TabStop         =   0   'False
            ToolTipText     =   "Bairro"
            Top             =   1275
            Width           =   2200
         End
         Begin VB.TextBox txtProprietario 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   1560
            TabIndex        =   19
            TabStop         =   0   'False
            ToolTipText     =   "Proprietario"
            Top             =   900
            Width           =   6465
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cód."
            Height          =   195
            Left            =   120
            TabIndex        =   58
            Top             =   300
            Width           =   330
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Locatário"
            Height          =   195
            Left            =   960
            TabIndex        =   57
            Top             =   300
            Width           =   660
         End
         Begin VB.Label lblContar 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "00 casa(s)"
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
            Left            =   7215
            TabIndex        =   56
            Top             =   180
            Width           =   900
         End
      End
      Begin VB.Frame frmFatura 
         Caption         =   "Fatura"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   120
         TabIndex        =   44
         Top             =   2220
         Width           =   8175
         Begin ChamaleonBtn.chameleonButton chameleonButton1 
            Height          =   315
            Left            =   1020
            TabIndex        =   3
            TabStop         =   0   'False
            Tag             =   "Calendario"
            Top             =   540
            Width           =   315
            _ExtentX        =   556
            _ExtentY        =   556
            BTYPE           =   8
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
            BCOL            =   15790320
            BCOLO           =   15790320
            FCOL            =   0
            FCOLO           =   0
            MCOL            =   12632256
            MPTR            =   1
            MICON           =   "Fatura_Cadastro.frx":06EB
            PICN            =   "Fatura_Cadastro.frx":0707
            PICH            =   "Fatura_Cadastro.frx":2A5A
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton chameleonButton2 
            Height          =   315
            Left            =   7800
            TabIndex        =   11
            TabStop         =   0   'False
            Tag             =   "Calendario"
            Top             =   540
            Width           =   315
            _ExtentX        =   556
            _ExtentY        =   556
            BTYPE           =   8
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
            BCOL            =   15790320
            BCOLO           =   15790320
            FCOL            =   0
            FCOLO           =   0
            MCOL            =   12632256
            MPTR            =   1
            MICON           =   "Fatura_Cadastro.frx":4DAD
            PICN            =   "Fatura_Cadastro.frx":4DC9
            PICH            =   "Fatura_Cadastro.frx":711C
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.TextBox txtInicial 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1320
            TabIndex        =   4
            Top             =   540
            Width           =   885
         End
         Begin VB.TextBox txtFinal 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2280
            TabIndex        =   5
            Top             =   540
            Width           =   885
         End
         Begin VB.TextBox txtConsumo 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   3210
            TabIndex        =   6
            Top             =   540
            Width           =   1005
         End
         Begin VB.TextBox txtValor1 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   4215
            TabIndex        =   7
            Top             =   540
            Width           =   915
         End
         Begin VB.TextBox txtValor2 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5115
            TabIndex        =   8
            Top             =   540
            Width           =   915
         End
         Begin VB.TextBox txtFatura 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6060
            TabIndex        =   9
            Text            =   "0"
            Top             =   540
            Width           =   915
         End
         Begin MSMask.MaskEdBox mskVencimento 
            Height          =   315
            Left            =   7020
            TabIndex        =   10
            Top             =   540
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskData 
            Height          =   315
            Left            =   120
            TabIndex        =   2
            Top             =   540
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data"
            Height          =   195
            Left            =   120
            TabIndex        =   52
            Top             =   300
            Width           =   345
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Leit. Inicial"
            Height          =   195
            Left            =   1320
            TabIndex        =   51
            Top             =   300
            Width           =   750
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Leit. Final"
            Height          =   195
            Left            =   2340
            TabIndex        =   50
            Top             =   300
            Width           =   675
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Consumo(m³)"
            Height          =   195
            Left            =   3240
            TabIndex        =   49
            Top             =   300
            Width           =   915
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor (m³)"
            Height          =   195
            Left            =   4260
            TabIndex        =   48
            Top             =   300
            Width           =   660
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor* (m³)"
            Height          =   195
            Left            =   5160
            TabIndex        =   47
            Top             =   300
            Width           =   720
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fatura (R$)"
            Height          =   195
            Left            =   6060
            TabIndex        =   46
            Top             =   300
            Width           =   795
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Vencimento"
            Height          =   195
            Left            =   7020
            TabIndex        =   45
            Top             =   300
            Width           =   840
         End
      End
      Begin VB.Frame frmTaxas 
         Caption         =   "Débitos de Faturas Anteriores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1515
         Left            =   120
         TabIndex        =   35
         Top             =   3240
         Width           =   8175
         Begin VB.CheckBox chkMulta 
            Caption         =   "Check1"
            Height          =   195
            Left            =   180
            TabIndex        =   12
            Top             =   360
            Width           =   255
         End
         Begin VB.TextBox txtAtraso 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   1680
            Locked          =   -1  'True
            TabIndex        =   23
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   360
            Width           =   1000
         End
         Begin VB.TextBox txtJuros 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   1680
            Locked          =   -1  'True
            TabIndex        =   24
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   720
            Width           =   1000
         End
         Begin VB.TextBox txtServicos 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   1680
            Locked          =   -1  'True
            TabIndex        =   25
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   1080
            Width           =   1000
         End
         Begin VB.TextBox txtHidrometro 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   4800
            Locked          =   -1  'True
            TabIndex        =   26
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   360
            Width           =   1000
         End
         Begin VB.TextBox txtReligacao 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   4800
            Locked          =   -1  'True
            TabIndex        =   27
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   720
            Width           =   1000
         End
         Begin VB.TextBox txtDesligamento 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   4800
            Locked          =   -1  'True
            TabIndex        =   28
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   1080
            Width           =   1000
         End
         Begin VB.TextBox txtCodMulta 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2700
            TabIndex        =   37
            Top             =   360
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtCodTaxas 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2700
            TabIndex        =   36
            Top             =   1080
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Multa por Atraso:"
            ForeColor       =   &H00000080&
            Height          =   315
            Left            =   420
            TabIndex        =   43
            Top             =   360
            Width           =   1200
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Juros por dia:"
            ForeColor       =   &H00000080&
            Height          =   315
            Left            =   660
            TabIndex        =   42
            Top             =   720
            Width           =   945
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Taxa de Serviços:"
            ForeColor       =   &H00000080&
            Height          =   195
            Left            =   300
            TabIndex        =   41
            Top             =   1080
            Width           =   1290
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Taxa de Hidrômetro:"
            ForeColor       =   &H00000080&
            Height          =   195
            Left            =   3060
            TabIndex        =   40
            Top             =   360
            Width           =   1440
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Taxa de Religação:"
            ForeColor       =   &H00000080&
            Height          =   195
            Left            =   3060
            TabIndex        =   39
            Top             =   720
            Width           =   1395
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Taxa de Desligamento:"
            ForeColor       =   &H00000080&
            Height          =   195
            Left            =   3060
            TabIndex        =   38
            Top             =   1080
            Width           =   1635
         End
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   735
         Left            =   4860
         ScaleHeight     =   705
         ScaleWidth      =   3405
         TabIndex        =   32
         Top             =   4800
         Width           =   3435
         Begin VB.TextBox txtTotal 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   1800
            TabIndex        =   33
            Top             =   135
            Width           =   1515
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "VALOR TOTAL:"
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
            Left            =   360
            TabIndex        =   34
            Top             =   240
            Width           =   1350
         End
      End
      Begin ChamaleonBtn.chameleonButton cmdImprimir 
         Height          =   615
         Left            =   8400
         TabIndex        =   15
         Top             =   3900
         Width           =   2175
         _ExtentX        =   3836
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
         MICON           =   "Fatura_Cadastro.frx":946F
         PICN            =   "Fatura_Cadastro.frx":948B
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
         Height          =   615
         Left            =   8400
         TabIndex        =   14
         Top             =   1920
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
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
         MICON           =   "Fatura_Cadastro.frx":97A5
         PICN            =   "Fatura_Cadastro.frx":97C1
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
         Height          =   615
         Left            =   8400
         TabIndex        =   16
         Top             =   2580
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "&Alterar"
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
         MICON           =   "Fatura_Cadastro.frx":B553
         PICN            =   "Fatura_Cadastro.frx":B56F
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
         Height          =   615
         Left            =   8400
         TabIndex        =   17
         Top             =   3240
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "&Excluir"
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
         MICON           =   "Fatura_Cadastro.frx":D301
         PICN            =   "Fatura_Cadastro.frx":D31D
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdSalvar 
         Height          =   615
         Left            =   8400
         TabIndex        =   13
         Top             =   1260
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
         MICON           =   "Fatura_Cadastro.frx":F0AF
         PICN            =   "Fatura_Cadastro.frx":F0CB
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdNovo 
         Height          =   615
         Left            =   8400
         TabIndex        =   0
         Top             =   600
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "&Novo"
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
         MICON           =   "Fatura_Cadastro.frx":10E5D
         PICN            =   "Fatura_Cadastro.frx":10E79
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdIMPFatura 
         Height          =   315
         Left            =   -74880
         TabIndex        =   54
         Top             =   5340
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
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
         MICON           =   "Fatura_Cadastro.frx":12C0B
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdExibir 
         Height          =   315
         Left            =   -65400
         TabIndex        =   55
         Top             =   1260
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "&Exibir"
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
         MICON           =   "Fatura_Cadastro.frx":12C27
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label lblTotalGrid 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   -65700
         TabIndex        =   69
         ToolTipText     =   "Total"
         Top             =   5340
         Width           =   1275
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   -68700
         TabIndex        =   62
         Top             =   6540
         Width           =   795
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Quant.:"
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
         Left            =   -74880
         TabIndex        =   61
         Top             =   6540
         Width           =   795
      End
      Begin VB.Label lblLocQuant 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   -66720
         TabIndex        =   60
         ToolTipText     =   "Quant"
         Top             =   5340
         Width           =   735
      End
      Begin VB.Label lblLocTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "R$ 0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   -67920
         TabIndex        =   59
         Top             =   6540
         Width           =   1215
      End
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   285
      Left            =   0
      TabIndex        =   29
      Top             =   6555
      Width           =   10905
      _ExtentX        =   19235
      _ExtentY        =   503
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   3
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            AutoSize        =   1
            Object.Width           =   15266
            Text            =   "Desenv.: Online.Info - Tel.: (89) 9 9427-5280"
            TextSave        =   "Desenv.: Online.Info - Tel.: (89) 9 9427-5280"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   6
            Alignment       =   1
            Object.Width           =   1940
            MinWidth        =   1940
            TextSave        =   "29/11/2026"
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1940
            MinWidth        =   1940
            TextSave        =   "15:27"
            Object.Tag             =   ""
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
   Begin VB.Label Label33 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "CADASTRO DE FATURAS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   435
      Left            =   120
      TabIndex        =   30
      Top             =   60
      Width           =   8340
   End
End
Attribute VB_Name = "Fatura_Cadastro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sSQL As String
Dim r As ADODB.Recordset
'=================================================
Private moCombo As cComboHelper
Dim printSQL As String
Dim mTar As TTarifa            'tarifa em vigor (tabela FATURA_TARIFA), carregada em AplicarTarifa

Private Function SQ(ByVal s As String) As String
'duplica apostrofo para o texto poder entrar em SQL
SQ = Replace(s, "'", "''")
End Function

Private Sub AplicarTarifa(ByVal sTipo As String)
'carrega a tarifa vigente na data da leitura (ou hoje) e preenche os valores por m3 conforme o tipo do locatario
Dim dRef As Date

If IsDate(mskData.Text) Then dRef = CDate(mskData.Text) Else dRef = Date
mTar = Tarifa_Vigente(dRef)
If UCase$(Trim$(sTipo)) = "FISICA" Then
    txtValor1.Text = Format(mTar.PFAte, ocMONEY)
    txtValor2.Text = Format(mTar.PFAcima, ocMONEY)
Else
    txtValor1.Text = Format(mTar.PJAte, ocMONEY)
    txtValor2.Text = Format(mTar.PJAcima, ocMONEY)
End If
End Sub

Private Function FaturaPaga() As Boolean
'fatura ja paga = STATUS <> 0 (Fatura_Pagamento grava -1)
Dim rP As ADODB.Recordset

FaturaPaga = False
If Not IsNumeric(txtCodigo.Text) Then Exit Function
Set rP = dbData.OpenRecordset("SELECT STATUS FROM FATURA WHERE COD_FATURA = " & CLng(txtCodigo.Text))
If Not rP.EOF Then FaturaPaga = (Val(rP("STATUS") & "") <> 0)
If rP.State <> 0 Then rP.Close
Set rP = Nothing
End Function

Private Function FaturaDuplicada() As Boolean
'ja existe outra fatura do mesmo imovel (locatario/rua/numero/bairro) com vencimento no mesmo mes/ano?
Dim rD As ADODB.Recordset
Dim dVenc As Date

FaturaDuplicada = False
dVenc = CDate(mskVencimento.Text)
Set rD = dbData.OpenRecordset("SELECT COUNT(*) AS N FROM FATURA WHERE COD_LOCATARIO = " & Val(txtCodLocatario.Text) & _
        " AND RUA = '" & SQ(txtRua.Text) & "' AND BAIRRO = '" & SQ(txtBairro.Text) & "' AND NUM = " & Val(txtNum.Text) & _
        " AND MONTH(VENCIMENTO) = " & Month(dVenc) & " AND YEAR(VENCIMENTO) = " & Year(dVenc) & _
        " AND COD_FATURA <> " & Val(txtCodigo.Text))
If Not rD.EOF Then FaturaDuplicada = (Val(rD("N") & "") > 0)
If rD.State <> 0 Then rD.Close
Set rD = Nothing
End Function

Private Function ValidarFatura() As Boolean
'valida os campos antes de gravar/alterar
ValidarFatura = False
If cboLocatario.Text = "" Or Not IsNumeric(txtCodLocatario.Text) Then
    MsgBox "Selecione o locatário.", vbInformation, "Aviso do Sistema"
    cboLocatario.SetFocus: Exit Function
End If
If Trim$(txtRua.Text) = "" Or Not IsNumeric(txtNum.Text) Then
    MsgBox "O cadastro do locatário precisa ter rua e número (numérico) para gerar a fatura.", vbInformation, "Aviso do Sistema"
    cboLocatario.SetFocus: Exit Function
End If
If Not IsDate(mskData.Text) Then
    MsgBox "Informe a data da leitura.", vbInformation, "Aviso do Sistema"
    mskData.SetFocus: Exit Function
End If
If Not IsDate(mskVencimento.Text) Then
    MsgBox "Informe o vencimento.", vbInformation, "Aviso do Sistema"
    mskVencimento.SetFocus: Exit Function
End If
If Not IsNumeric(txtInicial.Text) Or Not IsNumeric(txtFinal.Text) Or Not IsNumeric(txtConsumo.Text) Then
    MsgBox "Informe as leituras inicial e final.", vbInformation, "Aviso do Sistema"
    txtInicial.SetFocus: Exit Function
End If
If Val(txtFinal.Text) < Val(txtInicial.Text) Then
    If MsgBox("A leitura final é menor que a inicial (consumo negativo)." & vbCr & "Deseja gravar assim mesmo?", vbQuestion + vbYesNo + vbDefaultButton2, "Aviso do Sistema") = vbNo Then
        txtFinal.SetFocus: Exit Function
    End If
End If
If txtFatura.Text = "" Or txtTotal.Text = "" Then
    MsgBox "FORMULÁRIO INCOMPLETO!", vbInformation, "Aviso do Sistema"
    Exit Function
End If
If FaturaDuplicada Then
    If MsgBox("Já existe uma fatura deste imóvel com vencimento em " & Format(CDate(mskVencimento.Text), "mm/yyyy") & "." & vbCr & "Deseja gravar mesmo assim?", vbQuestion + vbYesNo + vbDefaultButton2, "Aviso do Sistema") = vbNo Then Exit Function
End If
ValidarFatura = True
End Function






Private Sub MARCAR_MULTA()
If Val(txtCodMulta.Text) <= 0 Then Exit Sub
dbData.Execute "UPDATE multas SET STATUS = -1, COD_FATURA = " & txtCodigo.Text & " WHERE CODIGO = " & txtCodMulta.Text & " AND STATUS = 0"
End Sub

Private Sub MARCAR_TAXAS()
If Val(txtCodTaxas.Text) <= 0 Then Exit Sub
dbData.Execute "UPDATE taxas SET STATUS = -1, COD_FATURA = " & txtCodigo.Text & " WHERE CODIGO = " & txtCodTaxas.Text & " AND STATUS = 0"
End Sub


Private Sub Mostrar_Entrada(rTabela As ADODB.Recordset)
Dim sSQL As String
Dim r As ADODB.Recordset

'Se o parametro passado é Nothing, sai da rotina
If rTabela Is Nothing Then Exit Sub

If Not rTabela.BOF Then
    txtCodigo.Text = ValidateNull(rTabela("COD_FATURA"))
    txtCodLocatario.Text = ValidateNull(rTabela("COD_LOCATARIO"))
    cboLocatario.Text = ValidateNull(rTabela("NOME"))
    txtProprietario.Text = ValidateNull(rTabela("PROPRIETARIO"))
    txtBairro.Text = ValidateNull(rTabela("BAIRRO"))
    txtRua.Text = ValidateNull(rTabela("RUA"))
    txtNum.Text = ValidateNull(rTabela("NUM"))
    mskData.Text = Format(rTabela("DATA_LEITURA"), "dd/mm/yy")
    txtInicial.Text = ValidateNull(rTabela("LEITURA_INICIAL"))
    txtFinal.Text = ValidateNull(rTabela("LEITURA_FINAL"))
    txtConsumo.Text = ValidateNull(rTabela("CONSUMO"))
    txtFatura.Text = ValidateNull(rTabela("VALOR_NORMAL"))
    mskVencimento.Text = Format(rTabela("VENCIMENTO"), "dd/mm/yy")
    txtTotal.Text = ValidateNull(rTabela("VALOR_TOTAL"))
    txtServicos.Text = ValidateNull(rTabela("TAXA_SERVICO"))
    txtHidrometro.Text = ValidateNull(rTabela("TAXA_HIDROMETRO"))
    txtReligacao.Text = ValidateNull(rTabela("TAXA_RELIGACAO"))
    txtDesligamento.Text = ValidateNull(rTabela("TAXA_DESLIGAMENTO"))
    txtAtraso.Text = ValidateNull(rTabela("MULTA"))
    txtJuros.Text = ValidateNull(rTabela("JUROS"))
    'tarifa conforme o tipo do locatario (igual ao calculo da fatura nova)
    Set r = dbData.OpenRecordset("SELECT TIPO FROM Cliente WHERE CODIGO = " & Val(txtCodLocatario.Text))
    If Not r.EOF Then txtTipo.Text = ValidateNull(r("TIPO"))
    If r.State <> 0 Then r.Close
    Set r = Nothing
    AplicarTarifa txtTipo.Text
End If
End Sub

Private Sub Mostrar_Multas()
If txtCodLocatario.Text <> "" And txtRua.Text <> "" And txtNum.Text <> "" And txtBairro.Text <> "" Then
    sSQL = "SELECT * FROM MULTAS WHERE COD_LOCATARIO = " & txtCodLocatario.Text & " AND STATUS = 0 AND RUA = '" & SQ(txtRua.Text) & "' AND NUM = '" & SQ(txtNum.Text) & "' AND BAIRRO = '" & SQ(txtBairro.Text) & "' ORDER BY COD_FATURA"
    Set r = dbData.OpenRecordset(sSQL)
    
    If r.RecordCount <> 0 Then
        r.MoveFirst
        txtCodMulta.Text = ValidateNull(r("CODIGO"))
        txtAtraso.Text = ValidateNull(r("MULTA"))
        txtJuros.Text = ValidateNull(r("JUROS"))
    Else
        txtCodMulta.Text = 0
        txtJuros.Text = Format(0, ocMONEY)
        txtAtraso.Text = Format(0, ocMONEY)
    End If
End If
End Sub

Private Sub cboLocatario_GotFocus()
Dim sSQL As String
Dim r As ADODB.Recordset

Dim varNomeAntes As String
Dim varCodAntes As String

varNomeAntes = cboLocatario.Text
varCodAntes = txtCodLocatario.Text

cboLocatario.Clear

sSQL = "SELECT DISTINCT LOCATARIO, CODIGO FROM Cliente ORDER BY LOCATARIO"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboLocatario.AddItem ValidateNull(r("LOCATARIO"))
   cboLocatario.ItemData(cboLocatario.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

cboLocatario.Text = varNomeAntes
txtCodLocatario.Text = varCodAntes

SelectControl cboLocatario
moCombo.AttachTo cboLocatario

End Sub


Private Sub cboLocatario_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboLocatario_LostFocus()
If cboLocatario.Text = "" Then txtCodLocatario.Text = "": Exit Sub
If cboLocatario.ListIndex = -1 Then txtCodLocatario.Text = "": MsgBox "Locatário inexistente!!", vbCritical: cboLocatario.Text = "": Exit Sub
txtCodLocatario = cboLocatario.ItemData(cboLocatario.ListIndex)
Exit Sub
End Sub

Private Sub cboLocLocatario_GotFocus()
cboLocLocatario.Clear

sSQL = "SELECT DISTINCT LOCATARIO, CODIGO FROM Cliente ORDER BY LOCATARIO"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboLocLocatario.AddItem ValidateNull(r("LOCATARIO"))
   cboLocLocatario.ItemData(cboLocLocatario.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

moCombo.AttachTo cboLocLocatario
End Sub


Private Sub cboLocLocatario_LostFocus()
On Error GoTo TrataErro

    If cboLocLocatario.Text = "" Then txtCodLocLocatario.Text = "": Exit Sub
    If cboLocLocatario.ListIndex = -1 Then txtCodLocLocatario.Text = "": cmdExibir_Click: Exit Sub

        txtCodLocLocatario = cboLocLocatario.ItemData(cboLocLocatario.ListIndex)
  Exit Sub

TrataErro:
  If Err.Number = 381 Then
     Exit Sub
  End If
  
  
If cboLocLocatario.Text = "" Then txtCodLocLocatario.Text = "": Exit Sub

If cmdAlterar.Enabled = False Then
    If cboLocLocatario.ListIndex = -1 Then txtCodLocLocatario.Text = "": MsgBox "Funcionário inexistente!!", vbCritical: cboLocLocatario.Text = "": Exit Sub
    txtCodLocLocatario = cboLocLocatario.ItemData(cboLocLocatario.ListIndex)
End If
Exit Sub
End Sub


Private Sub cboMes_GotFocus()
Dim vMes As Integer

cboMes.Clear

For vMes = 1 To 12
   cboMes.AddItem StrConv(MonthName(vMes), vbProperCase)
Next

moCombo.AttachTo cboMes
End Sub
Private Sub cboSituacao_GotFocus()
cboSituacao.Clear
cboSituacao.AddItem "TODAS"
cboSituacao.AddItem "À PAGAR"
cboSituacao.AddItem "PAGAS"

SelectControl cboSituacao
End Sub


Private Sub cboTipo_Change()
If cboTipo.Text = "TODOS" Then
    lblLocatario.Visible = False
    cboLocLocatario.Visible = False
    lblMes.Visible = False
    lblAno.Visible = False
    cboMes.Visible = False
    cboAno.Visible = False
ElseIf cboTipo.Text = "MENSAL" Then
    lblLocatario.Visible = False
    cboLocLocatario.Visible = False
    lblMes.Visible = True
    lblAno.Visible = True
    cboMes.Visible = True
    cboAno.Visible = True
ElseIf cboTipo.Text = "LOCATÁRIO" Then
    lblLocatario.Visible = True
    cboLocLocatario.Visible = True
    lblMes.Visible = False
    lblAno.Visible = False
    cboMes.Visible = False
    cboAno.Visible = False
End If
End Sub


Private Sub cboTipo_Click()
cboTipo_Change
End Sub


Private Sub cboTipo_GotFocus()
cboTipo.Clear
cboTipo.AddItem "TODOS"
cboTipo.AddItem "MENSAL"
cboTipo.AddItem "LOCATÁRIO"
SelectControl cboTipo
End Sub


Private Sub chameleonButton1_Click()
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

mskData = Format(varData, "dd/mm/yy")   'Exibe a data no campo
End Sub

Private Sub chameleonButton2_Click()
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

mskVencimento = Format(varData, "dd/mm/yy")   'Exibe a data no campo
End Sub


Private Sub chkMulta_Click()
If chkMulta.Value = Unchecked Then
    txtAtraso.Text = 0
    txtCodMulta.Text = 0
    txtJuros.Text = 0
Else
    Mostrar_Multas
End If
End Sub

Private Sub cmdAlterar_Click()
Dim sErr As String

If FaturaPaga Then
    MsgBox "Esta fatura já foi paga e não pode ser alterada.", vbInformation, "Aviso do Sistema"
    Exit Sub
End If
If Not ValidarFatura Then Exit Sub

On Error GoTo TrataErro
If Not Atualizar_Dados Then
    ShowMsg "Não foi possível atualizar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
    Exit Sub
End If

Limpar_Campos
Form_Load

cmdNovo.Enabled = True
cmdSalvar.Enabled = False
cmdImprimir.Enabled = True
Exit Sub

TrataErro:
sErr = Err.Description
MsgBox "Não foi possível alterar a fatura:" & vbCrLf & sErr, vbExclamation, "Aviso do Sistema"
End Sub

Private Sub cmdCancelar_Click()
Limpar_Campos
frmLocatario.Enabled = True
frmFatura.Enabled = False
frmTaxas.Enabled = False
cmdNovo.Enabled = True
cmdSalvar.Enabled = False
cmdCancelar.Enabled = False
cmdImprimir.Enabled = False
cmdAlterar.Enabled = False
cmdExcluir.Enabled = False
End Sub

Private Sub cmdExcluir_Click()
Dim sSQL As String
Dim bRet As Boolean

If cboLocatario.Text = "" Or txtFatura.Text = "" Or txtTotal.Text = "" Then
    MsgBox "FORMULÁRIO INCOMPLETO!", , "Aviso do Sistema"
    cboLocatario.SetFocus
    Exit Sub
End If



If txtCodigo.Text = "" Then Exit Sub

If FaturaPaga Then
    MsgBox "Esta fatura já foi paga e não pode ser excluída.", vbInformation, "Aviso do Sistema"
    Exit Sub
End If

If ShowMsg("Excluir essa fatura?", vbInformation + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub

sSQL = "DELETE FROM fatura WHERE (COD_FATURA = " & txtCodigo.Text & ")"
bRet = dbData.Execute(sSQL)

If Not bRet Then
   ShowMsg "Não foi possível excluir o registro.", vbCritical
   Exit Sub
End If

'MUDAR O STATUS=-1 PARA STATUS=0 NA TABELA TAXAS
dbData.Execute "UPDATE taxas SET STATUS = 0, COD_FATURA = 0 WHERE COD_FATURA = " & txtCodigo.Text & ""

'MUDAR O STATUS=-1 PARA STATUS=0 NA TABELA MULTAS
dbData.Execute "UPDATE multas SET STATUS = 0, COD_FATURA = 0 WHERE COD_FATURA = " & txtCodigo.Text & ""

cmdImprimir.Enabled = True
cmdNovo.Enabled = True
cmdSalvar.Enabled = False
    
Limpar_Campos
Form_Load
End Sub


Private Sub cmdExibir_Click()
Dim varSituacao As String

If cboSituacao.Text = "TODAS" Then
      varSituacao = " "
ElseIf cboSituacao.Text = "À PAGAR" Then
    varSituacao = "AND (STATUS = 0) "
ElseIf cboSituacao.Text = "PAGAS" Then
    varSituacao = "AND (STATUS <> 0) "
Else

End If

If cboTipo.Text = "TODOS" Then
    sSQL = "SELECT *, CASE STATUS WHEN 0 THEN 'À PAGAR' ELSE 'PAGO' END as var_STATUS  FROM FATURA WHERE COD_LOCATARIO > 1 " & varSituacao & "  ORDER BY COD_FATURA desc"
ElseIf cboTipo.Text = "MENSAL" Then
    If cboMes.Text = "" Or cboAno.Text = "" Then Exit Sub
    sSQL = "SELECT *, CASE STATUS WHEN 0 THEN 'À PAGAR' ELSE 'PAGO' END as var_STATUS  FROM FATURA WHERE (MONTH(vencimento) = " & cboMes.ListIndex + 1 & ") AND (YEAR(vencimento) = " & cboAno & ") " & varSituacao & "  ORDER BY COD_FATURA desc"
ElseIf cboTipo.Text = "LOCATÁRIO" Then
    If txtCodLocLocatario.Text = "" Then Exit Sub
    sSQL = "SELECT *, CASE STATUS WHEN 0 THEN 'À PAGAR' ELSE 'PAGO' END as var_STATUS  FROM FATURA WHERE (COD_LOCATARIO = " & txtCodLocLocatario.Text & ") " & varSituacao & "  ORDER BY COD_FATURA desc"
Else
    sSQL = "SELECT *, CASE STATUS WHEN 0 THEN 'À PAGAR' ELSE 'PAGO' END as var_STATUS  FROM FATURA WHERE COD_LOCATARIO > 1 " & varSituacao & "  ORDER BY COD_FATURA desc"
End If



Set r = dbData.OpenRecordset(sSQL)

FormatarGrid r

lblLocQuant.Caption = r.RecordCount
lblTotalGrid.Caption = Format(SomaGrid(grid_Ver_Horario, 8), ocMONEY)

If r.State <> 0 Then r.Close
Set r = Nothing

printSQL = sSQL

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

Private Sub cmdIMPFatura_Click()
Dim r As ADODB.Recordset
Dim sErr As String

On Error GoTo deuErro
Me.Hide

Set r = dbData.OpenRecordset(printSQL)

Set REL_FaturaConsulta.Relatorio.Recordset = r

REL_FaturaConsulta.Relatorio.Ativar
Unload REL_FaturaConsulta

Me.Show 1
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Erro ao imprimir: " & sErr, vbExclamation, "Aviso do Sistema"
Me.Show 1
End Sub

Private Sub cmdImprimir_Click()
On Error GoTo deuErro
Me.Hide
REL_Fatura_Impressao.loadPedidos txtCodigo.Text


REL_Fatura_Impressao.Relatorio.NumeroRegistros = 2
REL_Fatura_Impressao.Relatorio.Pagina = pagUsuario
REL_Fatura_Impressao.Relatorio.MargemDireita = 0
REL_Fatura_Impressao.Relatorio.MargemEsquerda = 1
REL_Fatura_Impressao.Relatorio.MargemInferior = 0
REL_Fatura_Impressao.Relatorio.MargemSuperior = 1
REL_Fatura_Impressao.Relatorio.AlturaPapel = 296
REL_Fatura_Impressao.Relatorio.LarguraPapel = 210
REL_Fatura_Impressao.Relatorio.Ativar
Me.Show 1
Exit Sub

deuErro:
MsgBox "Erro ao imprimir: " & Err.Description, vbExclamation, "Aviso do Sistema"
Me.Show 1
End Sub

Private Sub cmdNovo_Click()
Limpar_Campos
Autonumeracao
'Form_Load
frmLocatario.Enabled = True
frmFatura.Enabled = True
frmTaxas.Enabled = True
cmdNovo.Enabled = False
cmdSalvar.Enabled = True
cmdCancelar.Enabled = True
cmdImprimir.Enabled = False
cmdAlterar.Enabled = False
cmdExcluir.Enabled = False
cboLocatario.SetFocus
End Sub

Private Sub cmdSalvar_Click()
Dim bTrans As Boolean
Dim sErr As String

If Not ValidarFatura Then Exit Sub

On Error GoTo TrataErro

'recalcula o numero na hora de gravar (outro computador pode ter gravado desde o clique em Novo)
Autonumeracao

dbData.Execute "BEGIN TRANSACTION"
bTrans = True
If Not Inserir_Dados Then
    dbData.Execute "ROLLBACK TRANSACTION"
    bTrans = False
    ShowMsg "Não foi possível cadastrar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
    Exit Sub
End If
MARCAR_TAXAS
MARCAR_MULTA
dbData.Execute "COMMIT TRANSACTION"
bTrans = False

cmdNovo.Enabled = True
cmdSalvar.Enabled = False
cmdCancelar.Enabled = False
cmdImprimir.Enabled = True
cmdAlterar.Enabled = True
cmdExcluir.Enabled = True
frmLocatario.Enabled = False
frmFatura.Enabled = False
frmTaxas.Enabled = False
Exit Sub

TrataErro:
sErr = Err.Description
On Error Resume Next
If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
On Error GoTo 0
MsgBox "Não foi possível gravar a fatura:" & vbCrLf & sErr, vbExclamation, "Aviso do Sistema"
End Sub


Private Function Inserir_Dados() As Boolean
Dim sSQL As String

sSQL = "INSERT INTO fatura (COD_FATURA, COD_LOCATARIO, NOME, PROPRIETARIO, BAIRRO, RUA, NUM, DATA_LEITURA, LEITURA_INICIAL, LEITURA_FINAL, CONSUMO, VALOR_NORMAL, VENCIMENTO, VALOR_TOTAL, TAXA_SERVICO, TAXA_HIDROMETRO, TAXA_RELIGACAO, TAXA_DESLIGAMENTO, MULTA, JUROS, STATUS, STATUS_MARCADA) VALUES (" & _
        txtCodigo.Text & ", " & txtCodLocatario.Text & ", '" & SQ(cboLocatario.Text) & "', '" & SQ(txtProprietario.Text) & "', '" & SQ(txtBairro.Text) & "', '" & SQ(txtRua.Text) & "', " & txtNum.Text & ", CONVERT(DATETIME, '" & Format$(mskData.Text, ocDATA) & "', 103), " & txtInicial.Text & ", " & txtFinal.Text & ", " & txtConsumo.Text & ", " & Replace(CCur(txtFatura.Text), ",", ".") & ", CONVERT(DATETIME, '" & Format$(mskVencimento.Text, ocDATA) & "', 103), " & Replace(CCur(txtTotal.Text), ",", ".") & ", " & Replace(CCur(txtServicos.Text), ",", ".") & ", " & Replace(CCur(txtHidrometro.Text), ",", ".") & ", " & Replace(CCur(txtReligacao.Text), ",", ".") & ", " & Replace(CCur(txtDesligamento.Text), ",", ".") & ", " & Replace(CCur(txtAtraso.Text), ",", ".") & ", " & Replace(CCur(txtJuros.Text), ",", ".") & ", 0, 0);"

Inserir_Dados = dbData.Execute(sSQL)

End Function


Private Sub Form_Load()
mskData.Text = Format(Date, "dd/mm/yy")
txtAtraso.Text = Format(0, ocMONEY)
txtJuros.Text = Format(0, ocMONEY)
txtServicos.Text = Format(0, ocMONEY)
txtHidrometro.Text = Format(0, ocMONEY)
txtReligacao.Text = Format(0, ocMONEY)
txtFatura = Format(0, ocMONEY)
txtDesligamento.Text = Format(0, ocMONEY)

frmLocatario.Enabled = False
frmFatura.Enabled = False
frmTaxas.Enabled = False
cmdNovo.Enabled = True
cmdSalvar.Enabled = False
cmdCancelar.Enabled = False
cmdImprimir.Enabled = False
cmdAlterar.Enabled = False
cmdExcluir.Enabled = False
'guia consulta
lblLocatario.Visible = False
cboLocLocatario.Visible = False
lblMes.Visible = False
lblAno.Visible = False
cboMes.Visible = False
cboAno.Visible = False

SSTab1.Tab = 0
Set moCombo = New cComboHelper
End Sub
Private Sub cboAno_GotFocus()
   Dim iAno As Integer, FirstYear As Integer, LastYear As Integer
   Dim i As Integer
   
   cboAno.Clear
   
   iAno = Year(Date)
   FirstYear = iAno - 2
   LastYear = iAno + 2
   
   For i = LastYear To FirstYear Step -1
      cboAno.AddItem i
   Next
End Sub


Private Function Atualizar_Dados() As Boolean
Dim sSQL As String

'Comando de atualização
sSQL = "UPDATE fatura SET " & _
"COD_FATURA = " & txtCodigo.Text & ", " & _
"COD_LOCATARIO = " & txtCodLocatario.Text & ", " & _
"NOME = '" & SQ(cboLocatario.Text) & "', " & _
"PROPRIETARIO = '" & SQ(txtProprietario.Text) & "', " & _
"BAIRRO = '" & SQ(txtBairro.Text) & "', " & _
"RUA = '" & SQ(txtRua.Text) & "', " & _
"NUM = " & txtNum.Text & ", " & _
"DATA_LEITURA = CONVERT(DATETIME, '" & Format$(mskData.Text, ocDATA) & "', 103), " & _
"LEITURA_INICIAL = " & txtInicial.Text & ", " & _
"LEITURA_FINAL = " & txtFinal.Text & ", " & _
"CONSUMO = " & txtConsumo.Text & ", " & _
"VALOR_NORMAL = " & Replace(CCur(txtFatura.Text), ",", ".") & ", " & _
"VENCIMENTO = CONVERT(DATETIME, '" & Format$(mskVencimento.Text, ocDATA) & "', 103), " & _
"VALOR_TOTAL = " & Replace(CCur(txtTotal.Text), ",", ".") & ", " & _
"TAXA_SERVICO = " & Replace(CCur(txtServicos.Text), ",", ".") & ", " & _
"TAXA_HIDROMETRO = " & Replace(CCur(txtHidrometro.Text), ",", ".") & ", " & _
"TAXA_RELIGACAO = " & Replace(CCur(txtReligacao.Text), ",", ".") & ", " & _
"TAXA_DESLIGAMENTO = " & Replace(CCur(txtDesligamento.Text), ",", ".") & ", " & _
"MULTA = " & Replace(CCur(txtAtraso.Text), ",", ".") & ", " & _
"JUROS = " & Replace(CCur(txtJuros.Text), ",", ".") & ""


'Condição para atualização
sSQL = sSQL & " WHERE (COD_FATURA = " & txtCodigo.Text & ");"

'Retorna o resultado da atualização
Atualizar_Dados = dbData.Execute(sSQL)
End Function


Private Sub FormatarGrid(rTabela As ADODB.Recordset)
Dim i As Integer, x As Integer
Dim aCor As ColorConstants

With grid_Ver_Horario
   .Clear
   .Cols = 10
   .Rows = 2
   
   .ColWidth(0) = 0
   .ColWidth(1) = 600
   .ColWidth(2) = 1000
   .ColWidth(3) = 1050
   .ColWidth(4) = 2700
   .ColWidth(5) = 1500
   .ColWidth(6) = 750
   .ColWidth(7) = 750
   .ColWidth(8) = 800
   .ColWidth(9) = 1050
   
   For x = 0 To .Cols - 1
      .Col = x
      .Row = 0
      .CellFontBold = True
   Next
   
   .TextMatrix(0, 1) = "COD"
   .TextMatrix(0, 2) = "STATUS"
   .TextMatrix(0, 3) = "VENC."
   .TextMatrix(0, 4) = "LOCATÁRIO"
   .TextMatrix(0, 5) = "ENDEREÇO"
   .TextMatrix(0, 6) = "NUM"
   .TextMatrix(0, 7) = "CONS"
   .TextMatrix(0, 8) = "VALOR"
   .TextMatrix(0, 9) = "PGTO"
   
   .Redraw = False
   
   i = 1
   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         .TextMatrix(.Rows - 1, 1) = rTabela("COD_FATURA")
         .TextMatrix(.Rows - 1, 2) = rTabela("VAR_STATUS")
         .TextMatrix(.Rows - 1, 3) = ValidateNull(rTabela("VENCIMENTO"))
         .TextMatrix(.Rows - 1, 4) = rTabela("NOME")
         .TextMatrix(.Rows - 1, 5) = rTabela("RUA")
         .TextMatrix(.Rows - 1, 6) = ValidateNull(rTabela("NUM"))
         .TextMatrix(.Rows - 1, 7) = rTabela("CONSUMO")
         .TextMatrix(.Rows - 1, 8) = Format(rTabela("VALOR_TOTAL"), ocMONEY)
         If IsNull(rTabela("PAGAMENTO")) Then
            .TextMatrix(.Rows - 1, 9) = ""
         ElseIf Year(rTabela("PAGAMENTO")) <= 1900 Then
            .TextMatrix(.Rows - 1, 9) = ""   'pagamentos antigos ficaram com 01/01/1900 (data nao gravada)
         Else
            .TextMatrix(.Rows - 1, 9) = Format(rTabela("PAGAMENTO"), "dd/mm/yy")
         End If
         rTabela.MoveNext
        
         .Rows = .Rows + 1
         i = i + 1
      Loop
   End If
   .Rows = .Rows - 1
   
 'Colocar a coluna em negrito
   For i = 1 To .Rows - 1
      .Row = i
      .Col = 2
      .CellFontBold = True
   Next

   'For i = 1 To .Rows - 1
   '   .Row = i
   '   .Col = 3
   '   .CellFontBold = True
   'Next
 
   'mudar a cor da fonte
   For i = 1 To .Rows - 1
      If UCase(Trim(.TextMatrix(i, 2))) = UCase("PAGO") Then
         aCor = vbBlue
      ElseIf UCase(Trim(.TextMatrix(i, 2))) = UCase("À PAGAR") Then
         aCor = vbRed
      End If
      
      .Col = 2 'a coluna do aberto ou fechado
      .Row = i
      .CellForeColor = aCor
   Next
   
   .Redraw = True
End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set moCombo = Nothing
End Sub


Private Sub grid_Ver_Horario_DblClick()
If grid_Ver_Horario.Row < 1 Then Exit Sub
If Not IsNumeric(grid_Ver_Horario.TextMatrix(grid_Ver_Horario.Row, 1)) Then Exit Sub
SSTab1.Tab = 0
cmdSalvar.Enabled = False
cmdAlterar.Enabled = True
cmdExcluir.Enabled = True
cmdImprimir.Enabled = True
txtCodigo.Text = ""
txtCodigo.Text = (grid_Ver_Horario.TextMatrix(grid_Ver_Horario.Row, 1))
End Sub


Private Sub mskData_GotFocus()
If mskData.Text = "" Then mskData.Text = Format(Date, "dd/mm/yy")
SelectControl mskData
End Sub

Private Sub Autonumeracao()
Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT ISNULL(MAX(COD_FATURA), 0) AS COD FROM FATURA;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then txtCodigo.Text = r("COD") + 1
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub
Private Sub Limpar_Campos()
If cmdAlterar.Enabled = False Then txtCodigo.Text = ""
txtCodLocatario.Text = ""
cboLocatario.Text = ""
txtProprietario.Text = ""
txtBairro.Text = ""
txtRua.Text = ""
txtNum.Text = ""
mskData.Mask = ""
mskData.Text = ""
txtInicial.Text = ""
txtFinal.Text = ""
txtConsumo.Text = ""
txtValor1.Text = ""
txtValor2.Text = ""
mskVencimento.Mask = ""
mskVencimento.Text = ""
txtAtraso.Text = Format(0, ocMONEY)
txtJuros.Text = Format(0, ocMONEY)
txtServicos.Text = Format(0, ocMONEY)
txtHidrometro.Text = Format(0, ocMONEY)
txtReligacao.Text = Format(0, ocMONEY)
txtFatura.Text = Format(0, ocMONEY)
txtDesligamento.Text = Format(0, ocMONEY)
txtTotal.Text = ""
End Sub
Private Sub mskData_KeyPress(KeyAscii As Integer)
mskData.Mask = "##/##/##"
End Sub


Private Sub mskData_LostFocus()
If mskData.Text = "" Or mskData.Text = "__/__/__" Then
    mskData.Mask = ""
    mskData.Text = ""
Else
    If IsDate(mskData.Text) Then
        Exit Sub
    Else
        MsgBox "DATA INVÁLIDA!" & vbCrLf & "A data digitada está incompleta ou errada." & vbCrLf & "Verifique e digite novamente.", vbInformation, "Aviso do Sistema"
        mskData.SetFocus
    End If
End If

End Sub

Private Sub mskVencimento_GotFocus()
Dim dData As Date
Dim dVenc As Date

'sugere o dia 10 apenas se o campo estiver vazio (nao sobrescreve data digitada/carregada)
If Replace(Replace(Replace(mskVencimento.Text, "_", ""), "/", ""), " ", "") <> "" Then SelectControl mskVencimento: Exit Sub
If Not IsDate(mskData.Text) Then SelectControl mskVencimento: Exit Sub
dData = CDate(mskData.Text)
mTar = Tarifa_Vigente(dData)
If Day(dData) > mTar.DiaCorte Then
    dVenc = DateSerial(Year(dData), Month(dData) + 1, mTar.DiaVenc)
Else
    dVenc = DateSerial(Year(dData), Month(dData), mTar.DiaVenc)
End If
mskVencimento.Text = Format(dVenc, "dd/mm/yy")

SelectControl mskVencimento
End Sub

Private Sub mskVencimento_KeyPress(KeyAscii As Integer)
mskVencimento.Mask = "##/##/##"
End Sub


Private Sub mskVencimento_LostFocus()
If mskVencimento.Text = "" Or mskVencimento.Text = "__/__/__" Then
    mskVencimento.Mask = ""
    mskVencimento.Text = ""
Else
    If IsDate(mskVencimento.Text) Then
        Exit Sub
    Else
        MsgBox "DATA INVÁLIDA!" & vbCrLf & "A data digitada está incompleta ou errada." & vbCrLf & "Verifique e digite novamente.", vbInformation, "Aviso do Sistema"
        mskVencimento.SetFocus
    End If
End If
End Sub

Private Sub txtAtraso_Change()
txtTotal_GotFocus
End Sub

Private Sub txtCodigo_Change()
Dim sSQL As String
Dim r As ADODB.Recordset

If cmdSalvar.Enabled = False Then

If txtCodigo.Text = "" Then Exit Sub
    sSQL = "SELECT * FROM FATURA WHERE (COD_FATURA = " & txtCodigo.Text & ")"
    Set r = dbData.OpenRecordset(sSQL)
    
    If r.BOF Then
       If r.State <> 0 Then r.Close
       Set r = Nothing
       Exit Sub
    End If

    Limpar_Campos
    Mostrar_Entrada r
    
    
    If r.State <> 0 Then r.Close
    Set r = Nothing
    
    cmdSalvar.Enabled = False
    cmdAlterar.Enabled = True
    cmdExcluir.Enabled = True
    frmFatura.Enabled = True
    frmTaxas.Enabled = True
End If


End Sub

Private Sub txtCodLocatario_Change()
txtTipo.Text = ""
txtProprietario.Text = ""
txtBairro.Text = ""
txtRua.Text = ""
txtNum.Text = ""
mskData.Mask = ""
mskData.Text = ""
txtInicial.Text = ""
txtFinal.Text = ""
txtConsumo.Text = ""
txtValor1.Text = ""
txtValor2.Text = ""
mskVencimento.Mask = ""
mskVencimento.Text = ""
txtAtraso.Text = Format(0, ocMONEY)
txtJuros.Text = Format(0, ocMONEY)
txtServicos.Text = Format(0, ocMONEY)
txtHidrometro.Text = Format(0, ocMONEY)
txtReligacao.Text = Format(0, ocMONEY)
txtFatura.Text = Format(0, ocMONEY)
txtDesligamento.Text = Format(0, ocMONEY)
txtTotal.Text = ""
    
If cboLocatario.ListIndex <> -1 Then
    'localiza o cliente
    sSQL = "SELECT * FROM Cliente WHERE (CODIGO = " & Val(txtCodLocatario.Text) & ")"
    Set r = dbData.OpenRecordset(sSQL)
    If r.EOF Then
        If r.State <> 0 Then r.Close
        Set r = Nothing
        Exit Sub
    End If
    
    txtProprietario.Text = ValidateNull(r("NOME"))
    txtBairro.Text = ValidateNull(r("BAIRRO"))
    txtRua.Text = ValidateNull(r("RUA"))
    txtNum.Text = ValidateNull(r("NUM"))
    txtTipo.Text = ValidateNull(r("TIPO"))
    
    AplicarTarifa txtTipo.Text
    
    
    'EXIBIR A TAXAS EXTRAS===============
    If txtCodLocatario.Text <> "" And txtRua.Text <> "" And txtNum.Text <> "" And txtBairro.Text <> "" Then
        sSQL = "SELECT * FROM TAXAS WHERE COD_LOCATARIO = " & txtCodLocatario.Text & " AND STATUS = 0 AND RUA = '" & SQ(txtRua.Text) & "' AND NUM = '" & SQ(txtNum.Text) & "' AND BAIRRO = '" & SQ(txtBairro.Text) & "' ORDER BY COD_FATURA"
        Set r = dbData.OpenRecordset(sSQL)
        
        If r.RecordCount <> 0 Then
            r.MoveFirst
            txtCodTaxas.Text = ValidateNull(r("CODIGO"))
            txtServicos.Text = ValidateNull(r("SERVICO"))
            txtHidrometro.Text = ValidateNull(r("HIDROMETRO"))
            txtReligacao.Text = ValidateNull(r("RELIGACAO"))
            txtDesligamento.Text = ValidateNull(r("DESLIGAMENTO"))
        Else
            txtCodTaxas.Text = 0
            txtServicos.Text = Format(0, ocMONEY)
            txtHidrometro.Text = Format(0, ocMONEY)
            txtReligacao.Text = Format(0, ocMONEY)
            txtDesligamento.Text = Format(0, ocMONEY)
        End If
    End If
    
    'EXIBIR A MULTA/JUROS===============
    chkMulta.Value = Checked
    Mostrar_Multas
    
    
    'CONTAR QUANTOS REGISTROS=========
    sSQL = "SELECT COUNT(NOME)AS CONTAR FROM Cliente WHERE (LOCATARIO = '" & SQ(cboLocatario.Text) & "')"
    Set r = dbData.OpenRecordset(sSQL)
    
    Dim RESULTADO As Double
    r.MoveFirst
    If r.RecordCount = 0 Then
        lblContar.Caption = Format(0, "00") & " casa(s)"
    Else
        Do
        RESULTADO = ValidateNull(r("CONTAR"))
        r.MoveNext
        lblContar.Caption = Format(RESULTADO, "00") & " casa(s)"
        Loop While Not r.EOF = True
    End If
End If

End Sub

Private Sub txtConsumo_GotFocus()
If txtInicial.Text <> "" And txtFinal.Text <> "" Then
    Dim INICIAL As Long
    Dim FINAL As Long
    Dim CONSUMO As Long
    
    INICIAL = Val(txtInicial.Text)
    FINAL = Val(txtFinal.Text)
    CONSUMO = FINAL - INICIAL
    txtConsumo.Text = CONSUMO
End If

SelectControl txtConsumo
End Sub


Private Sub txtDesligamento_Change()
txtTotal_GotFocus
End Sub

Private Sub txtFatura_Change()
txtTotal_GotFocus
End Sub

Private Sub txtFatura_GotFocus()
If txtValor1.Text <> "" And txtValor2.Text <> "" And txtConsumo.Text <> "" Then
Dim CONSUMO As Long
Dim VALOR1 As Currency
Dim VALOR2 As Currency
Dim RESULTADO As Currency

Dim CONSUMO1 As Long
Dim CONSUMO2 As Long
Dim Resultado1 As Currency
Dim RESULTADO2 As Currency

AplicarTarifa txtTipo.Text      'tarifa vigente na data da leitura
VALOR1 = txtValor1.Text
VALOR2 = txtValor2.Text

If Val(txtConsumo.Text) <= mTar.Limite Then
    CONSUMO = mTar.Limite       'consumo minimo: cobra o minimo mesmo que tenha consumido menos
Else
    CONSUMO = Val(txtConsumo.Text)
End If

If Val(txtConsumo.Text) <= mTar.Limite Then
    RESULTADO = VALOR1 * CONSUMO
    txtFatura.Text = Format(RESULTADO, ocMONEY)
Else
    CONSUMO1 = mTar.Limite
    CONSUMO2 = CONSUMO - mTar.Limite
    Resultado1 = CONSUMO1 * VALOR1
    RESULTADO2 = CONSUMO2 * VALOR2
    RESULTADO = Resultado1 + RESULTADO2
    txtFatura = Format(RESULTADO, ocMONEY)
End If
End If

SelectControl txtFatura
End Sub
Private Sub txtFinal_GotFocus()
SelectControl txtFinal
End Sub

Private Sub txtFinal_LostFocus()
If IsNumeric(txtFinal) Then
    txtFinal.Text = Format(txtFinal, "000000")
Else
    txtFinal.Text = ""
End If
End Sub


Private Sub txtHidrometro_Change()
txtTotal_GotFocus
End Sub

Private Sub txtInicial_GotFocus()
'sugere a leitura inicial (= leitura final da ultima fatura do imovel) apenas em fatura NOVA;
'ao editar uma fatura existente nao mexe no valor gravado
Dim rU As ADODB.Recordset

If cmdSalvar.Enabled And txtCodLocatario.Text <> "" And txtRua.Text <> "" And txtNum.Text <> "" And txtBairro.Text <> "" Then
    Set rU = dbData.OpenRecordset("SELECT TOP 1 LEITURA_FINAL FROM FATURA WHERE COD_LOCATARIO = " & txtCodLocatario.Text & " AND RUA = '" & SQ(txtRua.Text) & "' AND BAIRRO = '" & SQ(txtBairro.Text) & "' AND NUM = " & Val(txtNum.Text) & " ORDER BY COD_FATURA DESC")
    If rU.EOF Then
        txtInicial.Text = Format(0, "000000")
    ElseIf Not IsNull(rU("LEITURA_FINAL")) Then
        txtInicial.Text = Format(rU("LEITURA_FINAL"), "000000")
    End If
    If rU.State <> 0 Then rU.Close
    Set rU = Nothing
End If

SelectControl txtInicial
End Sub

Private Sub txtInicial_LostFocus()
If IsNumeric(txtInicial) Then
    txtInicial.Text = Format(txtInicial, "000000")
Else
    txtInicial.Text = ""
End If
End Sub


Private Sub txtJuros_Change()
txtTotal_GotFocus
End Sub

Private Sub txtReligacao_Change()
txtTotal_GotFocus
End Sub

Private Sub txtServicos_Change()
txtTotal_GotFocus
End Sub


Private Sub txtTotal_GotFocus()
txtTotal.SelStart = 0
txtTotal.SelLength = Len(txtTotal)

    Dim FATURA As Currency
    Dim ATRASO As Currency
    Dim Juros As Currency
    Dim Servicos As Currency
    Dim HIDROMETRO As Currency
    Dim RELIGACAO As Currency
    Dim DESLIGAMENTO As Currency
    Dim RESULTADO As Currency
    
    FATURA = txtFatura.Text
    If txtAtraso.Text = "" Then ATRASO = 0 Else ATRASO = txtAtraso.Text
     If txtJuros.Text = "" Then Juros = 0 Else Juros = txtJuros.Text
    Servicos = txtServicos.Text
    HIDROMETRO = txtHidrometro.Text
    RELIGACAO = txtReligacao.Text
    DESLIGAMENTO = txtDesligamento.Text
    RESULTADO = FATURA + ATRASO + Juros + Servicos + HIDROMETRO + RELIGACAO + DESLIGAMENTO
    txtTotal.Text = Format(RESULTADO, ocMONEY)
End Sub


Private Sub txtValor1_GotFocus()
SelectControl txtValor1
End Sub


Private Sub txtValor2_GotFocus()
SelectControl txtValor2
End Sub


