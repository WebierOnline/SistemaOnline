VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form OS_Recapadora 
   Caption         =   "ORDEM DE SERVIÇOS"
   ClientHeight    =   9900
   ClientLeft      =   120
   ClientTop       =   690
   ClientWidth     =   12825
   ForeColor       =   &H00008000&
   Icon            =   "OS_Recapadora.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   9900
   ScaleWidth      =   12825
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   675
      Left            =   0
      ScaleHeight     =   645
      ScaleWidth      =   12645
      TabIndex        =   104
      Top             =   0
      Width           =   12675
      Begin VB.TextBox txtCodOS 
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
         Left            =   11340
         TabIndex        =   106
         TabStop         =   0   'False
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label Label33 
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
         Left            =   10860
         TabIndex        =   107
         Top             =   120
         Width           =   420
      End
      Begin VB.Image Image1 
         Height          =   555
         Left            =   3120
         Picture         =   "OS_Recapadora.frx":1EDA
         Top             =   0
         Width           =   675
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ORDEM DE SERVIÇOS"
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
         Left            =   3900
         TabIndex        =   105
         Top             =   120
         Width           =   3360
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   108
      Top             =   9630
      Width           =   12825
      _ExtentX        =   22622
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   11721
            Text            =   "Desenv.: Online.Info Sistemas - Tel.: (89) 9 9427-5280"
            TextSave        =   "Desenv.: Online.Info Sistemas - Tel.: (89) 9 9427-5280"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "14:20"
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
      Height          =   8865
      Left            =   120
      TabIndex        =   109
      Top             =   720
      Width           =   12630
      _ExtentX        =   22278
      _ExtentY        =   15637
      _Version        =   393216
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   452
      TabMaxWidth     =   2646
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "SITUAÇÃO"
      TabPicture(0)   =   "OS_Recapadora.frx":2441
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblPecasServicos"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblQuantOS"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "lblSomaDesconto"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "llblTotalSemDesconto"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label15"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "cmdEmitirNFe"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "cmdEmitirNFCe"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "cmdEmitirNFSe"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "cmdReabrir"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "cmdExcluir"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "cmdImpGarantia1"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "cmdImpPedido1"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "cmdImpOrcamento1"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "cmdImpEntrada1"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "cmdFinanceiroOS"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "cmdNovoOS"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "cmdEditarOS"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "GridPecasServicos"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Grid_OS"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Text2"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "optFinanceiroAberto"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "optFinanceiroFechado"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Frame6"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Text1"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).ControlCount=   24
      TabCaption(1)   =   "CADASTRO"
      TabPicture(1)   =   "OS_Recapadora.frx":245D
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblDataAberturaCaixa"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "cmdImpPedido2"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "cmdImpOrcamento2"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "cmdImpEntrada2"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "cmdNovo"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "cmdGerarEntrada"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "cmdApagar"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "cmdAlterar"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "cmdCancelarEntrada"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "frmPrincipal"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "frmSecundario"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "txtCodPedido"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "frmParecer"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).ControlCount=   13
      TabCaption(2)   =   "FINANCEIRO"
      TabPicture(2)   =   "OS_Recapadora.frx":2479
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "frmVendaFechamento"
      Tab(2).Control(1)=   "cmdFinalizarAV"
      Tab(2).Control(2)=   "cmdFinalizarAP"
      Tab(2).ControlCount=   3
      TabCaption(3)   =   " "
      TabPicture(3)   =   "OS_Recapadora.frx":2495
      Tab(3).ControlEnabled=   0   'False
      Tab(3).ControlCount=   0
      TabCaption(4)   =   " "
      TabPicture(4)   =   "OS_Recapadora.frx":24B1
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "lblQuantFiltro"
      Tab(4).ControlCount=   1
      Begin VB.Frame frmParecer 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Parecer Técnico"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2955
         Left            =   -72060
         TabIndex        =   226
         Top             =   3180
         Visible         =   0   'False
         Width           =   4935
         Begin VB.TextBox txtParecerTecnico 
            Appearance      =   0  'Flat
            Height          =   2295
            Left            =   60
            MultiLine       =   -1  'True
            TabIndex        =   227
            Top             =   240
            Width           =   4815
         End
         Begin ChamaleonBtn.chameleonButton cmdCancelarParecer 
            Height          =   315
            Left            =   3840
            TabIndex        =   228
            Top             =   2580
            Width           =   975
            _ExtentX        =   1720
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
            MICON           =   "OS_Recapadora.frx":24CD
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdSalvarParecer 
            Height          =   315
            Left            =   2820
            TabIndex        =   229
            Top             =   2580
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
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
            MICON           =   "OS_Recapadora.frx":24E9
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
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00400000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   420
         Left            =   60
         TabIndex        =   111
         Text            =   "ORDEM DE SERVIÇO"
         Top             =   600
         Width           =   12495
      End
      Begin VB.Frame Frame6 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ClipControls    =   0   'False
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   120
         TabIndex        =   215
         Top             =   270
         Width           =   4335
         Begin VB.OptionButton optGarantia 
            Caption         =   "Garantia"
            Height          =   195
            Left            =   3300
            TabIndex        =   219
            Top             =   120
            Width           =   975
         End
         Begin VB.OptionButton optOrcamento 
            Caption         =   "Orçamento"
            Height          =   195
            Left            =   2040
            TabIndex        =   218
            Top             =   120
            Width           =   1215
         End
         Begin VB.OptionButton optServico 
            Caption         =   "Serviço"
            Height          =   195
            Left            =   1020
            TabIndex        =   217
            Top             =   120
            Width           =   855
         End
         Begin VB.OptionButton optTodos 
            Caption         =   "Todos"
            Height          =   195
            Left            =   120
            TabIndex        =   216
            Top             =   120
            Value           =   -1  'True
            Width           =   855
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
         Height          =   8280
         Left            =   -72600
         TabIndex        =   165
         Top             =   360
         Visible         =   0   'False
         Width           =   7515
         Begin VB.Frame frmDescAplicado 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Desconto aplicado"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1095
            Left            =   120
            TabIndex        =   237
            Top             =   840
            Width           =   1695
            Begin VB.OptionButton optServicos 
               BackColor       =   &H00C0FFFF&
               Caption         =   "Serviços"
               Height          =   195
               Left            =   120
               TabIndex        =   240
               Top             =   720
               Width           =   975
            End
            Begin VB.OptionButton optProdutos 
               BackColor       =   &H00C0FFFF&
               Caption         =   "Produtos"
               Height          =   195
               Left            =   120
               TabIndex        =   239
               Top             =   480
               Value           =   -1  'True
               Width           =   1035
            End
            Begin VB.OptionButton optTudo 
               BackColor       =   &H00C0FFFF&
               Caption         =   "Tudo"
               Height          =   195
               Left            =   120
               TabIndex        =   238
               Top             =   240
               Width           =   795
            End
         End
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
            Height          =   3675
            Left            =   120
            TabIndex        =   164
            Top             =   2640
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
               Height          =   1635
               Left            =   660
               TabIndex        =   169
               Top             =   1980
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
            Begin VB.Image imgFormaDesa 
               Height          =   825
               Index           =   0
               Left            =   840
               Picture         =   "OS_Recapadora.frx":2505
               Stretch         =   -1  'True
               Top             =   230
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaDesa 
               Height          =   810
               Index           =   1
               Left            =   2830
               Picture         =   "OS_Recapadora.frx":3FE8
               Stretch         =   -1  'True
               Top             =   230
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaDesa 
               Height          =   825
               Index           =   2
               Left            =   4830
               Picture         =   "OS_Recapadora.frx":58D7
               Stretch         =   -1  'True
               Top             =   230
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaDesa 
               Height          =   810
               Index           =   3
               Left            =   840
               Picture         =   "OS_Recapadora.frx":736B
               Stretch         =   -1  'True
               Top             =   1140
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaDesa 
               Height          =   825
               Index           =   5
               Left            =   4830
               Picture         =   "OS_Recapadora.frx":8E48
               Stretch         =   -1  'True
               Top             =   1140
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaDesa 
               Height          =   825
               Index           =   4
               Left            =   2830
               Picture         =   "OS_Recapadora.frx":A9A4
               Stretch         =   -1  'True
               Top             =   1140
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaSel 
               Height          =   825
               Index           =   4
               Left            =   2830
               Picture         =   "OS_Recapadora.frx":C5EC
               Stretch         =   -1  'True
               Top             =   1140
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgForma 
               Height          =   825
               Index           =   4
               Left            =   2830
               Picture         =   "OS_Recapadora.frx":E00A
               Top             =   1140
               Width           =   1650
            End
            Begin VB.Image imgFormaSel 
               Height          =   825
               Index           =   5
               Left            =   4830
               Picture         =   "OS_Recapadora.frx":F937
               Stretch         =   -1  'True
               Top             =   1140
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaSel 
               Height          =   825
               Index           =   3
               Left            =   840
               Picture         =   "OS_Recapadora.frx":1132B
               Stretch         =   -1  'True
               Top             =   1140
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaSel 
               Height          =   825
               Index           =   2
               Left            =   4830
               Picture         =   "OS_Recapadora.frx":12CA4
               Stretch         =   -1  'True
               Top             =   230
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaSel 
               Height          =   825
               Index           =   1
               Left            =   2830
               Picture         =   "OS_Recapadora.frx":1458C
               Stretch         =   -1  'True
               Top             =   230
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgFormaSel 
               Height          =   825
               Index           =   0
               Left            =   840
               Picture         =   "OS_Recapadora.frx":15E92
               Stretch         =   -1  'True
               Top             =   230
               Visible         =   0   'False
               Width           =   1620
            End
            Begin VB.Image imgForma 
               Height          =   825
               Index           =   5
               Left            =   4830
               Picture         =   "OS_Recapadora.frx":17854
               Top             =   1140
               Width           =   1650
            End
            Begin VB.Image imgForma 
               Height          =   825
               Index           =   0
               Left            =   840
               Picture         =   "OS_Recapadora.frx":19122
               Top             =   230
               Width           =   1620
            End
            Begin VB.Image imgForma 
               Height          =   825
               Index           =   3
               Left            =   840
               Picture         =   "OS_Recapadora.frx":1A9F8
               Top             =   1140
               Width           =   1620
            End
            Begin VB.Image imgForma 
               Height          =   825
               Index           =   2
               Left            =   4830
               Picture         =   "OS_Recapadora.frx":1C2D5
               Top             =   230
               Width           =   1635
            End
            Begin VB.Image imgForma 
               Height          =   825
               Index           =   1
               Left            =   2830
               Picture         =   "OS_Recapadora.frx":1DAEE
               Top             =   230
               Width           =   1635
            End
         End
         Begin VB.CommandButton Command1 
            Caption         =   "X"
            Height          =   195
            Left            =   7320
            TabIndex        =   196
            Top             =   60
            Width           =   195
         End
         Begin VB.Frame Frame17 
            BackColor       =   &H00C0FFFF&
            Height          =   675
            Left            =   2340
            TabIndex        =   193
            Top             =   6300
            Width           =   5055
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
               Left            =   1020
               TabIndex        =   82
               Top             =   180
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
               Left            =   3600
               Locked          =   -1  'True
               TabIndex        =   83
               TabStop         =   0   'False
               Top             =   180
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
               Left            =   3000
               TabIndex        =   195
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
               TabIndex        =   194
               Top             =   180
               Width           =   885
            End
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Forma Pagamento"
            Height          =   615
            Left            =   3360
            TabIndex        =   192
            Top             =   240
            Width           =   1695
            Begin VB.ComboBox cboTipoPgto 
               Height          =   315
               Left            =   60
               TabIndex        =   76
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
            TabIndex        =   191
            Top             =   240
            Width           =   2295
            Begin VB.ComboBox cboQuantForma 
               Height          =   315
               Left            =   60
               TabIndex        =   77
               Top             =   240
               Width           =   2175
            End
         End
         Begin VB.Timer tmrDebito 
            Enabled         =   0   'False
            Interval        =   150
            Left            =   180
            Top             =   7860
         End
         Begin VB.Frame Frame12 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Usuário"
            Height          =   615
            Left            =   120
            TabIndex        =   190
            Top             =   240
            Width           =   3195
            Begin VB.TextBox txtFuncAP 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   840
               Locked          =   -1  'True
               TabIndex        =   75
               TabStop         =   0   'False
               Top             =   240
               Width           =   2235
            End
            Begin VB.TextBox txtCodFuncAP 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   120
               TabIndex        =   74
               Top             =   240
               Width           =   675
            End
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00C0FFFF&
            Height          =   855
            Left            =   120
            TabIndex        =   180
            Top             =   6960
            Width           =   7275
            Begin VB.TextBox txtValorParc 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1620
               Locked          =   -1  'True
               TabIndex        =   90
               Text            =   "0"
               Top             =   420
               Width           =   1155
            End
            Begin VB.ComboBox cboQuantParc 
               Height          =   315
               Left            =   120
               TabIndex        =   88
               Text            =   "1"
               Top             =   420
               Width           =   735
            End
            Begin VB.ComboBox cboPrazo 
               Height          =   315
               Left            =   900
               TabIndex        =   89
               Text            =   "30"
               Top             =   420
               Width           =   675
            End
            Begin ChamaleonBtn.chameleonButton cmdCal2 
               Height          =   315
               Left            =   3780
               TabIndex        =   92
               Tag             =   "Calendario"
               Top             =   420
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
               MICON           =   "OS_Recapadora.frx":1F2DA
               PICN            =   "OS_Recapadora.frx":1F2F6
               PICH            =   "OS_Recapadora.frx":21649
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin MSMask.MaskEdBox mskInicio 
               Height          =   315
               Left            =   2820
               TabIndex        =   91
               Top             =   420
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskTermino 
               Height          =   315
               Left            =   4080
               TabIndex        =   93
               Top             =   420
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   556
               _Version        =   393216
               PromptChar      =   "_"
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Termino:"
               Height          =   195
               Left            =   4080
               TabIndex        =   187
               Top             =   180
               Width           =   615
            End
            Begin VB.Label Label16 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor Parc.:"
               Height          =   195
               Left            =   1620
               TabIndex        =   186
               Top             =   180
               Width           =   825
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Quant:"
               Height          =   195
               Left            =   120
               TabIndex        =   185
               Top             =   180
               Width           =   480
            End
            Begin VB.Label lblQuantParc 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Prazo:"
               Height          =   195
               Left            =   900
               TabIndex        =   183
               Top             =   180
               Width           =   450
            End
            Begin VB.Label lblInicio 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Inicio:"
               Height          =   195
               Left            =   2820
               TabIndex        =   182
               Top             =   180
               Width           =   420
            End
         End
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Height          =   1815
            Left            =   3960
            TabIndex        =   166
            Top             =   840
            Width           =   3435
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
               Left            =   2520
               TabIndex        =   80
               Top             =   960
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
               Left            =   2520
               TabIndex        =   79
               Top             =   600
               Visible         =   0   'False
               Width           =   855
            End
            Begin VB.TextBox txtDescItens 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   120
               TabIndex        =   175
               Top             =   1440
               Visible         =   0   'False
               Width           =   1215
            End
            Begin VB.PictureBox Picture4 
               BackColor       =   &H00C0FFFF&
               BorderStyle     =   0  'None
               Height          =   210
               Left            =   1440
               ScaleHeight     =   210
               ScaleWidth      =   1035
               TabIndex        =   84
               TabStop         =   0   'False
               Top             =   1020
               Width           =   1035
               Begin VB.OptionButton optAscrescPorc 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "%"
                  Height          =   210
                  Left            =   600
                  TabIndex        =   85
                  TabStop         =   0   'False
                  Top             =   0
                  Value           =   -1  'True
                  Width           =   435
               End
               Begin VB.OptionButton optAscrescRS 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "R$"
                  Height          =   210
                  Left            =   60
                  TabIndex        =   86
                  TabStop         =   0   'False
                  Top             =   0
                  Width           =   555
               End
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
               TabIndex        =   87
               ToolTipText     =   "Pressiona a tecla ""ENTER"" para desconto em dinheiro."
               Top             =   960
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
               TabIndex        =   78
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
               TabIndex        =   181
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
               TabIndex        =   81
               TabStop         =   0   'False
               Text            =   "0,00"
               Top             =   1320
               Width           =   1455
            End
            Begin VB.PictureBox Picture3 
               BackColor       =   &H00C0FFFF&
               BorderStyle     =   0  'None
               Height          =   210
               Left            =   1440
               ScaleHeight     =   210
               ScaleWidth      =   1035
               TabIndex        =   167
               TabStop         =   0   'False
               Top             =   660
               Width           =   1035
               Begin VB.OptionButton optDescPorc 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "%"
                  Height          =   210
                  Left            =   600
                  TabIndex        =   184
                  TabStop         =   0   'False
                  Top             =   0
                  Value           =   -1  'True
                  Width           =   435
               End
               Begin VB.OptionButton optDescRS 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "R$"
                  Height          =   210
                  Left            =   0
                  TabIndex        =   168
                  TabStop         =   0   'False
                  Top             =   0
                  Width           =   555
               End
            End
            Begin VB.Label Label30 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Acresc.:"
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
               Left            =   660
               TabIndex        =   179
               Top             =   960
               Width           =   720
            End
            Begin VB.Label Label31 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Desc.:"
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
               Left            =   780
               TabIndex        =   178
               Top             =   600
               Width           =   570
            End
            Begin VB.Label Label32 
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
               TabIndex        =   177
               Top             =   1380
               Width           =   510
            End
            Begin VB.Label Label36 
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
               TabIndex        =   176
               Top             =   300
               Width           =   840
            End
         End
         Begin ChamaleonBtn.chameleonButton cmdCancelar 
            Height          =   315
            Left            =   6540
            TabIndex        =   95
            Top             =   7860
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
            MICON           =   "OS_Recapadora.frx":2399C
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdFinalizar 
            Height          =   315
            Left            =   5640
            TabIndex        =   94
            Top             =   7860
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
            MICON           =   "OS_Recapadora.frx":239B8
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label lblInfoDebito 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "POR FAVOR, ENCAMINHE O CLIENTE PARA A GERÊNCIA"
            Height          =   195
            Left            =   120
            TabIndex        =   197
            Top             =   7860
            Visible         =   0   'False
            Width           =   4365
         End
      End
      Begin VB.OptionButton optFinanceiroFechado 
         Caption         =   "Fechado"
         Height          =   195
         Left            =   11520
         TabIndex        =   139
         Top             =   390
         Width           =   975
      End
      Begin VB.OptionButton optFinanceiroAberto 
         Caption         =   "Aberto"
         Height          =   195
         Left            =   10680
         TabIndex        =   138
         Top             =   390
         Value           =   -1  'True
         Width           =   795
      End
      Begin VB.TextBox txtCodPedido 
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
         Left            =   -63840
         TabIndex        =   128
         TabStop         =   0   'False
         Top             =   7800
         Width           =   1095
      End
      Begin VB.PictureBox frmSecundario 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   7515
         Left            =   -74880
         ScaleHeight     =   7485
         ScaleWidth      =   10305
         TabIndex        =   114
         Top             =   1260
         Width           =   10335
         Begin VB.PictureBox frmTotaisGeral 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            ForeColor       =   &H80000008&
            Height          =   1180
            Left            =   7560
            ScaleHeight     =   1155
            ScaleWidth      =   2685
            TabIndex        =   161
            Top             =   6240
            Visible         =   0   'False
            Width           =   2715
            Begin VB.TextBox txtDescGeral 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   330
               Left            =   1080
               Locked          =   -1  'True
               TabIndex        =   188
               TabStop         =   0   'False
               Top             =   420
               Width           =   1575
            End
            Begin VB.TextBox txtTotalGeral 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00C0C0C0&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   330
               Left            =   1080
               TabIndex        =   163
               TabStop         =   0   'False
               Top             =   780
               Width           =   1575
            End
            Begin VB.TextBox txtSubtotalGeral 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H8000000F&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   1080
               Locked          =   -1  'True
               TabIndex        =   162
               TabStop         =   0   'False
               Top             =   60
               Width           =   1575
            End
            Begin VB.Label Label26 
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
               Index           =   2
               Left            =   480
               TabIndex        =   225
               Top             =   780
               Width           =   510
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Desconto:"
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
               Index           =   1
               Left            =   105
               TabIndex        =   224
               Top             =   420
               Width           =   885
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Subtotal:"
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
               Index           =   0
               Left            =   210
               TabIndex        =   223
               Top             =   60
               Width           =   780
            End
         End
         Begin TabDlg.SSTab stProdSer 
            Height          =   2340
            Left            =   60
            TabIndex        =   144
            Top             =   1680
            Visible         =   0   'False
            Width           =   10155
            _ExtentX        =   17912
            _ExtentY        =   4128
            _Version        =   393216
            Tabs            =   2
            Tab             =   1
            TabsPerRow      =   2
            TabHeight       =   520
            TabMaxWidth     =   3528
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TabCaption(0)   =   "Serviços"
            TabPicture(0)   =   "OS_Recapadora.frx":239D4
            Tab(0).ControlEnabled=   0   'False
            Tab(0).Control(0)=   "frmServicos"
            Tab(0).ControlCount=   1
            TabCaption(1)   =   "Produtos"
            TabPicture(1)   =   "OS_Recapadora.frx":239F0
            Tab(1).ControlEnabled=   -1  'True
            Tab(1).Control(0)=   "frmProdutos"
            Tab(1).Control(0).Enabled=   0   'False
            Tab(1).ControlCount=   1
            Begin VB.Frame frmProdutos 
               Caption         =   "Produtos"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1815
               Left            =   120
               TabIndex        =   155
               Top             =   360
               Width           =   9915
               Begin VB.OptionButton optCodigo 
                  Caption         =   "Código"
                  Height          =   195
                  Left            =   1200
                  TabIndex        =   96
                  Top             =   240
                  Width           =   855
               End
               Begin VB.OptionButton optCodBarra 
                  Caption         =   "Cód.Barra"
                  Height          =   195
                  Left            =   60
                  TabIndex        =   235
                  Top             =   240
                  Value           =   -1  'True
                  Width           =   1035
               End
               Begin VB.TextBox txtCustoPeca 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   5100
                  Locked          =   -1  'True
                  TabIndex        =   234
                  TabStop         =   0   'False
                  Top             =   1080
                  Visible         =   0   'False
                  Width           =   1155
               End
               Begin VB.ComboBox cboPecas 
                  BackColor       =   &H00C0FFFF&
                  Height          =   315
                  Left            =   2160
                  TabIndex        =   47
                  Top             =   480
                  Width           =   7635
               End
               Begin VB.TextBox txtCodBarra 
                  Height          =   315
                  Left            =   60
                  MaxLength       =   90
                  TabIndex        =   46
                  Top             =   480
                  Width           =   2055
               End
               Begin VB.TextBox txtCodPeca 
                  Appearance      =   0  'Flat
                  Height          =   255
                  Left            =   3960
                  TabIndex        =   156
                  TabStop         =   0   'False
                  Top             =   240
                  Visible         =   0   'False
                  Width           =   555
               End
               Begin VB.TextBox txtValorPeca 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   60
                  Locked          =   -1  'True
                  TabIndex        =   48
                  Top             =   1080
                  Width           =   1035
               End
               Begin VB.TextBox txtDescPecas 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   2940
                  TabIndex        =   51
                  Top             =   1080
                  Width           =   915
               End
               Begin VB.TextBox txtSubtotalPecas 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   1860
                  Locked          =   -1  'True
                  TabIndex        =   50
                  TabStop         =   0   'False
                  Top             =   1080
                  Width           =   1035
               End
               Begin VB.TextBox txtTotalPeca 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   3900
                  Locked          =   -1  'True
                  TabIndex        =   52
                  TabStop         =   0   'False
                  Top             =   1080
                  Width           =   1155
               End
               Begin VB.TextBox txtQuantPeca 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   1140
                  TabIndex        =   49
                  Top             =   1080
                  Width           =   675
               End
               Begin ChamaleonBtn.chameleonButton cmdRemoverPecas 
                  Height          =   315
                  Left            =   8580
                  TabIndex        =   54
                  Top             =   1440
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   556
                  BTYPE           =   3
                  TX              =   "&Remover"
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
                  MICON           =   "OS_Recapadora.frx":23A0C
                  UMCOL           =   -1  'True
                  SOFT            =   0   'False
                  PICPOS          =   0
                  NGREY           =   0   'False
                  FX              =   0
                  HAND            =   0   'False
                  CHECK           =   0   'False
                  VALUE           =   0   'False
               End
               Begin ChamaleonBtn.chameleonButton cmdAdicionarPecas 
                  Height          =   315
                  Left            =   7320
                  TabIndex        =   53
                  Top             =   1440
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   556
                  BTYPE           =   3
                  TX              =   "&Adicionar"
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
                  MICON           =   "OS_Recapadora.frx":23A28
                  UMCOL           =   -1  'True
                  SOFT            =   0   'False
                  PICPOS          =   0
                  NGREY           =   0   'False
                  FX              =   0
                  HAND            =   0   'False
                  CHECK           =   0   'False
                  VALUE           =   0   'False
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Total"
                  Height          =   195
                  Index           =   6
                  Left            =   3900
                  TabIndex        =   213
                  Top             =   840
                  Width           =   360
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Desconto"
                  Height          =   195
                  Index           =   5
                  Left            =   2940
                  TabIndex        =   212
                  Top             =   840
                  Width           =   690
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Subtotal"
                  Height          =   195
                  Index           =   4
                  Left            =   1860
                  TabIndex        =   211
                  Top             =   840
                  Width           =   585
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Quant."
                  Height          =   195
                  Index           =   3
                  Left            =   1140
                  TabIndex        =   210
                  Top             =   840
                  Width           =   480
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Valor"
                  Height          =   195
                  Index           =   2
                  Left            =   60
                  TabIndex        =   209
                  Top             =   840
                  Width           =   360
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Descrição"
                  Height          =   195
                  Index           =   1
                  Left            =   2160
                  TabIndex        =   208
                  Top             =   240
                  Width           =   720
               End
               Begin VB.Label lblAvisoF2Pecas 
                  AutoSize        =   -1  'True
                  Caption         =   "Pressione a tecla  [ F2 ]  para obter os produtos."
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
                  Left            =   5520
                  TabIndex        =   157
                  Top             =   240
                  Width           =   4260
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.Frame frmServicos 
               Caption         =   "Serviço"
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
               Left            =   -74880
               TabIndex        =   145
               Top             =   360
               Width           =   9915
               Begin VB.ComboBox cboMecanicoServ 
                  Height          =   315
                  Left            =   7020
                  Sorted          =   -1  'True
                  TabIndex        =   97
                  Top             =   480
                  Width           =   2115
               End
               Begin VB.TextBox txtObsServ 
                  Height          =   315
                  Left            =   120
                  TabIndex        =   36
                  Top             =   1680
                  Width           =   4455
               End
               Begin VB.TextBox txtSerie 
                  Height          =   315
                  Left            =   1800
                  TabIndex        =   32
                  Top             =   480
                  Width           =   735
               End
               Begin VB.TextBox txtFogo 
                  Height          =   315
                  Left            =   2580
                  TabIndex        =   33
                  Top             =   480
                  Width           =   735
               End
               Begin VB.ComboBox cboTipo 
                  Height          =   315
                  Left            =   60
                  Sorted          =   -1  'True
                  TabIndex        =   31
                  Top             =   480
                  Width           =   1695
               End
               Begin VB.ComboBox cboMarca 
                  Height          =   315
                  Left            =   4860
                  Sorted          =   -1  'True
                  TabIndex        =   35
                  Top             =   480
                  Width           =   2115
               End
               Begin VB.TextBox txtDote 
                  Height          =   315
                  Left            =   3360
                  TabIndex        =   34
                  Top             =   480
                  Width           =   1455
               End
               Begin VB.TextBox mskValorServicoAuto 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   4020
                  TabIndex        =   38
                  Top             =   1080
                  Width           =   1155
               End
               Begin VB.TextBox txtSubTotalServicoAuto 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   6000
                  Locked          =   -1  'True
                  TabIndex        =   40
                  TabStop         =   0   'False
                  Top             =   1080
                  Width           =   1335
               End
               Begin VB.TextBox txtDescServicoAuto 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   7380
                  TabIndex        =   41
                  Top             =   1080
                  Width           =   1035
               End
               Begin VB.TextBox txtTotalServicoAuto 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   8460
                  Locked          =   -1  'True
                  TabIndex        =   42
                  TabStop         =   0   'False
                  Top             =   1080
                  Width           =   1335
               End
               Begin VB.TextBox txtQuantServicoAuto 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   5220
                  TabIndex        =   39
                  Top             =   1080
                  Width           =   735
               End
               Begin VB.TextBox txtCodServicoAuto 
                  Appearance      =   0  'Flat
                  Height          =   285
                  Left            =   3300
                  TabIndex        =   146
                  TabStop         =   0   'False
                  Top             =   900
                  Visible         =   0   'False
                  Width           =   555
               End
               Begin VB.ComboBox cboServicosAuto 
                  Height          =   315
                  Left            =   60
                  Sorted          =   -1  'True
                  TabIndex        =   37
                  Top             =   1080
                  Width           =   3915
               End
               Begin ChamaleonBtn.chameleonButton cmdRemoverServicosAuto 
                  Height          =   315
                  Left            =   7800
                  TabIndex        =   44
                  Top             =   1440
                  Width           =   975
                  _ExtentX        =   1720
                  _ExtentY        =   556
                  BTYPE           =   3
                  TX              =   "R&emover"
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
                  MICON           =   "OS_Recapadora.frx":23A44
                  UMCOL           =   -1  'True
                  SOFT            =   0   'False
                  PICPOS          =   0
                  NGREY           =   0   'False
                  FX              =   0
                  HAND            =   0   'False
                  CHECK           =   0   'False
                  VALUE           =   0   'False
               End
               Begin ChamaleonBtn.chameleonButton cmdAdicionarServicosAuto 
                  Height          =   315
                  Left            =   6780
                  TabIndex        =   43
                  Top             =   1440
                  Width           =   975
                  _ExtentX        =   1720
                  _ExtentY        =   556
                  BTYPE           =   3
                  TX              =   "A&dicionar"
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
                  MICON           =   "OS_Recapadora.frx":23A60
                  UMCOL           =   -1  'True
                  SOFT            =   0   'False
                  PICPOS          =   0
                  NGREY           =   0   'False
                  FX              =   0
                  HAND            =   0   'False
                  CHECK           =   0   'False
                  VALUE           =   0   'False
               End
               Begin ChamaleonBtn.chameleonButton cmdEditarServicosAuto 
                  Height          =   315
                  Left            =   8820
                  TabIndex        =   98
                  Top             =   1440
                  Width           =   975
                  _ExtentX        =   1720
                  _ExtentY        =   556
                  BTYPE           =   3
                  TX              =   "Editar"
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
                  MICON           =   "OS_Recapadora.frx":23A7C
                  UMCOL           =   -1  'True
                  SOFT            =   0   'False
                  PICPOS          =   0
                  NGREY           =   0   'False
                  FX              =   0
                  HAND            =   0   'False
                  CHECK           =   0   'False
                  VALUE           =   0   'False
               End
               Begin VB.Label lblMecanicoServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Mecânico"
                  Height          =   195
                  Left            =   7020
                  TabIndex        =   99
                  Top             =   240
                  Width           =   705
               End
               Begin VB.Label lblObsServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Obs.:"
                  Height          =   195
                  Left            =   120
                  TabIndex        =   207
                  Top             =   1440
                  Width           =   375
               End
               Begin VB.Label lblSerieServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Série"
                  Height          =   195
                  Left            =   1800
                  TabIndex        =   206
                  Top             =   240
                  Width           =   360
               End
               Begin VB.Label lblFogoServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Fogo"
                  Height          =   195
                  Left            =   2580
                  TabIndex        =   205
                  Top             =   240
                  Width           =   360
               End
               Begin VB.Label lblTipoServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Tipo"
                  Height          =   195
                  Left            =   60
                  TabIndex        =   204
                  Top             =   240
                  Width           =   315
               End
               Begin VB.Label lblMarca 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Fabricante"
                  Height          =   195
                  Left            =   4860
                  TabIndex        =   154
                  Top             =   240
                  Width           =   750
               End
               Begin VB.Label lblDote 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Dote No."
                  Height          =   195
                  Left            =   3360
                  TabIndex        =   153
                  Top             =   240
                  Width           =   645
               End
               Begin VB.Label lblTotalServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Total"
                  Height          =   195
                  Left            =   8460
                  TabIndex        =   152
                  Top             =   840
                  Width           =   360
               End
               Begin VB.Label lblDescServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Desconto"
                  Height          =   195
                  Left            =   7380
                  TabIndex        =   151
                  Top             =   840
                  Width           =   690
               End
               Begin VB.Label lblSubTotalServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Subtotal"
                  Height          =   195
                  Left            =   6000
                  TabIndex        =   150
                  Top             =   840
                  Width           =   585
               End
               Begin VB.Label lblDescricaoServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Serviços:"
                  Height          =   195
                  Left            =   60
                  TabIndex        =   149
                  Top             =   840
                  Width           =   660
               End
               Begin VB.Label lblQuantServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Quant:"
                  Height          =   195
                  Left            =   5220
                  TabIndex        =   148
                  Top             =   840
                  Width           =   480
               End
               Begin VB.Label lblValorServ 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Valor"
                  Height          =   195
                  Left            =   4020
                  TabIndex        =   147
                  Top             =   840
                  Width           =   360
               End
            End
         End
         Begin VB.Frame frmParecerCliente 
            Caption         =   "Parecer do Cliente"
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
            Left            =   60
            TabIndex        =   129
            Top             =   1680
            Width           =   10155
            Begin VB.TextBox txtPareceCliente 
               Appearance      =   0  'Flat
               Height          =   1455
               Left            =   60
               MultiLine       =   -1  'True
               TabIndex        =   55
               Top             =   240
               Width           =   9975
            End
         End
         Begin VB.TextBox txtObs 
            Appearance      =   0  'Flat
            Height          =   915
            Left            =   60
            MultiLine       =   -1  'True
            TabIndex        =   45
            Top             =   1500
            Visible         =   0   'False
            Width           =   10155
         End
         Begin VB.Frame frmSituacao 
            Caption         =   "Situação"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2655
            Left            =   5160
            TabIndex        =   135
            Top             =   3540
            Width           =   5055
            Begin ChamaleonBtn.chameleonButton ccmdIncluirSituacao 
               Height          =   315
               Left            =   2400
               TabIndex        =   143
               Top             =   480
               Width           =   255
               _ExtentX        =   450
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   "+"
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
               MICON           =   "OS_Recapadora.frx":23A98
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin VB.ComboBox cboSituacao 
               Height          =   315
               Left            =   60
               TabIndex        =   60
               Top             =   480
               Width           =   2355
            End
            Begin VB.TextBox txtCodSituacao 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   136
               Top             =   180
               Visible         =   0   'False
               Width           =   675
            End
            Begin MSFlexGridLib.MSFlexGrid Grid_Situacao 
               Height          =   2295
               Left            =   2700
               TabIndex        =   62
               Top             =   180
               Width           =   2235
               _ExtentX        =   3942
               _ExtentY        =   4048
               _Version        =   393216
               ScrollBars      =   2
               SelectionMode   =   1
               Appearance      =   0
            End
            Begin ChamaleonBtn.chameleonButton cmdRemoverSituacao 
               Height          =   315
               Left            =   1380
               TabIndex        =   63
               Top             =   900
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   "R&emover"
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
               MICON           =   "OS_Recapadora.frx":23AB4
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin ChamaleonBtn.chameleonButton cmdAdicionarSituacao 
               Height          =   315
               Left            =   60
               TabIndex        =   61
               Top             =   900
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   "A&dicionar"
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
               MICON           =   "OS_Recapadora.frx":23AD0
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Item"
               Height          =   195
               Left            =   60
               TabIndex        =   137
               Top             =   240
               Width           =   300
            End
         End
         Begin VB.Frame frmAcessorios 
            Caption         =   "Acessórios"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2655
            Left            =   60
            TabIndex        =   130
            Top             =   3540
            Width           =   5055
            Begin ChamaleonBtn.chameleonButton ccmdIncluirAcessório 
               Height          =   315
               Left            =   2400
               TabIndex        =   142
               Top             =   480
               Width           =   255
               _ExtentX        =   450
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   "+"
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
               MICON           =   "OS_Recapadora.frx":23AEC
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin VB.TextBox txtCodAcessorio 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1920
               TabIndex        =   131
               Top             =   180
               Visible         =   0   'False
               Width           =   675
            End
            Begin VB.ComboBox cboAcessorios 
               Height          =   315
               Left            =   60
               TabIndex        =   56
               Top             =   480
               Width           =   2355
            End
            Begin MSFlexGridLib.MSFlexGrid Grid_Acessorio 
               Height          =   2295
               Left            =   2700
               TabIndex        =   59
               Top             =   180
               Width           =   2235
               _ExtentX        =   3942
               _ExtentY        =   4048
               _Version        =   393216
               ScrollBars      =   2
               SelectionMode   =   1
               Appearance      =   0
            End
            Begin ChamaleonBtn.chameleonButton cmdRemoverAcessorios 
               Height          =   315
               Left            =   1380
               TabIndex        =   58
               Top             =   900
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   "R&emover"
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
               MICON           =   "OS_Recapadora.frx":23B08
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin ChamaleonBtn.chameleonButton cmdAdicionarAcessorios 
               Height          =   315
               Left            =   60
               TabIndex        =   57
               Top             =   900
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   "A&dicionar"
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
               MICON           =   "OS_Recapadora.frx":23B24
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Item"
               Height          =   195
               Left            =   60
               TabIndex        =   132
               Top             =   240
               Width           =   300
            End
         End
         Begin VB.Frame frmEquipamento 
            Caption         =   "Veículo:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   975
            Left            =   60
            TabIndex        =   127
            Top             =   660
            Width           =   10155
            Begin VB.TextBox txtChassi 
               Height          =   315
               Left            =   6150
               TabIndex        =   189
               Top             =   540
               Width           =   1755
            End
            Begin VB.ComboBox cboModelo 
               BackColor       =   &H00C0FFC0&
               Height          =   315
               Left            =   1962
               TabIndex        =   23
               Top             =   540
               Width           =   1575
            End
            Begin VB.ComboBox cboFabricante 
               BackColor       =   &H00C0C0FF&
               Height          =   315
               Left            =   60
               TabIndex        =   22
               Top             =   540
               Width           =   1875
            End
            Begin VB.ComboBox cboTanque 
               BackColor       =   &H00C0FFFF&
               Height          =   315
               Left            =   9160
               TabIndex        =   242
               TabStop         =   0   'False
               Top             =   540
               Width           =   915
            End
            Begin VB.ComboBox cboCor 
               BackColor       =   &H00FFFFFF&
               Height          =   315
               Left            =   7932
               TabIndex        =   243
               Top             =   540
               Width           =   1215
            End
            Begin VB.TextBox txtKm 
               Height          =   315
               Left            =   5328
               TabIndex        =   244
               Top             =   540
               Width           =   795
            End
            Begin VB.TextBox txtPlaca 
               Height          =   315
               Left            =   4386
               TabIndex        =   245
               Top             =   540
               Width           =   915
            End
            Begin VB.TextBox txtAno 
               Height          =   315
               Left            =   3564
               TabIndex        =   246
               Top             =   540
               Width           =   795
            End
            Begin VB.Label lblArray 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Tanque:"
               Height          =   195
               Index           =   14
               Left            =   9180
               TabIndex        =   100
               Top             =   300
               Width           =   600
            End
            Begin VB.Label lblArray 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cor:"
               Height          =   195
               Index           =   13
               Left            =   7920
               TabIndex        =   101
               Top             =   300
               Width           =   285
            End
            Begin VB.Label lblArray 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Chassi:"
               Height          =   195
               Index           =   12
               Left            =   6180
               TabIndex        =   102
               Top             =   300
               Width           =   510
            End
            Begin VB.Label lblArray 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "KM:"
               Height          =   195
               Index           =   11
               Left            =   5340
               TabIndex        =   103
               Top             =   300
               Width           =   285
            End
            Begin VB.Label lblArray 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Placa:"
               Height          =   195
               Index           =   10
               Left            =   4440
               TabIndex        =   198
               Top             =   300
               Width           =   450
            End
            Begin VB.Label lblArray 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Ano:"
               Height          =   195
               Index           =   9
               Left            =   3600
               TabIndex        =   199
               Top             =   300
               Width           =   330
            End
            Begin VB.Label lblArray 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Modelo:"
               Height          =   195
               Index           =   8
               Left            =   1980
               TabIndex        =   200
               Top             =   300
               Width           =   570
            End
            Begin VB.Label lblArray 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Fabricante:"
               Height          =   195
               Index           =   7
               Left            =   60
               TabIndex        =   201
               Top             =   300
               Width           =   795
            End
         End
         Begin VB.TextBox txtCodCliente 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   6300
            TabIndex        =   121
            TabStop         =   0   'False
            Top             =   60
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtCodFuncionario 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   1200
            TabIndex        =   120
            TabStop         =   0   'False
            Top             =   60
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.ComboBox cboCliente 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   2400
            TabIndex        =   21
            Top             =   300
            Width           =   6555
         End
         Begin VB.ComboBox cboFuncionario 
            Height          =   315
            Left            =   60
            TabIndex        =   20
            Top             =   300
            Width           =   2295
         End
         Begin VB.Frame frmGridServicos 
            Caption         =   "Serviços Adicionados"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2775
            Left            =   60
            TabIndex        =   119
            Top             =   3420
            Width           =   10155
            Begin MSFlexGridLib.MSFlexGrid Grid_Servicos 
               Height          =   2115
               Left            =   60
               TabIndex        =   64
               Top             =   600
               Width           =   10035
               _ExtentX        =   17701
               _ExtentY        =   3731
               _Version        =   393216
               WordWrap        =   -1  'True
               ScrollBars      =   2
               SelectionMode   =   1
               Appearance      =   0
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
         End
         Begin VB.PictureBox frmTotaisProdServ 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            ForeColor       =   &H80000008&
            Height          =   1180
            Left            =   60
            ScaleHeight     =   1155
            ScaleWidth      =   2625
            TabIndex        =   115
            Top             =   6240
            Visible         =   0   'False
            Width           =   2655
            Begin VB.TextBox txtQuantGeral 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   330
               Left            =   900
               TabIndex        =   160
               TabStop         =   0   'False
               Top             =   780
               Width           =   435
            End
            Begin VB.TextBox txtQuantPecas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H8000000F&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   900
               Locked          =   -1  'True
               TabIndex        =   159
               TabStop         =   0   'False
               Top             =   420
               Width           =   435
            End
            Begin VB.TextBox txtQuantServicos 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H8000000F&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   900
               Locked          =   -1  'True
               TabIndex        =   158
               TabStop         =   0   'False
               Top             =   60
               Width           =   435
            End
            Begin VB.TextBox txtTotalServicos 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H8000000F&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   1380
               Locked          =   -1  'True
               TabIndex        =   118
               TabStop         =   0   'False
               Top             =   60
               Width           =   1215
            End
            Begin VB.TextBox txtTotalPecasServicos 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   330
               Left            =   1380
               TabIndex        =   117
               TabStop         =   0   'False
               Top             =   780
               Width           =   1215
            End
            Begin VB.TextBox txtTotalPecas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H8000000F&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   330
               Left            =   1380
               Locked          =   -1  'True
               TabIndex        =   116
               TabStop         =   0   'False
               Top             =   420
               Width           =   1215
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Subtotal:"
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
               Index           =   5
               Left            =   60
               TabIndex        =   222
               Top             =   780
               Width           =   780
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Peças:"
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
               Index           =   4
               Left            =   255
               TabIndex        =   221
               Top             =   420
               Width           =   585
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Serviços:"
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
               Index           =   3
               Left            =   30
               TabIndex        =   220
               Top             =   60
               Width           =   810
            End
         End
         Begin ChamaleonBtn.chameleonButton cmdPlaca 
            Height          =   315
            Left            =   9000
            TabIndex        =   236
            Top             =   300
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Buscar Placa"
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
            MICON           =   "OS_Recapadora.frx":23B40
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label lblArray 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cliente"
            Height          =   195
            Index           =   6
            Left            =   2400
            TabIndex        =   202
            Top             =   60
            Width           =   480
         End
         Begin VB.Label lblArray 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Recepcionista"
            Height          =   195
            Index           =   5
            Left            =   60
            TabIndex        =   203
            Top             =   60
            Width           =   1020
         End
         Begin VB.Label lblValidade 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   4920
            TabIndex        =   122
            Top             =   6660
            Visible         =   0   'False
            Width           =   1875
         End
      End
      Begin VB.PictureBox frmPrincipal 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   795
         Left            =   -74880
         ScaleHeight     =   765
         ScaleWidth      =   10305
         TabIndex        =   30
         Top             =   360
         Width           =   10335
         Begin VB.ComboBox cboTipoOS 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   4200
            TabIndex        =   13
            Top             =   300
            Width           =   2115
         End
         Begin VB.ComboBox cboStatus 
            BackColor       =   &H00C0C0FF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   60
            TabIndex        =   11
            Top             =   300
            Width           =   1755
         End
         Begin VB.ComboBox cboMecanico 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1860
            TabIndex        =   12
            Top             =   300
            Width           =   2295
         End
         Begin VB.TextBox txtCodMecanico 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2880
            TabIndex        =   112
            TabStop         =   0   'False
            Top             =   0
            Visible         =   0   'False
            Width           =   735
         End
         Begin ChamaleonBtn.chameleonButton chameleonButton1 
            Height          =   315
            Left            =   9240
            TabIndex        =   18
            TabStop         =   0   'False
            Tag             =   "Calendario"
            Top             =   300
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
            MICON           =   "OS_Recapadora.frx":23B5C
            PICN            =   "OS_Recapadora.frx":23B78
            PICH            =   "OS_Recapadora.frx":25ECB
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdCal1 
            Height          =   315
            Left            =   7260
            TabIndex        =   15
            TabStop         =   0   'False
            Tag             =   "Calendario"
            Top             =   300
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
            MICON           =   "OS_Recapadora.frx":2821E
            PICN            =   "OS_Recapadora.frx":2823A
            PICH            =   "OS_Recapadora.frx":2A58D
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin MSMask.MaskEdBox mskDataSaida 
            Height          =   315
            Left            =   8280
            TabIndex        =   17
            Top             =   300
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   12648384
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskHoraSaida 
            Height          =   315
            Left            =   9600
            TabIndex        =   19
            Top             =   300
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   12648384
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDataEntrada 
            Height          =   315
            Left            =   6360
            TabIndex        =   14
            Top             =   300
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskHoraEntrada 
            Height          =   315
            Left            =   7620
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   300
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin VB.Label lblArray 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Saída (Previsão)"
            Height          =   195
            Index           =   4
            Left            =   8280
            TabIndex        =   230
            Top             =   60
            Width           =   1185
         End
         Begin VB.Label lblArray 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Entrada"
            Height          =   195
            Index           =   3
            Left            =   6360
            TabIndex        =   231
            Top             =   60
            Width           =   555
         End
         Begin VB.Label lblArray 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo de Serviço"
            Height          =   195
            Index           =   2
            Left            =   4200
            TabIndex        =   232
            Top             =   60
            Width           =   1125
         End
         Begin VB.Label lblArray 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Responsável"
            Height          =   195
            Index           =   1
            Left            =   1860
            TabIndex        =   233
            Top             =   60
            Width           =   930
         End
         Begin VB.Label lblArray 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Status"
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   113
            Top             =   60
            Width           =   450
         End
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000008&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   420
         Left            =   120
         TabIndex        =   110
         Text            =   "PEÇAS / SERVIÇOS"
         Top             =   5700
         Width           =   12375
      End
      Begin MSFlexGridLib.MSFlexGrid Grid_OS 
         Height          =   3915
         Left            =   60
         TabIndex        =   0
         Top             =   1020
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   6906
         _Version        =   393216
         SelectionMode   =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ChamaleonBtn.chameleonButton cmdCancelarEntrada 
         Height          =   615
         Left            =   -64485
         TabIndex        =   66
         Top             =   1740
         Width           =   1995
         _ExtentX        =   3519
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
         MICON           =   "OS_Recapadora.frx":2C8E0
         PICN            =   "OS_Recapadora.frx":2C8FC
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
         Left            =   -64485
         TabIndex        =   67
         Top             =   2400
         Width           =   1995
         _ExtentX        =   3519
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
         MICON           =   "OS_Recapadora.frx":2E68E
         PICN            =   "OS_Recapadora.frx":2E6AA
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdApagar 
         Height          =   615
         Left            =   -64485
         TabIndex        =   68
         Top             =   3060
         Width           =   1995
         _ExtentX        =   3519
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
         MICON           =   "OS_Recapadora.frx":3043C
         PICN            =   "OS_Recapadora.frx":30458
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdGerarEntrada 
         Height          =   615
         Left            =   -64500
         TabIndex        =   65
         Top             =   1080
         Width           =   1995
         _ExtentX        =   3519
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
         MICON           =   "OS_Recapadora.frx":321EA
         PICN            =   "OS_Recapadora.frx":32206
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
         Left            =   -64500
         TabIndex        =   10
         Top             =   360
         Width           =   1995
         _ExtentX        =   3519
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
         MICON           =   "OS_Recapadora.frx":33F98
         PICN            =   "OS_Recapadora.frx":33FB4
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin MSFlexGridLib.MSFlexGrid GridPecasServicos 
         Height          =   2415
         Left            =   120
         TabIndex        =   123
         TabStop         =   0   'False
         Top             =   6120
         Width           =   12375
         _ExtentX        =   21828
         _ExtentY        =   4260
         _Version        =   393216
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin ChamaleonBtn.chameleonButton cmdEditarOS 
         Height          =   375
         Left            =   1020
         TabIndex        =   2
         Top             =   5100
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Alterar"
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
         MICON           =   "OS_Recapadora.frx":35D46
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdNovoOS 
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Top             =   5100
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Novo"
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
         MICON           =   "OS_Recapadora.frx":35D62
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdFinanceiroOS 
         Height          =   375
         Left            =   1860
         TabIndex        =   3
         Top             =   5100
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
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
         BCOL            =   13160660
         BCOLO           =   13160660
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "OS_Recapadora.frx":35D7E
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpEntrada2 
         Height          =   615
         Left            =   -64500
         TabIndex        =   69
         Top             =   4260
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Entrada"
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
         MICON           =   "OS_Recapadora.frx":35D9A
         PICN            =   "OS_Recapadora.frx":35DB6
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpOrcamento2 
         Height          =   615
         Left            =   -64500
         TabIndex        =   70
         Top             =   4920
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   1085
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
         MICON           =   "OS_Recapadora.frx":360D0
         PICN            =   "OS_Recapadora.frx":360EC
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpEntrada1 
         Height          =   375
         Left            =   2880
         TabIndex        =   4
         Top             =   5100
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Imprimir Entrada"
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
         MICON           =   "OS_Recapadora.frx":36406
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpOrcamento1 
         Height          =   375
         Left            =   4380
         TabIndex        =   5
         Top             =   5100
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   661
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
         BCOL            =   13160660
         BCOLO           =   13160660
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "OS_Recapadora.frx":36422
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpPedido1 
         Height          =   375
         Left            =   5520
         TabIndex        =   7
         Top             =   5100
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Imprimir Pedido"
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
         MICON           =   "OS_Recapadora.frx":3643E
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpPedido2 
         Height          =   615
         Left            =   -64500
         TabIndex        =   71
         Top             =   5580
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   1085
         BTYPE           =   3
         TX              =   "Pedido"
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
         MICON           =   "OS_Recapadora.frx":3645A
         PICN            =   "OS_Recapadora.frx":36476
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImpGarantia1 
         Height          =   375
         Left            =   6840
         TabIndex        =   9
         Top             =   5100
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Garantia"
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
         MICON           =   "OS_Recapadora.frx":36790
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdFinalizarAV 
         Height          =   555
         Left            =   -74640
         TabIndex        =   72
         Top             =   540
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   979
         BTYPE           =   3
         TX              =   "Venda à Vista (F10)"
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
         MICON           =   "OS_Recapadora.frx":367AC
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdFinalizarAP 
         Height          =   555
         Left            =   -72120
         TabIndex        =   73
         Top             =   540
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   979
         BTYPE           =   3
         TX              =   "Venda à Prazo (F12)"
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
         MICON           =   "OS_Recapadora.frx":367C8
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
         Height          =   375
         Left            =   7740
         TabIndex        =   214
         Top             =   5100
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Excluir"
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
         BCOL            =   13160660
         BCOLO           =   13160660
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "OS_Recapadora.frx":367E4
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdReabrir 
         Height          =   375
         Left            =   8640
         TabIndex        =   241
         Top             =   5100
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "Reabrir"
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
         BCOL            =   13160660
         BCOLO           =   13160660
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "OS_Recapadora.frx":36800
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdEmitirNFSe 
         Height          =   375
         Left            =   9540
         TabIndex        =   247
         Top             =   5100
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "NFSe"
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
         BCOL            =   13160660
         BCOLO           =   13160660
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "OS_Recapadora.frx":3681C
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdEmitirNFCe 
         Height          =   375
         Left            =   10440
         TabIndex        =   6
         Top             =   5100
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "NFCe"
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
         BCOL            =   13160660
         BCOLO           =   13160660
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "OS_Recapadora.frx":36838
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdEmitirNFe 
         Height          =   375
         Left            =   11340
         TabIndex        =   8
         Top             =   5100
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         BTYPE           =   3
         TX              =   "NFe"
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
         BCOL            =   13160660
         BCOLO           =   13160660
         FCOL            =   0
         FCOLO           =   0
         MCOL            =   12632256
         MPTR            =   1
         MICON           =   "OS_Recapadora.frx":36854
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label lblDataAberturaCaixa 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "00/00/0000"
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
         Left            =   -63960
         TabIndex        =   141
         Top             =   6600
         Width           =   1035
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "Financeiro:"
         Height          =   195
         Left            =   9780
         TabIndex        =   140
         Top             =   390
         Width           =   780
      End
      Begin VB.Label llblTotalSemDesconto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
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
         Height          =   195
         Left            =   10200
         TabIndex        =   134
         Top             =   8595
         Width           =   225
      End
      Begin VB.Label lblSomaDesconto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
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
         Height          =   195
         Left            =   11160
         TabIndex        =   133
         Top             =   8595
         Width           =   225
      End
      Begin VB.Label lblQuantFiltro 
         AutoSize        =   -1  'True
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
         Left            =   -74880
         TabIndex        =   126
         Top             =   8040
         Width           =   75
      End
      Begin VB.Label lblQuantOS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   12300
         TabIndex        =   125
         Top             =   4920
         Width           =   225
      End
      Begin VB.Label lblPecasServicos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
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
         Height          =   195
         Left            =   12300
         TabIndex        =   124
         Top             =   8580
         Width           =   225
      End
   End
   Begin VB.Image ImgMarcada 
      Height          =   195
      Left            =   0
      Picture         =   "OS_Recapadora.frx":36870
      Top             =   0
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Menu menu_Cadastrk 
      Caption         =   "&Cadastro"
      Begin VB.Menu menu_Cadastro_Cliente 
         Caption         =   "Cli&ente"
      End
      Begin VB.Menu menu_Cadastro_Pecas 
         Caption         =   "&Produtos"
      End
      Begin VB.Menu menu_Cadastro_Servicos 
         Caption         =   "&Serviços"
      End
      Begin VB.Menu menu_Cadastro_Oleo 
         Caption         =   "Óleo - Limites"
      End
      Begin VB.Menu menu_Cadastro_Pneus 
         Caption         =   "Pneus"
      End
      Begin VB.Menu Menu_Cadastro_Acessorios 
         Caption         =   "Acessórios"
      End
      Begin VB.Menu Menu_Cadastro_Situacoes 
         Caption         =   "Situações"
      End
      Begin VB.Menu Menu_Cadastro_Parecer 
         Caption         =   "Parecer Técnico"
      End
   End
   Begin VB.Menu Menu_Consulta 
      Caption         =   "&Consulta"
      Begin VB.Menu Menu_Consulta_Placa 
         Caption         =   "Placa"
      End
      Begin VB.Menu Menu_Consulta_OS 
         Caption         =   "Ordem de Serviços"
      End
      Begin VB.Menu Menu_Consulta_Oleo 
         Caption         =   "Troca de Óleo"
      End
      Begin VB.Menu Menu_Consulta_ProdutosLimites 
         Caption         =   "Produtos - Fora do Limite"
      End
   End
   Begin VB.Menu menu_Impressao 
      Caption         =   "&Impressão"
      Begin VB.Menu menu_Impressao_Entrada 
         Caption         =   "&Entrada"
         Enabled         =   0   'False
      End
      Begin VB.Menu menu_Impressao_Orcamento 
         Caption         =   "&Orçamento"
         Enabled         =   0   'False
      End
      Begin VB.Menu menu_Impressao_Pedido 
         Caption         =   "&Pedido"
         Enabled         =   0   'False
      End
      Begin VB.Menu menu_Impressao_Garantia 
         Caption         =   "&Garantia"
         Enabled         =   0   'False
      End
   End
   Begin VB.Menu Menu_Atendimento 
      Caption         =   "&Atendimento"
      Begin VB.Menu Menu_Atendimento_Externo 
         Caption         =   "Atendimento &Externo (visita)"
      End
   End
   Begin VB.Menu Menu_NFSe 
      Caption         =   "&NFS-e"
      Begin VB.Menu Menu_NFSe_Notas 
         Caption         =   "NFSe - Notas Fiscais de Serviço"
      End
      Begin VB.Menu Menu_NFSe_Recebidas 
         Caption         =   "NFSe Recebidas"
      End
   End
End
Attribute VB_Name = "OS_Recapadora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private moCombo As cComboHelper
Private Declare Function SendMessageForma Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Const CB_SHOWDROPDOWN_F = &H14F
Private Declare Function GetAsyncKeyStateOS Lib "user32" Alias "GetAsyncKeyState" (ByVal vKey As Long) As Integer
Private vSlotForma As Integer          'forma rapida: 1 = 1a forma (cboFormaPgtoEntrada), 2 = forma unica ou 2a forma (cboformaPgto), 3 = 3a forma (cboformaPgtoTerceira)
Private vFormaRapida2Ant As Boolean    'forma rapida: estava com 2 formas na ultima atualizacao (para voltar ao slot 1 quando passa a ter 2)
Private vOutros1 As Boolean            'OUTROS marcado: 1a forma (cboFormaPgtoEntrada) / 2a (cboformaPgto) / 3a (cboformaPgtoTerceira)
Private vOutros2 As Boolean
Private vOutros3 As Boolean
Private sPDFImpressoraEmail As String   'impressora PDF silenciosa do envio por e-mail (vazio = "Impressora PDF" com Salvar Como)
Private bSemPrevia As Boolean   'True = nao abre a visualizacao do relatorio (envio por e-mail)
Dim r_Itens As ADODB.Recordset
Dim sSQL_Itens As String
Dim vTabelaServicos As String
Public codPedido As String
Public vVisitaConv As Long      'visita da agenda a converter em OS (preenchido por OS_AtendExterno)
Public vClienteConv As Long
Public vTecnicoConv As Long
Public vProblemaConv As String
Private vVisitaAtiva As Long    'visita cuja OS esta sendo digitada; o vinculo so e gravado em cmdGerarEntrada
Private WithEvents tmrAvisoVisita As VB.Timer   'criado por codigo (IniciarAvisoVisitas): avisa o tecnico pelo WhatsApp 15 min antes da visita
Attribute tmrAvisoVisita.VB_VarHelpID = -1
Private mAvisoProxTentativa As Date            'depois de uma falha de envio so tenta de novo apos alguns minutos
Dim rFunc As ADODB.Recordset
Dim rTecnico As ADODB.Recordset
Dim rPedido As ADODB.Recordset
Dim rOS As ADODB.Recordset
Dim rCliente As ADODB.Recordset
Dim rEquip As ADODB.Recordset

'Usados no rateio de desconto geral entre produtos/servicos no fechamento da
'OS (ver ValidarRateioDescontoOS/RatearDescontoProdutosServicosOS) - subtotal
'bruto calculado antes do BEGIN TRANSACTION e reaproveitado dentro dela
Dim vSubtotalProdOS As Currency
Dim vSubtotalServOS As Currency

Dim xParc As Long, xAcess As Long
Dim xPeca As Long, xServ As Long, xPecaItem As Long

Dim w As Long
Dim vCodPedido As Long
Dim numCol As Integer
Dim numRow As Integer

Dim texto As String         'usado pra preencher os combos
Dim i, Posicao As Integer   'usado pra preencher os combos
Dim Posicionar As Boolean   'usado pra preencher os combos

Dim OS_FECHADA As Boolean
Dim OS_FINANCEIROABERTO As Boolean
Dim VERIFICAR_QUANTIDADE As Boolean
Dim CAIXA_FECHADO As Boolean
Dim vDataAberturaCaixa As Date          'data de abertura do caixa aberto desta maquina (0 = nenhum)
Dim vCaixaReaberto As Boolean            'caixa aberto foi reaberto pelo Fluxo_Caixa (caixa_dia.REABERTO) - nao e tratado como caixa antigo
Dim vAvisoCaixaAntigoMostrado As Boolean   'a mensagem de caixa antigo aparece uma vez por abertura do form
Dim vAvisoRelogioMostrado As Boolean   'o aviso de relogio errado aparece uma vez por abertura
Dim vAssinaturaOS As String            'foto dos campos da OS quando foi carregada/salva - detecta alteracao pendente ao sair
Dim vSaindoDaOS As Boolean             'evita reentrada na checagem de saida da OS
Private Const HORA_LIMITE_CAIXA_ANTIGO = 6   'caixa aberto de ontem so e "antigo" a partir das 6h de hoje (turnos que viram a madrugada)

Public oCfg As ConfigItem
Dim bConfFechAP As Boolean
Dim iCopiasAP As Integer
Dim bEntregaAP As Boolean
Dim bImprAP As Integer
Dim bConfImprAP As Boolean
Dim vTabelaServico As String
Dim vCodMecanicoServ As String
Dim vCodItemServicoEditando As String

Dim NumCopias As Integer
Dim ii As Integer
Dim lNovoCod As Long

Dim cn As ADODB.Connection
Dim rs As ADODB.Recordset
Dim r As ADODB.Recordset
Dim sSQL As String

Public cCfg As ConfigItem       'arquivo .ini
Public oIni As ini              'arquivo .ini
Dim var_ImpNormal As String

Dim NFCe_OK As Boolean
Dim PararFechamentoVenda As Boolean

'desconto
Public vTipoDesc As String
Public vLimitarDesc As String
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
Dim vEtapa As Integer
Public bFechAP As Boolean       'impressão aprazo
Dim Passou_Limite As Boolean
Dim Cliente_Debito As Boolean
Public bFechAV As Boolean

Private Sub AutoNumeracao_Pedido()
sSQL = "SELECT ISNULL(MAX(cod_pedido), 0) AS ultimo_Ped FROM pedidos WITH (UPDLOCK, HOLDLOCK);"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then txtCodPedido.Text = Format(r("ultimo_Ped") + 1, "000000")
'If r.State <> 0 Then r.Close
'Set r = Nothing
End Sub

Private Sub CalcularTotalServicoAuto()
If txtQuantServicoAuto.Text = "" Then txtQuantServicoAuto.Text = 1
If mskValorServicoAuto.Text = "" Then mskValorServicoAuto.Text = Format(0, ocMONEY)

Dim vQuantServ As Integer
Dim vValorServ As Currency
Dim vSubtotalServ As Currency

vQuantServ = txtQuantServicoAuto.Text
vValorServ = mskValorServicoAuto.Text
vSubtotalServ = vValorServ * vQuantServ

txtSubTotalServicoAuto.Text = Format(vSubtotalServ, ocMONEY)

Dim vDescServico As Currency
Dim vTotalServico As Currency

If txtDescServicoAuto.Text = "" Then txtDescServicoAuto.Text = 0
vDescServico = txtDescServicoAuto.Text
vTotalServico = vSubtotalServ - vDescServico
txtTotalServicoAuto.Text = Format(vTotalServico, ocMONEY)

End Sub

Private Sub Calcular_Prazo()
If cboPrazo.Text = "" Then Exit Sub

If txtEntrada.Text = "0,00" And cboQuantParc.Text = "1" Then
   mskInicio.Text = Format(DateAdd("d", cboPrazo, Date), "dd/mm/yy")
   mskTermino.Text = Format(DateAdd("d", cboPrazo, Date), "dd/mm/yy")

ElseIf txtEntrada.Text = "0,00" And cboQuantParc.Text > "1" Then
   mskInicio.Text = Format(DateAdd("d", cboPrazo, Date), "dd/mm/yy")
   mskTermino.Text = Format(DateAdd("d", cboPrazo * (cboQuantParc.Text), Date), "dd/mm/yy")

ElseIf txtEntrada.Text <> "0,00" And cboQuantParc.Text = "1" Then
   mskInicio.Text = Format(Date, "dd/mm/yy")
   mskTermino.Text = Format(DateAdd("d", cboPrazo * (cboQuantParc.Text), Date), "dd/mm/yy")

ElseIf txtEntrada.Text <> "0,00" And cboQuantParc.Text > "1" Then
   mskInicio.Text = Format(Date, "dd/mm/yy")
   mskTermino.Text = Format(DateAdd("d", cboPrazo * (cboQuantParc.Text), Date), "dd/mm/yy")

End If
End Sub


Private Sub CalcularValorPeca()
Dim vValorPeca As Currency
Dim vQuantPeca As Double
Dim vSubtotalPeca As Currency

If txtQuantPeca.Text = "" Then txtQuantPeca.Text = 1: vQuantPeca = 1 Else vQuantPeca = txtQuantPeca.Text
If txtValorPeca.Text = "" Then txtTotalPeca.Text = "0,00": vValorPeca = 0 Else vValorPeca = txtValorPeca.Text

vSubtotalPeca = vValorPeca * vQuantPeca
txtSubtotalPecas.Text = Format(vSubtotalPeca, ocMONEY)

Dim vDescPeca As Currency
Dim vTotalPeca As Currency

If txtDescPecas.Text = "" Then txtDescPecas.Text = Format(0, ocMONEY)

vDescPeca = txtDescPecas.Text
vTotalPeca = vSubtotalPeca - vDescPeca
txtTotalPeca = Format(vTotalPeca, ocMONEY)
End Sub

Private Sub ExibirObjetosServicos()
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    lblMarca.Visible = False
    lblDote.Visible = False
    cboMarca.Visible = False
    txtDote.Visible = False
    cboTipo.Visible = False
    txtSerie.Visible = False
    txtFogo.Visible = False
    lblFogoServ.Visible = False
    lblSerieServ.Visible = False
    lblTipoServ.Visible = False
    lblObsServ.Visible = False
    txtObsServ.Visible = False
    txtObs.Visible = False
    cmdImpEntrada2.Visible = True
    
    lblDescricaoServ.Left = 60
    lblValorServ.Left = 4020
    lblQuantServ.Left = 5220
    lblSubTotalServ.Left = 6000
    lblDescServ.Left = 7380
    lblTotalServ.Left = 8460
    
    lblDescricaoServ.Top = 240
    lblValorServ.Top = 240
    lblQuantServ.Top = 240
    lblSubTotalServ.Top = 240
    lblDescServ.Top = 240
    lblTotalServ.Top = 240
    
    cboServicosAuto.Left = 60
    mskValorServicoAuto.Left = 4020
    txtQuantServicoAuto.Left = 5220
    txtSubTotalServicoAuto.Left = 6000
    txtDescServicoAuto.Left = 7380
    txtTotalServicoAuto.Left = 8460
    
    cboServicosAuto.Top = 480
    mskValorServicoAuto.Top = 480
    txtQuantServicoAuto.Top = 480
    txtSubTotalServicoAuto.Top = 480
    txtDescServicoAuto.Top = 480
    txtTotalServicoAuto.Top = 480
    
    lblMecanicoServ.Left = 60
    lblMecanicoServ.Top = 840
    cboMecanicoServ.Left = 60
    cboMecanicoServ.Top = 1080
    
    cmdAdicionarServicosAuto.Left = 6780
    cmdRemoverServicosAuto.Left = 7800
    cmdEditarServicosAuto.Left = 8820
    
    cmdAdicionarServicosAuto.Top = 840
    cmdRemoverServicosAuto.Top = 840
    cmdEditarServicosAuto.Top = 840
    txtTotalServicoAuto.Width = 1335
    
    frmServicos.Caption = "Serviços"
    
ElseIf vTipoOS = "Comunicação Visual" Then
    lblMarca.Visible = False
    lblDote.Visible = False
    cboMarca.Visible = False
    txtDote.Visible = False
    cboTipo.Visible = False
    txtSerie.Visible = False
    txtFogo.Visible = False
    lblFogoServ.Visible = False
    lblSerieServ.Visible = False
    lblTipoServ.Visible = False
    lblObsServ.Visible = True
    txtObsServ.Visible = True
    cmdImpEntrada2.Visible = False
        
    lblDescricaoServ.Left = 60
    lblValorServ.Left = 4020
    lblQuantServ.Left = 5220
    lblSubTotalServ.Left = 6000
    lblDescServ.Left = 7380
    lblTotalServ.Left = 8460
    
    lblDescricaoServ.Top = 240
    lblValorServ.Top = 240
    lblQuantServ.Top = 240
    lblSubTotalServ.Top = 240
    lblDescServ.Top = 240
    lblTotalServ.Top = 240
    
    cboServicosAuto.Left = 60
    mskValorServicoAuto.Left = 4020
    txtQuantServicoAuto.Left = 5220
    txtSubTotalServicoAuto.Left = 6000
    txtDescServicoAuto.Left = 7380
    txtTotalServicoAuto.Left = 8460
    
    cboServicosAuto.Top = 480
    mskValorServicoAuto.Top = 480
    txtQuantServicoAuto.Top = 480
    txtSubTotalServicoAuto.Top = 480
    txtDescServicoAuto.Top = 480
    txtTotalServicoAuto.Top = 480
    
    cmdAdicionarServicosAuto.Left = 7800
    cmdRemoverServicosAuto.Left = 8820
    
    cmdAdicionarServicosAuto.Top = 1440
    cmdRemoverServicosAuto.Top = 1440
    txtTotalServicoAuto.Width = 1335
    frmServicos.Caption = "Serviços"
ElseIf vTipoOS = "Recapadora" Then
    lblMarca.Visible = True
    lblDote.Visible = True
    cboMarca.Visible = True
    txtDote.Visible = True
    cboTipo.Visible = True
    txtSerie.Visible = True
    txtFogo.Visible = True
    lblFogoServ.Visible = True
    lblSerieServ.Visible = True
    lblTipoServ.Visible = True
    lblObsServ.Visible = False
    txtObsServ.Visible = False
    cmdImpEntrada2.Visible = True
        
    lblDescricaoServ.Left = 60
    lblValorServ.Left = 4020
    lblQuantServ.Left = 5220
    lblSubTotalServ.Left = 6000
    lblDescServ.Left = 7380
    lblTotalServ.Left = 8460
    
    lblDescricaoServ.Top = 840
    lblValorServ.Top = 840
    lblQuantServ.Top = 840
    lblSubTotalServ.Top = 840
    lblDescServ.Top = 840
    lblTotalServ.Top = 840
    
    cboServicosAuto.Left = 60
    mskValorServicoAuto.Left = 4020
    txtQuantServicoAuto.Left = 5220
    txtSubTotalServicoAuto.Left = 6000
    txtDescServicoAuto.Left = 7380
    txtTotalServicoAuto.Left = 8460
    
    cboServicosAuto.Top = 1080
    mskValorServicoAuto.Top = 1080
    txtQuantServicoAuto.Top = 1080
    txtSubTotalServicoAuto.Top = 1080
    txtDescServicoAuto.Top = 1080
    txtTotalServicoAuto.Top = 1080
    
    cmdAdicionarServicosAuto.Left = 7800
    cmdRemoverServicosAuto.Left = 8820
    
    cmdAdicionarServicosAuto.Top = 1440
    cmdRemoverServicosAuto.Top = 1440
    txtTotalServicoAuto.Width = 1335
    frmServicos.Caption = "Pneus/Serviços"
End If

End Sub

Private Sub LimparObjetos_Equipamento()
cboFabricante.Text = ""
cboModelo.Text = ""
txtAno.Text = ""
txtPlaca.Text = ""
txtKM.Text = ""
txtChassi.Text = ""
cboCor.Text = ""
cboTanque.Text = ""
txtPareceCliente.Text = ""
End Sub

Private Sub LimparTotais()
txtQuantServicos.Text = "0"
txtQuantPecas.Text = "0"
txtQuantGeral.Text = "0"
txtTotalServicos.Text = Format(0, ocMONEY)
txtTotalPecas.Text = Format(0, ocMONEY)
txtTotalPecasServicos.Text = Format(0, ocMONEY)
txtSubtotalGeral.Text = Format(0, ocMONEY)
txtDescGeral.Text = Format(0, ocMONEY)
txtTotalGeral.Text = Format(0, ocMONEY)
End Sub

Private Sub Mostrar_Equipamento_Automoveis()
lblArray(7).Visible = True
lblArray(8).Visible = True
lblArray(9).Visible = True
lblArray(10).Visible = True
lblArray(11).Visible = True
lblArray(12).Visible = True
lblArray(13).Visible = True
lblArray(14).Visible = True
cboFabricante.Visible = True
cboModelo.Visible = True
txtAno.Visible = True
txtPlaca.Visible = True
txtKM.Visible = True
txtChassi.Visible = True
cboCor.Visible = True
cboTanque.Visible = True

cboFabricante.Left = 60
cboModelo.Left = 1962
txtAno.Left = 3564
txtPlaca.Left = 4386
txtKM.Left = 5328
txtChassi.Left = 6150
cboCor.Left = 7932
cboTanque.Left = 9180

'lblArray(7).Top = 300
'lblArray(7).Left = 60
'cboFabricante.Top = 540
'cboFabricante.Left = 60

'lblArray(8).Top = 300
'lblArray(8).Left = 2640
'cboModelo.Top = 540
'cboModelo.Left = 2640

'lblArray(14).Top = 300
'lblArray(14).Left = 9240
'cboTanque.Top = 540
'cboTanque.Left = 9240
'cboTanque.Width = 855
lblArray(14).Caption = "Tanque"
End Sub

Private Sub Mostrar_Equipamentos_Informatica()
lblArray(7).Visible = True
lblArray(8).Visible = True
lblArray(9).Visible = False
lblArray(10).Visible = False
lblArray(11).Visible = False
lblArray(12).Visible = False
lblArray(13).Visible = False
lblArray(14).Visible = True
cboFabricante.Visible = True
cboModelo.Visible = True
txtAno.Visible = False
txtPlaca.Visible = False
txtKM.Visible = False
txtChassi.Visible = False
cboCor.Visible = False
cboTanque.Visible = True

lblArray(7).Top = 300
lblArray(7).Left = 3840
cboFabricante.Top = 540
cboFabricante.Left = 3840

lblArray(8).Top = 300
lblArray(8).Left = 5740
cboModelo.Top = 540
cboModelo.Left = 5740

lblArray(14).Top = 300
lblArray(14).Left = 60
lblArray(14).Caption = "Equipamento"
cboTanque.Top = 540
cboTanque.Left = 60
cboTanque.Width = 3735
End Sub


'===== FORMA DE PAGAMENTO RAPIDA (imagens do frmFormaRapida + teclas F8 a F12) =====
'So preenche cboformaPgto / cboFormaPgtoEntrada / cboformaPgtoTerceira (o resto do fechamento continua igual). Codigos: DIN, PIX, DEB, CRE, LOJ (credito loja = promissoria), OUT.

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

Frame4.Visible = bPrazo               'parcelas: so a prazo
Label23.Visible = bPrazo
lblQuantParc.Visible = bPrazo
Label16.Visible = bPrazo
lblInicio.Visible = bPrazo
Label17.Visible = bPrazo
cboQuantParc.Visible = bPrazo
cboPrazo.Visible = bPrazo
txtValorParc.Visible = bPrazo
mskInicio.Visible = bPrazo
mskTermino.Visible = bPrazo
cmdCal2.Visible = bPrazo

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
FormaRapidaImagem imgForma(0), imgFormaSel(0), imgFormaDesa(0), FormaRapidaDisponivel("DIN"), (sSel1 = "DIN" Or sSel2 = "DIN" Or sSel3 = "DIN")
FormaRapidaImagem imgForma(1), imgFormaSel(1), imgFormaDesa(1), FormaRapidaDisponivel("PIX"), (sSel1 = "PIX" Or sSel2 = "PIX" Or sSel3 = "PIX")
FormaRapidaImagem imgForma(2), imgFormaSel(2), imgFormaDesa(2), FormaRapidaDisponivel("DEB"), (sSel1 = "DEB" Or sSel2 = "DEB" Or sSel3 = "DEB")
FormaRapidaImagem imgForma(3), imgFormaSel(3), imgFormaDesa(3), FormaRapidaDisponivel("CRE"), (sSel1 = "CRE" Or sSel2 = "CRE" Or sSel3 = "CRE")
FormaRapidaImagem imgForma(4), imgFormaSel(4), imgFormaDesa(4), FormaRapidaDisponivel("LOJ"), (sSel1 = "LOJ" Or sSel2 = "LOJ" Or sSel3 = "LOJ")
FormaRapidaImagem imgForma(5), imgFormaSel(5), imgFormaDesa(5), FormaRapidaDisponivel("OUT"), (sSel1 = "OUT" Or sSel2 = "OUT" Or sSel3 = "OUT")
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
    Case "PIX": sTxt = "10 - PIX"
    Case "DEB": sTxt = "3 - CARTÃO - DÉBITO"
    Case "CRE": sTxt = "4 - CARTÃO - CRÉDITO"
    Case "LOJ": sTxt = "2 - PROMISSÓRIA"
End Select
oCbo.Text = sTxt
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

'imagens da forma rapida (arrays para caber no limite de 254 controles do form): 0 = dinheiro, 1 = pix, 2 = debito, 3 = credito, 4 = credito loja (promissoria), 5 = outros
Private Sub FormaRapidaEscolherIndice(ByVal Index As Integer)
Select Case Index
    Case 0: FormaRapidaEscolher "DIN"
    Case 1: FormaRapidaEscolher "PIX"
    Case 2: FormaRapidaEscolher "DEB"
    Case 3: FormaRapidaEscolher "CRE"
    Case 4: FormaRapidaEscolher "LOJ"
    Case 5: FormaRapidaEscolher "OUT"
End Select
End Sub

Private Sub imgForma_Click(Index As Integer)
FormaRapidaEscolherIndice Index
End Sub

Private Sub imgFormaSel_Click(Index As Integer)
FormaRapidaEscolherIndice Index
End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
'com o fechamento aberto, F8 a F12 escolhem a forma de pagamento
If frmVendaFechamento.Visible Then
    If FormaRapidaTecla(KeyCode) Then KeyCode = 0
End If
End Sub

Private Sub Mostrar_ValorRestante()
Dim Valor As Currency
Dim Entrada As Currency
Dim VALOR_SENTRADA As Currency
Dim TERCEIRA As Currency

If txtEntrada.Text = "" Then Entrada = 0 Else Entrada = txtEntrada.Text
If txtTotalDesc.Text = "" Then Valor = 0 Else Valor = txtTotalDesc.Text
TERCEIRA = 0
If cboQuantForma.Text = "3 - FORMAS" Then
    If IsNumeric(txtValorTerceira.Text) Then TERCEIRA = CCur(txtValorTerceira.Text)
End If
If TERCEIRA > 0 Then
    If Entrada + TERCEIRA > Valor Then
        'passou do total: avisa quanto resta para a 2a e 3a formas e desfaz a terceira (o restante volta ao valor anterior)
        If Entrada >= Valor Then
            MsgBox "Valor da 1ª forma igual ou superior ao valor da venda!", vbExclamation, "Aviso do Sistema"
        Else
            MsgBox "A soma dos valores informados é superior ao valor da venda!" & vbCrLf & vbCrLf & _
                   "Restam " & Format(Valor - Entrada, ocMONEY) & " para dividir entre a 2ª e a 3ª forma.", vbExclamation, "Aviso do Sistema"
        End If
        TERCEIRA = 0
        txtValorTerceira.Text = Format(0, ocMONEY)
    End If
End If

VALOR_SENTRADA = Valor - Entrada - TERCEIRA
txtValorRest.Text = Format(VALOR_SENTRADA, "##,##0.00")
End Sub

'True quando o operador esta digitando no campo (e nao o codigo preenchendo o texto)
Private Function CampoComFoco(oTxt As TextBox) As Boolean
Dim oAtivo As Object
On Error Resume Next
Set oAtivo = Me.ActiveControl
On Error GoTo 0
If oAtivo Is Nothing Then Exit Function
CampoComFoco = (oAtivo Is oTxt)
End Function

'Recalcula o valor restante (txtValorRest) enquanto o operador digita na 1a (txtEntrada) ou na 3a (txtValorTerceira) forma.
'Silencioso: se a soma passar do total nao avisa nem altera nada (o aviso e o desfazer ficam no LostFocus, em Mostrar_ValorRestante)
Private Sub Mostrar_ValorRestanteDigitando()
Dim Valor As Currency, Entrada As Currency, TERCEIRA As Currency
If Not IsNumeric(txtTotalDesc.Text) Then Exit Sub
Valor = CCur(txtTotalDesc.Text)
If IsNumeric(txtEntrada.Text) Then Entrada = CCur(txtEntrada.Text)
If cboQuantForma.Text = "3 - FORMAS" Then
    If IsNumeric(txtValorTerceira.Text) Then TERCEIRA = CCur(txtValorTerceira.Text)
End If
If Entrada + TERCEIRA > Valor Then Exit Sub
txtValorRest.Text = Format(Valor - Entrada - TERCEIRA, "##,##0.00")
End Sub

Private Sub LimparObjetos_Avista()
   txtSubtotal.Text = "0,00"
   optDescPorc.Value = True
   'optAVdinheiro.Value = True
   'optDebito.Value = True
   'frmCartao.Visible = False
End Sub

Private Sub LimparObjetos_Prazo()
txtEntrada.Text = Format(0, ocMONEY)
cboPrazo.Text = "30"
txtValorParc.Text = Format(0, ocMONEY)
mskInicio.Mask = ""
mskInicio.Text = ""
optDescRS.Value = True
txtDesc.Text = Format(0, ocMONEY)
cboQuantParc.Text = "1"
End Sub

Private Function Autonumeracao_Parcelas() As Long
Dim sSQL As String
Dim r As ADODB.Recordset
Dim lNovoCod As Long

sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultima_parcela FROM parcelas;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then lNovoCod = r("ultima_parcela") + 1
If r.State <> 0 Then r.Close
Set r = Nothing

Autonumeracao_Parcelas = lNovoCod
End Function


'Grava o status e o mecanico direto na OS, sem depender do botao ALTERAR (antes, quem esquecia de clicar nele
'deixava a OS com itens lancados mas ainda "À COMEÇAR", e ao reabrir os produtos/servicos nao apareciam).
'Nao mexe em OS nova ainda nao salva, em OS fechada/paga nem em TERMINADO (essas mudancas tem as validacoes do ALTERAR).
Private Sub GravarStatusMecanicoNaHora()
Dim rsS As ADODB.Recordset
Dim sStatusBanco As String
Dim sMecBanco As String

If txtCodOS.Text = "" Then Exit Sub
If cmdGerarEntrada.Enabled = True Then Exit Sub
If cboStatus.Text <> "À COMEÇAR" And cboStatus.Text <> "EM EXECUÇÃO" And cboStatus.Text <> "AGUARDANDO" Then Exit Sub

Set rsS = dbData.OpenRecordset("SELECT status, COD_RESPONSAVEL FROM os WHERE (cod_os = " & txtCodOS.Text & ");")
If rsS.EOF Then
   If rsS.State <> 0 Then rsS.Close
   Set rsS = Nothing
   Exit Sub
End If
sStatusBanco = ValidateNull(rsS("status")) & ""
sMecBanco = ValidateNull(rsS("COD_RESPONSAVEL")) & ""
If rsS.State <> 0 Then rsS.Close
Set rsS = Nothing

If sStatusBanco = "TERMINADO" Then Exit Sub
If sStatusBanco = cboStatus.Text And sMecBanco = txtCodMecanico.Text Then Exit Sub

dbData.Execute "UPDATE os SET status = '" & cboStatus.Text & "', COD_RESPONSAVEL = " & IIf(txtCodMecanico.Text = "", "Null", txtCodMecanico.Text) & _
   " WHERE (cod_os = " & txtCodOS.Text & ") AND (ISNULL(status_os, 0) = 0);"
End Sub

'Chamado antes de lancar peca/servico: a OS "À COMEÇAR" passa para "EM EXECUÇÃO" (com confirmacao) e o status/mecanico
'ja ficam gravados antes do item. Devolve False se o usuario preferir nao passar.
Private Function ConfirmarStatusParaItens() As Boolean
ConfirmarStatusParaItens = True

If cboStatus.Text = "À COMEÇAR" And vTipoOS <> "Comunicação Visual" Then
   If ShowMsg("Esta OS está com o status ""À COMEÇAR""." & vbCr & "Para lançar produtos/serviços ela precisa estar ""EM EXECUÇÃO""." & vbCr & vbCr & "Passar para ""EM EXECUÇÃO"" agora?", vbQuestion + vbYesNo) = vbNo Then
      ConfirmarStatusParaItens = False
      Exit Function
   End If
   cboStatus.Text = "EM EXECUÇÃO"
End If

GravarStatusMecanicoNaHora
End Function

'A OS ja tem produto ou servico lancado?
Private Function OSTemItens() As Boolean
Dim rsI As ADODB.Recordset
Dim sTab As String

OSTemItens = False
If txtCodOS.Text = "" Then Exit Function

If vTipoOS = "Recapadora" Then
   sTab = "OS_Servicos_recapadora"
ElseIf vTipoOS = "Comunicação Visual" Then
   sTab = "OS_Servicos_Comunicacao"
Else
   sTab = "OS_Servicos_Auto"
End If

Set rsI = dbData.OpenRecordset("SELECT (SELECT COUNT(*) FROM pedidos_itens WHERE cod_pedido = (SELECT cod_pedido FROM os WHERE cod_os = " & txtCodOS.Text & ")) + " & _
                               "(SELECT COUNT(*) FROM " & sTab & " WHERE cod_os = " & txtCodOS.Text & ") AS n;")
If Not rsI.EOF Then OSTemItens = (Val(ValidateNull(rsI("n")) & "") > 0)
If rsI.State <> 0 Then rsI.Close
Set rsI = Nothing
End Function

Private Function SemMascara(ByVal sTxt As String) As String
SemMascara = Replace(Replace(sTxt, "_", ""), " ", "")
End Function

'Foto dos campos editaveis da OS (os que o ALTERAR grava). Status e mecanico so entram quando TERMINADO, porque nos
'demais casos ja sao gravados na hora.
Private Function AssinaturaOS() As String
Dim s As String

s = txtCodCliente.Text & "|" & txtCodFuncionario.Text & "|" & cboTipoOS.Text & "|" & txtObs.Text & "|"
s = s & SemMascara(mskDataEntrada.Text) & "|" & SemMascara(mskHoraEntrada.Text) & "|" & SemMascara(mskDataSaida.Text) & "|" & SemMascara(mskHoraSaida.Text) & "|"
s = s & cboFabricante.Text & "|" & cboModelo.Text & "|" & txtPlaca.Text & "|" & txtAno.Text & "|" & txtKM.Text & "|"
s = s & txtChassi.Text & "|" & cboCor.Text & "|" & cboTanque.Text & "|" & txtPareceCliente.Text
If cboStatus.Text = "TERMINADO" Then s = s & "|" & cboStatus.Text & "|" & txtCodMecanico.Text
AssinaturaOS = s
End Function

Private Sub GuardarAssinaturaOS()
vAssinaturaOS = AssinaturaOS()
End Sub

'Antes de sair da OS (trocar de aba, nova OS, fechar o form): se ha alteracao nao salva, pergunta.
'Devolve False se o usuario quer continuar na OS.
Private Function ConfirmarSaidaDaOS() As Boolean
Dim iResp As Integer

ConfirmarSaidaDaOS = True
If txtCodOS.Text = "" Or vAssinaturaOS = "" Then Exit Function
If cmdGerarEntrada.Enabled = True Then Exit Function    'OS nova: ja tem o aviso proprio
If cmdAlterar.Enabled = False Then Exit Function
If AssinaturaOS() = vAssinaturaOS Then Exit Function

iResp = MsgBox("Há alterações nesta OS que ainda não foram salvas." & vbCrLf & vbCrLf & "Deseja salvar agora?", vbQuestion + vbYesNoCancel, "Aviso do Sistema")
If iResp = vbCancel Then
   ConfirmarSaidaDaOS = False
   Exit Function
End If

If iResp = vbYes Then
   cmdAlterar_Click
   'o ALTERAR nao conseguiu salvar (alguma validacao): continua na OS
   If txtCodOS.Text <> "" Then
      If AssinaturaOS() <> vAssinaturaOS Then ConfirmarSaidaDaOS = False
   End If
Else
   vAssinaturaOS = ""    'descartou as alteracoes
End If
End Function

'Recepcionista da OS nova = usuario que fez o login (continua podendo trocar); o mesmo codigo vai para o
'funcionario do pagamento (txtCodFuncAP)
Private Sub SelecionarRecepcionistaLogado()
Dim rsF As ADODB.Recordset

If vCodFunc = 0 Then Exit Sub

txtCodFuncionario.Text = vCodFunc
txtCodFuncAP.Text = vCodFunc

Set rsF = dbData.OpenRecordset("SELECT nome FROM funcionario WHERE (codigo = " & vCodFunc & ");")
If Not rsF.EOF Then cboFuncionario.Text = ValidateNull(rsF("nome")) & ""
If rsF.State <> 0 Then rsF.Close
Set rsF = Nothing
End Sub

Private Function Atualizar_Dados_OS() As Boolean
Dim sSQL As String
Dim cSubtotal As Currency

'Subtotal = soma dos itens antes dos descontos (OS.TOTAL e o valor ja com desconto)
cSubtotal = SomaSubtotalItens(Val(txtCodOS.Text), Val(txtCodPedido.Text))
If cSubtotal <= 0 Then cSubtotal = CCur(txtTotalPecasServicos.Text)

'Comando de atualização
sSQL = "UPDATE os SET " & _
   "data_entrada = CONVERT(DATETIME, '" & Format$(mskDataEntrada.Text, ocDATA) & "', 103), " & _
   "hora_entrada = '" & Format$(mskHoraEntrada.Text, ocHORA) & "', " & _
   "cod_cliente = " & txtCodCliente.Text & ", " & _
   "cod_funcionario = " & txtCodFuncionario.Text & ", " & _
   "status = '" & cboStatus.Text & "', " & _
   "status_os = 0, " & _
   "SUBTOTAL = " & Replace(cSubtotal, ",", ".") & ", " & _
   "TIPO_DESC = 'P', " & _
   "OBS = '" & txtObs.Text & "', " & _
   "VALOR_DESC = " & Replace(CCur(0), ",", ".") & ", " & _
   "TOTAL = " & Replace(CCur(txtTotalPecasServicos.Text), ",", ".") & ", " & _
   "COD_RESPONSAVEL = " & IIf(txtCodMecanico.Text = "", "Null", txtCodMecanico.Text) & ", " & _
   "DATA_TERMINO = " & IIf(mskDataSaida.Text = "", "Null", "CONVERT(DATETIME, '" & Format$(mskDataSaida.Text, ocDATA) & "', 103)") & ", " & _
   "HORA_TERMINO = " & IIf(mskHoraSaida.Text = "", "Null", "'" & Format$(mskHoraSaida.Text, ocHORA) & "'") & ", " & _
   "tipo_os = '" & cboTipoOS.Text & "' "
'" & Replace(CCur(txtSubTotalServicoAuto.Text), ",", ".") & "
'Condição para atualização
sSQL = sSQL & "WHERE (cod_os = " & txtCodOS.Text & ");"

'Retorna o resultado da atualização
Atualizar_Dados_OS = dbData.Execute(sSQL)
End Function

Private Sub AutoNumeracao_Situacao_Auto()
sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultimo FROM OS_Situacao_Auto;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then xAcess = Format(r("ultimo") + 1, "000000")
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub AutoNumeracao_Situacao()
sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultimo FROM OS_Situacao;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then xAcess = Format(r("ultimo") + 1, "000000")
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub


Private Sub AutoNumeracao_Acessorio_Auto()
sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultimo FROM OS_acessorios_Auto;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then xAcess = Format(r("ultimo") + 1, "000000")
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub
Private Sub AutoNumeracao_Acessorio()
sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultimo FROM OS_acessorios;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then xAcess = Format(r("ultimo") + 1, "000000")
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub AutoNumeracao_OS()
sSQL = "SELECT ISNULL(MAX(COD_OS), 0) AS ultima_os FROM os WITH (UPDLOCK, HOLDLOCK);"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then txtCodOS.Text = Format(r("ultima_os") + 1, "000000")
'If r.State <> 0 Then r.Close
'Set r = Nothing
End Sub

Private Sub AutoNumeracao_PecaItem()
sSQL = "SELECT ISNULL(MAX(item), 0) AS ultima_peca FROM pedidos_itens where cod_pedido = " & txtCodPedido.Text & " ;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then xPecaItem = r("ultima_peca") + 1
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub AutoNumeracao_Peca()
sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultima_peca FROM pedidos_itens;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then xPeca = Format(r("ultima_peca") + 1, "000000")
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub
Private Sub AutoNumeracao_Servico()
Dim vTabelaServico As String
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    vTabelaServico = "OS_Servicos_Auto"
ElseIf vTipoOS = "Recapadora" Then
    vTabelaServico = "os_servicos_recapadora"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    vTabelaServico = "OS_Servicos_Auto"
ElseIf vTipoOS = "Comunicação Visual" Then
    vTabelaServico = "OS_Servicos_Comunicacao"
End If

sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultimo FROM " & vTabelaServico
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then xServ = Format(r("ultimo") + 1, "000000")
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub FormatarGrid_PecasServicos(rTabela As ADODB.Recordset)
   Dim i As Integer
   
   With GridPecasServicos
      .Clear
      .Cols = 9
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 1050
      .ColWidth(3) = 6300
      .ColWidth(4) = 900
      .ColWidth(5) = 850
      .ColWidth(6) = 1050
      .ColWidth(7) = 900
      .ColWidth(8) = 1050
      
      For i = 0 To .Cols - 1
         .Col = i
         .Row = 0
         .CellFontBold = True
      Next
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "TIPO"
      .TextMatrix(0, 3) = "SERVIÇOS"
      .TextMatrix(0, 4) = "VALOR"
      .TextMatrix(0, 5) = "QTDE"
      .TextMatrix(0, 6) = "SUBTOTAL"
      .TextMatrix(0, 7) = "DESC."
      .TextMatrix(0, 8) = "TOTAL"
      
      .Redraw = False
      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            .TextMatrix(.Rows - 1, 1) = rTabela("var_COD")
            .TextMatrix(.Rows - 1, 2) = ValidateNull(rTabela("var_tipo"))
            If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
                .TextMatrix(.Rows - 1, 3) = ValidateNull(rTabela("descricao"))
            ElseIf vTipoOS = "Comunicação Visual" Then
                .TextMatrix(.Rows - 1, 3) = ValidateNull(rTabela("descricao"))
            ElseIf vTipoOS = "Recapadora" Then
                .TextMatrix(.Rows - 1, 3) = ValidateNull(rTabela("descricao")) & " | " & rTabela("vartipo") & " | " & rTabela("varMEDIDA") & " | " & rTabela("varARO") & " "
            End If
            .TextMatrix(.Rows - 1, 4) = Format(rTabela("preco"), ocMONEY)
            .TextMatrix(.Rows - 1, 5) = rTabela("quantidade")
            .TextMatrix(.Rows - 1, 6) = Format(rTabela("var_SUBtotal"), ocMONEY)
            .TextMatrix(.Rows - 1, 7) = Format(rTabela("var_DESCONTO"), ocMONEY)
            .TextMatrix(.Rows - 1, 8) = Format(rTabela("var_total"), ocMONEY)
            
            rTabela.MoveNext
            .Rows = .Rows + 1
            i = i + 1
         Loop
      End If
      
      .Rows = .Rows - 1
      .Redraw = True
      
      .ColAlignment(3) = flexAlignLeftCenter
      
      lblPecasServicos.Caption = Format(SomaGrid(GridPecasServicos, 8), ocMONEY)
      llblTotalSemDesconto.Caption = Format(SomaGrid(GridPecasServicos, 6), ocMONEY)
      lblSomaDesconto.Caption = Format(SomaGrid(GridPecasServicos, 7), ocMONEY)
   End With
End Sub

Private Sub LimparGrid_Situacao()
Dim i As Integer

With GridPecasServicos
    .Clear
    .Rows = 1       'INICIA O Grid_OS COM UMA LINHA
    .FixedCols = 0  'DETERMINA QUE NÃO HAJA COLUNA FIXA
    
    'Abaixo o cabeçalho é criado
    .FormatString = "^CÓD.|^TECNICO|^FINANCEIRO|^CLIENTE|^VEICULO|^ENTRADA|^PEDIDO"
    .ColWidth(0) = 650
    .ColWidth(1) = 1500
    .ColWidth(2) = 1500
    .ColWidth(3) = 4000
    .ColWidth(4) = 3000
    .ColWidth(5) = 1350
    .ColWidth(6) = 1000
     
     'colocar os cabeçalho em negrito
    For i = 0 To .Cols - 1
       .Col = i
       .Row = 0
       .CellFontBold = True
    Next

 .Redraw = False
 
End With
End Sub

Private Sub LimparGrid_Servicos()
   Dim i As Integer
   
   With Grid_Servicos
      .Clear
      .Cols = 6
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 4400
      .ColWidth(3) = 1000
      .ColWidth(4) = 1000
      .ColWidth(5) = 1000
      
      For i = 0 To .Cols - 1
         .Col = i
         .Row = 0
         .CellFontBold = True
      Next
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "SERVIÇOS"
      .TextMatrix(0, 3) = "VALOR"
      .TextMatrix(0, 4) = "QUANT."
      .TextMatrix(0, 5) = "TOTAL"
      
      .Redraw = False
      .Rows = .Rows + 1
      i = i + 1
      
      .Rows = .Rows - 1
      .Redraw = True
      
      'lblTotal.Caption = Format(0, ocMONEY)
   End With
End Sub


Private Sub LimparObjetos_Pecas()
txtCodPeca.Text = ""
cboPecas.Text = ""
txtQuantPeca.Text = ""
txtValorPeca.Text = ""
txtCustoPeca.Text = ""
txtTotalPeca.Text = ""
txtCodBarra.Text = ""
txtSubtotalPecas.Text = ""
txtDescPecas.Text = ""
End Sub

Private Sub LimparObjetos_ServicosAuto()
txtCodServicoAuto.Text = ""
cboServicosAuto.Text = ""
txtQuantServicoAuto.Text = ""
mskValorServicoAuto.Text = ""
txtSubTotalServicoAuto.Text = ""
txtDescServicoAuto.Text = ""
txtTotalServicoAuto.Text = ""
txtDote.Text = ""
cboTipo.Text = ""
txtSerie.Text = ""
txtFogo.Text = ""
cboMarca.Text = ""
txtObsServ.Text = ""
cboMecanicoServ.Text = ""
vCodMecanicoServ = ""
End Sub



Private Sub LimparObjetos_Servicos()
txtCodServicoAuto.Text = ""
cboServicosAuto.Text = ""
txtQuantServicoAuto.Text = ""
mskValorServicoAuto.Text = ""
cboMarca.Text = ""
txtDote.Text = ""

End Sub

Private Sub MostrarEquipamento()
If txtCodOS.Text = "" Then Exit Sub

sSQL = "SELECT * FROM OS_Equipamento WHERE (cod_os = " & txtCodOS.Text & ");"
Set r = dbData.OpenRecordset(sSQL)

If Not r.BOF Then
   cboTanque.Text = ValidateNull(r("equipamento"))
   cboFabricante.Text = ValidateNull(r("fabricante"))
   cboModelo.Text = ValidateNull(r("MODELO"))
   txtPareceCliente.Text = ValidateNull(r("PARECER_CLIENTE"))
End If
End Sub

Private Sub MostrarEquipamentoAuto()
If txtCodOS.Text = "" Then Exit Sub

sSQL = "SELECT * FROM OS_Equipamento_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
Set r = dbData.OpenRecordset(sSQL)

If Not r.BOF Then
   'cboFabricante.Text = ValidateNull(rTabela("fabricante"))
   cboFabricante.Text = ValidateNull(r("fabricante"))
   cboModelo.Text = ValidateNull(r("MODELO"))
   txtPlaca.Text = ValidateNull(r("PLACA"))
   txtAno.Text = ValidateNull(r("ANO"))
   txtKM.Text = ValidateNull(r("KM"))
   txtChassi.Text = ValidateNull(r("CHASSI"))
   cboCor.Text = ValidateNull(r("COR"))
   cboTanque.Text = ValidateNull(r("TANQUE"))
   txtPareceCliente.Text = ValidateNull(r("PARECER_CLIENTE"))
End If
End Sub


Private Sub ImprimirGarantia()
Dim iGar As Integer
Dim vCodOSGar As Long
Dim vCodPedidoGar As Long
Dim rOSGar As ADODB.Recordset
Dim rPedidoGar As ADODB.Recordset
Dim rClienteGar As ADODB.Recordset
Dim rEquipGar As ADODB.Recordset
Dim rOleoGar As ADODB.Recordset
Dim sSQLGar As String
Dim lKmAtualGar As Long
Dim lKmProximaGar As Long

If Grid_OS.Rows <= 1 Or Grid_OS.TextMatrix(Grid_OS.Row, 0) = "" Then Exit Sub

'abrindo arquivo .ini
Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"
var_ImpNormal = oIni.LerTexto("IMPRESSORA_NORMAL", "impressora")

If sPDFImpressoraEmail <> "" Then var_ImpNormal = sPDFImpressoraEmail
Dim Prt As Printer
Dim oldPrinter As String
oldPrinter = Printer.DeviceName
For Each Prt In Printers
   If Prt.DeviceName = var_ImpNormal Then
      Set Printer = Prt
      Exit For
   End If
Next

iGar = Grid_OS.Row
vCodOSGar = Grid_OS.TextMatrix(iGar, 0)
Dim iColPedidoGar As Integer
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    iColPedidoGar = 7
Else
    iColPedidoGar = 6
End If
vCodPedidoGar = Grid_OS.TextMatrix(iGar, iColPedidoGar)

Set rOSGar = dbData.OpenRecordset("SELECT DATA_ENTRADA, DATA_TERMINO FROM OS WHERE (COD_OS = " & vCodOSGar & ");")
Set rPedidoGar = dbData.OpenRecordset("SELECT COD_CLIENTE FROM pedidos WHERE (COD_PEDIDO = " & vCodPedidoGar & ");")
Set rClienteGar = dbData.OpenRecordset("SELECT nome, cpf FROM cliente WHERE (codigo = " & rPedidoGar("COD_CLIENTE") & ");")

Me.Hide

REL_OS_Garantia.txtNumOSGar.Caption = vCodOSGar
REL_OS_Garantia.txtDataSaidaGar.Caption = IIf(IsNull(rOSGar("DATA_TERMINO")), "", Format(rOSGar("DATA_TERMINO"), "dd/mm/yy"))
REL_OS_Garantia.txtClienteGar.Caption = rClienteGar("nome")
REL_OS_Garantia.txtDocumentoGar.Caption = ValidateNull(rClienteGar("cpf"))

REL_OS_Garantia.LimparParagrafos
REL_OS_Garantia.AdicionarParagrafo " "
REL_OS_Garantia.AdicionarParagrafo "1. PRAZO E COBERTURA DA GARANTIA", True, 9.75
REL_OS_Garantia.AdicionarParagrafo " "
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    REL_OS_Garantia.AdicionarParagrafo "1.1. SERVIÇOS (Mão de Obra): Garantia de 90 (noventa) dias, a contar da data de saída do veículo, conforme o Art. 26 do Código de Defesa do Consumidor (CDC)."
Else
    REL_OS_Garantia.AdicionarParagrafo "1.1. SERVIÇOS (Mão de Obra): Garantia de 90 (noventa) dias, a contar da data de saída do equipamento, conforme o Art. 26 do Código de Defesa do Consumidor (CDC)."
End If
REL_OS_Garantia.AdicionarParagrafo "1.2. PEÇAS APLICADAS: Garantia de 90 (noventa) dias contra defeitos de fabricação, ressalvada a garantia estendida fornecida por fabricantes específicos."
REL_OS_Garantia.AdicionarParagrafo " "
REL_OS_Garantia.AdicionarParagrafo "2. CONDIÇÕES GERAIS E PERDA DA GARANTIA", True, 9.75
REL_OS_Garantia.AdicionarParagrafo " "
REL_OS_Garantia.AdicionarParagrafo "A garantia cobrirá exclusivamente os itens e serviços discriminados nesta OS. A garantia será AUTOMATICAMENTE CANCELADA se:"
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    REL_OS_Garantia.AdicionarParagrafo "a) O veículo for submetido a uso severo, manobras indevidas ou sobrecarga."
    REL_OS_Garantia.AdicionarParagrafo "b) Houver intervenção, reparo ou alteração realizada por terceiros/outras oficinas nos componentes atendidos por esta OS sem prévia autorização."
    REL_OS_Garantia.AdicionarParagrafo "c) O veículo trafegar sem os níveis adequados de fluídos (óleo, líquido de arrefecimento) ou por danos causados por acidentes/agentes externos."
Else
    REL_OS_Garantia.AdicionarParagrafo "a) O equipamento for submetido a uso indevido, sobrecarga elétrica ou instalação em desacordo com as especificações do fabricante."
    REL_OS_Garantia.AdicionarParagrafo "b) Houver intervenção, reparo ou alteração realizada por terceiros não autorizados nos componentes atendidos por esta OS sem prévia autorização."
    REL_OS_Garantia.AdicionarParagrafo "c) O equipamento for exposto a umidade excessiva, quedas, picos de energia ou danos causados por acidentes/agentes externos."
End If

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    Set rEquipGar = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, KM FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOSGar & ");")
    lKmAtualGar = Val(ValidateNull(rEquipGar("KM")))

    REL_OS_Garantia.lblVeiculoGar.Caption = "VEÍCULO:"
    REL_OS_Garantia.txtVeiculoGar.Caption = IIf(IsNull(rEquipGar("fabricante")), "", rEquipGar("fabricante")) & " " & IIf(IsNull(rEquipGar("MODELO")), "", rEquipGar("MODELO"))
    REL_OS_Garantia.txtPlacaGar.Caption = IIf(IsNull(rEquipGar("PLACA")), "", rEquipGar("PLACA"))
    REL_OS_Garantia.txtKmAtualGar.Caption = Format(lKmAtualGar, "#,##0")
    REL_OS_Garantia.lblPlacaGar.Visible = True
    REL_OS_Garantia.txtPlacaGar.Visible = True
    REL_OS_Garantia.lblKmAtualGar.Visible = True
    REL_OS_Garantia.txtKmAtualGar.Visible = True

    REL_OS_Garantia.AdicionarParagrafo "d) O veículo ultrapassar o limite de 10.000 KM rodados a partir do KM registrado no momento da entrega."
REL_OS_Garantia.AdicionarParagrafo " "

    sSQLGar = "SELECT TOP 1 OS_ControleOleo.LIMITE_KM FROM pedidos_itens " & _
        "INNER JOIN OS_ControleOleo ON OS_ControleOleo.COD_PRODUTO = pedidos_itens.COD_PRODUTO " & _
        "WHERE (pedidos_itens.COD_PEDIDO = " & vCodPedidoGar & ") AND (OS_ControleOleo.LIMITE_KM IS NOT NULL)"
    RsOpen rOleoGar, sSQLGar
    If Not rOleoGar.EOF Then
        lKmProximaGar = lKmAtualGar + Val(rOleoGar("LIMITE_KM"))
    Else
        lKmProximaGar = lKmAtualGar + 5000
    End If
    If rOleoGar.State <> 0 Then rOleoGar.Close

    REL_OS_Garantia.AdicionarParagrafo "3. RECOMENDAÇÕES IMPORTANTES", True, 9.75
REL_OS_Garantia.AdicionarParagrafo " "
    REL_OS_Garantia.AdicionarParagrafo "- Próxima troca de óleo recomendada para o KM: " & Format(lKmProximaGar, "#,##0") & " ou em 6 meses."
    REL_OS_Garantia.AdicionarParagrafo "- Verifique semanalmente o nível de água e óleo com o motor frio."
REL_OS_Garantia.AdicionarParagrafo " "
Else
    Set rEquipGar = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOSGar & ");")

    REL_OS_Garantia.lblVeiculoGar.Caption = "EQUIPAMENTO:"
    REL_OS_Garantia.txtVeiculoGar.Caption = IIf(IsNull(rEquipGar("EQUIPAMENTO")), "", rEquipGar("EQUIPAMENTO")) & " - " & IIf(IsNull(rEquipGar("fabricante")), "", rEquipGar("fabricante")) & " " & IIf(IsNull(rEquipGar("MODELO")), "", rEquipGar("MODELO"))
    REL_OS_Garantia.lblPlacaGar.Visible = False
    REL_OS_Garantia.txtPlacaGar.Visible = False
    REL_OS_Garantia.lblKmAtualGar.Visible = False
    REL_OS_Garantia.txtKmAtualGar.Visible = False
    REL_OS_Garantia.lblPlacaGar.Caption = ""
    REL_OS_Garantia.txtPlacaGar.Caption = ""
    REL_OS_Garantia.lblKmAtualGar.Caption = ""
    REL_OS_Garantia.txtKmAtualGar.Caption = ""

REL_OS_Garantia.AdicionarParagrafo " "
    REL_OS_Garantia.AdicionarParagrafo "3. RECOMENDAÇÕES IMPORTANTES", True, 9.75
REL_OS_Garantia.AdicionarParagrafo " "
    REL_OS_Garantia.AdicionarParagrafo "- Realize manutenção preventiva a cada 6 meses."
REL_OS_Garantia.AdicionarParagrafo " "
End If

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    REL_OS_Garantia.AdicionarParagrafo "Declaro que recebi o veículo em perfeitas condições de funcionamento e estou de acordo com os termos de garantia e serviços executados constantes nesta OS."
Else
    REL_OS_Garantia.AdicionarParagrafo "Declaro que recebi o equipamento em perfeitas condições de funcionamento e estou de acordo com os termos de garantia e serviços executados constantes nesta OS."
End If
REL_OS_Garantia.AdicionarParagrafo " "
REL_OS_Garantia.AdicionarParagrafo " "
REL_OS_Garantia.AdicionarParagrafo " "
REL_OS_Garantia.AdicionarParagrafo " "
REL_OS_Garantia.AdicionarParagrafo "________________________________________    ____________________________________"
REL_OS_Garantia.AdicionarParagrafo "                 Assinatura do Cliente                                           Oficina / Responsável"

If rOSGar.State <> 0 Then rOSGar.Close
If rPedidoGar.State <> 0 Then rPedidoGar.Close
If rClienteGar.State <> 0 Then rClienteGar.Close
If rEquipGar.State <> 0 Then rEquipGar.Close

REL_OS_Garantia.ReportMain1.NumeroRegistros = REL_OS_Garantia.ContagemParagrafos
REL_OS_Garantia.ReportMain1.NomeImpressora = var_ImpNormal
REL_OS_Garantia.ReportMain1.Visualizar = Not bSemPrevia
REL_OS_Garantia.ReportMain1.Ativar
Unload REL_OS_Garantia

If bSemPrevia Then Me.Show Else Me.Show 1
End Sub

Private Sub Grid_Servicos_DblClick()
If vTipoOS <> "Automóveis" And vTipoOS <> "Motocicletas" And vTipoOS <> "Informática" And vTipoOS <> "Celular" And vTipoOS <> "Climatização" Then Exit Sub
If Grid_Servicos.Row = 0 Then Exit Sub
If Grid_Servicos.TextMatrix(Grid_Servicos.Row, 1) = "" Then Exit Sub
If Grid_Servicos.TextMatrix(Grid_Servicos.Row, 2) <> "SERVIÇO" Then Exit Sub

vCodItemServicoEditando = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 9)
txtCodServicoAuto.Text = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 13)
vServico = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 3)
cboServicosAuto.Text = vServico
mskValorServicoAuto.Text = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 4)
txtQuantServicoAuto.Text = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 5)
txtSubTotalServicoAuto.Text = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 6)
txtDescServicoAuto.Text = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 7)
txtTotalServicoAuto.Text = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 8)

Dim vCodMecEdit As String
vCodMecEdit = Grid_Servicos.TextMatrix(Grid_Servicos.Row, 11)
If vCodMecEdit <> "" Then
    sSQL = "SELECT nome FROM funcionario WHERE (codigo = " & vCodMecEdit & ");"
    Set r = dbData.OpenRecordset(sSQL)
    If Not r.EOF Then
        cboMecanicoServ.Text = r("nome")
        vCodMecanicoServ = vCodMecEdit
    End If
    If r.State <> 0 Then r.Close
    Set r = Nothing
Else
    cboMecanicoServ.Text = ""
    vCodMecanicoServ = ""
End If

cmdEditarServicosAuto.Enabled = True
cmdAdicionarServicosAuto.Enabled = False
cmdRemoverServicosAuto.Enabled = False
End Sub

'Descricao do servico para impressao/PDF: nas OS de veiculos/equipamentos (OS_Servicos_Auto) acrescenta o primeiro nome
'do mecanico que executou, ex.: Conserto de motor (Gabriel). Demais tabelas: so a descricao.
Private Function DescServicoComMecanico(ByVal sTabela As String) As String
If UCase(sTabela) = "OS_SERVICOS_AUTO" Then
    DescServicoComMecanico = "descricao + ISNULL(' (' + (SELECT LEFT(f.nome, CHARINDEX(' ', f.nome + ' ') - 1) FROM funcionario f WHERE f.codigo = " & sTabela & ".cod_mecanico) + ')', '')"
Else
    DescServicoComMecanico = "descricao"
End If
End Function

Private Sub MostrarGrid_Servicos()
If txtCodOS.Text = "" Then txtCodOS.Text = 0
If txtCodPedido.Text = "" Then txtCodPedido.Text = 0

'If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
'    sSQL = "SELECT 'SERVIÇO' as var_Tipo, * FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
'ElseIf vTipoOS = "Recapadora" Then
'    sSQL = "SELECT 'SERVIÇO' as var_Tipo, *  FROM os_servicos_recapadora WHERE (cod_os = " & txtCodOS.Text & ");"
'ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
'    sSQL = "SELECT 'SERVIÇO' as var_Tipo, * FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
'End If

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    sSQL = "SELECT 'SERVIÇO' as var_Tipo, COD_OS as var_COD, DESCRICAO, PRECO, QUANTIDADE, SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, TOTAL as var_TOTAL, CODIGO AS var_CODITEM, '' as var_CODPROD, cod_mecanico, (SELECT nome FROM funcionario WHERE funcionario.codigo = OS_Servicos_Auto.cod_mecanico) AS var_nomemecanico, cod_servico FROM OS_Servicos_Auto WHERE (COD_OS = " & txtCodOS.Text & ")" & _
          " UNION ALL "
    sSQL = sSQL & "SELECT 'PRODUTO' AS var_Tipo, pedidos_itens.COD_PEDIDO as var_COD, produtos.descricao as var_desc, preco, quantidade, pedidos_itens.SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, pedidos_itens.TOTAL AS var_TOTAL, pedidos_itens.CODIGO AS var_CODITEM, pedidos_itens.COD_PRODUTO as var_CODPROD, NULL as cod_mecanico, NULL as var_nomemecanico, NULL as cod_servico " & _
             "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
             "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
             "WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ") "
ElseIf vTipoOS = "Comunicação Visual" Then
    sSQL = "SELECT 'SERVIÇO' as var_Tipo, COD_OS as var_COD, DESCRICAO, PRECO, QUANTIDADE, SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, TOTAL as var_TOTAL, CODIGO AS var_CODITEM, '' as var_CODPROD, OBS as var_obs FROM OS_Servicos_Comunicacao WHERE (COD_OS = " & txtCodOS.Text & ")" & _
          " UNION ALL "
    sSQL = sSQL & "SELECT 'PRODUTO' AS var_Tipo, pedidos_itens.COD_PEDIDO as var_COD, produtos.descricao as var_desc, preco, quantidade, pedidos_itens.SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, pedidos_itens.TOTAL AS var_TOTAL, pedidos_itens.CODIGO AS var_CODITEM, pedidos_itens.COD_PRODUTO as var_CODPROD, '' as var_obs " & _
             "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
             "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
             "WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ") "
             Debug.Print sSQL
ElseIf vTipoOS = "Recapadora" Then
    sSQL = "SELECT 'SERVIÇO' as var_Tipo, COD_OS as var_COD, DESCRICAO, PRECO, QUANTIDADE, SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, TOTAL as var_TOTAL, TIPO as var_TipoPneu, SERIE as var_serie, FOGO as var_fogo, ARO as var_aro, BANDA as var_banda, DOTE as var_dote, MEDIDA as var_medida, FABRICANTE as var_fabricante, CODIGO AS var_CODITEM, '' as var_CODPROD FROM os_servicos_recapadora WHERE (COD_OS = " & txtCodOS.Text & ")" & _
          " UNION ALL "
    sSQL = sSQL & "SELECT 'PRODUTO' AS var_Tipo, pedidos_itens.COD_PEDIDO as var_COD, produtos.descricao as var_desc, preco, quantidade, pedidos_itens.SUBTOTAL as var_SUBTOTAL, pedidos_itens.DESCONTO as var_DESCONTO, pedidos_itens.TOTAL AS var_TOTAL, '' as var_TipoPneu, '' as var_serie, '' as var_fogo, '' as var_aro, '' as var_banda, '' as var_dote, '' as var_medida, '' as var_fabricante, pedidos_itens.CODIGO AS var_CODITEM , pedidos_itens.COD_PRODUTO as var_CODPROD " & _
             "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
             "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
             "WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ") "
End If

Set r = dbData.OpenRecordset(sSQL)
'Debug.Print sSQL

'If r.RecordCount > 0 Then
'    cmdImpOrcamento2.Enabled = True
'Else
'    cmdImpOrcamento2.Enabled = False
'End If

FormatarGrid_Servicos r

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub FormatarGrid_Servicos(rTabela As ADODB.Recordset)
Dim i As Integer
Dim j As Integer
Dim soma As Currency
Dim QUANT As Integer

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    With Grid_Servicos
       .Clear
       .Cols = 14
       .Rows = 2
       
       .ColWidth(0) = 0
       .ColWidth(1) = 0
       .ColWidth(2) = 1000
       .ColWidth(3) = 3000
       .ColWidth(4) = 1000
       .ColWidth(5) = 600
       .ColWidth(6) = 1100
       .ColWidth(7) = 800
       .ColWidth(8) = 1100
       .ColWidth(9) = 0
       .ColWidth(10) = 0
       .ColWidth(11) = 0
       .ColWidth(12) = 1300
       .ColWidth(13) = 0
       
       For i = 0 To .Cols - 1
          .Col = i
          .Row = 0
          .CellFontBold = True
       Next
       
       .TextMatrix(0, 1) = "COD"
       .TextMatrix(0, 2) = "TIPO"
       .TextMatrix(0, 3) = "SERVIÇOS"
       .TextMatrix(0, 4) = "VALOR"
       .TextMatrix(0, 5) = "QTDE"
       .TextMatrix(0, 6) = "SUBTOTAL"
       .TextMatrix(0, 7) = "DESC."
       .TextMatrix(0, 8) = "TOTAL"
       .TextMatrix(0, 9) = "ITEM"
       .TextMatrix(0, 10) = "PROD"
       .TextMatrix(0, 11) = "MEC"
       .TextMatrix(0, 12) = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO", "TÉCNICO")
       .TextMatrix(0, 13) = "CODSERV"
    
       .Redraw = False
       
       If Not rTabela Is Nothing Then
          Do While Not rTabela.EOF
             .TextMatrix(.Rows - 1, 1) = rTabela("var_COD")
             .TextMatrix(.Rows - 1, 2) = rTabela("VAR_TIPO")
             .TextMatrix(.Rows - 1, 3) = rTabela("descricao")
             .TextMatrix(.Rows - 1, 4) = Format(rTabela("preco"), ocMONEY)
             .TextMatrix(.Rows - 1, 5) = rTabela("quantidade")
             .TextMatrix(.Rows - 1, 6) = Format(rTabela("var_SUBTOTAL"), ocMONEY)
             .TextMatrix(.Rows - 1, 7) = Format(rTabela("var_desconto"), ocMONEY)
             .TextMatrix(.Rows - 1, 8) = Format(rTabela("var_total"), ocMONEY)
             .TextMatrix(.Rows - 1, 9) = rTabela("var_CODITEM")
             .TextMatrix(.Rows - 1, 10) = rTabela("var_CODPROD")
             .TextMatrix(.Rows - 1, 11) = ValidateNull(rTabela("cod_mecanico"))
             .TextMatrix(.Rows - 1, 12) = ValidateNull(rTabela("var_nomemecanico"))
             .TextMatrix(.Rows - 1, 13) = ValidateNull(rTabela("cod_servico"))
             
             rTabela.MoveNext
             .Rows = .Rows + 1
             i = i + 1
          Loop
       End If
    
          'MUDAR COR DE FONTE DA COLUNA
          For i = 1 To .Rows - 1
             .Row = i
             .Col = 6
             .CellForeColor = &HC0&
             .CellFontBold = True
          Next

      'Deixar linha de outra cor
      For i = 1 To .Rows - 1
         For j = 0 To .Cols - 1
            .Col = j
            .Row = i
            
            If .TextMatrix(i, 2) = "PRODUTO" Then
               .CellForeColor = vbRed
               '.CellFontBold = True
            End If
         Next
      Next

       .Rows = .Rows - 1
       .Redraw = True
       
   
    'somando os serviços
    soma = 0
    QUANT = 0
    With Grid_Servicos
       For i = 1 To .Rows - 1
          If .TextMatrix(i, 2) = "SERVIÇO" Then
             soma = soma + CCur(.TextMatrix(i, 8))
             QUANT = QUANT + 1
          End If
       Next
    End With

    txtTotalServicos.Text = Format(soma, "#,##0.00")
    txtQuantServicos.Text = Format(QUANT, "000")
    
    'somando as peças
    soma = 0
    QUANT = 0
    With Grid_Servicos
       For i = 1 To .Rows - 1
          If .TextMatrix(i, 2) = "PRODUTO" Then
             soma = soma + CCur(.TextMatrix(i, 8))
             QUANT = QUANT + 1
          End If
       Next
    End With

    txtTotalPecas.Text = Format(soma, "#,##0.00")
    txtQuantPecas.Text = Format(QUANT, "000")

    'somar totais
    txtSubtotalGeral.Text = Format(SomaGrid(Grid_Servicos, 6), ocMONEY)
    txtDescGeral.Text = Format(SomaGrid(Grid_Servicos, 7), ocMONEY)
    txtTotalGeral.Text = Format(SomaGrid(Grid_Servicos, 8), ocMONEY)
    End With
ElseIf vTipoOS = "Comunicação Visual" Then
    With Grid_Servicos
       .Clear
       .Cols = 11
       .Rows = 2
       
       .ColWidth(0) = 0
       .ColWidth(1) = 0
       .ColWidth(2) = 1000
       .ColWidth(3) = 4000
       .ColWidth(4) = 1000
       .ColWidth(5) = 600
       .ColWidth(6) = 1100
       .ColWidth(7) = 800
       .ColWidth(8) = 1100
       .ColWidth(9) = 0
       .ColWidth(10) = 1000
       
       For i = 0 To .Cols - 1
          .Col = i
          .Row = 0
          .CellFontBold = True
       Next
       
       .TextMatrix(0, 1) = "COD"
       .TextMatrix(0, 2) = "TIPO"
       .TextMatrix(0, 3) = "SERVIÇOS"
       .TextMatrix(0, 4) = "VALOR"
       .TextMatrix(0, 5) = "QTDE"
       .TextMatrix(0, 6) = "SUBTOTAL"
       .TextMatrix(0, 7) = "DESC."
       .TextMatrix(0, 8) = "TOTAL"
       .TextMatrix(0, 9) = "ITEM"
       .TextMatrix(0, 10) = "PROD"
    
       .Redraw = False
       
       '.RowHeight(-1) = .RowHeight(1) * 2
       
       If Not rTabela Is Nothing Then
          Do While Not rTabela.EOF
             .TextMatrix(.Rows - 1, 1) = rTabela("var_COD")
             .TextMatrix(.Rows - 1, 2) = rTabela("VAR_TIPO")
             .TextMatrix(.Rows - 1, 3) = rTabela("descricao") & vbCrLf & rTabela("var_obs")
             .TextMatrix(.Rows - 1, 4) = Format(rTabela("preco"), ocMONEY)
             .TextMatrix(.Rows - 1, 5) = rTabela("quantidade")
             .TextMatrix(.Rows - 1, 6) = Format(rTabela("var_SUBTOTAL"), ocMONEY)
             .TextMatrix(.Rows - 1, 7) = Format(rTabela("var_desconto"), ocMONEY)
             .TextMatrix(.Rows - 1, 8) = Format(rTabela("var_total"), ocMONEY)
             .TextMatrix(.Rows - 1, 9) = rTabela("var_CODITEM")
             .TextMatrix(.Rows - 1, 10) = rTabela("var_CODPROD")
             
             rTabela.MoveNext
             .Rows = .Rows + 1
             i = i + 1
          Loop
       End If
    
          'MUDAR COR DE FONTE DA COLUNA
          For i = 1 To .Rows - 1
             .Row = i
             .Col = 6
             .CellForeColor = &HC0&
             .CellFontBold = True
          Next

      'Deixar linha de outra cor
      For i = 1 To .Rows - 1
         For j = 0 To .Cols - 1
            .Col = j
            .Row = i
            
            If .TextMatrix(i, 2) = "PRODUTO" Then
               .CellForeColor = vbRed
               '.CellFontBold = True
            End If
         Next
      Next

       .Rows = .Rows - 1
       .Redraw = True
       
   
    'somando os serviços
    soma = 0
    QUANT = 0
    With Grid_Servicos
       For i = 1 To .Rows - 1
          If .TextMatrix(i, 2) = "SERVIÇO" Then
             soma = soma + CCur(.TextMatrix(i, 8))
             QUANT = QUANT + 1
          End If
       Next
    End With

    txtTotalServicos.Text = Format(soma, "#,##0.00")
    txtQuantServicos.Text = Format(QUANT, "000")
    
    'somando as peças
    soma = 0
    QUANT = 0
    With Grid_Servicos
       For i = 1 To .Rows - 1
          If .TextMatrix(i, 2) = "PRODUTO" Then
             soma = soma + CCur(.TextMatrix(i, 8))
             QUANT = QUANT + 1
          End If
       Next
    End With

    txtTotalPecas.Text = Format(soma, "#,##0.00")
    txtQuantPecas.Text = Format(QUANT, "000")

    'somar totais
    txtSubtotalGeral.Text = Format(SomaGrid(Grid_Servicos, 6), ocMONEY)
    txtDescGeral.Text = Format(SomaGrid(Grid_Servicos, 7), ocMONEY)
    txtTotalGeral.Text = Format(SomaGrid(Grid_Servicos, 8), ocMONEY)
    End With
ElseIf vTipoOS = "Recapadora" Then
    With Grid_Servicos
       .Clear
       .Cols = 11
       .Rows = 2
       
       .ColWidth(0) = 0
       .ColWidth(1) = 0
       .ColWidth(2) = 800
       .ColWidth(3) = 5500
       .ColWidth(4) = 750
       .ColWidth(5) = 500
       .ColWidth(6) = 850
       .ColWidth(7) = 550
       .ColWidth(8) = 800
       .ColWidth(9) = 0
       .ColWidth(10) = 0
       
       For i = 0 To .Cols - 1
          .Col = i
          .Row = 0
          .CellFontBold = True
       Next
       
       .TextMatrix(0, 1) = "COD"
       .TextMatrix(0, 2) = "TIPO"
       .TextMatrix(0, 3) = "DETALHES"
       .TextMatrix(0, 4) = "VALOR"
       .TextMatrix(0, 5) = "QTDE"
       .TextMatrix(0, 6) = "SUBTOTAL"
       .TextMatrix(0, 7) = "DESC."
       .TextMatrix(0, 8) = "TOTAL"
       .TextMatrix(0, 9) = "ITEM"
       .TextMatrix(0, 10) = "PROD"
    
       .Redraw = False
       
       If Not rTabela Is Nothing Then
          Do While Not rTabela.EOF
             .TextMatrix(.Rows - 1, 1) = rTabela("var_COD")
             .TextMatrix(.Rows - 1, 2) = rTabela("VAR_TIPO")
            If .TextMatrix(.Rows - 1, 2) = "SERVIÇO" Then
             .TextMatrix(.Rows - 1, 3) = rTabela("descricao") & " | " & ValidateNull(rTabela("var_TipoPneu")) & " | " & ValidateNull(rTabela("var_serie")) & " | " & ValidateNull(rTabela("var_fogo")) & " | " & ValidateNull(rTabela("var_aro")) & " | " & ValidateNull(rTabela("var_banda")) & " | " & ValidateNull(rTabela("var_dote")) & " | " & ValidateNull(rTabela("var_medida")) & " | " & ValidateNull(rTabela("var_fabricante"))
            Else
                .TextMatrix(.Rows - 1, 3) = rTabela("descricao")
            End If
            
             .TextMatrix(.Rows - 1, 4) = Format(rTabela("preco"), ocMONEY)
             .TextMatrix(.Rows - 1, 5) = rTabela("quantidade")
             .TextMatrix(.Rows - 1, 6) = Format(rTabela("var_subtotal"), ocMONEY)
             .TextMatrix(.Rows - 1, 7) = Format(rTabela("var_desconto"), ocMONEY)
             .TextMatrix(.Rows - 1, 8) = Format(rTabela("var_total"), ocMONEY)
             .TextMatrix(.Rows - 1, 9) = rTabela("var_CODITEM")
             .TextMatrix(.Rows - 1, 10) = rTabela("var_CODPROD")
             rTabela.MoveNext
             .Rows = .Rows + 1
             i = i + 1
          Loop
       End If
    
          'MUDAR COR DE FONTE DA COLUNA
          For i = 1 To .Rows - 1
             .Row = i
             .Col = 8
             .CellForeColor = &HC0&
             .CellFontBold = True
          Next
       
       .Rows = .Rows - 1
       .Redraw = True

    'somando os serviços

    soma = 0
    QUANT = 0
    With Grid_Servicos
       For i = 1 To .Rows - 1
          If .TextMatrix(i, 2) = "SERVIÇO" Then
             soma = soma + CCur(.TextMatrix(i, 8))
             QUANT = QUANT + 1
          End If
       Next
    End With

    txtTotalServicos.Text = Format(soma, "#,##0.00")
    txtQuantServicos.Text = Format(QUANT, "000")
    
    'somando as peças
    soma = 0
    QUANT = 0
    With Grid_Servicos
       For i = 1 To .Rows - 1
          If .TextMatrix(i, 2) = "PRODUTO" Then
             soma = soma + CCur(.TextMatrix(i, 8))
             QUANT = QUANT + 1
          End If
       Next
    End With

    txtTotalPecas.Text = Format(soma, "#,##0.00")
    txtQuantPecas.Text = Format(QUANT, "000")

    'somar totais
    txtSubtotalGeral.Text = Format(SomaGrid(Grid_Servicos, 6), ocMONEY)
    txtDescGeral.Text = Format(SomaGrid(Grid_Servicos, 7), ocMONEY)
    txtTotalGeral.Text = Format(SomaGrid(Grid_Servicos, 8), ocMONEY)

    End With
End If
End Sub


Private Sub LimparObjetos_Entrada()
txtCodCliente.Text = ""
txtCodFuncionario.Text = ""
mskDataEntrada.Mask = ""
mskDataEntrada.Text = ""
mskHoraEntrada.Mask = ""
mskHoraEntrada.Text = ""
cboCliente.Text = ""
cboFuncionario.Text = ""
cboStatus.Text = ""
txtCodMecanico.Text = ""
cboMecanico.Text = ""
cboTipoOS.Text = ""
txtObs.Text = ""
mskDataSaida.Mask = ""
mskDataSaida.Text = ""
mskHoraSaida.Mask = ""
mskHoraSaida.Text = ""
txtTotalPecasServicos.Text = Format(0, "##,##0.00")
LimparObjetos_Equipamento
LimparGrid_Servicos
vAssinaturaOS = ""
End Sub
Private Sub Mostrar_Entrada(rTabela As ADODB.Recordset)
'Se o parametro passado é Nothing, sai da rotina
If rTabela Is Nothing Then Exit Sub

If Not rTabela.BOF Then
   mskDataEntrada.Text = Format(rTabela("data_entrada"), "dd/mm/yy")
   mskHoraEntrada.Text = Format(rTabela("hora_entrada"), ocHRMN)
   txtCodCliente.Text = ValidateNull(rTabela("cod_cliente"))
   txtCodFuncionario.Text = ValidateNull(rTabela("cod_funcionario"))
   cboStatus.Text = ValidateNull(rTabela("status"))
   txtCodMecanico.Text = ValidateNull(rTabela("COD_RESPONSAVEL"))
   mskDataSaida.Text = Format(rTabela("DATA_TERMINO"), "dd/mm/yy")
   mskHoraSaida.Text = Format(rTabela("DATA_TERMINO"), ocHRMN)
   cboTipoOS.Text = ValidateNull(rTabela("tipo_os"))
   txtObs.Text = ValidateNull(rTabela("OBS"))
   txtCodPedido.Text = ValidateNull(rTabela("cod_Pedido"))
End If

'sSQL = "SELECT cod_cliente, cod_pedido FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
'Set r = dbData.OpenRecordset(sSQL)
'If Not r.BOF Then txtCodCliente.Text = rTabela("cod_cliente")
'If r.State <> 0 Then r.Close
'Set r = Nothing

If txtCodCliente.Text = "" Then Exit Sub

sSQL = "SELECT codigo, nome, celular FROM cliente WHERE (codigo = " & txtCodCliente.Text & ");"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then cboCliente.Text = r("nome") & IIf(Trim(ValidateNull(r("celular"))) = "", "", "     (" & Right$(ValidateNull(r("celular")), 9) & ")")
If r.State <> 0 Then r.Close
Set r = Nothing

End Sub

Private Sub MostrarGrid_PecasServicos()
Dim totalRegistros As Long

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    sSQL = "SELECT 'SERVIÇO' as var_Tipo, COD_OS as var_COD, DESCRICAO, PRECO, QUANTIDADE, SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, TOTAL as var_TOTAL FROM OS_Servicos_Auto WHERE (COD_OS = " & Grid_OS.TextMatrix(Grid_OS.Row, 0) & ")" & _
          " UNION ALL "
    sSQL = sSQL & "SELECT 'PRODUTO' AS var_Tipo, pedidos_itens.COD_PEDIDO as var_COD, produtos.descricao as var_desc, preco, quantidade, pedidos_itens.SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, pedidos_itens.TOTAL AS var_TOTAL " & _
             "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
             "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
             "WHERE (pedidos_itens.cod_pedido = " & Grid_OS.TextMatrix(Grid_OS.Row, 7) & ") "
             'Debug.Print sSQL
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    sSQL = "SELECT 'SERVIÇO' as var_Tipo, COD_OS as var_COD, DESCRICAO, PRECO, QUANTIDADE, SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, TOTAL as var_TOTAL FROM OS_Servicos_Auto WHERE (COD_OS = " & Grid_OS.TextMatrix(Grid_OS.Row, 0) & ")" & _
          " UNION ALL "
    sSQL = sSQL & "SELECT 'PRODUTO' AS var_Tipo, pedidos_itens.COD_PEDIDO as var_COD, produtos.descricao as var_desc, preco, quantidade, pedidos_itens.SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, pedidos_itens.TOTAL AS var_TOTAL " & _
             "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
             "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
             "WHERE (pedidos_itens.cod_pedido = " & Grid_OS.TextMatrix(Grid_OS.Row, 6) & ") "
             'Debug.Print sSQL
ElseIf vTipoOS = "Comunicação Visual" Then
    sSQL = "SELECT 'SERVIÇO' as var_Tipo, COD_OS as var_COD, DESCRICAO, PRECO, QUANTIDADE, SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, TOTAL as var_TOTAL FROM OS_Servicos_Comunicacao WHERE (COD_OS = " & Grid_OS.TextMatrix(Grid_OS.Row, 0) & ")" & _
          " UNION ALL "
    sSQL = sSQL & "SELECT 'PRODUTO' AS var_Tipo, pedidos_itens.COD_PEDIDO as var_COD, produtos.descricao as var_desc, preco, quantidade, pedidos_itens.SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, pedidos_itens.TOTAL AS var_TOTAL " & _
             "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
             "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
             "WHERE (pedidos_itens.cod_pedido = " & Grid_OS.TextMatrix(Grid_OS.Row, 5) & ") "
ElseIf vTipoOS = "Recapadora" Then
    sSQL = "SELECT 'SERVIÇO' as var_Tipo, COD_OS as var_COD, DESCRICAO, PRECO, QUANTIDADE, SUBTOTAL as var_SUBTOTAL, DESCONTO as var_DESCONTO, TOTAL as var_TOTAL, DOTE as varTipo, MEDIDA as varMedida, FABRICANTE as varAro, BANDA as varBanda FROM os_servicos_recapadora WHERE (COD_OS = " & Grid_OS.TextMatrix(Grid_OS.Row, 0) & ")" & _
          " UNION ALL "
    sSQL = sSQL & "SELECT 'PRODUTO' AS var_Tipo, pedidos_itens.COD_PEDIDO as var_COD, produtos.descricao as var_desc, preco, quantidade, pedidos_itens.SUBTOTAL as var_SUBTOTAL, pedidos_itens.DESCONTO as var_DESCONTO, pedidos_itens.TOTAL AS var_TOTAL, '' as varTipo, '' as varMedida, '' as varAro, '' as varBanda " & _
             "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
             "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
             "WHERE (pedidos_itens.cod_pedido = " & Grid_OS.TextMatrix(Grid_OS.Row, 7) & ") "
End If
      
Set r = dbData.OpenRecordset(sSQL, totalRegistros)
FormatarGrid_PecasServicos r

'cmdEditarOS.Enabled = True

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub
Private Sub MostrarGrid_OS_Situacao()
Dim totalRegistros As Long
Dim SITUACAO As String
Dim var_STATUS As String
Dim INDICE As String
Dim varTIPO_OS As String
Dim vStatusFinanceiro As String

INDICE = "os.COD_OS DESC "

If optFinanceiroFechado.Value = True Then
    vStatusFinanceiro = "and os.status_os = 1"
ElseIf optFinanceiroAberto.Value = True Then
    vStatusFinanceiro = "and os.status_os = 0"
End If

SITUACAO = ""
var_STATUS = ""

If optTodos.Value = True Then
    varTIPO_OS = " (os.tipo_os <> 'TODOS') "
ElseIf optServico.Value = True Then
    varTIPO_OS = " (os.tipo_os = 'CONSERTO') "
ElseIf optOrcamento.Value = True Then
    varTIPO_OS = " (os.tipo_os = 'ORÇAMENTO') "
ElseIf optGarantia.Value = True Then
    varTIPO_OS = " (os.tipo_os = 'GARANTIA') "
End If

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
   sSQL = "SELECT DISTINCT OS.COD_OS, cliente.Nome, OS.COD_PEDIDO, OS.TIPO_OS, OS_Equipamento_Auto.FABRICANTE, OS_Equipamento_Auto.ANO, OS_Equipamento_Auto.MODELO, OS_Equipamento_Auto.PLACA, os.DATA_ENTRADA, os.HORA_ENTRADA, os.STATUS AS var_status, CASE status_os WHEN 1 THEN 'FECHADO' WHEN 0 THEN 'ABERTO' END AS var_status_Financeiro,  os.STATUS_OS, os.STATUS, os.SUBTOTAL, os.TOTAL, os.TIPO_PAGAMENTO, os.PAGAMENTO, os.ValorDescReal " & _
      "FROM cliente INNER JOIN OS ON cliente.CODIGO = OS.COD_CLIENTE INNER JOIN OS_Equipamento_Auto ON OS.COD_OS = OS_Equipamento_Auto.COD_OS " & _
      "WHERE " & varTIPO_OS & " " & SITUACAO & " " & var_STATUS & vStatusFinanceiro & _
      "ORDER BY " & INDICE
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
   sSQL = "SELECT DISTINCT OS.COD_OS, cliente.Nome, OS.COD_PEDIDO, OS.TIPO_OS, OS_Equipamento.FABRICANTE, OS_Equipamento.EQUIPAMENTO, OS_Equipamento.MODELO, os.DATA_ENTRADA, os.HORA_ENTRADA, os.STATUS AS var_status, CASE status_os WHEN 1 THEN 'FECHADO' WHEN 0 THEN 'ABERTO' END AS var_status_Financeiro, os.STATUS_OS, os.STATUS, os.SUBTOTAL, os.TOTAL, os.TIPO_PAGAMENTO, os.PAGAMENTO, os.ValorDescReal " & _
      "FROM cliente INNER JOIN OS ON cliente.CODIGO = OS.COD_CLIENTE INNER JOIN OS_Equipamento ON OS.COD_OS = OS_Equipamento.COD_OS " & _
      "WHERE " & varTIPO_OS & " " & SITUACAO & " " & var_STATUS & vStatusFinanceiro & _
      "ORDER BY " & INDICE
ElseIf vTipoOS = "Comunicação Visual" Then
   'sSQL = "SELECT DISTINCT OS.COD_OS, cliente.Nome, OS.COD_PEDIDO, OS_Equipamento.FABRICANTE, OS_Equipamento.EQUIPAMENTO, OS_Equipamento.MODELO, os.DATA_ENTRADA, os.HORA_ENTRADA, os.STATUS AS var_status, CASE status_os WHEN 1 THEN 'FECHADO' WHEN 0 THEN 'ABERTO' END AS var_status_Financeiro, os.STATUS_OS, os.STATUS, os.SUBTOTAL, os.TOTAL, os.TIPO_PAGAMENTO, os.PAGAMENTO, os.ValorDescReal " & _
      "FROM cliente INNER JOIN OS ON cliente.CODIGO = OS.COD_CLIENTE INNER JOIN OS_Equipamento ON OS.COD_OS = OS_Equipamento.COD_OS WHERE " & varTIPO_OS & " " & SITUACAO & " " & var_STATUS & vStatusFinanceiro & _
      "ORDER BY " & INDICE
    'sSQL = "SELECT DISTINCT OS.COD_OS, cliente.Nome, OS.COD_PEDIDO, OS.DATA_ENTRADA, OS.HORA_ENTRADA, OS.STATUS AS var_status, CASE status_os WHEN 1 THEN 'FECHADO' WHEN 0 THEN 'ABERTO' END AS var_status_Financeiro, OS.STATUS_OS, OS.STATUS, OS.SUBTOTAL, OS.TOTAL, OS.TIPO_PAGAMENTO, OS.PAGAMENTO, OS.ValorDescReal " & _
        "FROM cliente INNER JOIN OS ON cliente.CODIGO = OS.COD_CLIENTE WHERE (OS.TIPO_OS <> 'TODOS') AND (OS.STATUS_OS = 0) " & _
        "ORDER BY " & INDICE
        
   sSQL = "SELECT DISTINCT OS.COD_OS, cliente.Nome, OS.COD_PEDIDO, OS.TIPO_OS, os.DATA_ENTRADA, os.HORA_ENTRADA, os.STATUS AS var_status, CASE status_os WHEN 1 THEN 'FECHADO' WHEN 0 THEN 'ABERTO' END AS var_status_Financeiro, os.STATUS_OS, os.STATUS, os.SUBTOTAL, os.TOTAL, os.TIPO_PAGAMENTO, os.PAGAMENTO, os.ValorDescReal " & _
      "FROM cliente INNER JOIN OS ON cliente.CODIGO = OS.COD_CLIENTE " & _
      "WHERE " & varTIPO_OS & " " & SITUACAO & " " & var_STATUS & vStatusFinanceiro & _
      "ORDER BY " & INDICE

'SELECT DISTINCT OS.COD_OS, cliente.Nome, OS.COD_PEDIDO, OS.DATA_ENTRADA, OS.HORA_ENTRADA, OS.STATUS AS var_status, CASE status_os WHEN 1 THEN 'FECHADO' WHEN 0 THEN 'ABERTO' END AS var_status_Financeiro, OS.STATUS_OS, OS.STATUS, OS.SUBTOTAL, OS.TOTAL, OS.TIPO_PAGAMENTO, OS.PAGAMENTO, OS.ValorDescReal
'FROM cliente INNER JOIN OS ON cliente.CODIGO = OS.COD_CLIENTE
      'Debug.Print sSQL
Else
    FormatarGrid_OS_Situacao Nothing
    lblQuantOS.Caption = 0
    Exit Sub
End If

Set r = dbData.OpenRecordset(sSQL, totalRegistros)

FormatarGrid_OS_Situacao r

lblQuantOS.Caption = totalRegistros

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub MostrarTipoOS()
cboTipoOS.Clear
cboTipoOS.AddItem "CONSERTO"
cboTipoOS.AddItem "GARANTIA"
cboTipoOS.AddItem "ORÇAMENTO"
cboTipoOS.AddItem "CONFECÇÃO"
End Sub

Private Sub Somar_Totais()
Dim Servicos As Currency
Dim Pecas As Currency
Dim Total As Currency

If txtTotalServicos.Text <> "" Then Servicos = txtTotalServicos.Text Else Servicos = 0
If txtTotalPecas.Text <> "" Then Pecas = txtTotalPecas.Text Else Pecas = 0
Total = Servicos + Pecas

'txtSubTotal.Text = Format(Total, ocMONEY)
txtTotalPecasServicos.Text = Format(Total, ocMONEY)

If txtQuantServicos.Text <> "" Then Servicos = txtQuantServicos.Text Else Servicos = 0
If txtQuantPecas.Text <> "" Then Pecas = txtQuantPecas.Text Else Pecas = 0
Total = Servicos + Pecas

txtQuantGeral.Text = Format(Total, "000")
End Sub




Private Sub cboAcessorios_GotFocus()
cboAcessorios.Clear

sSQL = "SELECT DISTINCT acessorio, codigo FROM OS_acessorios ORDER BY acessorio;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboAcessorios.AddItem r("acessorio")
   cboAcessorios.ItemData(cboAcessorios.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

moCombo.AttachTo cboAcessorios
End Sub


Private Sub cboAcessorios_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboAcessorios_LostFocus()
On Error GoTo TrataErro

If cboAcessorios.Text = "" Then txtCodAcessorio.Text = "": Exit Sub
If cboAcessorios.ListIndex = -1 Then txtCodAcessorio.Text = "": Exit Sub
txtCodAcessorio = cboAcessorios.ItemData(cboAcessorios.ListIndex)
Exit Sub

TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub


Private Sub CboCliente_GotFocus()
Dim varNomeAntes As String
Dim varCodAntes As String

varNomeAntes = cboCliente.Text
varCodAntes = txtCodCliente.Text

cboCliente.Clear

sSQL = "SELECT DISTINCT nome, codigo FROM cliente ORDER BY nome;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboCliente.AddItem r("nome")
   cboCliente.ItemData(cboCliente.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

cboCliente.Text = varNomeAntes
txtCodCliente.Text = varCodAntes

cboCliente.SelStart = 0
cboCliente.SelLength = Len(cboCliente)

moCombo.AttachTo cboCliente
End Sub

Private Sub CboCliente_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cmdPlaca_Click()
If vTipoOS <> "Automóveis" And vTipoOS <> "Motocicletas" And vTipoOS <> "Recapadora" Then
   MsgBox "Consulta por Placa disponível apenas para veículos!", vbInformation, "Aviso do Sistema"
   Exit Sub
End If

With frmBuscarPlaca
   .Show vbModal
   If .sPlacaSel <> "" Then
      txtCodCliente.Text = .lCodClienteSel
      cboCliente.Text = .sNomeClienteSel & IIf(Trim(.sCelularClienteSel) = "", "", "     (" & Right$(.sCelularClienteSel, 9) & ")")
      cboModelo.Text = .sModeloSel
      txtAno.Text = .sAnoSel
      txtPlaca.Text = .sPlacaSel
      txtKM.Text = .sKmSel
      cboCor.Text = .sCorSel
      txtChassi.Text = .sChassiSel
   End If
   Unload frmBuscarPlaca
End With
End Sub

Private Sub CboCliente_LostFocus()
On Error GoTo TrataErro

'avanca o foco so se saiu pela tecla Tab; se clicou com o mouse em outro campo, respeita o clique
If SaiuPorTab() Then
    If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
        If cboFabricante.Enabled And cboFabricante.Visible Then cboFabricante.SetFocus
    ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
        If cboTanque.Enabled And cboTanque.Visible Then cboTanque.SetFocus
    End If
End If

If cboCliente.Text = "" Then txtCodCliente.Text = "": Exit Sub

If cmdAlterar.Enabled = False Then
   If cboCliente.ListIndex = -1 Then
      'txtCodCliente.Text = ""
      'Exit Sub
   End If
End If

txtCodCliente = cboCliente.ItemData(cboCliente.ListIndex)



Exit Sub

TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub







Private Sub cboCor_GotFocus()
'Limpa a lista atual
cboCor.Clear

sSQL = "SELECT DISTINCT cor FROM OS_Equipamento_Auto ORDER BY cor;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboCor.AddItem ValidateNull(r("cor"))
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

moCombo.AttachTo cboCor
End Sub


Private Sub cboCor_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboCor_LostFocus()
If Not SaiuPorTab() Then Exit Sub
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    If cboTanque.Enabled And cboTanque.Visible Then cboTanque.SetFocus
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    'cboTanque.SetFocus
End If
End Sub

Private Sub cboFabricante_GotFocus()
Dim varNomeAntes As String
varNomeAntes = cboFabricante.Text
   
cboFabricante.Clear

If vTipoOS = "Automóveis" Then
    sSQL = "SELECT DISTINCT fabricante FROM OS_Fabricantes_Carro ORDER BY fabricante;"
ElseIf vTipoOS = "Motocicletas" Then
    sSQL = "SELECT DISTINCT fabricante FROM OS_Fabricante_Moto ORDER BY fabricante;"
ElseIf vTipoOS = "Recapadora" Then
    sSQL = "SELECT DISTINCT fabricante FROM OS_Fabricante_Caminhao ORDER BY fabricante;"
ElseIf vTipoOS = "Informática" Then
    sSQL = "SELECT DISTINCT fabricante FROM OS_Equipamento ORDER BY fabricante;"
ElseIf vTipoOS = "Comunicação Visual" Then
    sSQL = "SELECT DISTINCT fabricante FROM OS_Equipamento ORDER BY fabricante;"
ElseIf vTipoOS = "Celular" Then
    sSQL = "SELECT DISTINCT fabricante FROM OS_Equipamento ORDER BY fabricante;"
ElseIf vTipoOS = "Climatização" Then
    sSQL = "SELECT DISTINCT fabricante FROM OS_Equipamento ORDER BY fabricante;"
End If
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboFabricante.AddItem ValidateNull(r("fabricante"))
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

   cboFabricante.Text = varNomeAntes
   
SelectControl cboFabricante
moCombo.AttachTo cboFabricante
End Sub




Private Sub cboFabricante_LostFocus()
cboFabricante.Text = TirarEspaco(cboFabricante.Text)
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
vSlotForma = 1
cboFormaPgtoEntrada.AddItem "1 - DINHEIRO"
cboFormaPgtoEntrada.AddItem "3 - CARTÃO - DÉBITO"
cboFormaPgtoEntrada.AddItem "4 - CARTÃO - CRÉDITO"
cboFormaPgtoEntrada.AddItem "5 - CHEQUE"
cboFormaPgtoEntrada.AddItem "6 - BOLETO"
cboFormaPgtoEntrada.AddItem "7 - TRANSFERÊNCIA"
cboFormaPgtoEntrada.AddItem "8 - DEPOSITO"
cboFormaPgtoEntrada.AddItem "10 - PIX"
AtualizarFormaRapida
End Sub

Private Sub cboModelo_GotFocus()
Dim varNomeAntes As String
varNomeAntes = cboModelo.Text
   
cboModelo.Clear

If vTipoOS = "Automóveis" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Modelo_Carro ORDER BY MODELO;"
ElseIf vTipoOS = "Motocicletas" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Modelo_Moto ORDER BY MODELO;"
ElseIf vTipoOS = "Recapadora" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Modelo_Caminhao ORDER BY MODELO;"
ElseIf vTipoOS = "Informática" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Equipamento ORDER BY MODELO;"
ElseIf vTipoOS = "Climatização" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Equipamento ORDER BY MODELO;"
ElseIf vTipoOS = "Comunicação Visual" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Equipamento ORDER BY MODELO;"
ElseIf vTipoOS = "Celular" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Equipamento ORDER BY MODELO;"

End If
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboModelo.AddItem ValidateNull(r("MODELO"))
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

   cboModelo.Text = varNomeAntes

SelectControl cboModelo
moCombo.AttachTo cboModelo
End Sub

Private Sub cboModelo_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub






Private Sub cboFuncionario_GotFocus()
Dim varNomeAntes As String
Dim varCodAntes As String

varNomeAntes = cboFuncionario.Text
varCodAntes = txtCodFuncionario.Text

cboFuncionario.Clear

sSQL = "SELECT DISTINCT nome, codigo FROM funcionario WHERE (cargo <> 'mecânico') ORDER BY nome;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboFuncionario.AddItem r("nome")
   cboFuncionario.ItemData(cboFuncionario.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

txtCodFuncionario.Text = varCodAntes
cboFuncionario.Text = varNomeAntes

cboFuncionario.SelStart = 0
cboFuncionario.SelLength = Len(cboFuncionario)
   
   moCombo.AttachTo cboFuncionario
End Sub

Private Sub cboFuncionario_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboFuncionario_LostFocus()
   On Error GoTo TrataErro
   
   If cboFuncionario.Text = "" Then txtCodFuncionario.Text = "": Exit Sub
   
   If cmdAlterar.Enabled = False Then
      If cboFuncionario.ListIndex = -1 Then
         'txtCodFuncionario.Text = ""
         'Exit Sub
      End If
   End If
   
   txtCodFuncionario = cboFuncionario.ItemData(cboFuncionario.ListIndex)
   Exit Sub
   
TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub



Private Sub cboMecanico_GotFocus()
Dim varNomeAntes As String
Dim varCodAntes As String

varNomeAntes = cboMecanico.Text
varCodAntes = txtCodMecanico.Text

cboMecanico.Clear

sSQL = "SELECT DISTINCT nome, codigo FROM funcionario order by nome;"
'WHERE (cargo IN ('tecnico', 'aux. tecnico')) ORDER BY nome;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboMecanico.AddItem r("nome")
   cboMecanico.ItemData(cboMecanico.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

cboMecanico.Text = varNomeAntes
txtCodMecanico.Text = varCodAntes

moCombo.AttachTo cboMecanico
End Sub

Private Sub cboMecanico_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboMecanico_LostFocus()
   On Error GoTo TrataErro
   
   If cboMecanico.Text = "" Then txtCodMecanico.Text = "": Exit Sub
   
   If cmdAlterar.Enabled = False Then
      If cboMecanico.ListIndex = -1 Then
         'txtCodMecanico.Text = ""
         'Exit Sub
      End If
   End If
   
   txtCodMecanico = cboMecanico.ItemData(cboMecanico.ListIndex)
   GravarStatusMecanicoNaHora
   Exit Sub
   
TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub

Private Sub cboMecanicoServ_GotFocus()
Dim varNomeAntes As String
Dim varCodAntes As String

varNomeAntes = cboMecanicoServ.Text
varCodAntes = vCodMecanicoServ

cboMecanicoServ.Clear

sSQL = "SELECT DISTINCT nome, codigo FROM funcionario order by nome;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboMecanicoServ.AddItem r("nome")
   cboMecanicoServ.ItemData(cboMecanicoServ.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

cboMecanicoServ.Text = varNomeAntes
vCodMecanicoServ = varCodAntes

moCombo.AttachTo cboMecanicoServ
End Sub

Private Sub cboMecanicoServ_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboMecanicoServ_LostFocus()
   On Error GoTo TrataErro
   
   If cboMecanicoServ.Text = "" Then vCodMecanicoServ = "": Exit Sub
   
   vCodMecanicoServ = cboMecanicoServ.ItemData(cboMecanicoServ.ListIndex)
   Exit Sub
   
TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub

Private Sub cboFabricante_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboModelo_LostFocus()
cboModelo.Text = TirarEspaco(cboModelo.Text)
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    'txtPareceCliente.SetFocus
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    If SaiuPorTab() Then
        If txtPareceCliente.Enabled And txtPareceCliente.Visible Then txtPareceCliente.SetFocus
    End If
End If
End Sub

'True = a tecla Tab esta apertada (o LostFocus veio da navegacao por Tab, nao de um clique do mouse em outro campo)
Private Function SaiuPorTab() As Boolean
SaiuPorTab = (GetAsyncKeyStateOS(9) < 0)
End Function

Private Sub cboPecas_Change()
If vTipoConsPecas <> 1 Then
    If Len(cboPecas.Text) > 3 Then
        sSQL = "SELECT DISTINCT descricao, codigo FROM produtos WHERE (descricao LIKE '" & cboPecas & "%')  ORDER BY descricao;"
        Set r = dbData.OpenRecordset(sSQL)
        
        Do While Not r.EOF
           cboPecas.AddItem ValidateNull(r("descricao"))
            cboPecas.ItemData(cboPecas.NewIndex) = r("codigo")
           r.MoveNext
        Loop
    End If
End If
End Sub

Private Sub cboPrazo_Change()
Calcular_Prazo
End Sub

Private Sub cboPrazo_Click()
   Calcular_Prazo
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
ElseIf cboQuantForma.Text = "2 - FORMAS" Then
    txtEntrada.Enabled = True
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Enabled = True
    lblFormaParcelas.Enabled = True
    lblValorParc.Enabled = True
    txtValorRest.Enabled = True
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
ElseIf cboQuantForma.Text = "2 - COM ENTRADA" Then
    txtEntrada.Enabled = True
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Enabled = True
    lblFormaParcelas.Enabled = True
    lblValorParc.Enabled = True
    txtValorRest.Enabled = True
End If
'3a forma: so existe com "3 - FORMAS"
If cboQuantForma.Text <> "3 - FORMAS" Then txtValorTerceira.Text = Format(0, ocMONEY)
txtValorTerceira.Enabled = (cboQuantForma.Text = "3 - FORMAS")
cboformaPgtoTerceira.Enabled = (cboQuantForma.Text = "3 - FORMAS")
End Sub


Private Sub cboQuantParc_LostFocus()
   Calcular_Parcelas
   Calcular_Prazo
End Sub

Private Sub cboQuantParc_Validate(Cancel As Boolean)
If cboQuantParc.Text = "" Then cboQuantParc = "1"
End Sub


Private Sub cboServicosAuto_GotFocus()
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    cboServicosAuto.Clear
    sSQL = "SELECT * FROM os_Servicos ORDER BY servico;"
    Set r = dbData.OpenRecordset(sSQL)
    
    Do While Not r.EOF
        
       cboServicosAuto.AddItem r("servico")
       cboServicosAuto.ItemData(cboServicosAuto.NewIndex) = r("codigo")
       r.MoveNext
    Loop
    If r.State <> 0 Then r.Close
    Set r = Nothing
ElseIf vTipoOS = "Comunicação Visual" Then
    cboServicosAuto.Clear
    sSQL = "SELECT * FROM os_Servicos ORDER BY servico;"
    Set r = dbData.OpenRecordset(sSQL)
    
    Do While Not r.EOF
        
       cboServicosAuto.AddItem r("servico")
       cboServicosAuto.ItemData(cboServicosAuto.NewIndex) = r("codigo")
       r.MoveNext
    Loop
    If r.State <> 0 Then r.Close
    Set r = Nothing
ElseIf vTipoOS = "Recapadora" Then
    sSQL = "SELECT * FROM os_Servicos WHERE (TIPO = '" & cboTipo.Text & "') ORDER BY servico;"
    Set r = dbData.OpenRecordset(sSQL)
    
    Do While Not r.EOF
       cboServicosAuto.AddItem r("servico") & " | " & r("TIPO") & " | " & r("MEDIDA") & " | " & r("ARO") & " | " & r("BANDA")
       cboServicosAuto.ItemData(cboServicosAuto.NewIndex) = r("codigo")
       r.MoveNext
    Loop
    'desativei daqui pra frente=============
    'Dim itemAtual As String
    'itemAtual = cboServicosAuto.Text
    'cboServicosAuto.Clear
    'cboServicosAuto.AddItem "RECAPAGEM"
    'cboServicosAuto.AddItem "CONSERTO"
    'cboServicosAuto.AddItem "ENCHIMENTO"
    'cboServicosAuto.AddItem "TELA DE AÇO"
    'cboServicosAuto.AddItem "ENGALOCHAMENTO"
    'cboServicosAuto.AddItem "DUPLAGEM"
    'cboServicosAuto.Text = itemAtual
    moCombo.AttachTo cboServicosAuto
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    cboServicosAuto.Clear
    sSQL = "SELECT * FROM os_Servicos ORDER BY servico;"
    Set r = dbData.OpenRecordset(sSQL)
    
    Do While Not r.EOF
        
       cboServicosAuto.AddItem r("servico")
       cboServicosAuto.ItemData(cboServicosAuto.NewIndex) = r("codigo")
       r.MoveNext
    Loop
    If r.State <> 0 Then r.Close
    Set r = Nothing
ElseIf vTipoOS = "Comunicação Visual" Then
    cboServicosAuto.Clear
    sSQL = "SELECT * FROM os_Servicos ORDER BY servico;"
    Set r = dbData.OpenRecordset(sSQL)
    
    Do While Not r.EOF
        
       cboServicosAuto.AddItem r("servico")
       cboServicosAuto.ItemData(cboServicosAuto.NewIndex) = r("codigo")
       r.MoveNext
    Loop
    If r.State <> 0 Then r.Close
    Set r = Nothing
End If

moCombo.AttachTo cboServicosAuto
End Sub


Private Sub cboServicosAuto_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboServicosAuto_LostFocus()
On Error GoTo TrataErro

If cboServicosAuto.Text = "" Then txtCodServicoAuto.Text = "": Exit Sub
txtCodServicoAuto = cboServicosAuto.ItemData(cboServicosAuto.ListIndex)
Exit Sub
   
TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub

Private Sub cboSituacao_GotFocus()
cboSituacao.Clear

sSQL = "SELECT DISTINCT situacao, codigo FROM OS_situacao ORDER BY situacao;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboSituacao.AddItem r("situacao")
   cboSituacao.ItemData(cboSituacao.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

moCombo.AttachTo cboSituacao
End Sub


Private Sub cboSituacao_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboSituacao_LostFocus()
On Error GoTo TrataErro

If cboSituacao.Text = "" Then txtCodSituacao.Text = "": Exit Sub
If cboSituacao.ListIndex = -1 Then txtCodSituacao.Text = "": Exit Sub
txtCodSituacao = cboSituacao.ItemData(cboSituacao.ListIndex)
Exit Sub

TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub


Private Sub cboStatus_Change()
If cboStatus.Text = "À COMEÇAR" Then
   'cmdImprimirEntrada.Enabled = False
   lblArray(1).Enabled = False
   cboMecanico.Enabled = False
   cmdFinalizarAP.Visible = False
   cmdFinalizarAV.Visible = False
   frmServicos.Enabled = True
   stProdSer.Visible = False
   frmParecerCliente.Visible = True
   frmAcessorios.Visible = True
   frmSituacao.Visible = True
   frmGridServicos.Visible = False
   frmTotaisGeral.Visible = False
   frmTotaisProdServ.Visible = False
   cmdImpEntrada2.Enabled = False
   cmdImpOrcamento2.Enabled = False
   cmdImpPedido2.Enabled = False
ElseIf cboStatus.Text = "EM EXECUÇÃO" Or cboStatus.Text = "AGUARDANDO" Then
   'cmdImprimirEntrada.Enabled = True
   lblArray(1).Enabled = True
   cboMecanico.Enabled = True
   cmdFinalizarAP.Visible = False
   cmdFinalizarAV.Visible = False
   frmServicos.Enabled = True
   stProdSer.Visible = True
   frmParecerCliente.Visible = False
   frmAcessorios.Visible = False
   frmSituacao.Visible = False
   frmGridServicos.Visible = True
   frmTotaisGeral.Visible = True
   frmTotaisProdServ.Visible = True
   cmdImpEntrada2.Enabled = True
   cmdImpOrcamento2.Enabled = True
   cmdImpPedido2.Enabled = True
ElseIf cboStatus.Text = "TERMINADO" Then
   'dbData.Execute "UPDATE OS SET DATA_TERMINO = '" & Format(Date, ocDATA) & "', DATA_TERMINO = '" & Format(Now, ocHORA) & "' WHERE (cod_os = " & txtCodOS.Text & ");"
   lblArray(1).Enabled = True
   cboMecanico.Enabled = True
   frmServicos.Enabled = False
   stProdSer.Visible = True
   frmParecerCliente.Visible = False
   frmAcessorios.Visible = False
   frmSituacao.Visible = False
   frmGridServicos.Visible = True
   frmTotaisGeral.Visible = True
   frmTotaisProdServ.Visible = True
   cmdImpEntrada2.Enabled = True
   cmdImpOrcamento2.Enabled = True
   cmdImpPedido2.Enabled = True
End If
End Sub

Private Sub cboStatus_Click()
   cboStatus_Change
End Sub

Private Sub cboStatus_GotFocus()
   Dim itemAtual As String
   itemAtual = cboStatus.Text
   cboStatus.Clear
   cboStatus.AddItem "À COMEÇAR"
   cboStatus.AddItem "EM EXECUÇÃO"
   cboStatus.AddItem "AGUARDANDO"
   cboStatus.AddItem "TERMINADO"
   cboStatus.Text = itemAtual
   moCombo.AttachTo cboStatus
End Sub

Private Sub cboStatus_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboStatus_LostFocus()
cboStatus_Change
GravarStatusMecanicoNaHora
If cboStatus.Text = "TERMINADO" Then
    If frmPrincipal.Enabled = True And cboMecanico.Enabled = True Then
        'cboMecanico.SetFocus
    End If
End If
End Sub

Private Sub cboTanque_GotFocus()
Dim varNomeAntes As String

varNomeAntes = cboTanque.Text

cboTanque.Clear

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    cboTanque.AddItem "VAZIO"
    cboTanque.AddItem "CHEIO"
    cboTanque.AddItem "1/4"
    cboTanque.AddItem "3/4"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    sSQL = "SELECT DISTINCT EQUIPAMENTO FROM OS_Equipamento ORDER BY EQUIPAMENTO;"
    Set r = dbData.OpenRecordset(sSQL)

    Do While Not r.EOF
       cboTanque.AddItem ValidateNull(r("EQUIPAMENTO"))
       r.MoveNext
    Loop
    
    If r.State <> 0 Then r.Close
    Set r = Nothing
ElseIf vTipoOS = "Comunicação Visual" Then
    sSQL = "SELECT DISTINCT EQUIPAMENTO FROM OS_Equipamento ORDER BY EQUIPAMENTO;"
    Set r = dbData.OpenRecordset(sSQL)

    Do While Not r.EOF
       cboTanque.AddItem ValidateNull(r("EQUIPAMENTO"))
       r.MoveNext
    Loop
    
    If r.State <> 0 Then r.Close
    Set r = Nothing
End If

cboTanque.Text = varNomeAntes
SelectControl cboTanque
moCombo.AttachTo cboTanque
End Sub


Private Sub cboTanque_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboTanque_LostFocus()
cboTanque.Text = TirarEspaco(cboTanque.Text)
If Not SaiuPorTab() Then Exit Sub    'so avanca o foco se saiu pelo Tab (clique do mouse em outro campo nao e puxado de volta)
'so passa o foco se o destino puder recebe-lo (ao cancelar a OS os campos ficam desabilitados e SetFocus daria erro 5)
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    If txtPareceCliente.Enabled And txtPareceCliente.Visible Then txtPareceCliente.SetFocus
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    If cboFabricante.Enabled And cboFabricante.Visible Then cboFabricante.SetFocus
End If
End Sub

Public Function TirarEspaco(ByVal Value As String) As String
Dim bRepete As Boolean
Value = Replace$(Value, "'", vbNullString)
Do
  Value = Replace$(Value, "  ", " ")
  bRepete = InStr(1, Value, "  ", vbTextCompare)
  Value = Trim(Value)
Loop Until Not bRepete

TirarEspaco = Value
End Function

Private Sub cboMarca_GotFocus()
cboMarca.Clear

sSQL = "SELECT DISTINCT FABRICANTE FROM OS_Servicos_Recapadora ORDER BY FABRICANTE;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboMarca.AddItem ValidateNull(r("FABRICANTE"))
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

moCombo.AttachTo cboMarca
End Sub


Private Sub cboMarca_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboTipo_GotFocus()
Dim itemAtual As String
itemAtual = cboTipo.Text
cboTipo.Clear
cboTipo.AddItem "AGRICOLA"
cboTipo.AddItem "CARGA"
cboTipo.AddItem "CAMINHONETE"
cboTipo.Text = itemAtual
moCombo.AttachTo cboTipo
End Sub


Private Sub cboTipo_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboTipoOS_GotFocus()
Dim varNomeAntes As String

varNomeAntes = cboTipoOS.Text

MostrarTipoOS

cboTipoOS.Text = varNomeAntes

moCombo.AttachTo cboTipoOS
End Sub

Private Sub cboTipoOS_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub



Private Sub cboTipoPgto_Change()
If cboTipoPgto.Text = "À VISTA" Then
    txtEntrada.Enabled = False
    cboPrazo.Enabled = False
    txtValorRest.Enabled = False
    cboQuantParc.Enabled = False
    txtValorParc.Enabled = False
    mskInicio.Enabled = False
    mskTermino.Enabled = False
    lblQuantParc.Enabled = False
    lblValorParc.Enabled = False
    'Label6.Enabled = False 'saber
    'Label7.Enabled = False
    lblInicio.Enabled = False
    Label17.Enabled = False
    cboFormaPgtoEntrada.Enabled = False
    'BuscarClienteConsumidor
    cboFormaPgto.Text = "1 - DINHEIRO"
    cboFormaPgtoEntrada.Text = "1 - DINHEIRO"
ElseIf cboTipoPgto.Text = "À PRAZO" Then
    txtEntrada.Enabled = True
    cboPrazo.Enabled = True
    txtValorRest.Enabled = True
    cboQuantParc.Enabled = True
    txtValorParc.Enabled = True
    mskInicio.Enabled = True
    mskTermino.Enabled = True
    lblQuantParc.Enabled = True
    lblValorParc.Enabled = True
    'Label6.Enabled = True  'saber
    'Label7.Enabled = True  'saber
    lblInicio.Enabled = True
    Label17.Enabled = True
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Text = "1 - PROMISSÓRIA"
    cboFormaPgtoEntrada.Text = "1 - DINHEIRO"
    
ElseIf cboTipoPgto.Text = "ORÇAMENTO" Then
    txtEntrada.Enabled = False
    cboPrazo.Enabled = False
    txtValorRest.Enabled = False
    cboQuantParc.Enabled = False
    txtValorParc.Enabled = False
    mskInicio.Enabled = False
    mskTermino.Enabled = False
    lblQuantParc.Enabled = False
    lblValorParc.Enabled = False
    'Label6.Enabled = False 'saber
    'Label7.Enabled = False 'saber
    lblInicio.Enabled = False
    Label17.Enabled = False
    'BuscarClienteConsumidor
    cboFormaPgtoEntrada.Enabled = True
    cboFormaPgto.Text = "1 - DINHEIRO"
    cboFormaPgtoEntrada.Text = "1 - DINHEIRO"
End If
vOutros1 = False: vOutros2 = False: vOutros3 = False
AtualizarFormaRapida
End Sub


Private Sub ccmdIncluirAcessório_Click()
If cboAcessorios.Text = "" Or txtCodOS.Text = "" Then Exit Sub

'CHECAR SE A OS ESTÁ FECHADA
'Verificar_OS_Fechada
'If OS_FECHADA = True Then Exit Sub

'ADICIONAR NA TABELA OS SERVIÇOS
AutoNumeracao_Acessorio
dbData.Execute "INSERT INTO OS_acessorios (codigo, acessorio) VALUES(" & xAcess & ", '" & cboAcessorios.Text & "')"

cboAcessorios.Text = ""
txtCodAcessorio.Text = ""
cboAcessorios.SetFocus
End Sub

Private Sub ccmdIncluirSituacao_Click()
If cboSituacao.Text = "" Or txtCodOS.Text = "" Then Exit Sub

'CHECAR SE A OS ESTÁ FECHADA
'Verificar_OS_Fechada
'If OS_FECHADA = True Then Exit Sub

'ADICIONAR NA TABELA OS SERVIÇOS
AutoNumeracao_Situacao
dbData.Execute "INSERT INTO OS_Situacao (codigo, SITUACAO) VALUES(" & xAcess & ", '" & cboSituacao.Text & "')"

cboSituacao.Text = ""
txtCodSituacao.Text = ""
cboSituacao.SetFocus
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

mskDataSaida = Format(varData, "dd/mm/yy")   'Exibe a data no campo
End Sub

Private Sub Verificar_OS_FechadaePaga()
sSQL = "SELECT cod_os, status_os FROM os WHERE (cod_os = " & txtCodOS.Text & ") AND (status_os = 0);"
Set r = dbData.OpenRecordset(sSQL)

OS_FINANCEIROABERTO = (r.RecordCount <> 0)

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub Verificar_OS_Fechada()
sSQL = "SELECT cod_os, status_os FROM os WHERE (cod_os = " & txtCodOS.Text & ") AND (status_os = 1);"
Set r = dbData.OpenRecordset(sSQL)

OS_FECHADA = False

If r.RecordCount <> 0 Then
   ShowMsg "ESTA O.S. JÁ ESTÁ FECHADA!", vbExclamation
   OS_FECHADA = True
End If

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub Verificar_Caixa()
sSQL = "SELECT * " & _
       "FROM caixa_dia " & _
       "WHERE (caixa = '" & StatusBar1.Panels(2).Text & "') and caixa_dia.status = 0;"
Set r = dbData.OpenRecordset(sSQL)

If r.BOF Then
    'MsgBox "O caixa ainda não foi aberto", vbInformation, "Aviso do Sistema"
    varCodCaixa = CInt(0)
    StatusBar1.Panels(3).Text = Format(varCodCaixa, "0000")
    CAIXA_FECHADO = True
    vDataAberturaCaixa = 0
    vCaixaReaberto = False
    lblDataAberturaCaixa.Caption = ""
    
Else
    vDataAberturaCaixa = Int(CDate(r("DATA_ABERTURA")))
    vCaixaReaberto = CaixaMarcadoReaberto(r)
    varCodCaixa = CInt(r("codcaixa"))
    StatusBar1.Panels(3).Text = Format(varCodCaixa, "0000")
    lblDataAberturaCaixa.Caption = CDate(r("DATA_ABERTURA"))
    CAIXA_FECHADO = False

    'caixa de um dia anterior ainda aberto (depois das 6h): avisa uma vez; o bloqueio e ao finalizar a OS
    If CaixaAntigoVencido() And Not vAvisoCaixaAntigoMostrado Then
        vAvisoCaixaAntigoMostrado = True
        MsgBox "ATENÇÃO: CAIXA ANTIGO ABERTO (" & Format(vDataAberturaCaixa, "dd/mm/yy") & ")" & vbCrLf & vbCrLf & _
               "Identificamos que o caixa do dia anterior não foi fechado." & vbCrLf & _
               "O que fazer? Feche o caixa antigo antes de iniciar as vendas de hoje.", vbExclamation, "Aviso do Sistema"
    End If

    'relogio do computador errado: avisa uma vez (o bloqueio e ao finalizar a OS)
    If Not vAvisoRelogioMostrado Then
        vAvisoRelogioMostrado = True
        RelogioConfere
    End If
End If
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
'(turnos que viram a madrugada nao tem alerta nem bloqueio). Caixa reaberto pelo Fluxo_Caixa
'(troca/devolucao de venda de outro dia) nao conta como antigo.
Private Function CaixaAntigoVencido() As Boolean
CaixaAntigoVencido = False
If vDataAberturaCaixa = 0 Then Exit Function
If vCaixaReaberto Then Exit Function
If Now >= DateAdd("h", 24 + HORA_LIMITE_CAIXA_ANTIGO, vDataAberturaCaixa) Then CaixaAntigoVencido = True
End Function


Private Sub Verificar_Limite()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   Dim Limite As Currency
   Dim LimiteAtual As Currency
   Dim Parcelas_Abertas As Currency
   
   Passou_Limite = False
   
   'ver o limite do cliente
   If txtCodCliente.Text = "" Then Exit Sub
   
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
   
   If Limite <= Parcelas_Abertas Then
      ShowMsg "O cliente passou do limite de crédito dele!", vbInformation
      Passou_Limite = True
   Else
      Passou_Limite = False
   End If
   
End Sub


Private Sub Mostrar_Desconto()
If vTipoDesc = "1" Then
    txtDesc.Text = Format(0, ocPESO)
ElseIf vTipoDesc = "2" Then
    If cboTipoPgto.Text = "À VISTA" Then
        txtDesc.Text = Format(vValorDescFixoAV, ocPESO)
    ElseIf cboTipoPgto.Text = "À PRAZO" Then
        txtDesc.Text = Format(vValorDescFixoAP, ocPESO)
    ElseIf cboTipoPgto.Text = "ORÇAMENTO" Then
        txtDesc.Text = Format(vValorDescFixoAV, ocPESO)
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
            txtDesc.Text = Format(vValorDescGradualAV1, ocPESO)
        ElseIf vEtapa = 2 Then
            txtDesc.Text = Format(vValorDescGradualAV2, ocPESO)
        ElseIf vEtapa = 3 Then
            txtDesc.Text = Format(vValorDescGradualAV3, ocPESO)
        End If
    ElseIf cboTipoPgto.Text = "À PRAZO" Then
        If vEtapa = 1 Then
            txtDesc.Text = Format(vValorDescGradualAP1, ocPESO)
        ElseIf vEtapa = 2 Then
            txtDesc.Text = Format(vValorDescGradualAP2, ocPESO)
        ElseIf vEtapa = 3 Then
            txtDesc.Text = Format(vValorDescGradualAP3, ocPESO)
        End If
    ElseIf cboTipoPgto.Text = "ORÇAMENTO" Then
        If vEtapa = 1 Then
            txtDesc.Text = Format(vValorDescGradualAV1, ocPESO)
        ElseIf vEtapa = 2 Then
            txtDesc.Text = Format(vValorDescGradualAV2, ocPESO)
        ElseIf vEtapa = 3 Then
            txtDesc.Text = Format(vValorDescGradualAV3, ocPESO)
        End If
    End If
End If
End Sub


Private Sub cmdAdicionarAcessorios_Click()
If txtCodAcessorio.Text = "" Or txtCodOS.Text = "" Then Exit Sub

'CHECAR SE A OS ESTÁ FECHADA
Verificar_OS_Fechada
If OS_FECHADA = True Then Exit Sub

'ADICIONAR NA TABELA OS SERVIÇOS
AutoNumeracao_Acessorio_Auto
dbData.Execute "INSERT INTO OS_acessorios_Auto (codigo, cod_os, cod_acessorio, acessorio) VALUES(" & xAcess & ", " & txtCodOS.Text & ", " & txtCodAcessorio.Text & ", '" & cboAcessorios.Text & "')"

MostrarGrid_Acessorios

txtCodAcessorio.Text = ""
cboAcessorios.Text = ""
cboAcessorios.SetFocus
End Sub

Private Sub cmdAdicionarPecas_Click()
   Dim QUANT As Integer
   Dim Valor As Currency
   Dim Total As Currency
   Dim sSQL As String
   Dim dQuantAntesPeca As Double
   Dim lAutoNumPeca As Long
   
   If txtCodPeca.Text = "" Or txtCodOS.Text = "" Or txtCodPedido.Text = "" Then Exit Sub
   If txtQuantPeca.Text = "" Then txtQuantPeca.Text = 1
   If txtSubtotalPecas.Text = "" Then Exit Sub
   If txtValorPeca.Text = "" Or txtValorPeca.Text = "0,00" Then Exit Sub
   
   'CHECAR SE A OS ESTÁ FECHADA
   Verificar_OS_Fechada
   If OS_FECHADA = True Then Exit Sub

   'status/mecanico gravados antes do item (e OS A COMECAR passa para EM EXECUCAO)
   If Not ConfirmarStatusParaItens() Then Exit Sub
   
   'VERIFICAR O STATUS
   'If cboStatus.Text = "À COMEÇAR" Then
   '   ShowMsg "Não é possivel adicionar peças em uma OS com Status = À COMEÇAR!", vbExclamation
   '   Exit Sub
   'End If
   
   'Verifica_Quantidade do Estoque
   Verifica_QuantEstoque
   If VERIFICAR_QUANTIDADE = True Then
      LimparObjetos_Pecas
      Exit Sub
   End If
   
   'calcular o total das peças no grid
   If txtQuantPeca.Text = "" Then txtQuantPeca.Text = 1
   
   'If txtQuantPeca.Text <> "" Or txtValorPeca.Text <> "" Then
   '   QUANT = txtQuantPeca.Text
   '   Valor = txtValorPeca.Text
   '   Total = Valor * QUANT
   'End If
   
   'adicionar na tabela PEDIDOS_ITENS
   AutoNumeracao_Peca
   AutoNumeracao_PecaItem

   sSQL = "INSERT INTO pedidos_itens (" & _
      "codigo, " & _
      "item, " & _
      "cod_pedido, " & _
      "cod_produto, " & _
      "preco, " & _
      "Custo, " & _
      "quantidade, " & _
      "SUBTOTAL, " & _
      "DESCONTO, " & _
      "TOTAL, " & _
      "data, " & _
      "tipo_venda) " & _
      "VALUES (" & _
      xPeca & ", " & _
      xPecaItem & ", " & _
      "" & txtCodPedido.Text & ", " & _
      "" & txtCodPeca.Text & ", " & _
      "" & Replace(CCur(txtValorPeca.Text), ",", ".") & ", " & Replace(CCur(txtCustoPeca.Text), ",", ".") & ", " & _
      "" & Replace(CDbl(txtQuantPeca.Text), ",", ".") & ", " & _
      "" & Replace(CCur(txtSubtotalPecas.Text), ",", ".") & ", " & _
      "" & Replace(CCur(txtDescPecas.Text), ",", ".") & ", " & _
      "" & Replace(CCur(txtTotalPeca.Text), ",", ".") & ", " & _
      "CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), " & _
      "'OFICINA')"

   dbData.Execute sSQL

   'Loga a baixa em Produtos_Quant na hora (nao depende da OS fechar/pagar
   'depois) - FORMA='OFICINA', excluida da fonte VENDA no historico pra nao
   'contar duas vezes quando essa OS for fechada com pagamento
   dQuantAntesPeca = Val(SQLExecutaRetorno("SELECT quant_estoque FROM produtos WHERE codigo = " & txtCodPeca.Text, "quant_estoque", "0"))
   dbData.Execute "UPDATE produtos SET quant_estoque = quant_estoque - " & Replace(CDbl(txtQuantPeca.Text), ",", ".") & " WHERE (codigo = " & txtCodPeca.Text & ");"
   lAutoNumPeca = Val(SQLExecutaRetorno("SELECT ISNULL(MAX(codigo), 0) AS cod_itens FROM produtos_quant", "cod_itens", "0")) + 1
   dbData.Execute "INSERT INTO Produtos_Quant (Codigo, COD_PRODUTO, Data, COD_ENTRADA, FORMA, QUANT, TIPO, HORA, COD_USUARIO, ESTOQUE) VALUES (" & _
      lAutoNumPeca & ", " & txtCodPeca.Text & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), 0, 'OFICINA', " & Replace(CDbl(txtQuantPeca.Text), ",", ".") & ", 'REMOÇÃO', '" & Format(Now, ocHRMN) & "', " & vCodFunc & ", " & Replace(CStr(dQuantAntesPeca), ",", ".") & ");"
   
MostrarGrid_Servicos

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Recapadora" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Comunicação Visual" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
End If

LimparObjetos_Pecas
If cboPecas.Visible And cboPecas.Enabled Then cboPecas.SetFocus
Somar_Totais
End Sub






Private Sub Verifica_QuantEstoque()
Dim oCfg As ConfigItem
Dim bEstNeg As Boolean

If txtCodPeca.Text = "" Then Exit Sub
If txtQuantPeca.Text = "" Then txtQuantPeca.Text = 1

Set oCfg = sysConfig("ESTOQUE_NEGATIVO")
bEstNeg = CBool(oCfg.Value)
Set oCfg = Nothing

If bEstNeg = False Then
   sSQL = "SELECT codigo, quant_estoque FROM produtos WHERE (codigo = " & txtCodPeca.Text & ");"
   Set r = dbData.OpenRecordset(sSQL)
   
   VERIFICAR_QUANTIDADE = False
   
   If Not r.BOF Then
      If r("quant_estoque") < CDbl(txtQuantPeca.Text) And r("quant_estoque") <> 0 Then
         ShowMsg "ESSA QUANTIDADE É INVÁLIDA!" & vbCrLf & "SEU ESTOQUE ATUAL É DE " & r("quant_estoque") & " PRODUTO(S)", vbExclamation
         LimparObjetos_Pecas
         VERIFICAR_QUANTIDADE = True
         
      ElseIf r("quant_estoque") = 0 Then
         ShowMsg "ESSA QUANTIDADE É INVÁLIDA!" & vbCrLf & "SEU ESTOQUE ATUAL É DE 0 PRODUTO(S)", vbExclamation
         LimparObjetos_Pecas
         VERIFICAR_QUANTIDADE = True
         
      End If
   End If
Else
   Exit Sub
End If
End Sub

Private Sub VerificarOleoVencido(ByVal bPorKM As Boolean)
    Dim rProd As ADODB.Recordset
    Dim rUlt As ADODB.Recordset
    Dim rDup As ADODB.Recordset
    Dim sSQLProd As String
    Dim sSQLUlt As String
    Dim sSQLDup As String
    Dim sLista As String
    Dim colCodigosVencidos As Collection
    Dim colQuantidadesVencidos As Collection
    Dim lCodProd As Long
    Dim dUltimaData As Date
    Dim dDataProxima As Date
    Dim lUltimoKm As Long
    Dim lKmProxima As Long
    Dim dUltimaQuant As Double
    Dim bVencido As Boolean
    Dim sPlacaEsc As String
    Dim j As Integer

    If Trim(txtPlaca.Text) = "" Then Exit Sub
    If txtCodOS.Text = "" Or txtCodPedido.Text = "" Then Exit Sub

    If bPorKM Then
        If Trim(txtKM.Text) = "" Or Not IsNumeric(txtKM.Text) Then Exit Sub
    Else
        If Not IsDate(mskDataEntrada.Text) Then Exit Sub
    End If

    sPlacaEsc = Replace(Trim(txtPlaca.Text), "'", "''")

    sSQLProd = "SELECT DISTINCT produtos.codigo AS cod_produto, produtos.descricao, " & _
        "OS_ControleOleo.LIMITE_KM, OS_ControleOleo.LIMITE_PRAZO " & _
        "FROM OS " & _
        "INNER JOIN OS_Equipamento_Auto ON OS_Equipamento_Auto.COD_OS = OS.COD_OS " & _
        "INNER JOIN pedidos_itens ON pedidos_itens.COD_PEDIDO = OS.COD_PEDIDO " & _
        "INNER JOIN produtos ON produtos.CODIGO = pedidos_itens.COD_PRODUTO " & _
        "INNER JOIN OS_ControleOleo ON OS_ControleOleo.COD_PRODUTO = produtos.CODIGO " & _
        "WHERE (OS_Equipamento_Auto.placa = '" & sPlacaEsc & "') AND (OS.COD_OS <> " & txtCodOS.Text & ")"

    RsOpen rProd, sSQLProd

    sLista = ""
    Set colCodigosVencidos = New Collection
    Set colQuantidadesVencidos = New Collection

    Do While Not rProd.EOF
        lCodProd = rProd("cod_produto")

        sSQLDup = "SELECT TOP 1 codigo FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (cod_produto = " & lCodProd & ")"
        RsOpen rDup, sSQLDup

        If rDup.EOF Then
            sSQLUlt = "SELECT TOP 1 OS.DATA_ENTRADA, OS_Equipamento_Auto.km, pedidos_itens.quantidade " & _
                "FROM OS " & _
                "INNER JOIN OS_Equipamento_Auto ON OS_Equipamento_Auto.COD_OS = OS.COD_OS " & _
                "INNER JOIN pedidos_itens ON pedidos_itens.COD_PEDIDO = OS.COD_PEDIDO " & _
                "WHERE (OS_Equipamento_Auto.placa = '" & sPlacaEsc & "') AND (pedidos_itens.COD_PRODUTO = " & lCodProd & ") AND (OS.COD_OS <> " & txtCodOS.Text & ") " & _
                "ORDER BY OS.DATA_ENTRADA DESC"
            RsOpen rUlt, sSQLUlt

            If Not rUlt.EOF Then
                bVencido = False
                dUltimaQuant = Val(ValidateNull(rUlt("quantidade")))

                If bPorKM Then
                    If Val(ValidateNull(rProd("LIMITE_KM"))) > 0 Then
                        lUltimoKm = Val(ValidateNull(rUlt("km")))
                        lKmProxima = lUltimoKm + Val(rProd("LIMITE_KM"))
                        If lKmProxima <= Val(txtKM.Text) Then bVencido = True
                    End If
                Else
                    If Val(ValidateNull(rProd("LIMITE_PRAZO"))) > 0 Then
                        dUltimaData = rUlt("DATA_ENTRADA")
                        dDataProxima = DateAdd("m", Val(rProd("LIMITE_PRAZO")), dUltimaData)
                        If dDataProxima <= CDate(mskDataEntrada.Text) Then bVencido = True
                    End If
                End If

                If bVencido Then
                    sLista = sLista & "- " & rProd("descricao") & vbCrLf
                    colCodigosVencidos.Add lCodProd
                    colQuantidadesVencidos.Add dUltimaQuant
                End If
            End If
            If rUlt.State <> 0 Then rUlt.Close
        End If
        If rDup.State <> 0 Then rDup.Close

        rProd.MoveNext
    Loop
    If rProd.State <> 0 Then rProd.Close

    If sLista <> "" Then
        If MsgBox("Os produtos abaixo já passaram do prazo de troca de óleo:" & vbCrLf & vbCrLf & sLista & vbCrLf & "Deseja adicionar à OS?", vbYesNo + vbQuestion, "Alerta de Troca de Óleo") = vbYes Then
            For j = 1 To colCodigosVencidos.Count
                AdicionarPecaAutomatico colCodigosVencidos(j), colQuantidadesVencidos(j)
            Next j
        End If
    End If
End Sub

Private Sub AdicionarPecaAutomatico(ByVal lCodProduto As Long, ByVal dQuantidade As Double)
    txtCodPeca.Text = lCodProduto
    MostrarValorVenda
    If dQuantidade > 0 Then txtQuantPeca.Text = dQuantidade
    txtDescPecas.Text = Format(0, ocMONEY)
    CalcularValorPeca
    cmdAdicionarPecas_Click
End Sub

Private Sub Menu_Consulta_ProdutosLimites_Click()
frmOleoVencidos.Show 1
End Sub

Private Sub Menu_NFSe_Recebidas_Click()
If Not NFSe_TemADN() Then
   MsgBox "Falta atualizar o banco de dados (script 180 - CreateTable_NFSeADN.sql) para baixar as NFS-e do Ambiente de Dados Nacional.", vbExclamation, "NFS-e"
   Exit Sub
End If
frmNFSe_ADN.Show vbModal
End Sub

Private Sub txtPlaca_LostFocus()
    VerificarOleoVencido False
End Sub

Private Sub txtKM_LostFocus()
    VerificarOleoVencido True
End Sub

Private Sub cmdAdicionarServicosAuto_Click()

If txtCodServicoAuto.Text = "" Or txtCodOS.Text = "" Then Exit Sub
If txtQuantServicoAuto.Text = "" Then txtQuantServicoAuto.Text = 1
If mskValorServicoAuto.Text = "" Or mskValorServicoAuto.Text = "0,00" Then Exit Sub
If vCodMecanicoServ = "" Then MsgBox "Selecione o mecânico que executou o serviço!", vbExclamation, "Aviso do Sistema": Exit Sub

'CHECAR SE A OS ESTÁ FECHADA
Verificar_OS_Fechada
If OS_FECHADA = True Then Exit Sub

'status/mecanico gravados antes do item (e OS A COMECAR passa para EM EXECUCAO)
If Not ConfirmarStatusParaItens() Then Exit Sub

'ADICIONAR NA TABELA OS SERVIÇOS
AutoNumeracao_Servico

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    dbData.Execute "INSERT INTO OS_Servicos_Auto (codigo, cod_os, descricao, preco, quantidade, subtotal, desconto, total, data, cod_mecanico, cod_servico) VALUES (" & _
       xServ & ", " & txtCodOS.Text & ", '" & vServico & "', " & Replace(CCur(mskValorServicoAuto.Text), ",", ".") & ", " & _
       txtQuantServicoAuto.Text & ", " & Replace(CCur(txtSubTotalServicoAuto.Text), ",", ".") & ", " & Replace(CCur(txtDescServicoAuto.Text), ",", ".") & ", " & Replace(CCur(txtTotalServicoAuto.Text), ",", ".") & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), " & vCodMecanicoServ & ", " & txtCodServicoAuto.Text & ")"
ElseIf vTipoOS = "Recapadora" Then
    dbData.Execute "INSERT INTO os_servicos_recapadora (codigo, cod_os, descricao, preco, quantidade, subtotal, desconto, total, data, DOTE, TIPO, SERIE, FOGO, FABRICANTE, MEDIDA, ARO, BANDA) VALUES (" & _
       xServ & ", " & txtCodOS.Text & ", '" & vServico & "', " & Replace(CCur(mskValorServicoAuto.Text), ",", ".") & ", " & _
       txtQuantServicoAuto.Text & ", " & Replace(CCur(txtSubTotalServicoAuto.Text), ",", ".") & ", " & Replace(CCur(txtDescServicoAuto.Text), ",", ".") & ", " & Replace(CCur(txtTotalServicoAuto.Text), ",", ".") & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), '" & txtDote.Text & "', '" & cboTipo.Text & "', '" & txtSerie.Text & "', '" & txtFogo.Text & "', '" & cboMarca.Text & "', '" & vMedida & "', '" & vAro & "', '" & vBanda & "')"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "INSERT INTO OS_Servicos_Auto (codigo, cod_os, descricao, preco, quantidade, subtotal, desconto, total, data, cod_mecanico, cod_servico) VALUES (" & _
       xServ & ", " & txtCodOS.Text & ", '" & vServico & "', " & Replace(CCur(mskValorServicoAuto.Text), ",", ".") & ", " & _
       txtQuantServicoAuto.Text & ", " & Replace(CCur(txtSubTotalServicoAuto.Text), ",", ".") & ", " & Replace(CCur(txtDescServicoAuto.Text), ",", ".") & ", " & Replace(CCur(txtTotalServicoAuto.Text), ",", ".") & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), " & vCodMecanicoServ & ", " & txtCodServicoAuto.Text & ")"
ElseIf vTipoOS = "Comunicação Visual" Then
    dbData.Execute "INSERT INTO OS_Servicos_Comunicacao (codigo, cod_os, descricao, preco, quantidade, subtotal, desconto, total, data, obs) VALUES (" & _
       xServ & ", " & txtCodOS.Text & ", '" & vServico & "', " & Replace(CCur(mskValorServicoAuto.Text), ",", ".") & ", " & _
       txtQuantServicoAuto.Text & ", " & Replace(CCur(txtSubTotalServicoAuto.Text), ",", ".") & ", " & Replace(CCur(txtDescServicoAuto.Text), ",", ".") & ", " & Replace(CCur(txtTotalServicoAuto.Text), ",", ".") & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), '" & txtObsServ.Text & "')"
End If

MostrarGrid_Servicos

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Recapadora" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Comunicação Visual" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"

End If

LimparObjetos_ServicosAuto
If cboTipo.Visible = True Then cboTipo.SetFocus Else cboServicosAuto.SetFocus
Somar_Totais
End Sub

Private Sub cmdEditarServicosAuto_Click()
If vCodItemServicoEditando = "" Or txtCodOS.Text = "" Then Exit Sub
If txtQuantServicoAuto.Text = "" Then txtQuantServicoAuto.Text = 1
If mskValorServicoAuto.Text = "" Or mskValorServicoAuto.Text = "0,00" Then Exit Sub
If vCodMecanicoServ = "" Then MsgBox "Selecione o mecânico que executou o serviço!", vbExclamation, "Aviso do Sistema": Exit Sub

'CHECAR SE A OS ESTÁ FECHADA
Verificar_OS_Fechada
If OS_FECHADA = True Then Exit Sub

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "UPDATE OS_Servicos_Auto SET descricao = '" & vServico & "', preco = " & Replace(CCur(mskValorServicoAuto.Text), ",", ".") & ", quantidade = " & txtQuantServicoAuto.Text & ", subtotal = " & Replace(CCur(txtSubTotalServicoAuto.Text), ",", ".") & ", desconto = " & Replace(CCur(txtDescServicoAuto.Text), ",", ".") & ", total = " & Replace(CCur(txtTotalServicoAuto.Text), ",", ".") & ", cod_mecanico = " & vCodMecanicoServ & ", cod_servico = " & txtCodServicoAuto.Text & " WHERE (codigo = " & vCodItemServicoEditando & ") AND (cod_os = " & txtCodOS.Text & ");"
End If

MostrarGrid_Servicos

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Recapadora" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Comunicação Visual" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"

End If

vCodItemServicoEditando = ""
LimparObjetos_ServicosAuto
If cboTipo.Visible = True Then cboTipo.SetFocus Else cboServicosAuto.SetFocus
Somar_Totais

cmdEditarServicosAuto.Enabled = False
cmdAdicionarServicosAuto.Enabled = True
cmdRemoverServicosAuto.Enabled = True
End Sub
Private Sub cmdAdicionarSituacao_Click()
If txtCodSituacao.Text = "" Or txtCodOS.Text = "" Then Exit Sub

'CHECAR SE A OS ESTÁ FECHADA
Verificar_OS_Fechada
If OS_FECHADA = True Then Exit Sub

'ADICIONAR NA TABELA OS SERVIÇOS
AutoNumeracao_Situacao_Auto
dbData.Execute "INSERT INTO OS_Situacao_Auto (codigo, cod_os, COD_SITUACAO, SITUACAO) VALUES(" & xAcess & ", " & txtCodOS.Text & ", " & txtCodSituacao.Text & ", '" & cboSituacao.Text & "')"

MostrarGrid_Situacao

txtCodSituacao.Text = ""
cboSituacao.Text = ""
cboSituacao.SetFocus
End Sub

Private Sub cmdAlterar_Click()

If cboStatus.Text = "TERMINADO" Then
    'ver a quantidade de peças e serviços da ordem de serviços
    If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
        vTabelaServicos = "OS_Servicos_Auto"
    ElseIf vTipoOS = "Recapadora" Then
        vTabelaServicos = "OS_Servicos_recapadora"
    ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
        vTabelaServicos = "OS_Servicos_Auto"
    ElseIf vTipoOS = "Comunicação Visual" Then
        vTabelaServicos = "OS_Servicos_Comunicacao"
    End If

   sSQL = "SELECT cod_os FROM " & vTabelaServicos & " WHERE (cod_os = " & txtCodOS & ")"
   Set r_Itens = dbData.OpenRecordset(sSQL)
   
   If r_Itens.EOF Then
        MsgBox "Não é permitido finalizar uma ordem de serviços somente com produtos!", vbExclamation, "Aviso do Sistema"
        Exit Sub
   End If
End If

If txtCodOS.Text = "" Then
   ShowMsg "OS VAZIA! Selecione uma OS na guia FILTRO!", vbInformation
   Exit Sub
End If

If txtCodCliente.Text = "" Then
   ShowMsg "Este cliente não encontra-se cadastrado!", vbInformation
   cboCliente.SetFocus
   Exit Sub
End If

If txtCodFuncionario.Text = "" Then
   ShowMsg "Este funcionário não encontra-se cadastrado!", vbInformation
   cboFuncionario.SetFocus
   Exit Sub
End If

If cboStatus.Text = "EM EXECUÇÃO" Or cboStatus.Text = "AGUARDANDO" Or cboStatus.Text = "TERMINADO" Then
   If cboMecanico.Text = "" Then
      ShowMsg "Indique o nome do do responsavel técnico pelo equipamento!", vbInformation
      cboMecanico.SetFocus
      Exit Sub
   End If
    cmdImpEntrada2.Enabled = True
    cmdImpOrcamento2.Enabled = True
    cmdImpPedido2.Enabled = True
End If
 
'Faz a atualização de forma direta e verifica se houve algum erro
If Not Atualizar_Dados_OS Then
   ShowMsg "Não foi possível atualizar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
   Exit Sub
End If

'editar tabela pedidos
dbData.Execute "UPDATE pedidos SET cod_cliente = " & txtCodCliente.Text & " WHERE (cod_pedido = " & txtCodPedido.Text & ");"

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    dbData.Execute "UPDATE OS_Equipamento_Auto SET fabricante = '" & cboFabricante.Text & "', modelo = '" & cboModelo.Text & "', placa = '" & txtPlaca.Text & "', ano = '" & txtAno.Text & "', km = '" & txtKM.Text & "', CHASSI = '" & txtChassi.Text & "', COR = '" & cboCor.Text & "', TANQUE = '" & cboTanque.Text & "', PARECER_CLIENTE = '" & txtPareceCliente.Text & "' WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Recapadora" Then
    dbData.Execute "UPDATE OS_Equipamento_Auto SET fabricante = '" & cboFabricante.Text & "', modelo = '" & cboModelo.Text & "', placa = '" & txtPlaca.Text & "', ano = '" & txtAno.Text & "', km = '" & txtKM.Text & "', CHASSI = '" & txtChassi.Text & "', COR = '" & cboCor.Text & "', TANQUE = '" & cboTanque.Text & "', PARECER_CLIENTE = '" & txtPareceCliente.Text & "' WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "UPDATE OS_Equipamento SET fabricante = '" & cboFabricante.Text & "', modelo = '" & cboModelo.Text & "', equipamento = '" & cboTanque.Text & "', PARECER_CLIENTE = '" & txtPareceCliente.Text & "' WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Comunicação Visual" Then
    'dbData.Execute "UPDATE OS_Equipamento SET fabricante = '" & cboFabricante.Text & "', modelo = '" & cboModelo.Text & "', equipamento = '" & cboTanque.Text & "', PARECER_CLIENTE = '" & txtPareceCliente.Text & "' WHERE (cod_os = " & txtCodOS.Text & ");"
Else

End If

'a OS gravada passa a ser a nova referencia para detectar alteracao pendente
GuardarAssinaturaOS

If cboTipoOS.Text = "CONSERTO" Or cboTipoOS.Text = "MONTAGEM" Or cboTipoOS.Text = "ASSISTENCIA" Or cboTipoOS.Text = "AUTOMAÇÃO" Or cboTipoOS.Text = "CONSULTORIA" Or cboTipoOS.Text = "CONFECÇÃO" Then
   'CHECAR SE A OS ESTÁ FECHADA & PAGA
   Verificar_OS_FechadaePaga
   
   If OS_FINANCEIROABERTO = True Then
      If cboStatus.Text = "TERMINADO" Then
         SSTab1.Tab = 2
         cmdFinalizarAV.Visible = True
         cmdFinalizarAP.Visible = True
         cmdFinalizarAV.Enabled = True
         cmdFinalizarAP.Enabled = True
      End If
   Else
      cmdFinalizarAV.Visible = False
      cmdFinalizarAP.Visible = False
   End If

ElseIf cboTipoOS.Text = "GARANTIA" And cboStatus.Text = "TERMINADO" Then
   'ATUALIZAR A TABELA OS
   dbData.Execute "UPDATE os SET status_os = 1 WHERE (cod_os = " & txtCodOS.Text & ");"

   'ATUALIZANDO A TABELA PEDIDOS
   dbData.Execute "UPDATE pedidos SET tipo_desc = null, valor_desc = null, tipo_acrescimo = null, valor_acrescimo = null, subtotal = null, total = null, tipo_pagamento = null, pagamento = null, entrada = null, tipo_pedido = 'OFICINA', maquina = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "', status_pedido = 1, validade = null WHERE (cod_pedido = " & txtCodPedido.Text & ");"

ElseIf cboTipoOS.Text = "ORÇAMENTO" And cboStatus.Text = "TERMINADO" Then
   'ATUALIZAR A TABELA OS
   dbData.Execute "UPDATE os SET status_os = 0 WHERE (cod_os = " & txtCodOS.Text & ");"

   'ATUALIZANDO A TABELA PEDIDOS
   dbData.Execute "UPDATE pedidos SET tipo_desc = 'P', valor_desc = 0, tipo_acrescimo = 'P', valor_acrescimo = 0, subtotal = " & Replace(CCur(txtTotalPecasServicos.Text), ",", ".") & ", total = " & Replace(CCur(txtTotalPecasServicos.Text), ",", ".") & ", tipo_pagamento = 'À Vista', pagamento = 'AVULSO', entrada = 0, tipo_pedido = 'OFICINA', maquina = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "', HORA_COMPRA = '" & Format(Now, ocHORA) & "', status_pedido = 1 WHERE (cod_pedido = " & txtCodPedido.Text & ");"
    ', validade = CONVERT(DATETIME, '" & Format(lblValidade.Caption, ocDATA) & "', 103)  'desativei essa parte por causa do campo nao encontrado
   'menu_Impressao_Orcamento_Click
End If

''MostrarGrid_OS
ShowMsg "ALTERAÇÃO DOS DADOS" & vbCr & "Confirmada com sucesso!!", vbExclamation

If cboStatus.Text <> "TERMINADO" Then
    MostrarGrid_OS_Situacao
    If cboStatus.Text <> "EM EXECUÇÃO" Then
        LimparObjetos_Entrada
        LimparObjetos_Servicos
        LimparObjetos_Pecas
        txtCodOS.Text = ""
        txtCodPedido.Text = ""
        Form_Load
    Else
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
            frmParecerCliente.Visible = False
            frmAcessorios.Visible = False
            frmSituacao.Visible = False
            'frmServicos.Visible = True
            frmGridServicos.Visible = True
            frmTotaisGeral.Visible = True
            frmTotaisProdServ.Visible = True
            stProdSer.Visible = True
        ElseIf vTipoOS = "Recapadora" Then
            frmParecerCliente.Visible = False
            frmAcessorios.Visible = False
            frmSituacao.Visible = False
            'frmServicos.Visible = True
            frmGridServicos.Visible = True
            frmTotaisGeral.Visible = True
            frmTotaisProdServ.Visible = True
            stProdSer.Visible = True
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            frmParecerCliente.Visible = False
            frmAcessorios.Visible = False
            frmSituacao.Visible = False
            'frmServicos.Visible = True
            frmGridServicos.Visible = True
            frmTotaisGeral.Visible = True
            frmTotaisProdServ.Visible = True
            stProdSer.Visible = True
        ElseIf vTipoOS = "Comunicação Visual" Then
            frmParecerCliente.Visible = False
            frmAcessorios.Visible = False
            frmSituacao.Visible = False
            'frmServicos.Visible = True
            frmGridServicos.Visible = True
            frmTotaisGeral.Visible = True
            frmTotaisProdServ.Visible = True
            stProdSer.Visible = True
        End If
    
    End If
End If
End Sub

Private Sub cmdApagar_Click()
If txtCodOS.Text = "" Or txtCodCliente.Text = "" Or txtCodFuncionario.Text = "" Then Exit Sub

If ShowMsg("Excluir essa O.S. ?", vbInformation + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub

Retorna_Produtos_Estoque

'EXCLUIR NA TABELA OS
dbData.Execute "DELETE FROM os WHERE (cod_os = " & txtCodOS.Text & ");"

'EXCLUIR NA TABELA PEDIDOS_ITENS
dbData.Execute "DELETE FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ");"

'EXCLUIR NA TABELA PEDIDOS
dbData.Execute "DELETE FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"

'EXCLUIR NA TABELA PARCELAS
dbData.Execute "DELETE FROM parcelas WHERE (cod_pedido = " & txtCodPedido.Text & ");"

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    dbData.Execute "DELETE FROM OS_Equipamento_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM os_servicos_recapadora WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Recapadora" Then
    dbData.Execute "DELETE FROM OS_Equipamento_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM os_servicos_recapadora WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "DELETE FROM OS_Equipamento WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM os_servicos_recapadora WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Comunicação Visual" Then
    'dbData.Execute "DELETE FROM OS_Equipamento WHERE (cod_pedido = " & txtCodPedido.Text & ");"
    'dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
    dbData.Execute "DELETE FROM OS_Servicos_Comunicacao WHERE (cod_os = " & txtCodOS.Text & ");"
    'dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"
End If

LimparObjetos_Entrada
LimparObjetos_Servicos
LimparObjetos_Pecas
txtCodOS.Text = ""
txtCodPedido.Text = ""
MostrarGrid_OS_Situacao
Form_Load
End Sub

Private Sub Retorna_Produtos_Estoque()
'Loga a devolucao em Produtos_Quant (1 linha por produto do pedido, FORMA=
'OFICINA, TIPO=ADIÇÃO) ANTES do UPDATE em lote abaixo, usando o saldo atual
'(pre-devolucao) como ESTOQUE
dbData.Execute "INSERT INTO Produtos_Quant (Codigo, COD_PRODUTO, Data, COD_ENTRADA, FORMA, QUANT, TIPO, HORA, COD_USUARIO, ESTOQUE) " & _
   "SELECT (SELECT ISNULL(MAX(codigo), 0) FROM Produtos_Quant) + ROW_NUMBER() OVER (ORDER BY pedidos_itens.codigo), " & _
   "pedidos_itens.cod_produto, CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), 0, 'OFICINA', pedidos_itens.quantidade, 'ADIÇÃO', '" & Format(Now, ocHRMN) & "', " & vCodFunc & ", produtos.quant_estoque " & _
   "FROM pedidos_itens INNER JOIN produtos ON produtos.codigo = pedidos_itens.cod_produto " & _
   "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") AND (ISNULL(pedidos_itens.tipo_venda,'') = 'OFICINA');"
dbData.Execute "UPDATE produtos SET quant_estoque = quant_estoque + pedidos_itens.quantidade " & _
   "FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
   "WHERE (pedidos_itens.cod_pedido = " & codPedido & ");"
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

mskDataEntrada = Format(varData, "dd/mm/yy")   'Exibe a data no campo
End Sub


Private Sub cmdCal2_Click()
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
End Sub

Private Sub cmdCancelar_Click()
LimparObjetos_Prazo
frmVendaFechamento.Visible = False
FormatarGrid_PecasServicos Nothing  'evita fantasma do frmVendaFechamento na area do grid
SSTab1.Tab = 1  'forca troca real de aba - evita frmVendaFechamento fantasma
SSTab1.Tab = 0
cmdFinalizarAV.Enabled = True
cmdFinalizarAP.Enabled = True
txtTotalPecasServicos.Text = Format(txtSubtotal.Text, ocMONEY)
End Sub

Private Sub cmdCancelarParecer_Click()
frmParecer.Visible = False
End Sub

Private Sub cmdEditarOS_Click()
Dim posit As Long
posit = Grid_OS.Row

If txtCodOS.Text <> "" And cmdGerarEntrada.Enabled = True Then
    MsgBox "A Ordem de Serviço iniciada ainda não foi salvo", vbInformation, "Aviso do Sistema"
    SSTab1.Tab = 1
    Exit Sub
End If

SSTab1.Tab = 1
frmSecundario.Enabled = True
cboStatus.Enabled = True
cmdGerarEntrada.Enabled = False
cmdCancelarEntrada.Enabled = False
cmdAlterar.Enabled = True
cmdApagar.Enabled = True
cmdNovo.Enabled = True

txtCodOS.Text = ""
txtCodOS.Text = (Grid_OS.TextMatrix(Grid_OS.Row, 0))

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    frmEquipamento.Visible = True
    txtObs.Visible = False
    'chkVeiculo.Visible = True
    cmdPlaca.Visible = True
    cboCliente.Width = 6555
ElseIf vTipoOS = "Recapadora" Then
    frmEquipamento.Visible = False
    txtObs.Visible = True
    'chkVeiculo.Visible = True
    cmdPlaca.Visible = False
    cboCliente.Width = 7815
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    frmEquipamento.Visible = True
    txtObs.Visible = False
    'chkVeiculo.Visible = True
    cmdPlaca.Visible = False
    cboCliente.Width = 7815
ElseIf vTipoOS = "Comunicação Visual" Then
    frmEquipamento.Visible = False
    txtObs.Visible = True
    'chkVeiculo.Visible = False
    cmdPlaca.Visible = False
    cboCliente.Width = 7815
End If

If (Trim(Grid_OS.TextMatrix(posit, 1))) = ("À COMEÇAR") Then
    If vTipoOS = "Comunicação Visual" Then
        stProdSer.Visible = True
    ElseIf OSTemItens() Then
        'ja tem produto/servico lancado mas o status ficou para tras (o ALTERAR nao foi clicado): acerta o status
        cboStatus.Text = "EM EXECUÇÃO"
        GravarStatusMecanicoNaHora
        stProdSer.Visible = True
        stProdSer.Tab = 0
        ShowMsg "Esta OS já tem produtos/serviços lançados e estava com o status ""À COMEÇAR""." & vbCr & "O status foi ajustado para ""EM EXECUÇÃO"". Indique o mecânico responsável, se ainda não indicou.", vbInformation
    Else
        stProdSer.Visible = False
    End If
Else
    stProdSer.Visible = True
    stProdSer.Tab = 0
End If

'funcionario do pagamento = usuario logado, se ainda vazio
If txtCodFuncAP.Text = "" And vCodFunc <> 0 Then txtCodFuncAP.Text = vCodFunc

'foto dos campos para avisar se sair com alteracao nao salva
GuardarAssinaturaOS
End Sub

Private Sub cmdExcluir_Click()
If ShowMsg("Tem certeza que deseja excluir essa Ordem de Serviço ?", vbInformation + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub

'buscando os dados do formulário
i = Grid_OS.Row

vCodOS = Grid_OS.TextMatrix(i, 0)
Dim iColPedido As Integer
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    iColPedido = 7
Else
    iColPedido = 6
End If
codPedido = Grid_OS.TextMatrix(i, iColPedido)

Retorna_Produtos_Estoque

'EXCLUIR NA TABELA OS
dbData.Execute "DELETE FROM os WHERE (cod_os = " & vCodOS & ");"

'EXCLUIR NA TABELA PEDIDOS_ITENS
dbData.Execute "DELETE FROM pedidos_itens WHERE (cod_pedido = " & codPedido & ");"

'EXCLUIR NA TABELA PEDIDOS
dbData.Execute "DELETE FROM pedidos WHERE (cod_pedido = " & codPedido & ");"

'EXCLUIR NA TABELA PARCELAS
dbData.Execute "DELETE FROM parcelas WHERE (cod_pedido = " & codPedido & ");"

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    dbData.Execute "DELETE FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM os_servicos_recapadora WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & vCodOS & ");"
ElseIf vTipoOS = "Recapadora" Then
    dbData.Execute "DELETE FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM os_servicos_recapadora WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & vCodOS & ");"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "DELETE FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM os_servicos_recapadora WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & vCodOS & ");"
ElseIf vTipoOS = "Comunicação Visual" Then
    'dbData.Execute "DELETE FROM OS_Equipamento WHERE (cod_pedido = " & codPedido & ");"
    'dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & vCodOS & ");"
    dbData.Execute "DELETE FROM OS_Servicos_Comunicacao WHERE (cod_os = " & vCodOS & ");"
    'dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & vCodOS & ");"
End If

'LimparObjetos_Entrada
'LimparObjetos_Servicos
'LimparObjetos_Pecas
'txtCodOS.Text = ""
'txtCodPedido.Text = ""
MostrarGrid_OS_Situacao
'Form_Load
End Sub

Private Sub Imprimir_Pedido()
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

'buscando os dados do formulário
'i = Grid_OS.Row

vCodOS = txtCodOS.Text

If txtCodPedido.Text = "" Then
    vCodPedido = codPedido
Else
    codPedido = txtCodPedido.Text
    vCodPedido = txtCodPedido.Text
End If

If vCodOS = "00000" Then MsgBox "Pedido gerado anterior as alterações não permite reimpressão de pedidos. Somente orçamento!", vbInformation, "Aviso do Sistema": Exit Sub

'ver a quantidade de peças e serviços da ordem de serviços
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Recapadora" Then
    vTabelaServicos = "OS_Servicos_recapadora"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Comunicação Visual" Then
    vTabelaServicos = "OS_Servicos_Comunicacao"
End If

'somando os produtos
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM pedidos_itens WHERE (cod_pedido = " & vCodPedido & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
Dim vQuantProduto As Double
Dim vTotalProduto As Currency
vQuantProduto = ValidateNull(r_Itens("VarQuant"))
vTotalProduto = ValidateNull(r_Itens("VarSoma"))
'somando os serviços
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM " & vTabelaServicos & " WHERE (cod_os = " & vCodOS & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
'Debug.Print sSQL_Itens
Dim vQuantServico As Double
Dim vTotalServico As Currency
vQuantServico = ValidateNull(r_Itens("VarQuant"))
vTotalServico = ValidateNull(r_Itens("VarSoma"))
Dim vSomaTotais As Currency
Dim vSomaQuant As Double
vSomaTotais = vTotalProduto + vTotalServico
vSomaQuant = vQuantProduto + vQuantServico

'TOTAIS RESUMIDO
REL_OS_Completo.txtQuantServicos.Caption = " " & Format(vQuantServico, "000")
REL_OS_Completo.txtQuantPecas.Caption = " " & Format(vQuantProduto, "000")
REL_OS_Completo.txtQuantGeral.Caption = " " & Format(vSomaQuant, "000")

REL_OS_Completo.txtTotalServicos.Caption = " " & FormatNumber(vTotalServico, 2)
REL_OS_Completo.txtTotalPecas.Caption = " " & FormatNumber(vTotalProduto, 2)
REL_OS_Completo.txtTotalPecasServicos.Caption = " " & FormatNumber(vSomaTotais, 2)
    
sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & vCodPedido & ")"
sSQL_Itens = sSQL_Itens & " UNION ALL "
sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & vCodOS & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

'Debug.Print sSQL_Itens

'buscar a ordem de serviços para impressão
sSQL = "SELECT * FROM os WHERE (cod_os = " & vCodOS & ");"
Set r = dbData.OpenRecordset(sSQL)

varImpPDF = False
Me.Hide
If r("TIPO_PAGAMENTO") = "À Prazo" Then
    'If r_Itens.RecordCount > 16 Then
        ''REL_OS_PedidoPrazo_Grande.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
        ''Unload REL_OS_PedidoPrazo_Grande

        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") "
        sSQL = sSQL & " UNION ALL "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & vCodOS & ") order by vTipo"
        
        'sSQL = sSQL & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & codPedido & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL, TIPO_DESC FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")

        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "RELATÓRIO DA ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas txtCodPedido.Text
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        'REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        
        If rOS("TIPO_DESC") = "R" Then
            REL_OS_Completo.rfDesc.Caption = FormatNumber(0, 2)
        Else
            REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        End If
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rPedido("DATA_COMPRA"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "VENDA À PRAZO"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If

        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = ""
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo

    'Else
    '    REL_OS_PedidoPrazo.loadPedidos txtCodPedido.Text, "OFICINA"
    '    Unload REL_OS_PedidoPrazo
    'End If
Else
    'If r_Itens.RecordCount > 16 Then
        ''REL_OS_PedidoVista_Grande.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
        ''Unload REL_OS_PedidoVista_Grande

        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & vCodPedido & ") "
        sSQL = sSQL & " UNION ALL "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & vCodOS & ") order by vTipo"
        'Debug.Print sSQL
        'sSQL = sSQL & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & txtCodPedido.Text & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL, TIPO_DESC FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")
        
        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "RELATÓRIO DA ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas txtCodPedido.Text
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        'REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        If rOS("TIPO_DESC") = "R" Then
            REL_OS_Completo.rfDesc.Caption = FormatNumber(0, 2)
        Else
            REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        End If
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rPedido("DATA_COMPRA"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "VENDA À VISTA"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If

        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = ""
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo

    'Else
    '    REL_OS_PedidoVista.loadPedidos txtCodPedido.Text, "OFICINA"
    '    Unload REL_OS_PedidoVista
    'End If
End If
Me.Show

'ANTERIOR
''ver a quantidade de peças e serviços da ordem de serviços
'If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
'    vTabelaServicos = "OS_Servicos_Auto"
'ElseIf vTipoOS = "Recapadora" Then
'    vTabelaServicos = "OS_Servicos_recapadora"
'ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
'    vTabelaServicos = "OS_Servicos_Auto"
'ElseIf vTipoOS = "Comunicação Visual" Then
'    vTabelaServicos = "OS_Servicos_Comunicacao"
'End If
    
'sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ")"
'sSQL_Itens = sSQL_Itens & " UNION "
'sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & txtCodOS.Text & ")"
'Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

''buscar a ordem de serviços para impressão
''sSQL = "SELECT * FROM os WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ");"
''Set r = dbData.OpenRecordset(sSQL)

'Me.Hide
'If cboTipoPgto.Text = "À PRAZO" And cboTipoOS.Text <> "ORÇAMENTO" Then
'    If r_Itens.RecordCount > 16 Then
'        REL_OS_PedidoPrazo_Grande.loadPedidos txtCodPedido.Text, "OFICINA"
'        Unload REL_OS_PedidoPrazo
'    Else
'        REL_OS_PedidoPrazo.loadPedidos txtCodPedido.Text, "OFICINA"
'        Unload REL_OS_PedidoPrazo
'    End If

'ElseIf cboTipoPgto.Text = "À VISTA" And cboTipoOS.Text <> "ORÇAMENTO" Then
'    If r_Itens.RecordCount > 16 Then
'        REL_OS_PedidoVista_Grande.loadPedidos txtCodPedido.Text, "OFICINA"
'        Unload REL_OS_PedidoVista_Grande
'    Else
'        REL_OS_PedidoVista.loadPedidos txtCodPedido.Text, "OFICINA"
'        Unload REL_OS_PedidoVista
'    End If
'ElseIf cboTipoOS.Text = "ORÇAMENTO" Then
'    If r_Itens.RecordCount > 16 Then
'        REL_Pedido_Orcamento.loadPedidos txtCodPedido.Text, "OFICINA"
'        Unload REL_Pedido_Orcamento
'    Else
'        REL_Pedido_Orcamento.loadPedidos txtCodPedido.Text, "OFICINA"
'        Unload REL_Pedido_Orcamento
'    End If
'End If
'Me.Show

''If cboTipoPgto.Text = "À PRAZO" And cboTipoOS.Text <> "ORÇAMENTO" Then
''   REL_OS_PedidoPrazo.loadPedidos txtCodPedido.Text, "OFICINA"
''   Unload REL_OS_PedidoPrazo
''ElseIf cboTipoPgto.Text = "À VISTA" And cboTipoOS.Text <> "ORÇAMENTO" Then
''   REL_OS_PedidoVista.loadPedidos txtCodPedido.Text, "OFICINA"
''   Unload REL_OS_PedidoVista
''ElseIf cboTipoOS.Text = "ORÇAMENTO" Then
''   REL_Pedido_Orcamento.loadPedidos txtCodPedido.Text, "OFICINA"
''   Unload REL_Pedido_Orcamento
''End If
End Sub

'============================================================================
'RATEIO DE DESCONTO ENTRE PRODUTOS E SERVICOS (fechamento da OS)
'Adaptado do padrao RatearDescontoItensPedido do PDV (PDV.frm). So se aplica
'quando o desconto informado no fechamento (txtDesc/txtDescDinheiro) e GERAL,
'ou seja, txtDesc.Enabled = True. Quando ja existe desconto individual dado
'por item/servico (txtDescGeral > 0), o sistema trava o txtDesc espelhando a
'soma (ver os pontos que fazem txtDesc.Enabled = False) - nesse caso o
'rateio NAO roda, pra nao estragar a precisao que ja esta correta.
'
'frmDescAplicado (optTudo/optProdutos/optServicos) decide como distribuir:
' - optTudo:      rateia proporcional entre produtos e servicos (pelo
'                 subtotal bruto de cada lado)
' - optProdutos:  desconto 100% nos produtos (servicos fica sem desconto)
' - optServicos:  desconto 100% nos servicos (produtos fica sem desconto)
'============================================================================

'Soma o subtotal bruto dos produtos (pedidos_itens) e servicos
'(OS_Servicos_Auto) do pedido/OS atual - usado pra validar e pra calcular o
'percentual do rateio. Le ANTES do BEGIN TRANSACTION (nunca dentro).
Private Sub CarregarSubtotaisRateioOS()
Dim rSub As ADODB.Recordset

Set rSub = dbData.OpenRecordset("SELECT ISNULL(SUM(Subtotal),0) AS vSoma FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")")
vSubtotalProdOS = ValidateNull(rSub("vSoma"))
rSub.Close

Set rSub = dbData.OpenRecordset("SELECT ISNULL(SUM(subtotal),0) AS vSoma FROM OS_Servicos_Auto WHERE (cod_os = " & vCodOS & ")")
vSubtotalServOS = ValidateNull(rSub("vSoma"))
rSub.Close
Set rSub = Nothing
End Sub

'Confere se o modo de rateio escolhido e compativel com o valor do desconto -
'evita desconto maior que o subtotal da categoria escolhida (daria
'desconto/total negativo no item). So valida quando o desconto e geral
'(txtDesc habilitado); quando e individual, nao ha rateio, nao ha o que
'validar.
Private Function ValidarRateioDescontoOS(ByVal vValorDesc As Currency) As Boolean
ValidarRateioDescontoOS = True
If txtDesc.Enabled = False Then Exit Function

CarregarSubtotaisRateioOS

If optProdutos.Value = True Then
    If vValorDesc > vSubtotalProdOS Then
        ShowMsg "O desconto (" & Format(vValorDesc, ocMONEY) & ") é maior que o subtotal dos PRODUTOS (" & Format(vSubtotalProdOS, ocMONEY) & "). Marque ""Tudo"" no desconto aplicado, ou ajuste o valor do desconto.", vbExclamation
        ValidarRateioDescontoOS = False
    End If
ElseIf optServicos.Value = True Then
    If vValorDesc > vSubtotalServOS Then
        ShowMsg "O desconto (" & Format(vValorDesc, ocMONEY) & ") é maior que o subtotal dos SERVIÇOS (" & Format(vSubtotalServOS, ocMONEY) & "). Marque ""Tudo"" no desconto aplicado, ou ajuste o valor do desconto.", vbExclamation
        ValidarRateioDescontoOS = False
    End If
End If
End Function

'Aplica o desconto geral (vValorDesc) nos itens/servicos, conforme
'frmDescAplicado. Chamado DENTRO da transacao do fechamento, logo depois do
'UPDATE da tabela pedidos. Pula completamente quando o desconto e
'individual (txtDesc.Enabled = False).
Private Sub RatearDescontoProdutosServicosOS(ByVal vValorDesc As Currency)
If txtDesc.Enabled = False Then Exit Sub

Dim vValorAlvoProd As Currency, vValorAlvoServ As Currency
Dim vPctProd As Double, vPctServ As Double
Dim vSubtotalTudo As Currency

If optTudo.Value = True Then
    vSubtotalTudo = vSubtotalProdOS + vSubtotalServOS
    If vSubtotalTudo <> 0 And vValorDesc <> 0 Then
        vValorAlvoProd = FormatNumber(vValorDesc * (vSubtotalProdOS / vSubtotalTudo), 2)
        vValorAlvoServ = vValorDesc - vValorAlvoProd
    Else
        vValorAlvoProd = 0
        vValorAlvoServ = 0
    End If
ElseIf optProdutos.Value = True Then
    vValorAlvoProd = vValorDesc
    vValorAlvoServ = 0
ElseIf optServicos.Value = True Then
    vValorAlvoProd = 0
    vValorAlvoServ = vValorDesc
End If

If vSubtotalProdOS <> 0 Then vPctProd = (vValorAlvoProd / vSubtotalProdOS) * 100 Else vPctProd = 0
If vSubtotalServOS <> 0 Then vPctServ = (vValorAlvoServ / vSubtotalServOS) * 100 Else vPctServ = 0

RatearDescontoPedidosItensOS vPctProd, vValorAlvoProd
RatearDescontoServicosAutoOS vPctServ, vValorAlvoServ
End Sub

'Rateia o percentual vPct em cada pedidos_itens do pedido (proporcional ao
'subtotal de cada item), e ajusta o item de maior CODIGO pra bater
'exatamente com vValorAlvo - mesmo padrao do RatearDescontoItensPedido do
'PDV (PDV.frm).
Private Sub RatearDescontoPedidosItensOS(ByVal vPct As Double, ByVal vValorAlvo As Currency)
Dim vSomaDescItens As Currency
Dim rSub As ADODB.Recordset

dbData.Execute "UPDATE pedidos_itens SET Desconto = ROUND(Subtotal * " & Replace(CStr(vPct), ",", ".") & " / 100, 2), Total = Subtotal - ROUND(Subtotal * " & Replace(CStr(vPct), ",", ".") & " / 100, 2) WHERE (cod_pedido = " & txtCodPedido.Text & ")"

If vPct <> 0 Then
    Set rSub = dbData.OpenRecordset("SELECT ISNULL(SUM(Desconto),0) AS vSoma FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ")")
    vSomaDescItens = FormatNumber(ValidateNull(rSub("vSoma")), 2)
    rSub.Close
    Set rSub = Nothing

    If vValorAlvo <> vSomaDescItens Then
        dbData.Execute "UPDATE pedidos_itens SET Desconto = Desconto + (" & Replace(CStr(vValorAlvo - vSomaDescItens), ",", ".") & "), Total = Total - (" & Replace(CStr(vValorAlvo - vSomaDescItens), ",", ".") & ") WHERE (CODIGO = (SELECT MAX(CODIGO) FROM pedidos_itens WHERE cod_pedido = " & txtCodPedido.Text & "))"
    End If
End If
End Sub

'Mesma logica de RatearDescontoPedidosItensOS, mas pra OS_Servicos_Auto
'(colunas em minusculo: desconto/total/subtotal).
Private Sub RatearDescontoServicosAutoOS(ByVal vPct As Double, ByVal vValorAlvo As Currency)
Dim vSomaDescServ As Currency
Dim rSub As ADODB.Recordset

dbData.Execute "UPDATE OS_Servicos_Auto SET desconto = ROUND(subtotal * " & Replace(CStr(vPct), ",", ".") & " / 100, 2), total = subtotal - ROUND(subtotal * " & Replace(CStr(vPct), ",", ".") & " / 100, 2) WHERE (cod_os = " & vCodOS & ")"

If vPct <> 0 Then
    Set rSub = dbData.OpenRecordset("SELECT ISNULL(SUM(desconto),0) AS vSoma FROM OS_Servicos_Auto WHERE (cod_os = " & vCodOS & ")")
    vSomaDescServ = FormatNumber(ValidateNull(rSub("vSoma")), 2)
    rSub.Close
    Set rSub = Nothing

    If vValorAlvo <> vSomaDescServ Then
        dbData.Execute "UPDATE OS_Servicos_Auto SET desconto = desconto + (" & Replace(CStr(vValorAlvo - vSomaDescServ), ",", ".") & "), total = total - (" & Replace(CStr(vValorAlvo - vSomaDescServ), ",", ".") & ") WHERE (codigo = (SELECT MAX(codigo) FROM OS_Servicos_Auto WHERE cod_os = " & vCodOS & "))"
    End If
End If
End Sub

Private Sub cmdFinalizar_Click()
If txtTotalPecasServicos.Text = "" Then Exit Sub
If txtCodPedido.Text = "" Then Exit Sub
If cboTipoPgto.Text = "" Then Exit Sub
If txtCodCliente.Text = "" Then cboCliente.Text = "": cboCliente.SetFocus: Exit Sub
If txtFuncAP.Text = "" Then ShowMsg "Digite o código do funcionário!", vbInformation: txtCodFuncAP.SetFocus: Exit Sub
If txtCodOS.Text = "" Then Exit Sub Else vCodOS = txtCodOS.Text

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

Dim varValorRealDesc As Currency
Dim varValorRealAcresc As Currency
Dim NumCopias As Integer
Dim ii As Integer
Dim lNovoCod As Long
Dim lNovoCodBase As Long
Dim bTrans As Boolean
'Dim varHora As String       'Saber a hora do pagamento da parcela

'Usando na NFCe
Dim vCPF As String
'Dim sistNFe As snfe.Util

'verificar se o caixa ainda está aberto
sSQL = "SELECT * " & _
       "FROM caixa_dia " & _
       "WHERE (codcaixa = " & varCodCaixa & ") AND (caixa = '" & StatusBar1.Panels(2).Text & "');"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    If r("status") = 0 Then
        'MsgBox "aberto"
    Else
        Verificar_Caixa
        If CAIXA_FECHADO = True Then
            MsgBox "Não existe nenhum caixa aberto para essa venda!", vbInformation, "Aviso do Sistema"
            Exit Sub
        End If
    End If
Else
    Verificar_Caixa
    If CAIXA_FECHADO = True Then
        MsgBox "Não existe nenhum caixa aberto para essa venda!", vbInformation, "Aviso do Sistema"
        Exit Sub
    End If
End If


'VERIFICAR SE EMITE NFCE =============================================
'NFCe_OK = False
'PararFechamentoVenda = False
    
'    If vConfImprimeNFCeLocal = "SIM" Then    'se essa maquina irá imprimir nfce localmente
'        'definir a impressora da nfce
'        Dim oIni As Ini
'        Set oIni = New Ini
'        oIni.Arquivo = appPathApp & "config.ini"
'        var_ImpNFCe = oIni.LerTexto("IMPRESSORA_NFCE", "impressora")
'        Set oIni = Nothing
        
'        Dim Prt As Printer
'        Dim oldPrinter As String
        
'        oldPrinter = Printer.DeviceName
        
'        For Each Prt In Printers
'           If Prt.DeviceName = var_ImpNFCe Then
'              Set Printer = Prt
'              Exit For
'           End If
'        Next
        
'        If cboTipoPgto.Text = "À VISTA" Then
'            If vNFCeConfImp = "SIM" Then
'                If MsgBox("Impressora Pronta?", vbQuestion + vbYesNo, "NFCe") = vbYes Then
'                    If PararFechamentoVenda = True Then
'                        NFCe_OK = False
'                        Exit Sub
'                    Else
'                        NFCe_OK = True
'                    End If
'                Else
'                    NFCe_OK = False
'                End If
'            Else
'                If PararFechamentoVenda = True Then
'                    NFCe_OK = False
'                    Exit Sub
'                Else
'                    NFCe_OK = True
'                End If
'            End If
'        Else
'            If vNFCeConfPrazo = "SIM" Then
'                If vNFCeConfImp = "SIM" Then
'                    If MsgBox("Impressora Pronta?", vbQuestion + vbYesNo, "NFCe") = vbYes Then
'                        If PararFechamentoVenda = True Then
'                            NFCe_OK = False
'                            Exit Sub
'                        Else
'                            NFCe_OK = True
'                        End If
'                    Else
'                        NFCe_OK = False
'                    End If
'                Else
'                    If PararFechamentoVenda = True Then
'                        NFCe_OK = False
'                        Exit Sub
'                    Else
'                        NFCe_OK = True
'                    End If
'                End If
'            Else
'                NFCe_OK = False
'            End If
'        End If
'    Else
'        NFCe_OK = False
'    End If

'TIPO DE CARTAO PARCELAS===========================================
Dim varTipoCartao As String
varTipoCartao = "NULL"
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
ElseIf cboFormaPgto.Text = "10 - PIX" Then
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
    ElseIf cboFormaPgtoEntrada.Text = "10 - PIX" Then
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
        Case "10 - PIX": var_PGTO_Terceira = "PIX"
        Case Else: var_PGTO_Terceira = "DINHEIRO"
    End Select
End If

'quantidade de formas de pagamento
Dim varDivisaoPgto As String
varDivisaoPgto = cboQuantForma.Text

'calcular desconto em dinheiro ===================================
If optDescRS.Value = True Then
    If txtDesc.Text = "0,00" Then
        varValorRealDesc = Format(0, ocPESO)
    Else
        varValorRealDesc = Format(txtDesc.Text, ocPESO)
    End If
ElseIf optDescPorc.Value = True Then
    If txtDesc.Text = "0,00" Then
        varValorRealDesc = Format(0, ocPESO)
    Else
        varValorRealDesc = Format(((txtSubtotal.Text * txtDesc.Text) / 100), ocPESO)
    End If
End If

'calcular acrescimo em dinheiro==========================================================
If optAscrescRS.Value = True Then
    If txtAcresc.Text = "0,00" Then
        varValorRealAcresc = Format(0, ocMONEY)
    Else
        varValorRealAcresc = Format(CCur(txtAcresc.Text), ocMONEY)
    End If
ElseIf optAscrescPorc.Value = True Then
    If txtAcresc.Text = "0,00" Then
        varValorRealAcresc = Format(0, ocMONEY)
    Else
        varValorRealAcresc = Format(((CCur(txtSubtotal.Text) * CCur(txtAcresc.Text)) / 100), ocMONEY)
    End If
End If

'validar o rateio do desconto geral entre produtos/servicos (frmDescAplicado:
'optTudo/optProdutos/optServicos) - so se aplica quando o desconto e geral
'(txtDesc habilitado); quando ja tem desconto individual por item/servico,
'nao ha nada pra validar (ValidarRateioDescontoOS sai sem fazer nada)
If Not ValidarRateioDescontoOS(CCur(varValorRealDesc)) Then
    cmdFinalizar.Enabled = True
    Exit Sub
End If

'declarar quem receber os produtos
'If vDeclararRecebedor = "SIM" Then
'    Dim vRevebedor As String
'    If ShowMsg("Deseja declarar o recebedor?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
'        vRevebedor = InputBox("Informe o nome do recebedor:", "ENTREGA DAS MERCADORIAS", "")
'    Else
'        vRevebedor = cboCliente.Text
'    End If
    
'    dbData.Execute "INSERT INTO pedidos_recebedor (cod_pedido, recebedor) VALUES (" & txtCodPedido.Text & ", '" & vRevebedor & "');"
'    vRevebedor = ""
'End If


bTrans = False
On Error GoTo TrataErroFinalizar
If cboTipoPgto.Text = "À PRAZO" Then
    Dim var_Vencimento As Date
    Dim Var_NumParc As Integer
    Dim arrayParc() As Currency
    If txtCodCliente = "1" Then MsgBox "IDENTIFIQUE O CLIENTE DA COMPRA!", vbExclamation, "Aviso do sistema": cmdFinalizar.Enabled = True: Exit Sub
           
    'função para checar o limite do cliente..
    If txtCodCliente.Text <> "1" Then
         Verificar_Limite
    End If
        'If Passou_Limite = True Then Exit Sub
           
    'tabela configurações
    If bFechAP Then
       If ShowMsg("Deseja finalizar essa compra?", vbQuestion + vbYesNo + vbDefaultButton1) = vbNo Then cmdFinalizar.Enabled = True: Exit Sub
    End If
           
    'Solicita autorização da gerência
    'If txtCodCliente.Text <> "1" Then
    '     If Passou_Limite Or Cliente_Debito Then
    '        Dim fLib As LiberarVenda
    '        Dim bCancel As Boolean
    '        Dim lGerente As Long
    '
    '        Set fLib = New LiberarVenda
    '        Load fLib
    '
    '        fLib.Show vbModal
    '        bCancel = fLib.Cancelled
    '        lGerente = fLib.Gerente
                  
    '        Unload fLib
    '        Set fLib = Nothing
    '
    '        If bCancel Then
    '           cboCliente.Text = ""
    '           txtCodCliente.Text = ""
    '           Exit Sub
     '       End If
    '     End If
    ' End If
           
        ''If varLiberarVendaDevedor = True Then
        
    'colocar a data da Ultima compra de cada produro
    'For i = 1 To Grid.Rows - 1
    '   dbData.Execute "UPDATE produtos SET ult_compra = '" & Format$(Date, "yyyy-dd-MM") & "' WHERE (codigo = " & Grid.TextMatrix(i, 2) & ");"
    'Next

        lNovoCodBase = Autonumeracao_Parcelas
        dbData.Execute "BEGIN TRANSACTION"
        bTrans = True
        'ATUALIZAR A TABELA OS
        dbData.Execute "UPDATE os SET status_os = 1, DATA_TERMINO = CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), HORA_TERMINO = '" & Format(Now, ocHORA) & "', tipo_desc = '" & IIf(optDescRS.Value = True, "R", "P") & "', valor_desc = " & Replace(CCur(txtDesc.Text), ",", ".") & ", subtotal = " & Replace(CCur(txtSubtotal.Text), ",", ".") & ", total = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", tipo_pagamento = 'À Prazo', pagamento = '" & var_PAGAMENTO & "', ValorDescReal = " & Replace(CCur(varValorRealDesc), ",", ".") & ", entrada = " & Replace(CCur(txtEntrada.Text), ",", ".") & " WHERE (cod_os = " & vCodOS & ");"

           
           'ATUALIZANDO A TABELA PEDIDOS
            sSQL = "UPDATE pedidos SET " & _
                 "cod_pedido = " & txtCodPedido.Text & ", " & _
                 "cod_cliente = " & txtCodCliente.Text & ", " & _
                 "data_compra = '" & Format$(Date, "yyyy-dd-MM") & "', " & _
                 "HORA_COMPRA = '" & Format(Now, ocHORA) & "', " & _
                 "tipo_desc = '" & IIf(optDescRS.Value = True, "R", "P") & "', " & _
                 "valor_desc = " & Replace(CCur(txtDesc.Text), ",", ".") & ", " & _
                 "ValorDescReal = " & Replace(CCur(varValorRealDesc), ",", ".") & ", " & _
                 "ValorAcrescReal = " & Replace(CCur(varValorRealAcresc), ",", ".") & ", " & _
                 "TIPO_ACRESCIMO = '" & IIf(optAscrescRS.Value = True, "R", "P") & "', " & _
                 "VALOR_ACRESCIMO = " & Replace(CCur(txtAcresc.Text), ",", ".") & ", " & _
                 "entrada = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
                 "subtotal = " & Replace(CCur(txtSubtotal.Text), ",", ".") & ", " & _
                 "total = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
                 "tipo_pagamento = 'À Prazo', pagamento = '" & var_PAGAMENTO & "', tipo_cartao = " & varTipoCartao & ", " & _
                 "cod_funcionario = " & txtCodFuncAP.Text & ", " & _
                 "tipo_pedido = 'OFICINA', " & _
                 "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "', " & _
                 "MAQUINA = '" & IIf(StatusBar1.Panels(4).Text = "", "PDV01", StatusBar1.Panels(4).Text) & "', " & _
                 "codcaixa = " & varCodCaixa & ", " & _
                 "status_pedido = 1 " & _
                 "WHERE (cod_pedido = " & txtCodPedido.Text & ");"
              dbData.Execute sSQL
           
           'rateia o desconto geral entre produtos/servicos (pula se for
           'desconto individual) - ver ValidarRateioDescontoOS acima
           RatearDescontoProdutosServicosOS CCur(varValorRealDesc)
           
           'COM ENTRADA =========================================================================
           If txtEntrada.Text <> "0,00" And txtValorParc.Text <> "0,00" Then
             
              'criar a entrada
              lNovoCod = lNovoCodBase
              
              dbData.Execute "INSERT INTO parcelas (codigo, cod_pedido, cod_os,  numero, data, valor, status, TIPO, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, VALOR_FINAL, COD_FUNCIONARIO) VALUES (" & _
                 lNovoCod & ", " & txtCodPedido.Text & ", " & vCodOS & ", 1, '" & Format$(Date, "yyyy-dd-MM") & "', " & _
                 Replace(CCur(txtEntrada.Text), ",", ".") & ", 0, 'OS', 0, 0, 0, 0, " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & txtCodFuncAP.Text & ");"
              
              'criar da segunda parcela em diante
              var_Vencimento = Format(DateAdd("m", Val(1), mskInicio.Text), "dd/mm/yy")
              Var_NumParc = 2
              
              CalcularParcelas (CCur(txtTotalDesc) - CCur(txtEntrada)), CInt(cboQuantParc), arrayParc
              
              For i = 1 To CInt(cboQuantParc)
                 lNovoCod = lNovoCodBase + i
                 
                 dbData.Execute "INSERT INTO parcelas (codigo, cod_pedido, cod_os, numero, data, valor, status, VALOR_FINAL, TIPO, DIAS_ATRAZO, JUROS, MULTA, DESCONTO) VALUES (" & _
                    lNovoCod & ", " & txtCodPedido.Text & ", " & vCodOS & ", " & Var_NumParc & ", '" & Format$(var_Vencimento, "yyyy-dd-MM") & "', " & _
                    Replace(arrayParc(i), ",", ".") & ", 0, " & Replace(arrayParc(i), ",", ".") & ", 'OS', 0, 0, 0, 0);"
                 
                 var_Vencimento = Format(DateAdd("m", Val(1), var_Vencimento), "dd/mm/yy")
                 Var_NumParc = Var_NumParc + 1
              Next
              
           'SEM ENTRADA =========================================================================
           ElseIf txtEntrada.Text = "0,00" And txtValorParc.Text <> "0,00" Then
              
              'parcelas
              var_Vencimento = CDate(mskInicio.Text)
              Var_NumParc = 1
              
              CalcularParcelas CCur(txtTotalDesc), CInt(cboQuantParc), arrayParc
              
              'criar as parcelas
              For i = 1 To CInt(cboQuantParc)
                 lNovoCod = lNovoCodBase + i - 1
                 
                 dbData.Execute "INSERT INTO parcelas (codigo, cod_pedido, cod_os, numero, data, valor, status, VALOR_FINAL, TIPO, DIAS_ATRAZO, JUROS, MULTA, DESCONTO) VALUES (" & _
                    lNovoCod & ", " & txtCodPedido.Text & ", " & vCodOS & ", " & Var_NumParc & ", '" & Format$(var_Vencimento, "yyyy-dd-MM") & "', " & _
                    Replace(arrayParc(i), ",", ".") & ", 0, " & Replace(arrayParc(i), ",", ".") & ", 'OS', 0, 0, 0, 0);"
                 
                 var_Vencimento = Format(DateAdd("m", Val(1), var_Vencimento), "dd/mm/yy")
                 Var_NumParc = Var_NumParc + 1
              Next
              
           End If
           
           'dar baixa na parcela de entrada ou compra à vista
           'If lblEstornar.Caption = "ESTORNO" Then
           '     If txtEntrada.Text <> "0,00" Then
           '        dbData.Execute "UPDATE parcelas SET " & _
           '           "status = 1, valor_final = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
           '           "pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', " & _
           '           "hora = '" & Format(txtHoraCompra, ocHORA) & "', " & _
           '           "forma_pgto = '" & var_PGTO_Entrada & "', " & _
           '           "tipo = 'PARCELA', tipo_cartao = " & varTipoCartaoEntrada & ", " & _
           '           "CODCAIXA = " & varCodCaixa & ", " & _
           '           "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "' " & _
           '           "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
           '     End If
           '
           '     'dar baixa nas parcelas de de cartão
           '     If cboformaPgto.Text = "3 - CARTÃO - DÉBITO" Or cboformaPgto.Text = "4 - CARTÃO - CRÉDITO" Then
           '        dbData.Execute "update parcelas set pagamento = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "', Status = 1, valor_final = VALOR, hora = '" & Format(txtHoraCompra, ocHORA) & "', forma_pgto = 'CARTAO', caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "', CODCAIXA = " & varCodCaixa & "  WHERE (cod_pedido = " & txtCodPedido.Text & ")"
           '     End If
           'Else
                If txtEntrada.Text <> "0,00" Then
                   'entrada paga na hora segue o mesmo padrao do PDV (tipo
                   'vira 'PARCELA', nao fica 'OS') - nao muda a categoria
                   'no fechamento de caixa, que ja agrupa OS e PARCELA juntos
                   dbData.Execute "UPDATE parcelas SET " & _
                      "status = 1, valor_final = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
                      "pagamento = '" & Format$(Date, "yyyy-dd-MM") & "', " & _
                      "hora = '" & Format(Now, ocHORA) & "', " & _
                      "forma_pgto = '" & var_PGTO_Entrada & "', " & _
                      "tipo = 'PARCELA', tipo_cartao = " & varTipoCartaoEntrada & ", " & _
                      "CODCAIXA = " & varCodCaixa & ", " & _
                      "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "' " & _
                      "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
                End If
                
                'dar baixa nas parcelas de de cartão
                If cboFormaPgto.Text = "3 - CARTÃO - DÉBITO" Or cboFormaPgto.Text = "4 - CARTÃO - CRÉDITO" Then
                   dbData.Execute "update parcelas set pagamento = '" & Format$(Date, "yyyy-dd-MM") & "', Status = 1, valor_final = VALOR, hora = '" & Format(Now, ocHORA) & "', forma_pgto = 'CARTAO', caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "', CODCAIXA = " & varCodCaixa & " WHERE (cod_pedido = " & txtCodPedido.Text & ")"
                End If
           'End If
           
           'txtHoraCompra.Text = ""
           
           'Colocando a data da ultima compra
           'execSQL "UPDATE CLIENTE SET Ultima_Compra = #" & Format(Date, "MM/dd/yyyy") & "# WHERE CODIGO = " & txtCodCliente.Text

'DESATIVEI PARA ANALISAR DEPOIS COMO DAR DESCONTO, POIS O DESCONTO É PARA PEÇA E SERVIÇOS
        'calcular subtotal de cada item
        'sSQL = "UPDATE pedidos_itens SET subtotal = preco * quantidade where (cod_pedido = " & txtCodPedido.Text & ")"
        'dbData.Execute sSQL
    
        'calcular desconto de cada item
        'If optDescRS.Value = True Then
        '    sSQL = "UPDATE pedidos_itens SET desconto = (subtotal * " & Replace(CDbl(txtDescItens.Text), ",", ".") & " / 100) where (cod_pedido = " & txtCodPedido.Text & ")"
        'Else
        '    sSQL = "UPDATE pedidos_itens SET desconto = (subtotal * " & Replace(CDbl(txtDesc.Text), ",", ".") & " / 100) where (cod_pedido = " & txtCodPedido.Text & ")"
        'End If
        'dbData.Execute sSQL
        
        'sSQL = "UPDATE pedidos_itens SET total = subtotal - desconto, data = '" & Format$(Date, "yyyy-dd-MM") & "' where (cod_pedido = " & txtCodPedido.Text & ")"
        'dbData.Execute sSQL
'DESATIVEI ATÉ AQUI
        
        'DESATIVEI 2026-07-07: estoque ja e debitado em cmdAdicionarPecas_Click (e devolvido em cmdRemoverPecas_Click);
        'manter esse loop aqui causaria debito duplicado ao finalizar.
        'Retirar da tabela PRODUTOS as QUANTIDADES mencionadas no grid
        'For i = 1 To Grid_Servicos.Rows - 1  'analizar essa linha
        '    If Grid_Servicos.TextMatrix(i, 2) = "PRODUTO" Then
        '        dbData.Execute "UPDATE produtos SET quant_estoque = quant_estoque - " & Replace(CDbl(Grid_Servicos.TextMatrix(i, 5)), ",", ".") & " WHERE (codigo = " & Grid_Servicos.TextMatrix(i, 10) & ");"
        '    End If
        'Next
        
        dbData.Execute "COMMIT TRANSACTION"
        bTrans = False
        FecharLogReaberturaOS Val(txtCodPedido.Text)

        If iCopiasAP <> 0 Then  'saber a quantidade de copias
           If bEntregaAP = True Then
              If ShowMsg("Desesa Imprimir o pedido para ENTREGAR?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                 NumCopias = iCopiasAP + 1
              Else
                 NumCopias = iCopiasAP
              End If
           Else
              NumCopias = iCopiasAP
           End If
        Else
           NumCopias = "1"
        End If
        
        If bImprAP = True Then       'Confirma se vai ter impressão
           If bConfImprAP = True Then
              If ShowMsg("Desesa Imprimir o pedido?", vbQuestion + vbYesNo + vbDefaultButton1) = vbYes Then
                 For ii = 1 To NumCopias
                    Imprimir_Pedido
                 Next
              End If
           Else
              For ii = 1 To NumCopias
                 Imprimir_Pedido
              Next
           End If
        End If
        
ElseIf cboTipoPgto.Text = "À VISTA" Then
           If bFechAV Then
              If ShowMsg("Deseja finalizar essa compra?", vbQuestion + vbYesNo + vbDefaultButton1) = vbNo Then cmdFinalizar.Enabled = True: Exit Sub
           End If
           
           'colocar a data da Ultima compra de cada produro
           'For i = 1 To Grid.Rows - 1
           '   dbData.Execute "UPDATE produtos SET ult_compra = '" & Format$(txtDataCompra, "yyyy-dd-MM") & "' WHERE (codigo = " & Grid.TextMatrix(i, 2) & ");"
           'Next

            lNovoCodBase = Autonumeracao_Parcelas
            dbData.Execute "BEGIN TRANSACTION"
            bTrans = True
            'ATUALIZAR A TABELA OS
            dbData.Execute "UPDATE os SET status_os = 1, DATA_TERMINO = CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), HORA_TERMINO = '" & Format(Now, ocHORA) & "', tipo_desc = '" & IIf(optDescRS.Value = True, "R", "P") & "', valor_desc = " & Replace(CCur(txtDesc.Text), ",", ".") & ", subtotal = " & Replace(CCur(txtSubtotal.Text), ",", ".") & ", total = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", tipo_pagamento = 'À Vista', pagamento = '" & varDivisaoPgto & "', ValorDescReal = " & Replace(CCur(varValorRealDesc), ",", ".") & ", entrada = 0 WHERE (cod_os = " & vCodOS & ");"

          
           'ATUALIZANDO A TABELA PEDIDOS
           sSQL = "UPDATE pedidos SET " & _
              "cod_pedido = " & txtCodPedido.Text & ", " & _
              "cod_cliente = " & txtCodCliente.Text & ", " & _
              "data_compra = '" & Format$(Date, "yyyy-dd-MM") & "', " & _
              "HORA_COMPRA = '" & Format(Now, ocHORA) & "', " & _
              "tipo_desc = '" & IIf(optDescRS.Value = True, "R", "P") & "', " & _
              "valor_desc = " & Replace(CCur(txtDesc.Text), ",", ".") & ", " & _
              "ValorDescReal = " & Replace(CCur(varValorRealDesc), ",", ".") & ", " & _
              "ValorAcrescReal = " & Replace(CCur(varValorRealAcresc), ",", ".") & ", " & _
              "TIPO_ACRESCIMO = '" & IIf(optAscrescRS.Value = True, "R", "P") & "', " & _
              "VALOR_ACRESCIMO = " & Replace(CCur(txtAcresc.Text), ",", ".") & ", " & _
              "entrada = 0, " & _
              "subtotal = " & Replace(CCur(txtSubtotal.Text), ",", ".") & ", " & _
              "total = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
              "tipo_pagamento = 'À Vista', pagamento = '" & varDivisaoPgto & "', tipo_cartao = " & varTipoCartao & ", " & _
              "cod_funcionario = " & txtCodFuncAP.Text & ",  " & _
              "tipo_pedido = 'OFICINA', caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "', maquina = '" & IIf(StatusBar1.Panels(4).Text = "", "PDV01", StatusBar1.Panels(4).Text) & "', codcaixa = " & varCodCaixa & ", " & _
              "status_pedido = 1 " & _
              "WHERE (cod_pedido = " & txtCodPedido.Text & ");"
           dbData.Execute sSQL
           
           'rateia o desconto geral entre produtos/servicos (pula se for
           'desconto individual) - ver ValidarRateioDescontoOS acima
           RatearDescontoProdutosServicosOS CCur(varValorRealDesc)
           
           '===========================================CRIAR E DAR BAIXA EM PARCELAS ==========================================
            If cboTipoPgto.Text = "À VISTA" And cboQuantForma.Text = "1 - FORMA" Then
                'autonumeração das parcelas
                lNovoCod = lNovoCodBase
                
                'Criando as Parcelas
                sSQL = "INSERT INTO parcelas (codigo, cod_pedido, cod_os, numero, data, valor, VALOR_FINAL, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, TIPO, COD_FUNCIONARIO) VALUES (" & _
                   lNovoCod & ", " & txtCodPedido.Text & ", " & vCodOS & ", 1, '" & Format$(Date, "yyyy-dd-MM") & "', " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", 0, 0, 0, 0, 'OS', " & txtCodFuncAP.Text & ");"
                dbData.Execute sSQL
                
                'DAR BAIXA NA PARCELA =====
                sSQL = "UPDATE parcelas SET " & _
                "status = 1, " & _
                "valor_final = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
                "pagamento = '" & Format$(Date, "yyyy-dd-MM") & "', " & _
                "hora = '" & Format(Now, ocHORA) & "', " & _
                "forma_pgto = '" & var_PAGAMENTO & "', " & _
                "tipo = 'OS', " & _
                "tipo_cartao = " & varTipoCartao & ", " & _
                "CODCAIXA = " & varCodCaixa & ", " & _
                "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "' " & _
                "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
                   
                dbData.Execute sSQL
                'txtHoraCompra.Text = ""
            
            ElseIf cboTipoPgto.Text = "À VISTA" And (cboQuantForma.Text = "2 - FORMAS" Or cboQuantForma.Text = "3 - FORMAS") Then
                'autonumeração das parcelas
                lNovoCod = lNovoCodBase
                
                'Criando as Parcelas
                sSQL = "INSERT INTO parcelas (codigo, cod_pedido, cod_os, numero, data, valor, VALOR_FINAL, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO) VALUES (" & _
                   lNovoCod & ", " & txtCodPedido.Text & ", " & vCodOS & ", 1, '" & Format$(Date, "yyyy-dd-MM") & "', " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & Replace(CCur(txtEntrada.Text), ",", ".") & ", 0, 0, 0, 0, " & txtCodFuncAP.Text & ");"
                dbData.Execute sSQL
            
                'autonumeração das parcelas
                lNovoCod = lNovoCodBase + 1
                
                'Criando as Parcelas
                sSQL = "INSERT INTO parcelas (codigo, cod_pedido, cod_os, numero, data, valor, VALOR_FINAL, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO) VALUES (" & _
                   lNovoCod & ", " & txtCodPedido.Text & ", " & vCodOS & ", 2, '" & Format$(Date, "yyyy-dd-MM") & "', " & Replace(CCur(txtValorRest.Text), ",", ".") & ", " & Replace(CCur(txtValorRest.Text), ",", ".") & ", 0, 0, 0, 0, " & txtCodFuncAP.Text & ");"
                dbData.Execute sSQL
            
                'DAR BAIXA NA PARCELA =====
                'compra com estorno pega a data e hora do estorno
                'If lblEstornar.Caption = "ESTORNO" Then
                '    varHora = Format(txtHoraCompra, ocHORA)
                'Else
                '    varHora = Format(Now, ocHORA)
                'End If
                
                'parcela 1
                sSQL = "UPDATE parcelas SET " & _
                "status = 1, " & _
                "valor_final = " & Replace(CCur(txtEntrada.Text), ",", ".") & ", " & _
                "pagamento = '" & Format$(Date, "yyyy-dd-MM") & "', " & _
                "hora = '" & Format(Now, ocHORA) & "', " & _
                "forma_pgto = '" & var_PGTO_Entrada & "', " & _
                "tipo = 'OS', " & _
                "tipo_cartao = " & varTipoCartaoEntrada & ", " & _
                "CODCAIXA = " & varCodCaixa & ", " & _
                "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "' " & _
                "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
                dbData.Execute sSQL
            
                'parcela 2
                sSQL = "UPDATE parcelas SET " & _
                "status = 1, " & _
                "valor_final = " & Replace(CCur(txtValorRest.Text), ",", ".") & ", " & _
                "pagamento = '" & Format$(Date, "yyyy-dd-MM") & "', " & _
                "hora = '" & Format(Now, ocHORA) & "', " & _
                "forma_pgto = '" & var_PAGAMENTO & "', " & _
                "tipo = 'OS', " & _
                "tipo_cartao = " & varTipoCartao & ", " & _
                "CODCAIXA = " & varCodCaixa & ", " & _
                "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "' " & _
                "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 2);"
                dbData.Execute sSQL

                'parcela 3 (terceira forma de pagamento, so "3 - FORMAS")
                If cboQuantForma.Text = "3 - FORMAS" Then
                    lNovoCod = lNovoCodBase + 2
                    sSQL = "INSERT INTO parcelas (codigo, cod_pedido, cod_os, numero, data, valor, VALOR_FINAL, DIAS_ATRAZO, JUROS, MULTA, DESCONTO, COD_FUNCIONARIO) VALUES (" & _
                       lNovoCod & ", " & txtCodPedido.Text & ", " & vCodOS & ", 3, '" & Format$(Date, "yyyy-dd-MM") & "', " & Replace(CCur(txtValorTerceira.Text), ",", ".") & ", " & Replace(CCur(txtValorTerceira.Text), ",", ".") & ", 0, 0, 0, 0, " & txtCodFuncAP.Text & ");"
                    dbData.Execute sSQL

                    sSQL = "UPDATE parcelas SET " & _
                    "status = 1, " & _
                    "valor_final = " & Replace(CCur(txtValorTerceira.Text), ",", ".") & ", " & _
                    "pagamento = '" & Format$(Date, "yyyy-dd-MM") & "', " & _
                    "hora = '" & Format(Now, ocHORA) & "', " & _
                    "forma_pgto = '" & var_PGTO_Terceira & "', " & _
                    "tipo = 'OS', " & _
                    "tipo_cartao = " & varTipoCartaoTerceira & ", " & _
                    "CODCAIXA = " & varCodCaixa & ", " & _
                    "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "' " & _
                    "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 3);"
                    dbData.Execute sSQL
                End If
                
                'txtHoraCompra.Text = ""
            End If
           
           'autonumeração das parcelas
           'lNovoCod = Autonumeracao_Parcelas
        
           'Criando as Parcelas
           'sSQL = "INSERT INTO parcelas (codigo, cod_pedido, cod_os, numero, data, valor) VALUES (" & _
           '   lNovoCod & ", " & txtCodPedido.Text & ", 1, '" & Format$(date, "yyyy-dd-MM") & "', " & Replace(CCur(txtTotalPecasServicos.Text), ",", ".") & ");"
           'dbData.Execute sSQL
           
           'Colocando a data da ultima compra
           ''execSQL "UPDATE CLIENTE SET Ultima_Compra = #" & Format(Date, "mm/dd/yyyy") & "# WHERE CODIGO = " & txtCodCliente.Text
           
        
           'dar baixa na parcela de entrada ou compra à vista
           'If lblEstornar.Caption = "ESTORNO" Then
           '   sSQL = "UPDATE parcelas SET " & _
            '  "status = 1, " & _
           '   "valor_final = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
           '   "pagamento = '" & Format$(date, "yyyy-dd-MM") & "', " & _
           '   "hora = '" & Format(txtHoraCompra, ocHORA) & "', " & _
           '   "forma_pgto = '" & var_PAGAMENTO & "', " & _
           '   "tipo = 'OS', " & _
           '   "tipo_cartao = " & varTipoCartao & ", " & _
           '   "CODCAIXA = " & varCodCaixa & ", " & _
           '   "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "' " & _
           '   "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
           'Else
           '   sSQL = "UPDATE parcelas SET " & _
           '   "status = 1, " & _
           '   "valor_final = " & Replace(CCur(txtTotalDesc.Text), ",", ".") & ", " & _
           '   "pagamento = '" & Format$(date, "yyyy-dd-MM") & "', " & _
           '   "hora = '" & Format(Now, ocHORA) & "', " & _
           '   "forma_pgto = '" & var_PAGAMENTO & "', " & _
           '   "tipo = 'OS', tipo_cartao = " & varTipoCartao & ", " & _
           '   "CODCAIXA = " & varCodCaixa & ", " & _
           '   "caixa = '" & IIf(StatusBar1.Panels(2).Text = "", "CAIXA01", StatusBar1.Panels(2).Text) & "' " & _
           '   "WHERE (cod_pedido = " & txtCodPedido.Text & ") AND (numero = 1);"
           'End If
           'dbData.Execute sSQL
           'txtHoraCompra.Text = ""

        'calcular itens do pedido
        'sSQL = "UPDATE pedidos_itens SET subtotal = preco * quantidade where (cod_pedido = " & txtCodPedido.Text & ")"
        'dbData.Execute sSQL
        
'DESATIVEI PARA ANALISAR DEPOIS COMO DAR DESCONTO, POIS O DESCONTO É PARA PEÇA E SERVIÇOS
        'If optDescRS.Value = True Then
        '    sSQL = "UPDATE pedidos_itens SET desconto = (subtotal * " & Replace(CDbl(txtDescItens.Text), ",", ".") & " / 100) where (cod_pedido = " & txtCodPedido.Text & ")"
        'Else
        '    sSQL = "UPDATE pedidos_itens SET desconto = (subtotal * " & Replace(CDbl(txtDesc.Text), ",", ".") & " / 100) where (cod_pedido = " & txtCodPedido.Text & ")"
        'End If
        'dbData.Execute sSQL
        
        'sSQL = "UPDATE pedidos_itens SET total = subtotal - desconto, data = '" & Format$(Date, "yyyy-dd-MM") & "' where (cod_pedido = " & txtCodPedido.Text & ")"
        'dbData.Execute sSQL
'DESATIVEI ATÉ AQUI
        
        'DESATIVEI 2026-07-07: estoque ja e debitado em cmdAdicionarPecas_Click (e devolvido em cmdRemoverPecas_Click);
        'manter esse loop aqui causaria debito duplicado ao finalizar.
        'Retirar da tabela PRODUTOS as QUANTIDADES mencionadas no grid
        'For i = 1 To Grid_Servicos.Rows - 1  'analizar essa linha
        '    If Grid_Servicos.TextMatrix(i, 2) = "PRODUTO" Then
        '        dbData.Execute "UPDATE produtos SET quant_estoque = quant_estoque - " & Replace(CDbl(Grid_Servicos.TextMatrix(i, 5)), ",", ".") & " WHERE (codigo = " & Grid_Servicos.TextMatrix(i, 10) & ");"
        '    End If
        'Next
        
        dbData.Execute "COMMIT TRANSACTION"
        bTrans = False
        FecharLogReaberturaOS Val(txtCodPedido.Text)

        If iCopiasAP <> 0 Then  'saber a quantidade de copias
           If bEntregaAP = True Then
              If ShowMsg("Desesa Imprimir o pedido para ENTREGAR?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
                 NumCopias = iCopiasAP + 1
              Else
                 NumCopias = iCopiasAP
              End If
           Else
              NumCopias = iCopiasAP
           End If
        Else
           NumCopias = "1"
        End If
        
        If bImprAP = True Then       'Confirma se vai ter impressão
           If bConfImprAP = True Then
              If ShowMsg("Desesa Imprimir o pedido?", vbQuestion + vbYesNo + vbDefaultButton1) = vbYes Then
                 For ii = 1 To NumCopias
                    Imprimir_Pedido
                 Next
              End If
           Else
              For ii = 1 To NumCopias
                 Imprimir_Pedido
              Next
           End If
        End If
End If

LimparObjetos_Entrada
LimparObjetos_Prazo
LimparGrid_Situacao
LimparTotais
txtCodOS.Text = ""
frmVendaFechamento.Visible = False
MostrarGrid_OS_Situacao
FormatarGrid_PecasServicos Nothing  'evita fantasma do frmVendaFechamento na area do grid
SSTab1.Tab = 1  'forca troca real de aba - evita frmVendaFechamento fantasma
SSTab1.Tab = 0

cmdFinalizar.Enabled = True

Exit Sub

TrataErroFinalizar:
Dim sErroFinalizar As String
sErroFinalizar = Err.Description
If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
cmdFinalizar.Enabled = True
MsgBox "Não foi possível finalizar a venda:" & vbCrLf & sErroFinalizar, vbCritical, "Erro ao Finalizar"

'If CAIXA_FECHADO = True Then
'Else
'    lblTipoPedido.Caption = ""
'    cmdFinalizarAvista.Enabled = True
'    cmdFinalizarPrazo.Enabled = True
'    cmdOrçamento.Enabled = True
'    cmdCancelarPedido.Enabled = True
'    cmdRemover.Enabled = True
'    cmdAvancado.Enabled = True
'    cmdInfProduto.Enabled = True
'    Grid.Enabled = True
'    txtCodBarra.Enabled = True
'    txtValor.Enabled = True
'    txtQuant.Enabled = True
'    txtTotal.Enabled = True
'End If

End Sub

Private Sub Calcular_Parcelas2()
'If txtTotalDesc.Text = "0,00" Or txtValorRest.Text = "0,00" Or cboQuantParc.Text = "" Then Exit Sub

Dim var_ValorRest As Currency
Dim QUANT As Integer
Dim RESULTADO As Currency

var_ValorRest = txtValorRest.Text
If cboQuantParc.Text = "0" Then cboQuantParc.Text = "1"
QUANT = cboQuantParc.Text

RESULTADO = CCur(var_ValorRest / QUANT)
txtValorParc = Format(RESULTADO, ocMONEY)
End Sub
Private Sub cmdFinalizarAP_Click()
If cboTipoOS.Text <> "CONSERTO" Then MsgBox "Somente é possivel geral financeiro para uma OS de conserto!", vbInformation, "Aviso do Sistema": SSTab1.Tab = 1: cboTipoOS.SetFocus: Exit Sub
If txtTotalPecasServicos.Text = "" Or txtTotalPecasServicos.Text = "0,00" Then Exit Sub
Dim varTipoPgto As String
Dim varTipoCartao As String

'reconsulta o caixa na hora do clique: o estado lido ao abrir a OS pode estar velho (caixa aberto/fechado depois)
Verificar_Caixa
If CAIXA_FECHADO Then
    MsgBox "Caixa Fechado"
    Exit Sub
End If

If CaixaAntigoVencido() Then
    MsgBox "Caixa antigo aberto (" & Format(vDataAberturaCaixa, "dd/mm/yy") & ")! Feche o caixa antigo antes de vender.", vbExclamation, "Aviso do Sistema"
    Exit Sub
End If

If Not RelogioConfere() Then Exit Sub

cboTipoPgto.Text = "À PRAZO"
frmVendaFechamento.Visible = True
vSlotForma = 2
vFormaRapida2Ant = False
vOutros1 = False: vOutros2 = False: vOutros3 = False
If vCodFunc <> 0 Then txtCodFuncAP.Text = vCodFunc   'funcionario do pagamento = usuario logado (pode trocar)
LimparObjetos_Prazo
txtSubtotal.Text = txtSubtotalGeral.Text
optDescRS.Value = True
txtDesc.Text = txtDescGeral.Text
txtAcresc.Text = FormatNumber(0, 2)

'If lblEstornar.Caption = "ESTORNO" Then
'    sSQL = "SELECT * FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
 '   Set r = dbData.OpenRecordset(sSQL)
    
'    'If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
'    'txtCodCliente.Text = ""
    
'    If Not r.EOF Then
'        If r("TIPO_PEDIDO") = "ORÇAMENTO" Then
'            mskInicio.Text = Format(Date, "dd/mm/yy")
'            mskTermino.Text = Format(Date, "dd/mm/yy")
'            txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
'        Else
'            txtDataCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
'            'txtHoraCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
'            mskInicio.Text = Format(r("data_compra"), "dd/mm/yy")
'            mskTermino.Text = Format(r("data_compra"), "dd/mm/yy")
'        End If
        
'        txtCodFuncAP.Text = ValidateNull(r("cod_funcionario"))
'        txtCodCliente.Text = ValidateNull(r("COD_CLIENTE"))
'        'lblTipoPedido.Caption = ValidateNull(r("tipo_pedido"))
'        varTipoPgto = ValidateNull(r("pagamento"))
'        varTipoCartao = ValidateNull(r("TIPO_CARTAO"))
        
'        If r("TIPO_DESC") = "P" Then
'            optDescPorc.Value = True
'        Else
'            optDescRS.Value = True
'        End If
        
'        txtDesc.Text = FormatNumber(r("VALOR_DESC"), 3)

'         If varTipoPgto = "DINHEIRO" Then
'             cboformaPgto.Text = "1 - DINHEIRO"
'         ElseIf varTipoPgto = "PROMISSORIA" Then
'             cboformaPgto.Text = "2 - PROMISSÓRIA"
'         ElseIf varTipoPgto = "CARTAO" And varTipoCartao = "D" Then
'             cboformaPgto.Text = "3 - CARTÃO - DÉBITO"
'         ElseIf varTipoPgto = "CARTAO" And varTipoCartao = "C" Then
'             cboformaPgto.Text = "4 - CARTÃO - CRÉDITO"
'         ElseIf varTipoPgto = "CHEQUE" Then
'             cboformaPgto.Text = "5 - CHEQUE"
'         ElseIf varTipoPgto = "BOLETO" Then
'             cboformaPgto.Text = "6 - BOLETO"
'         ElseIf varTipoPgto = "FINANCEIRA" Then
'             cboformaPgto.Text = "9 - FINANCEIRA"
'         End If
         
'        cboformaPgto.Text = "1 - DINHEIRO"
'        cboQuantForma.Text = "1 - FORMA"
'
'        txtRecebido.SetFocus
'    End If
'        Calcular_Desconto
'        'Calcular_Prazo
'Else
    
    cboFormaPgto.Text = "2 - PROMISSÓRIA"
    cboQuantForma.Text = "1 - SEM ENTRADA"
    optDescPorc.Value = False
    optDescPorc.Value = True
    cboQuantForma_LostFocus
    
    'limpar campo funcionario
    'If varLoginFunc <> "" Then
       'If varLoginFunc = "2" Then
          'If lblEstornar.Caption <> "ESTORNO" Then
          '   txtCodFuncAP.Text = ""
          '   txtFuncAP.Text = ""
          '   txtCodFuncAP.SetFocus
          'Else
          '   'cboCliente.SetFocus
          'End If
       'Else
          'cboCliente.SetFocus
       'End If
    'End If
    
    'If lblEstornar.Caption = "ESTORNO" Then
    
        mskInicio.Text = Format(Date, "dd/mm/yy")
        mskTermino.Text = Format(Date, "dd/mm/yy")
        'optDescPorc.Value = True
        'cboCliente.Text = ""
        'BuscarClienteConsumidor
        Mostrar_Desconto
        Calcular_Desconto
        'Calcular_Prazo
        'If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
        'If varLoginFunc = "2" Then txtFuncAP.Text = ""
        'If varLoginFunc = "2" Then txtCodFuncAP.SetFocus Else txtRecebido.SetFocus
    
    'HabilitaObjetosVenda True
'End If

cmdFinalizarAV.Enabled = False
cmdFinalizarAP.Enabled = False
'cmdOrçamento.Enabled = False
'cmdCancelarPedido.Enabled = False
'cmdRemover.Enabled = False
'cmdAvancado.Enabled = False
'cmdInfProduto.Enabled = False
'Grid.Enabled = False
'txtCodBarra.Enabled = False
'txtValor.Enabled = False
'txtQuant.Enabled = False
'txtTotal.Enabled = False
If txtDescGeral > 0 Then
    txtDesc.Text = txtDescGeral.Text
    txtDesc.Enabled = False
    optDescRS.Value = True
    optDescRS.Enabled = False
    optDescPorc.Enabled = False
    txtCodFuncAP.SetFocus
Else
    txtDesc.Text = "0"
    txtDesc.Enabled = True
    optDescRS.Value = True
    optDescRS.Enabled = True
    optDescPorc.Enabled = True
    txtCodFuncAP.SetFocus
End If

'Calcular_Desconto
Calcular_Parcelas
Calcular_Prazo
cmdFinalizar.Enabled = True
AtualizarFormaRapida
End Sub

Private Sub cmdFinalizarAV_Click()
If cboTipoOS.Text <> "CONSERTO" Then MsgBox "Somente é possivel geral financeiro para uma OS de conserto!", vbInformation, "Aviso do Sistema": SSTab1.Tab = 1: cboTipoOS.SetFocus: Exit Sub

Dim varTipoPgto As String
Dim varTipoCartao As String

'reconsulta o caixa na hora do clique: o estado lido ao abrir a OS pode estar velho (caixa aberto/fechado depois)
Verificar_Caixa
If CAIXA_FECHADO Then
    MsgBox "Caixa Fechado"
    Exit Sub
End If

If CaixaAntigoVencido() Then
    MsgBox "Caixa antigo aberto (" & Format(vDataAberturaCaixa, "dd/mm/yy") & ")! Feche o caixa antigo antes de vender.", vbExclamation, "Aviso do Sistema"
    Exit Sub
End If

If Not RelogioConfere() Then Exit Sub

If txtTotalPecasServicos.Text = "" Or txtTotalPecasServicos.Text = "0,00" Then Exit Sub
cboTipoPgto.Text = "À VISTA"
frmVendaFechamento.Visible = True
vSlotForma = 2
vFormaRapida2Ant = False
vOutros1 = False: vOutros2 = False: vOutros3 = False
If vCodFunc <> 0 Then txtCodFuncAP.Text = vCodFunc   'funcionario do pagamento = usuario logado (pode trocar)
LimparObjetos_Prazo
txtSubtotal.Text = txtSubtotalGeral.Text
txtAcresc.Text = FormatNumber(0, 2)

'If lblEstornar.Caption = "ESTORNO" Then
'    sSQL = "SELECT * FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
 '   Set r = dbData.OpenRecordset(sSQL)
    
'    'If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
'    'txtCodCliente.Text = ""
    
'    If Not r.EOF Then
'        If r("TIPO_PEDIDO") = "ORÇAMENTO" Then
'            mskInicio.Text = Format(Date, "dd/mm/yy")
'            mskTermino.Text = Format(Date, "dd/mm/yy")
'            txtDataCompra.Text = Format(Date, "dd/mm/yyyy")
'        Else
'            txtDataCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
'            'txtHoraCompra.Text = Format(r("data_compra"), "dd/mm/yyyy")
'            mskInicio.Text = Format(r("data_compra"), "dd/mm/yy")
'            mskTermino.Text = Format(r("data_compra"), "dd/mm/yy")
'        End If
        
'        txtCodFuncAP.Text = ValidateNull(r("cod_funcionario"))
'        txtCodCliente.Text = ValidateNull(r("COD_CLIENTE"))
'        'lblTipoPedido.Caption = ValidateNull(r("tipo_pedido"))
'        varTipoPgto = ValidateNull(r("pagamento"))
'        varTipoCartao = ValidateNull(r("TIPO_CARTAO"))
        
'        If r("TIPO_DESC") = "P" Then
'            optDescPorc.Value = True
'        Else
'            optDescRS.Value = True
'        End If
        
'        txtDesc.Text = FormatNumber(r("VALOR_DESC"), 3)

'         If varTipoPgto = "DINHEIRO" Then
'             cboformaPgto.Text = "1 - DINHEIRO"
'         ElseIf varTipoPgto = "PROMISSORIA" Then
'             cboformaPgto.Text = "2 - PROMISSÓRIA"
'         ElseIf varTipoPgto = "CARTAO" And varTipoCartao = "D" Then
'             cboformaPgto.Text = "3 - CARTÃO - DÉBITO"
'         ElseIf varTipoPgto = "CARTAO" And varTipoCartao = "C" Then
'             cboformaPgto.Text = "4 - CARTÃO - CRÉDITO"
'         ElseIf varTipoPgto = "CHEQUE" Then
'             cboformaPgto.Text = "5 - CHEQUE"
'         ElseIf varTipoPgto = "BOLETO" Then
'             cboformaPgto.Text = "6 - BOLETO"
'         ElseIf varTipoPgto = "FINANCEIRA" Then
'             cboformaPgto.Text = "9 - FINANCEIRA"
'         End If
         
'        cboformaPgto.Text = "1 - DINHEIRO"
'        cboQuantForma.Text = "1 - FORMA"
'
'        txtRecebido.SetFocus
'    End If
'        Calcular_Desconto
'        'Calcular_Prazo
'Else
    
    cboFormaPgto.Text = "1 - DINHEIRO"
    cboQuantForma.Text = "1 - FORMA"
    optDescPorc.Value = False
    optDescPorc.Value = True
    cboQuantForma_LostFocus
    
    'limpar campo funcionario
    'If varLoginFunc <> "" Then
       'If varLoginFunc = "2" Then
          'If lblEstornar.Caption <> "ESTORNO" Then
          '   txtCodFuncAP.Text = ""
          '   txtFuncAP.Text = ""
          '   txtCodFuncAP.SetFocus
          'Else
          '   'cboCliente.SetFocus
          'End If
       'Else
          'cboCliente.SetFocus
       'End If
    'End If
    
    'If lblEstornar.Caption = "ESTORNO" Then
    
        mskInicio.Text = Format(Date, "dd/mm/yy")
        mskTermino.Text = Format(Date, "dd/mm/yy")
        'optDescPorc.Value = True
        'cboCliente.Text = ""
        'BuscarClienteConsumidor
        Mostrar_Desconto
        Calcular_Desconto
        'Calcular_Prazo
        'If varLoginFunc = "2" Then txtCodFuncAP.Text = ""
        'If varLoginFunc = "2" Then txtFuncAP.Text = ""
        'If varLoginFunc = "2" Then txtCodFuncAP.SetFocus Else txtRecebido.SetFocus
    
    'HabilitaObjetosVenda True
'End If

cmdFinalizarAV.Enabled = False
cmdFinalizarAP.Enabled = False
'cmdOrçamento.Enabled = False
'cmdCancelarPedido.Enabled = False
'cmdRemover.Enabled = False
'cmdAvancado.Enabled = False
'cmdInfProduto.Enabled = False
'Grid.Enabled = False
'txtCodBarra.Enabled = False
'txtValor.Enabled = False
'txtQuant.Enabled = False
'txtTotal.Enabled = False
If txtDescGeral > 0 Then
    txtDesc.Text = txtDescGeral.Text
    txtDesc.Enabled = False
    optDescRS.Value = True
    optDescRS.Enabled = False
    optDescPorc.Enabled = False
Else
    txtDesc.Text = "0"
    txtDesc.Enabled = True
    optDescRS.Value = True
    optDescRS.Enabled = True
    optDescPorc.Enabled = True
End If
Calcular_Desconto
Calcular_Parcelas
Calcular_Prazo
cmdFinalizar.Enabled = True
End Sub

'Marca como concluido o registro de reabertura (Pedidos_Reabertura) quando a OS reaberta e finalizada de novo no financeiro
Private Sub FecharLogReaberturaOS(ByVal lCodPedido As Long)
On Error Resume Next
If lCodPedido > 0 Then dbData.Execute "UPDATE Pedidos_Reabertura SET STATUS_PEDIDO = 1 WHERE (COD_PEDIDO = " & lCodPedido & ") AND (STATUS_PEDIDO = 0);"
End Sub

'Reabre no financeiro uma OS ja fechada (status_os = 1): volta para EM EXECUCAO / financeiro ABERTO; DATA_TERMINO e HORA_TERMINO ficam como estao
'(a proxima finalizacao grava a data nova no lugar).
'Estoque NAO e mexido: o estoque das pecas e debitado em cmdAdicionarPecas_Click e devolvido em cmdRemoverPecas_Click,
'nunca ao finalizar. Bloqueia se houver nota fiscal/NFCe ativa, caixa ja fechado ou parcela quitada em outro dia.
'Mesma permissao que o PDV exige para reabrir venda (Usuario_Acessos, Cod_Permissao 1 = ABRIR VENDA); vCodFunc e o Usuario.Codigo do login
Private Function UsuarioPodeReabrirOS() As Boolean
UsuarioPodeReabrirOS = (Val(SQLExecutaRetorno("SELECT COUNT(*) AS qtd FROM Usuario_Acessos WHERE (Cod_Usuario = " & vCodFunc & ") AND (Cod_Permissao = 1);", "qtd", "0")) > 0)
End Function

Private Sub cmdReabrir_Click()
Dim rR As ADODB.Recordset
Dim lCodOS As Long, lCodPedido As Long
Dim curTotal As Currency
Dim sLoginR As String, sErroR As String, sNFSeR As String
Dim bTransR As Boolean

If optFinanceiroFechado.Value = False Then Exit Sub
If Grid_OS.Row < 1 Then Exit Sub
If Not UsuarioPodeReabrirOS() Then
    MsgBox "Você não tem permissão para reabrir (ABRIR VENDA)!" & vbCrLf & "Consulte o gerente.", vbInformation, "Aviso do Sistema"
    Exit Sub
End If
lCodOS = Val(Grid_OS.TextMatrix(Grid_OS.Row, 0))
If lCodOS = 0 Then Exit Sub

Set rR = dbData.OpenRecordset("SELECT cod_pedido, ISNULL(status_os, 0) AS st, ISNULL(total, 0) AS tot FROM os WHERE (cod_os = " & lCodOS & ");")
If rR.EOF Then
    rR.Close: Set rR = Nothing
    MsgBox "OS não encontrada!", vbInformation, "Aviso do Sistema"
    Exit Sub
End If
lCodPedido = Val(ValidateNull(rR("cod_pedido")))
curTotal = CCur(ValidateNull(rR("tot")))
If Val(ValidateNull(rR("st"))) <> 1 Then
    rR.Close: Set rR = Nothing
    MsgBox "Essa OS não está fechada no financeiro!", vbInformation, "Aviso do Sistema"
    MostrarGrid_OS_Situacao
    DesabilitarBotoesOS
    Exit Sub
End If
rR.Close
Set rR = Nothing

'nota fiscal / NFCe ativa vinculada: precisa ser cancelada antes
If Val(SQLExecutaRetorno("SELECT COUNT(*) AS qtd FROM TbNFCe WHERE (Num_OS_VD_Origem = " & lCodPedido & ") AND (ISNULL(NFCeCancelada, 0) = 0) AND (ISNULL(Inutilizada, 0) = 0);", "qtd", "0")) > 0 Or _
   Val(SQLExecutaRetorno("SELECT COUNT(*) AS qtd FROM NotaFiscal WHERE (Cod_Pedido = " & lCodPedido & ") AND (ISNULL(Cancelada, 0) = 0);", "qtd", "0")) > 0 Then
    MsgBox "Essa OS possui NFe/NFCe vinculada que não está cancelada!" & vbCrLf & vbCrLf & "Cancele a nota fiscal antes de reabrir a OS.", vbExclamation, "Aviso do Sistema"
    Exit Sub
End If

'NFS-e (servicos) da OS que nao foi cancelada (rascunho, autorizada ou pendente)
sNFSeR = NFSe_DaOS(lCodOS)
If sNFSeR <> "" Then
    MsgBox "Essa OS está na NFS-e " & sNFSeR & " (não cancelada)!" & vbCrLf & vbCrLf & "Cancele a NFS-e (ou exclua o rascunho) no menu NFS-e antes de reabrir a OS.", vbExclamation, "Aviso do Sistema"
    Exit Sub
End If

'o caixa onde o financeiro foi recebido precisa estar aberto
If Val(SQLExecutaRetorno("SELECT COUNT(*) AS qtd FROM parcelas p WHERE (p.cod_os = " & lCodOS & ") AND (p.CODCAIXA IS NOT NULL) AND NOT EXISTS (SELECT 1 FROM caixa_dia c WHERE (c.CODCAIXA = p.CODCAIXA) AND (c.CAIXA = p.CAIXA) AND (c.STATUS = 0));", "qtd", "0")) > 0 Then
    MsgBox "O caixa onde essa OS foi recebida já está fechado!" & vbCrLf & vbCrLf & "Não é possível reabrir uma OS de caixa fechado.", vbExclamation, "Aviso do Sistema"
    Exit Sub
End If

'parcela quitada depois do dia do fechamento: reabrir apagaria um recebimento de outro dia
If Val(SQLExecutaRetorno("SELECT COUNT(*) AS qtd FROM parcelas p INNER JOIN pedidos pd ON pd.cod_pedido = p.cod_pedido WHERE (p.cod_os = " & lCodOS & ") AND (p.STATUS = 1) AND (p.PAGAMENTO IS NOT NULL) AND (CONVERT(VARCHAR(8), p.PAGAMENTO, 112) <> CONVERT(VARCHAR(8), pd.data_compra, 112));", "qtd", "0")) > 0 Then
    MsgBox "Essa OS possui parcela quitada em outro dia!" & vbCrLf & vbCrLf & "Não é possível reabrir: o recebimento já foi lançado no caixa de outro dia.", vbExclamation, "Aviso do Sistema"
    Exit Sub
End If

If ShowMsg("Reabrir a OS " & Format(lCodOS, "0000") & " no financeiro?" & vbCrLf & vbCrLf & _
           "As parcelas e os recebimentos dessa OS serão apagados e a OS volta para EM EXECUÇÃO (financeiro ABERTO)." & vbCrLf & _
           "O estoque das peças não é alterado.", vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub

'login de quem reabriu (para o registro de reaberturas)
sLoginR = SQLExecutaRetorno("SELECT nome FROM funcionario WHERE (codigo = " & vCodFunc & ");", "nome", "")

On Error GoTo ErrReabrirOS
dbData.Execute "BEGIN TRANSACTION"
bTransR = True

dbData.Execute "DELETE FROM parcelas WHERE (cod_os = " & lCodOS & ");"
dbData.Execute "UPDATE os SET status_os = 0, status = 'EM EXECUÇÃO', tipo_pagamento = NULL, pagamento = NULL, entrada = 0 WHERE (cod_os = " & lCodOS & ");"
dbData.Execute "UPDATE pedidos SET status_pedido = 0, reaberto = 1, entrada = 0 WHERE (cod_pedido = " & lCodPedido & ");"
dbData.Execute "INSERT INTO Pedidos_Reabertura (COD_USUARIO, LOGIN, VLR_PEDIDO, DATA, HORA, CANCELADO, COD_PEDIDO, STATUS_PEDIDO) VALUES (" & vCodFunc & ", '" & Replace(sLoginR, "'", "''") & "', " & Replace(CStr(curTotal), ",", ".") & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), '" & Format(Now, ocHORA) & "', 0, " & lCodPedido & ", 0);"

dbData.Execute "COMMIT TRANSACTION"
bTransR = False
On Error GoTo 0

optFinanceiroAberto.Value = True   'atualiza o grid e os botoes (a OS passa a aparecer no financeiro aberto)
MsgBox "OS " & Format(lCodOS, "0000") & " reaberta: voltou para EM EXECUÇÃO." & vbCrLf & "Termine a OS novamente para gerar o financeiro.", vbInformation, "Aviso do Sistema"
Exit Sub

ErrReabrirOS:
sErroR = Err.Description
On Error Resume Next
If bTransR Then dbData.Execute "ROLLBACK TRANSACTION"
On Error GoTo 0
MsgBox "Não foi possível reabrir a OS:" & vbCrLf & sErroR, vbCritical, "Erro ao Reabrir"
End Sub

Private Sub cmdFinanceiroOS_Click()
Dim posit As Long
posit = Grid_OS.Row
txtCodOS.Text = ""
txtCodOS.Text = (Grid_OS.TextMatrix(Grid_OS.Row, 0))
SSTab1.Tab = 2
Dim iColStatusFin As Integer
Dim iColFinanceiroFin As Integer
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    iColStatusFin = 2
    iColFinanceiroFin = 3
Else
    iColStatusFin = 1
    iColFinanceiroFin = 2
End If
If (Trim(Grid_OS.TextMatrix(posit, iColStatusFin))) = ("TERMINADO") Then
    If (Trim(Grid_OS.TextMatrix(posit, iColFinanceiroFin))) = ("ABERTO") Then
        cmdFinalizarAP.Enabled = True
        cmdFinalizarAV.Enabled = True
    End If
End If
End Sub

Private Sub cmdGerarEntrada_Click()
'On Error GoTo TrataErro

If txtCodFuncionario.Text = "" Then
   ShowMsg "Faltou escolher o recepcionista!", vbInformation
   cboFuncionario.SetFocus
   Exit Sub
End If

'If Not IsDate(mskHoraSaida.Text) = True Then
'   ShowMsg "Falta a hora de previsão de saída!", vbInformation
'   mskHoraSaida.SetFocus
'   Exit Sub
'End If
If Not IsDate(mskHoraSaida.Text) = True Then mskHoraSaida.Text = "00:00"
'If txtKM.Text = "" Then ShowMsg "Quilometragem não especificada", vbInformation, "Aviso do Sistema": txtKM.SetFocus: Exit Sub

If txtCodCliente.Text = "" Then
   ShowMsg "Cliente não encontra-se cadastrado no sistema", vbInformation
   cboCliente.SetFocus
   Exit Sub
End If

If txtCodFuncionario.Text = "" Then
   ShowMsg "Funcionário não encontra-se cadastrado no sistema", vbInformation
   cboFuncionario.SetFocus
   Exit Sub
End If

'OS
If Not Atualizar_Dados_OS Then
   ShowMsg "Não foi possível atualizar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
   Exit Sub
End If

'alterar dados do pedido
dbData.Execute "UPDATE pedidos SET cod_cliente = " & txtCodCliente.Text & ", cod_funcionario = " & txtCodFuncionario.Text & ", data_entrega = CONVERT(DATETIME, '" & Format(StatusBar1.Panels(5).Text, ocDATA) & "', 103), data_compra = CONVERT(DATETIME, '" & Format(StatusBar1.Panels(5).Text, ocDATA) & "', 103) WHERE (cod_pedido = " & txtCodPedido.Text & ");"

'Equipamento
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    dbData.Execute "UPDATE OS_Equipamento_Auto SET fabricante = '" & cboFabricante.Text & "', modelo = '" & cboModelo.Text & "', placa = '" & txtPlaca.Text & "', ano = '" & txtAno.Text & "', km = '" & txtKM.Text & "',  CHASSI = '" & txtChassi.Text & "', COR = '" & cboCor.Text & "', TANQUE = '" & cboTanque.Text & "', PARECER_CLIENTE = '" & txtPareceCliente.Text & "' WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Recapadora" Then
    dbData.Execute "UPDATE OS_Equipamento_Auto SET fabricante = '" & cboFabricante.Text & "', modelo = '" & cboModelo.Text & "', placa = '" & txtPlaca.Text & "', ano = '" & txtAno.Text & "', km = '" & txtKM.Text & "',  CHASSI = '" & txtChassi.Text & "', COR = '" & cboCor.Text & "', TANQUE = '" & cboTanque.Text & "', PARECER_CLIENTE = '" & txtPareceCliente.Text & "' WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "UPDATE OS_Equipamento SET fabricante = '" & cboFabricante.Text & "', modelo = '" & cboModelo.Text & "', equipamento = '" & cboTanque.Text & "', PARECER_CLIENTE = '" & txtPareceCliente.Text & "' WHERE (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Comunicação Visual" Then
    'dbData.Execute "UPDATE OS_Equipamento SET fabricante = '" & cboFabricante.Text & "', modelo = '" & cboModelo.Text & "', equipamento = '" & cboTanque.Text & "', PARECER_CLIENTE = '" & txtPareceCliente.Text & "' WHERE (cod_os = " & txtCodOS.Text & ");"
End If

If vVisitaAtiva > 0 Then VincularVisitaOS
cmdGerarEntrada.Enabled = False
cmdCancelarEntrada.Enabled = False
cmdNovo.Enabled = True
''MostrarGrid_OS

LimparObjetos_Entrada
LimparObjetos_Servicos
LimparObjetos_Pecas
txtCodOS.Text = ""
txtCodPedido.Text = ""
MostrarGrid_OS_Situacao
Form_Load
   
'TrataErro:
   'If Err.Number = 3022 Then
   '   MsgBox "DADOS DUPLICADO!" & vbCrLf & "Verifique se já está cadastrado.", vbInformation, "Aviso do Sistema"
   '   Exit Sub
   'End If
End Sub

Private Sub ImprimirEntrada()
frmSecundario.Enabled = True
cmdGerarEntrada.Enabled = False
cmdCancelarEntrada.Enabled = False
cmdAlterar.Enabled = False
cmdApagar.Enabled = False
cmdNovo.Enabled = True

txtCodOS.Text = ""
txtCodOS.Text = (Grid_OS.TextMatrix(Grid_OS.Row, 0))

menu_Impressao_Entrada_Click
End Sub

Private Sub cmdImpEntrada2_Click()
menu_Impressao_Entrada_Click
End Sub

Private Sub cmdImpOrcamento1_Click()
SaidaDocumento 1
End Sub

Private Sub cmdImpPedido1_Click()
SaidaDocumento 2
End Sub

Private Sub cmdImpEntrada1_Click()
SaidaDocumento 3
End Sub

Private Sub cmdImpGarantia1_Click()
SaidaDocumento 4
End Sub

'Tela de saida do documento. nTipo: 1 = Orcamento, 2 = Pedido, 3 = Entrada, 4 = Garantia
Private Sub SaidaDocumento(ByVal nTipo As Integer)
Dim nEscolha As Integer

If Grid_OS.Row < 1 Then Exit Sub
If Val(Grid_OS.TextMatrix(Grid_OS.Row, 0)) = 0 Then Exit Sub

nEscolha = frmSaidaDocumento.Perguntar()
Unload frmSaidaDocumento

Select Case nEscolha
    Case 1  'Imprimir
        varImpPDF = False
        sPDFImpressoraEmail = ""
        EmitirDocumento nTipo
    Case 2  'Gerar PDF (Impressora PDF, com Salvar Como)
        GerarPDFDocumento nTipo
    Case 3  'Enviar por e-mail
        EnviarDocumentoPorEmail nTipo
    Case 4  'Enviar por WhatsApp
        EnviarDocumentoPorWhatsApp nTipo
End Select
End Sub

'Impressao normal (impressora do config.ini)
Private Sub EmitirDocumento(ByVal nTipo As Integer)
Select Case nTipo
    Case 1: ImprimirOrcamento
    Case 2: ImprimirPedido
    Case 3: ImprimirEntrada
    Case 4: ImprimirGarantia
End Select
End Sub

'Imprime o documento na impressora escolhida para PDF (Orcamento/Pedido usam as rotinas PDF existentes)
Private Sub ImprimirDocumentoPDF(ByVal nTipo As Integer)
Select Case nTipo
    Case 1: GerarOrcamentoPDF
    Case 2: GerarPedidoPDF
    Case 3: ImprimirEntrada
    Case 4: ImprimirGarantia
End Select
End Sub

'Tabela de servicos da OS conforme o tipo de OS
Private Function TabelaServicosDoTipo() As String
If vTipoOS = "Recapadora" Then
    TabelaServicosDoTipo = "OS_Servicos_recapadora"
ElseIf vTipoOS = "Comunicação Visual" Then
    TabelaServicosDoTipo = "OS_Servicos_Comunicacao"
Else
    TabelaServicosDoTipo = "OS_Servicos_Auto"
End If
End Function

'Soma dos subtotais dos itens da OS (servicos + pecas do pedido), antes dos descontos. 0 se nao conseguir somar.
Private Function SomaSubtotalItens(ByVal lCodOS As Long, ByVal lCodPedido As Long) As Currency
Dim sSQL As String

On Error GoTo semSoma
sSQL = "SELECT (SELECT ISNULL(SUM(subtotal), 0) FROM " & TabelaServicosDoTipo() & " WHERE (cod_os = " & lCodOS & ")) + " & _
       "(SELECT ISNULL(SUM(subtotal), 0) FROM pedidos_itens WHERE (cod_pedido = " & lCodPedido & ")) AS soma"
SomaSubtotalItens = CCur(SQLExecutaRetorno(sSQL, "soma", "0"))
semSoma:
Err.Clear
End Function

'Subtotal do documento = soma dos subtotais dos itens da OS que esta sendo impressa (antes dos descontos), igual ao Subtotal da tela.
'A OS e o pedido vem de vCodOS/codPedido (os mesmos que a rotina de impressao usou para montar o relatorio). Antes
'olhava a linha selecionada do Grid_OS: ao imprimir a OS recem-finalizada (ou pelo cmdImpOrcamento2/cmdImpPedido2,
'que usam a OS da tela) a linha do grid era de outra OS e o Subtotal saia somado com os itens dela.
'vFallback = OS.SUBTOTAL, usado se nao for possivel somar os itens (OS antigas gravaram o subtotal ja com desconto).
Private Function SubtotalItensDocumento(ByVal vFallback As Variant) As Currency
Dim cSoma As Currency

If IsNull(vFallback) Then vFallback = 0
SubtotalItensDocumento = CCur(vFallback)
cSoma = SomaSubtotalItens(Val(vCodOS), Val(codPedido))
If cSoma > 0 Then SubtotalItensDocumento = cSoma
End Function

Private Function ImpressoraInstalada(ByVal sNome As String) As Boolean
Dim Prt As Printer

For Each Prt In Printers
    If Prt.DeviceName = sNome Then
        ImpressoraInstalada = True
        Exit For
    End If
Next
End Function

'Gerar PDF: "Impressora PDF" (Salvar Como)
Private Sub GerarPDFDocumento(ByVal nTipo As Integer)
If nTipo >= 3 Then
    'Entrada e Garantia nao tem rotina PDF propria: usa a mesma impressao apontada para a Impressora PDF
    If Not ImpressoraInstalada("Impressora PDF") Then
        MsgBox "Não foi encontrada nenhuma impressora chamada ""Impressora PDF"" instalada neste computador." & vbCrLf & vbCrLf & "Entre em contato com o suporte para instalar a Impressora PDF.", vbExclamation, "Impressora PDF não encontrada"
        Exit Sub
    End If
    sPDFImpressoraEmail = "Impressora PDF"
End If
ImprimirDocumentoPDF nTipo
sPDFImpressoraEmail = ""
varImpPDF = False
End Sub

'Codigo do cliente da OS selecionada no Grid_OS (OS.COD_CLIENTE; se vazio, pelo pedido)
Private Function CodClienteDaLinhaOS() As Long
Dim iCol As Integer
Dim lCli As Long

lCli = Val(SQLExecutaRetorno("SELECT COD_CLIENTE FROM OS WHERE (COD_OS = " & Val(Grid_OS.TextMatrix(Grid_OS.Row, 0)) & ")", "COD_CLIENTE", "0"))
If lCli = 0 Then
    If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
        iCol = 7
    Else
        iCol = 6
    End If
    lCli = Val(SQLExecutaRetorno("SELECT COD_CLIENTE FROM pedidos WHERE (COD_PEDIDO = " & Val(Grid_OS.TextMatrix(Grid_OS.Row, iCol)) & ")", "COD_CLIENTE", "0"))
End If
CodClienteDaLinhaOS = lCli
End Function

'Gera o PDF do documento em silencio (impressora do config.ini) e envia por e-mail
Private Sub EnviarDocumentoPorEmail(ByVal nTipo As Integer)
Dim sImp As String
Dim sArq As String
Dim sMsg As String
Dim sEmail As String
Dim sEmailCad As String
Dim sAssunto As String
Dim sTexto As String
Dim lCli As Long
Dim lOS As Long
Dim bPronto As Boolean

lOS = Val(Grid_OS.TextMatrix(Grid_OS.Row, 0))
lCli = CodClienteDaLinhaOS()
sImp = PDFEmail_Impressora()
sArq = PDFEmail_Arquivo()

If sImp = "" Then
    Call PDFEmail_Preparar(sImp, sArq, sMsg)   'monta a mensagem de configuracao ausente
    MsgBox sMsg, vbExclamation, "Enviar por e-mail"
    Exit Sub
End If

sEmailCad = PDFEmail_EmailCliente(lCli)
sEmail = PDFEmail_PedirEmail(sEmailCad)
If sEmail = "" Then Exit Sub

If Not PDFEmail_Preparar(sImp, sArq, sMsg) Then
    MsgBox sMsg, vbExclamation, "Enviar por e-mail"
    Exit Sub
End If

If Not ImpressoraInstalada(sImp) Then
    MsgBox "A impressora """ & sImp & """ não foi encontrada neste computador.", vbExclamation, "Enviar por e-mail"
    Exit Sub
End If

Screen.MousePointer = vbHourglass
sPDFImpressoraEmail = sImp
bSemPrevia = True
ImprimirDocumentoPDF nTipo
bSemPrevia = False
sPDFImpressoraEmail = ""
varImpPDF = False
bPronto = PDFEmail_Aguardar(sArq, 40)
Screen.MousePointer = vbDefault

If Not bPronto Then
    MsgBox "O PDF não foi gerado. Verifique a impressora """ & sImp & """ e tente novamente.", vbExclamation, "Enviar por e-mail"
    Exit Sub
End If

Select Case nTipo
    Case 1
        sAssunto = "Orçamento da Ordem de Serviço Nº " & lOS
        sTexto = "Segue em anexo o orçamento da ordem de serviço nº " & lOS & "."
    Case 2
        sAssunto = "Pedido da Ordem de Serviço Nº " & lOS
        sTexto = "Segue em anexo o pedido da ordem de serviço nº " & lOS & "."
    Case 3
        sAssunto = "Entrada da Ordem de Serviço Nº " & lOS
        sTexto = "Segue em anexo a entrada da ordem de serviço nº " & lOS & "."
    Case Else
        sAssunto = "Termo de Garantia - Ordem de Serviço Nº " & lOS
        sTexto = "Segue em anexo o termo de garantia da ordem de serviço nº " & lOS & "."
End Select

Screen.MousePointer = vbHourglass
If PDFEmail_Enviar(sEmail, sArq, sAssunto, sTexto) Then
    Screen.MousePointer = vbDefault
    If LCase$(sEmail) <> LCase$(sEmailCad) Then
        If PDFEmail_AtualizarCliente(lCli, sEmail) Then
            MsgBox "PDF enviado para " & sEmail & "." & vbCrLf & "O e-mail do cliente foi atualizado no cadastro.", vbInformation, "Enviar por e-mail"
        Else
            MsgBox "PDF enviado para " & sEmail & "." & vbCrLf & vbCrLf & "O e-mail não foi gravado no cadastro do cliente (o campo aceita até 30 caracteres).", vbInformation, "Enviar por e-mail"
        End If
    Else
        MsgBox "PDF enviado para " & sEmail & ".", vbInformation, "Enviar por e-mail"
    End If
Else
    Screen.MousePointer = vbDefault
    MsgBox "Não foi possível enviar o e-mail." & vbCrLf & PDFEmail_UltimoErro, vbExclamation, "Enviar por e-mail"
End If
End Sub

'Gera o PDF do documento em silencio (impressora do e-mail no config.ini) e envia pelo WhatsApp da empresa
'(conectado no Online Commerce > Sistema > WhatsApp) para o celular do cliente.
Private Sub EnviarDocumentoPorWhatsApp(ByVal nTipo As Integer)
Const TITULO As String = "Enviar por WhatsApp"
Dim sImp As String, sArq As String, sMsg As String
Dim sCel As String, sCelCad As String
Dim sSit As String, sNum As String, sNomeZap As String
Dim sDoc As String, sNomeArq As String, sEnvio As String, sTexto As String, sNome As String, sEmpresa As String
Dim lCli As Long, lOS As Long

lOS = Val(Grid_OS.TextMatrix(Grid_OS.Row, 0))
lCli = CodClienteDaLinhaOS()
sImp = PDFEmail_Impressora()
sArq = PDFEmail_Arquivo()

If sImp = "" Then
    Call PDFEmail_Preparar(sImp, sArq, sMsg)   'monta a mensagem de configuracao ausente
    MsgBox sMsg, vbExclamation, TITULO
    Exit Sub
End If

'WhatsApp conectado? (antes de gerar o PDF)
Screen.MousePointer = vbHourglass
sSit = ZapOnlineSituacao(sNum, sNomeZap, sMsg)
Screen.MousePointer = vbDefault
If sSit = "" Then
    MsgBox sMsg, vbExclamation, ZapOnlineTitulo(TITULO)
    Exit Sub
ElseIf sSit <> "conectado" Then
    MsgBox "O WhatsApp da empresa não está conectado." & vbCrLf & vbCrLf & _
           "Conecte no Online Commerce, em Sistema > WhatsApp, lendo o QR code com o celular da empresa.", vbExclamation, TITULO
    Exit Sub
End If

sCelCad = PDFZap_CelularCliente(lCli)
sCel = PDFZap_PedirCelular(sCelCad)
If sCel = "" Then Exit Sub

If Not PDFEmail_Preparar(sImp, sArq, sMsg) Then
    MsgBox sMsg, vbExclamation, TITULO
    Exit Sub
End If

If Not ImpressoraInstalada(sImp) Then
    MsgBox "A impressora """ & sImp & """ não foi encontrada neste computador.", vbExclamation, TITULO
    Exit Sub
End If

Screen.MousePointer = vbHourglass
sPDFImpressoraEmail = sImp
bSemPrevia = True
ImprimirDocumentoPDF nTipo
bSemPrevia = False
sPDFImpressoraEmail = ""
varImpPDF = False
If Not PDFEmail_Aguardar(sArq, 40) Then
    Screen.MousePointer = vbDefault
    MsgBox "O PDF não foi gerado. Verifique a impressora """ & sImp & """ e tente novamente.", vbExclamation, TITULO
    Exit Sub
End If

Select Case nTipo
    Case 1: sDoc = "o orçamento": sNomeArq = "Orcamento"
    Case 2: sDoc = "o pedido": sNomeArq = "Pedido"
    Case 3: sDoc = "a entrada": sNomeArq = "Entrada"
    Case Else: sDoc = "o termo de garantia": sNomeArq = "Garantia"
End Select

'O nome do arquivo aparece para o cliente no WhatsApp
sEnvio = Environ$("TEMP") & "\" & sNomeArq & "_OS_" & lOS & ".pdf"
On Error Resume Next
Kill sEnvio
Err.Clear
FileCopy sArq, sEnvio
If Err.Number <> 0 Then sEnvio = sArq
Err.Clear
On Error GoTo 0

sNome = PDFZap_PrimeiroNome(lCli)
sEmpresa = PDFZap_NomeEmpresa()
sTexto = PDFZap_Mensagem(nTipo, lOS, sNome, sEmpresa, vTipoOS)

If ZapOnlineEnviar(sCel, sTexto, sEnvio, sMsg) Then
    Screen.MousePointer = vbDefault
    If Not PDFZap_MesmoNumero(sCel, sCelCad) Then
        If PDFZap_AtualizarCliente(lCli, sCel) Then
            MsgBox "PDF enviado pelo WhatsApp para " & sCel & "." & vbCrLf & "O celular do cliente foi atualizado no cadastro.", vbInformation, TITULO
        Else
            MsgBox "PDF enviado pelo WhatsApp para " & sCel & ".", vbInformation, TITULO
        End If
    Else
        MsgBox "PDF enviado pelo WhatsApp para " & sCel & ".", vbInformation, TITULO
    End If
Else
    Screen.MousePointer = vbDefault
    MsgBox "Não foi possível enviar pelo WhatsApp." & vbCrLf & vbCrLf & sMsg, vbExclamation, ZapOnlineTitulo(TITULO)
End If
If sEnvio <> sArq Then
    On Error Resume Next
    Kill sEnvio
    On Error GoTo 0
End If
End Sub

Private Sub ImprimirOrcamento()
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

'buscando os dados do formulário
i = Grid_OS.Row
vCodOS = Grid_OS.TextMatrix(i, 0)
Dim iColPedido As Integer
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    iColPedido = 7
Else
    iColPedido = 6
End If
codPedido = Grid_OS.TextMatrix(i, iColPedido)

'ver a quantidade de peças e serviços da ordem de serviços
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Recapadora" Then
    vTabelaServicos = "OS_Servicos_recapadora"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Comunicação Visual" Then
    vTabelaServicos = "OS_Servicos_Comunicacao"
End If

'somando os produtos
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM pedidos_itens WHERE (cod_pedido = " & codPedido & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
Dim vQuantProduto As Double
Dim vTotalProduto As Currency
vQuantProduto = ValidateNull(r_Itens("VarQuant"))
vTotalProduto = ValidateNull(r_Itens("VarSoma"))
'somando os serviços
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
'Debug.Print sSQL_Itens
Dim vQuantServico As Double
Dim vTotalServico As Currency
vQuantServico = ValidateNull(r_Itens("VarQuant"))
vTotalServico = ValidateNull(r_Itens("VarSoma"))
Dim vSomaTotais As Currency
Dim vSomaQuant As Double
vSomaTotais = vTotalProduto + vTotalServico
vSomaQuant = vQuantProduto + vQuantServico

'TOTAIS RESUMIDO
REL_OS_Completo.txtQuantServicos.Caption = " " & Format(vQuantServico, "000")
REL_OS_Completo.txtQuantPecas.Caption = " " & Format(vQuantProduto, "000")
REL_OS_Completo.txtQuantGeral.Caption = " " & Format(vSomaQuant, "000")

REL_OS_Completo.txtTotalServicos.Caption = " " & FormatNumber(vTotalServico, 2)
REL_OS_Completo.txtTotalPecas.Caption = " " & FormatNumber(vTotalProduto, 2)
REL_OS_Completo.txtTotalPecasServicos.Caption = " " & FormatNumber(vSomaTotais, 2)

    
sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & codPedido & ")"
sSQL_Itens = sSQL_Itens & " UNION "
sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

varImpPDF = False
Me.Hide

'If r_Itens.RecordCount > 16 Then
        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") "
        sSQL = sSQL & " UNION "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ") order by vTipo"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & codPedido & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL, TIPO_DESC, DATA_ENTRADA, DATA_TERMINO, OBS FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")
        
        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "ORÇAMENTO DA ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas CLng(codPedido)
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)

        If rOS("TIPO_DESC") = "R" Then
            REL_OS_Completo.rfDesc.Caption = FormatNumber(0, 2)
        Else
            REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        End If
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rOS("DATA_ENTRADA"), "dd/mm/yy")
        REL_OS_Completo.rfDataSaida.Caption = Format(rOS("DATA_TERMINO"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "ORÇAMENTO"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
        REL_OS_Completo.txtParecerTitulo.Visible = True
        REL_OS_Completo.txtParecer.Visible = True
        REL_OS_Completo.txtParecer.Caption = rOS("OBS")
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR, CHASSI FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If
        
        'DADOS DO VEICULO/EQUIPAMENTO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = IIf(IsNull(rEquip!CHASSI) = True, "", rEquip!CHASSI)
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Visualizar = Not bSemPrevia
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo
'Else
'    With REL_Pedido_Orcamento
'        REL_Pedido_Orcamento.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
'    End With
'    Unload REL_Pedido_Orcamento
'End If

Me.Show
End Sub

Private Sub cmdImpOrcamento2_Click()
menu_Impressao_Orcamento_Click
End Sub


Private Sub ImprimirPedido()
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

'buscando os dados do formulário
i = Grid_OS.Row

vCodOS = Grid_OS.TextMatrix(i, 0)
Dim iColPedido As Integer
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    iColPedido = 7
Else
    iColPedido = 6
End If
codPedido = Grid_OS.TextMatrix(i, iColPedido)

If codPedido = "00000" Then MsgBox "Pedido gerado anterior as alterações não permite reimpressão de pedidos. Somente orçamento!", vbInformation, "Aviso do Sistema": Exit Sub

'ver a quantidade de peças e serviços da ordem de serviços
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Recapadora" Then
    vTabelaServicos = "OS_Servicos_recapadora"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Comunicação Visual" Then
    vTabelaServicos = "OS_Servicos_Comunicacao"
End If

'somando os produtos
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM pedidos_itens WHERE (cod_pedido = " & codPedido & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
Dim vQuantProduto As Double
Dim vTotalProduto As Currency
vQuantProduto = ValidateNull(r_Itens("VarQuant"))
vTotalProduto = ValidateNull(r_Itens("VarSoma"))
'somando os serviços
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
'Debug.Print sSQL_Itens
Dim vQuantServico As Double
Dim vTotalServico As Currency
vQuantServico = ValidateNull(r_Itens("VarQuant"))
vTotalServico = ValidateNull(r_Itens("VarSoma"))
Dim vSomaTotais As Currency
Dim vSomaQuant As Double
vSomaTotais = vTotalProduto + vTotalServico
vSomaQuant = vQuantProduto + vQuantServico

'TOTAIS RESUMIDO
REL_OS_Completo.txtQuantServicos.Caption = " " & Format(vQuantServico, "000")
REL_OS_Completo.txtQuantPecas.Caption = " " & Format(vQuantProduto, "000")
REL_OS_Completo.txtQuantGeral.Caption = " " & Format(vSomaQuant, "000")

REL_OS_Completo.txtTotalServicos.Caption = " " & FormatNumber(vTotalServico, 2)
REL_OS_Completo.txtTotalPecas.Caption = " " & FormatNumber(vTotalProduto, 2)
REL_OS_Completo.txtTotalPecasServicos.Caption = " " & FormatNumber(vSomaTotais, 2)
    
sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & codPedido & ")"
sSQL_Itens = sSQL_Itens & " UNION ALL "
sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

'Debug.Print sSQL_Itens

'buscar a ordem de serviços para impressão
sSQL = "SELECT * FROM os WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ");"
Set r = dbData.OpenRecordset(sSQL)

varImpPDF = False
Me.Hide
If r("TIPO_PAGAMENTO") = "À Prazo" Then
    'If r_Itens.RecordCount > 16 Then
        ''REL_OS_PedidoPrazo_Grande.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
        ''Unload REL_OS_PedidoPrazo_Grande

        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") "
        sSQL = sSQL & " UNION ALL "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ") order by vTipo"
        
        ''sSQL = sSQL & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & codPedido & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL, TIPO_DESC FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")
        
        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas CLng(codPedido)
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        
        If rOS("TIPO_DESC") = "R" Then
            REL_OS_Completo.rfDesc.Caption = FormatNumber(0, 2)
        Else
            REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        End If
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rPedido("DATA_COMPRA"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "VENDA À PRAZO"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
        REL_OS_Completo.txtParecerTitulo.Visible = False
        REL_OS_Completo.txtParecerTitulo.Caption = ""
        REL_OS_Completo.txtParecer.Visible = False
        REL_OS_Completo.txtParecer.Caption = ""
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If

        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = ""
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo

    'Else
    '    REL_OS_PedidoPrazo.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
    '    Unload REL_OS_PedidoPrazo
    'End If
Else
    'If r_Itens.RecordCount > 16 Then
        ''REL_OS_PedidoVista_Grande.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
        ''Unload REL_OS_PedidoVista_Grande

        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") "
        sSQL = sSQL & " UNION ALL "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ") order by vTipo"
        
        ''sSQL = sSQL & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & codPedido & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL, TIPO_DESC FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")
        
        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "RELATÓRIO DA ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas CLng(codPedido)
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        'REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        
        If rOS("TIPO_DESC") = "R" Then
            REL_OS_Completo.rfDesc.Caption = FormatNumber(0, 2)
        Else
            REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        End If
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rPedido("DATA_COMPRA"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "VENDA À VISTA"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
        REL_OS_Completo.txtParecerTitulo.Visible = False
        REL_OS_Completo.txtParecerTitulo.Caption = ""
        REL_OS_Completo.txtParecer.Visible = False
        REL_OS_Completo.txtParecer.Caption = ""
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If

        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = ""
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Visualizar = Not bSemPrevia
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo

    'Else
    '    REL_OS_PedidoVista.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
    '    Unload REL_OS_PedidoVista
    'End If
End If
Me.Show
End Sub

Private Sub cmdImpPedido2_Click()
'menu_Impressao_Pedido_Click
If txtCodOS.Text = "" Then Exit Sub
If cboStatus.Text <> "TERMINADO" Then MsgBox "Somente é permitido a impressão de PEDIDOS de Ordem de Serviço terminado!", vbInformation, "Aviso dos Sistema": Exit Sub
'vCodOS = txtCodOS.Text
If txtCodPedido = "0" Then MsgBox "Pedido gerado anterior as alterações não permite reimpressão de pedidos. Somente orçamento!", vbInformation, "Aviso do Sistema": Exit Sub

Imprimir_Pedido

'sSQL = "SELECT * FROM os WHERE (cod_os = " & txtCodOS.Text & ");"
'Set r = dbData.OpenRecordset(sSQL)

'If r("TIPO_PAGAMENTO") = "À Prazo" Then
'    With REL_OS_PedidoPrazo
'        .txtQuantServicos.Caption = " " & Format(txtQuantServicos.Text, "000")
'        .txtQuantPecas.Caption = " " & Format(txtQuantPecas.Text, "000")
'        .txtQuantGeral.Caption = " " & Format(txtQuantGeral.Text, "000")
'
'        .txtTotalServicos.Caption = " " & FormatNumber(txtTotalServicos.Text, 2)
'        .txtTotalPecas.Caption = " " & FormatNumber(txtTotalPecas.Text, 2)
'        .txtTotalPecasServicos.Caption = " " & FormatNumber(txtTotalPecasServicos.Text, 2)
'    End With
'
'    REL_OS_PedidoPrazo.loadPedidos vCodOS, "OFICINA"
'    Unload REL_OS_PedidoPrazo
'Else
'    With REL_OS_PedidoVista
'        .txtQuantServicos.Caption = " " & Format(txtQuantServicos.Text, "000")
'        .txtQuantPecas.Caption = " " & Format(txtQuantPecas.Text, "000")
'        .txtQuantGeral.Caption = " " & Format(txtQuantGeral.Text, "000")
'
'        .txtTotalServicos.Caption = " " & FormatNumber(txtTotalServicos.Text, 2)
'        .txtTotalPecas.Caption = " " & FormatNumber(txtTotalPecas.Text, 2)
'        .txtTotalPecasServicos.Caption = " " & FormatNumber(txtTotalPecasServicos.Text, 2)
'    End With
'
'    REL_OS_PedidoVista.loadPedidos vCodOS, "OFICINA"
'    Unload REL_OS_PedidoVista
'End If
End Sub

Private Sub cmdNovo_Click()
LimparObjetos_Entrada
LimparTotais
LimparObjetos_Servicos
LimparObjetos_Pecas

Dim bTrans As Boolean
On Error GoTo ErrHandlerNovo
dbData.Execute "BEGIN TRANSACTION"
bTrans = True

AutoNumeracao_Pedido
AutoNumeracao_OS
mskDataEntrada.Text = Format(Date, "dd/mm/yy")
mskDataSaida.Text = Format(Date, "dd/mm/yy")
mskHoraEntrada.Text = Format(Time, "hh:mm")
cboStatus_GotFocus
cboStatus.ListIndex = 0

dbData.Execute "INSERT INTO pedidos (cod_pedido, status_pedido, tipo_pedido, orcamento, reaberto, cancelado, TIPO_DESC, ENTRADA) VALUES (" & txtCodPedido.Text & ", 0, 'OFICINA', 0, 0, 0, 'R', 0)"
dbData.Execute "INSERT INTO os (cod_os, cod_pedido, TIPO_DESC, ENTRADA) VALUES (" & txtCodOS.Text & ", " & txtCodPedido.Text & ", 'R', 0)"

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    dbData.Execute "INSERT INTO OS_Equipamento_Auto (cod_os) VALUES (" & txtCodOS.Text & ")"
ElseIf vTipoOS = "Recapadora" Then
    dbData.Execute "INSERT INTO OS_Equipamento_Auto (cod_os) VALUES (" & txtCodOS.Text & ")"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "INSERT INTO OS_Equipamento (cod_os) VALUES (" & txtCodOS.Text & ")"
ElseIf vTipoOS = "Comunicação Visual" Then
    'dbData.Execute "INSERT INTO OS_Equipamento (cod_os) VALUES (" & txtCodOS.Text & ")"
End If

'veículos = Automóveis ou Motocicletas (mesmos campos) - cmdPlaca so faz sentido pra quem tem placa
cmdPlaca.Visible = (vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas")
cboCliente.Width = IIf(cmdPlaca.Visible, 6555, 7815)

dbData.Execute "COMMIT TRANSACTION"
bTrans = False

cmdGerarEntrada.Enabled = True
cmdCancelarEntrada.Enabled = True
cboStatus.Enabled = False
cmdNovo.Enabled = False
cmdAlterar.Enabled = False
cmdApagar.Enabled = False
cmdAdicionarServicosAuto.Enabled = True
cmdRemoverServicosAuto.Enabled = True
cmdEditarServicosAuto.Enabled = False
vCodItemServicoEditando = ""
cboMecanicoServ.Text = ""
vCodMecanicoServ = ""

If cboStatus.Text = "À COMEÇAR" Then
    frmAcessorios.Visible = True
    frmSituacao.Visible = True
    frmParecerCliente.Visible = True
    
    If vTipoOS = "Comunicação Visual" Then
        frmTotaisGeral.Visible = True
        frmTotaisProdServ.Visible = True
        frmGridServicos.Visible = True
    Else
        frmTotaisGeral.Visible = False
        frmTotaisProdServ.Visible = False
        frmGridServicos.Visible = False
    End If
    frmSecundario.Enabled = True
    stProdSer.Visible = False
    frmEquipamento.Visible = True
    cboTipoOS.Text = "CONSERTO"
Else
    frmAcessorios.Visible = False
    frmSituacao.Visible = False
    frmParecerCliente.Visible = False
    frmGridServicos.Visible = True
    stProdSer.Visible = True
    frmTotaisGeral.Visible = True
    frmTotaisProdServ.Visible = True
    frmSecundario.Enabled = True
    frmEquipamento.Visible = True
    cboTipoOS.Text = "CONSERTO"
End If

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    frmAcessorios.Visible = True
    frmSituacao.Visible = True
ElseIf vTipoOS = "Recapadora" Then
    frmAcessorios.Visible = False
    frmSituacao.Visible = False
    frmEquipamento.Visible = False
    txtObs.Visible = True
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    frmAcessorios.Visible = True
    txtObs.Visible = False
    frmSituacao.Visible = True
ElseIf vTipoOS = "Comunicação Visual" Then
    frmAcessorios.Visible = False
    frmSituacao.Visible = False
    frmParecerCliente.Visible = False
    frmGridServicos.Visible = True
    stProdSer.Visible = True
    frmTotaisGeral.Visible = True
    frmTotaisProdServ.Visible = True
    'frmSecundario.Enabled = False
    frmEquipamento.Visible = False
    cboTipoOS.Text = "CONFECÇÃO"
    txtObs.Visible = True
End If

cmdImpEntrada2.Enabled = False
cmdImpOrcamento2.Enabled = False
cmdImpPedido2.Enabled = False

SelecionarRecepcionistaLogado
If txtCodFuncionario.Text <> "" Then cboCliente.SetFocus Else cboFuncionario.SetFocus
Exit Sub

ErrHandlerNovo:
   If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
   MsgBox "Erro ao iniciar a nova OS: " & Err.Description, vbCritical, "Erro"
End Sub

Private Sub cmdNovoOS_Click()
If txtCodOS.Text <> "" And cmdGerarEntrada.Enabled = True Then
    MsgBox "A Ordem de Serviço iniciada ainda não foi salvo", vbInformation, "Aviso do Sistema"
    SSTab1.Tab = 1
    Exit Sub
End If

'OS aberta com alteracao nao salva: pergunta antes de comecar outra
If Not ConfirmarSaidaDaOS() Then Exit Sub

SSTab1.Tab = 1
cmdNovo_Click
End Sub



Private Sub GerarOrcamentoPDF()
varImpPDF = True
'abrindo arquivo .ini
Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"

'nome da maquina
If varImpPDF = True Then
    If sPDFImpressoraEmail <> "" Then
        var_ImpNormal = sPDFImpressoraEmail
    Else
        var_ImpNormal = "Impressora PDF"
    End If
Else
    var_ImpNormal = oIni.LerTexto("IMPRESSORA_NORMAL", "impressora")
End If

Dim Prt As Printer
Dim oldPrinter As String
Dim bImpressoraEncontrada As Boolean

'Armazena o nome da impressora atual
oldPrinter = Printer.DeviceName

' Procura a impressora "Impressora PDF" entre as instaladas (CutePDF ou Microsoft Print to PDF, tanto faz)
bImpressoraEncontrada = False
For Each Prt In Printers
   If Prt.DeviceName = var_ImpNormal Then
      Set Printer = Prt
      bImpressoraEncontrada = True
      Exit For
   End If
Next

If Not bImpressoraEncontrada Then
    MsgBox "Não foi encontrada nenhuma impressora chamada """ & var_ImpNormal & """ instalada neste computador." & vbCrLf & vbCrLf & "Entre em contato com o suporte para instalar a Impressora PDF.", vbExclamation, "Impressora PDF não encontrada"
    Exit Sub
End If

'buscando os dados do formulário
i = Grid_OS.Row
vCodOS = Grid_OS.TextMatrix(i, 0)
Dim iColPedido As Integer
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    iColPedido = 7
Else
    iColPedido = 6
End If
codPedido = Grid_OS.TextMatrix(i, iColPedido)

'ver a quantidade de peças e serviços da ordem de serviços
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Recapadora" Then
    vTabelaServicos = "OS_Servicos_recapadora"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Comunicação Visual" Then
    vTabelaServicos = "OS_Servicos_Comunicacao"
End If

'somando os produtos
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM pedidos_itens WHERE (cod_pedido = " & codPedido & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
Dim vQuantProduto As Double
Dim vTotalProduto As Currency
vQuantProduto = ValidateNull(r_Itens("VarQuant"))
vTotalProduto = ValidateNull(r_Itens("VarSoma"))
'somando os serviços
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
'Debug.Print sSQL_Itens
Dim vQuantServico As Double
Dim vTotalServico As Currency
vQuantServico = ValidateNull(r_Itens("VarQuant"))
vTotalServico = ValidateNull(r_Itens("VarSoma"))
Dim vSomaTotais As Currency
Dim vSomaQuant As Double
vSomaTotais = vTotalProduto + vTotalServico
vSomaQuant = vQuantProduto + vQuantServico

'TOTAIS RESUMIDO
REL_OS_Completo.txtQuantServicos.Caption = " " & Format(vQuantServico, "000")
REL_OS_Completo.txtQuantPecas.Caption = " " & Format(vQuantProduto, "000")
REL_OS_Completo.txtQuantGeral.Caption = " " & Format(vSomaQuant, "000")

REL_OS_Completo.txtTotalServicos.Caption = " " & FormatNumber(vTotalServico, 2)
REL_OS_Completo.txtTotalPecas.Caption = " " & FormatNumber(vTotalProduto, 2)
REL_OS_Completo.txtTotalPecasServicos.Caption = " " & FormatNumber(vSomaTotais, 2)

    
sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & codPedido & ")"
sSQL_Itens = sSQL_Itens & " UNION "
sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

'varImpPDF = False
Me.Hide

'If r_Itens.RecordCount > 16 Then
        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") "
        sSQL = sSQL & " UNION "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ") order by vTipo"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & codPedido & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL, DATA_ENTRADA, DATA_TERMINO, OBS FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")

        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "ORÇAMENTO DA ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas CLng(codPedido)
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rOS("DATA_ENTRADA"), "dd/mm/yy")
        REL_OS_Completo.rfDataSaida.Caption = Format(rOS("DATA_TERMINO"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "ORÇAMENTO"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
            REL_OS_Completo.txtParecerTitulo.Visible = True
        REL_OS_Completo.txtParecer.Visible = True
        REL_OS_Completo.txtParecer.Caption = rOS("OBS")
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR, CHASSI FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If
        
        'DADOS DO VEICULO/EQUIPAMENTO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = IIf(IsNull(rEquip!CHASSI) = True, "", rEquip!CHASSI)
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Visualizar = Not bSemPrevia
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo
'Else
'    With REL_Pedido_Orcamento
'        REL_Pedido_Orcamento.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
'    End With
'    Unload REL_Pedido_Orcamento
'End If

Me.Show

End Sub

Private Sub GerarPedidoPDF()
'abrindo arquivo .ini
Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"
varImpPDF = True

'nome da maquina
If varImpPDF = True Then
    If sPDFImpressoraEmail <> "" Then
        var_ImpNormal = sPDFImpressoraEmail
    Else
        var_ImpNormal = "Impressora PDF"
    End If
Else
    var_ImpNormal = oIni.LerTexto("IMPRESSORA_NORMAL", "impressora")
End If

Dim Prt As Printer
Dim oldPrinter As String
Dim bImpressoraEncontrada As Boolean

'Armazena o nome da impressora atual
oldPrinter = Printer.DeviceName

' Procura a impressora "Impressora PDF" entre as instaladas (CutePDF ou Microsoft Print to PDF, tanto faz)
bImpressoraEncontrada = False
For Each Prt In Printers
   If Prt.DeviceName = var_ImpNormal Then
      Set Printer = Prt
      bImpressoraEncontrada = True
      Exit For
   End If
Next

If Not bImpressoraEncontrada Then
    MsgBox "Não foi encontrada nenhuma impressora chamada """ & var_ImpNormal & """ instalada neste computador." & vbCrLf & vbCrLf & "Entre em contato com o suporte para instalar a Impressora PDF.", vbExclamation, "Impressora PDF não encontrada"
    Exit Sub
End If

'buscando os dados do formulário
i = Grid_OS.Row

vCodOS = Grid_OS.TextMatrix(i, 0)
Dim iColPedido As Integer
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    iColPedido = 7
Else
    iColPedido = 6
End If
codPedido = Grid_OS.TextMatrix(i, iColPedido)

If codPedido = "00000" Then MsgBox "Pedido gerado anterior as alterações não permite reimpressão de pedidos. Somente orçamento!", vbInformation, "Aviso do Sistema": Exit Sub

'ver a quantidade de peças e serviços da ordem de serviços
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Recapadora" Then
    vTabelaServicos = "OS_Servicos_recapadora"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Comunicação Visual" Then
    vTabelaServicos = "OS_Servicos_Comunicacao"
End If

'somando os produtos
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM pedidos_itens WHERE (cod_pedido = " & codPedido & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
Dim vQuantProduto As Double
Dim vTotalProduto As Currency
vQuantProduto = r_Itens("VarQuant")
vTotalProduto = r_Itens("VarSoma")
'somando os serviços
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
'Debug.Print sSQL_Itens
Dim vQuantServico As Double
Dim vTotalServico As Currency
vQuantServico = r_Itens("VarQuant")
vTotalServico = r_Itens("VarSoma")
Dim vSomaTotais As Currency
Dim vSomaQuant As Double
vSomaTotais = vTotalProduto + vTotalServico
vSomaQuant = vQuantProduto + vQuantServico

'TOTAIS RESUMIDO
REL_OS_Completo.txtQuantServicos.Caption = " " & Format(vQuantServico, "000")
REL_OS_Completo.txtQuantPecas.Caption = " " & Format(vQuantProduto, "000")
REL_OS_Completo.txtQuantGeral.Caption = " " & Format(vSomaQuant, "000")

REL_OS_Completo.txtTotalServicos.Caption = " " & FormatNumber(vTotalServico, 2)
REL_OS_Completo.txtTotalPecas.Caption = " " & FormatNumber(vTotalProduto, 2)
REL_OS_Completo.txtTotalPecasServicos.Caption = " " & FormatNumber(vSomaTotais, 2)
    
sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & codPedido & ")"
sSQL_Itens = sSQL_Itens & " UNION ALL "
sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

'Debug.Print sSQL_Itens

'buscar a ordem de serviços para impressão
sSQL = "SELECT * FROM os WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ");"
Set r = dbData.OpenRecordset(sSQL)

varImpPDF = False
Me.Hide
If r("TIPO_PAGAMENTO") = "À Prazo" Then
    'If r_Itens.RecordCount > 16 Then
        ''REL_OS_PedidoPrazo_Grande.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
        ''Unload REL_OS_PedidoPrazo_Grande

        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") "
        sSQL = sSQL & " UNION ALL "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ") order by vTipo"
        
        ''sSQL = sSQL & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & codPedido & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")

        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "RELATÓRIO DA ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas CLng(codPedido)
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rPedido("DATA_COMPRA"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "VENDA À PRAZO"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
        REL_OS_Completo.txtParecerTitulo.Visible = False
        REL_OS_Completo.txtParecerTitulo.Caption = ""
        REL_OS_Completo.txtParecer.Visible = False
        REL_OS_Completo.txtParecer.Caption = ""
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If

        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = ""
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Visualizar = Not bSemPrevia
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo

    'Else
    '    REL_OS_PedidoPrazo.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
    '    Unload REL_OS_PedidoPrazo
    'End If
Else
    'If r_Itens.RecordCount > 16 Then
        ''REL_OS_PedidoVista_Grande.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
        ''Unload REL_OS_PedidoVista_Grande

        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") "
        sSQL = sSQL & " UNION ALL "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ") order by vTipo"
        
        ''sSQL = sSQL & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & codPedido & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")

        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "RELATÓRIO DA ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas CLng(codPedido)
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rPedido("DATA_COMPRA"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "VENDA À VISTA"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
        REL_OS_Completo.txtParecerTitulo.Visible = False
        REL_OS_Completo.txtParecerTitulo.Caption = ""
        REL_OS_Completo.txtParecer.Visible = False
        REL_OS_Completo.txtParecer.Caption = ""
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If

        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = ""
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Visualizar = Not bSemPrevia
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo

    'Else
        'REL_OS_PedidoVista.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
        'Unload REL_OS_PedidoVista
    'End If
End If
Me.Show

'i = Grid_OS.Row

'vCodOS = Grid_OS.TextMatrix(i, 0)
'
'If Grid_OS.TextMatrix(i, 6) = "00000" Then MsgBox "Pedido gerado anterior as alterações não permite reimpressão de pedidos. Somente orçamento!", vbInformation, "Aviso do Sistema": Exit Sub

'ver a quantidade de peças e serviços da ordem de serviços
'If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
'    vTabelaServicos = "OS_Servicos_Auto"
'ElseIf vTipoOS = "Recapadora" Then
'    vTabelaServicos = "OS_Servicos_recapadora"
'ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
'    vTabelaServicos = "OS_Servicos_Auto"
'ElseIf vTipoOS = "Comunicação Visual" Then
'    vTabelaServicos = "OS_Servicos_Comunicacao"
'End If

'somando os produtos
'sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM pedidos_itens WHERE (cod_pedido = " & Grid_OS.TextMatrix(i, 6) & ")"
'Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
'Dim vQuantProduto As Double
'Dim vTotalProduto As Currency
'vQuantProduto = r_Itens("VarQuant")
'vTotalProduto = r_Itens("VarSoma")
''somando os serviços
'sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
'Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
''Debug.Print sSQL_Itens
'Dim vQuantServico As Double
'Dim vTotalServico As Currency
'vQuantServico = r_Itens("VarQuant")
'vTotalServico = r_Itens("VarSoma")
'Dim vSomaTotais As Currency
'Dim vSomaQuant As Double
'vSomaTotais = vTotalProduto + vTotalServico
'vSomaQuant = vQuantProduto + vQuantServico

'TOTAIS RESUMIDO
'REL_OS_Completo.txtQuantServicos.Caption = " " & Format(vQuantServico, "000")
'REL_OS_Completo.txtQuantPecas.Caption = " " & Format(vQuantProduto, "000")
'REL_OS_Completo.txtQuantGeral.Caption = " " & Format(vSomaQuant, "000")

'REL_OS_Completo.txtTotalServicos.Caption = " " & FormatNumber(vTotalServico, 2)
'REL_OS_Completo.txtTotalPecas.Caption = " " & FormatNumber(vTotalProduto, 2)
'REL_OS_Completo.txtTotalPecasServicos.Caption = " " & FormatNumber(vSomaTotais, 2)
    
'sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & Grid_OS.TextMatrix(i, 6) & ")"
'sSQL_Itens = sSQL_Itens & " UNION "
'sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ")"
'Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

'buscar a ordem de serviços para impressão
'sSQL = "SELECT * FROM os WHERE (cod_os = " & Grid_OS.TextMatrix(i, 0) & ");"
'Set r = dbData.OpenRecordset(sSQL)

'varImpPDF = True
'Me.Hide
'If r("TIPO_PAGAMENTO") = "À Prazo" Then
'    If r_Itens.RecordCount > 16 Then
'        REL_OS_PedidoPrazo_Grande.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
'        Unload REL_OS_PedidoPrazo_Grande
'    Else
'        REL_OS_PedidoPrazo.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
'        Unload REL_OS_PedidoPrazo
'    End If
'Else
'    If r_Itens.RecordCount > 16 Then
'        REL_OS_PedidoVista_Grande.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
'        Unload REL_OS_PedidoVista_Grande
'    Else
'        REL_OS_PedidoVista.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
'        Unload REL_OS_PedidoVista
'    End If
'End If
'Me.Show
End Sub


Private Sub cmdRemoverAcessorios_Click()
   On Error GoTo erro
   
   If Grid_Acessorio.TextMatrix(Grid_Acessorio.Row, 1) = "" Then GoSub erro
   If ShowMsg("Deseja excluir o acessório: " & Grid_Acessorio.TextMatrix(Grid_Acessorio.Row, 4) & " ?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub
   
   dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (codigo = " & Grid_Acessorio.TextMatrix(Grid_Acessorio.Row, 1) & ") AND (cod_os = " & txtCodOS.Text & ");"
   
   MostrarGrid_Acessorios
   Exit Sub
   
erro:
   ShowMsg "Não existe nenhum acessório para ser excluido!", vbExclamation
   Exit Sub
End Sub

Private Sub LimparGrid_Acessorios()
   Dim i As Integer
   
   With Grid_Acessorio
      .Visible = False
      
      .Clear
      .Cols = 5
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 0
      .ColWidth(3) = 0
      .ColWidth(4) = 2900
      
      .RowHeight(0) = 0
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "OS"
      .TextMatrix(0, 3) = "COD_ACESSORIO"
      .TextMatrix(0, 4) = "ACESSÓRIO"
      
      .Redraw = False
      
    
      .Rows = .Rows - 1
      .Redraw = True
      .Visible = True
   End With
End Sub
Private Sub FormatarGrid_Situacao(rTabela As ADODB.Recordset)
   Dim i As Integer
   
   With Grid_Situacao
      .Visible = False
      
      .Clear
      .Cols = 5
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 0
      .ColWidth(3) = 0
      .ColWidth(4) = 2900
      
      .RowHeight(0) = 0
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "OS"
      .TextMatrix(0, 3) = "COD_ACESSORIO"
      .TextMatrix(0, 4) = "ACESSÓRIO"
      
      .Redraw = False
      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            .TextMatrix(.Rows - 1, 1) = rTabela("codigo")
            .TextMatrix(.Rows - 1, 2) = rTabela("cod_os")
            .TextMatrix(.Rows - 1, 3) = rTabela("cod_situacao")
            .TextMatrix(.Rows - 1, 4) = rTabela("situacao")
            
            rTabela.MoveNext
            .Rows = .Rows + 1
            i = i + 1
         Loop
      End If
      
      .Rows = .Rows - 1
      .Redraw = True
      .Visible = True
   End With
End Sub
Private Sub FormatarGrid_Acessorios(rTabela As ADODB.Recordset)
   Dim i As Integer
   
   With Grid_Acessorio
      .Visible = False
      
      .Clear
      .Cols = 5
      .Rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 0
      .ColWidth(3) = 0
      .ColWidth(4) = 2900
      
      .RowHeight(0) = 0
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "OS"
      .TextMatrix(0, 3) = "COD_ACESSORIO"
      .TextMatrix(0, 4) = "ACESSÓRIO"
      
      .Redraw = False
      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            .TextMatrix(.Rows - 1, 1) = rTabela("codigo")
            .TextMatrix(.Rows - 1, 2) = rTabela("cod_os")
            .TextMatrix(.Rows - 1, 3) = rTabela("cod_acessorio")
            .TextMatrix(.Rows - 1, 4) = rTabela("acessorio")
            
            rTabela.MoveNext
            .Rows = .Rows + 1
            i = i + 1
         Loop
      End If
      
      .Rows = .Rows - 1
      .Redraw = True
      .Visible = True
   End With
End Sub

Private Sub MostrarGrid_Situacao()
If txtCodOS.Text = "" Then txtCodOS.Text = 0

sSQL = "SELECT * FROM OS_situacao_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Situacao r

If r.State <> 0 Then r.Close
End Sub
Private Sub MostrarGrid_Acessorios()
If txtCodOS.Text = "" Then txtCodOS.Text = 0

sSQL = "SELECT * FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Acessorios r

If r.State <> 0 Then r.Close
End Sub

Private Sub cmdRemoverPecas_Click()
On Error GoTo erro
i = Grid_Servicos.Row
Dim dQuantAntesRem As Double
Dim lAutoNumRem As Long

'CHECAR SE A OS ESTÁ FECHADA
Verificar_OS_Fechada
If OS_FECHADA = True Then Exit Sub

'REMOVER O ITEM DA LISTA
If Grid_Servicos.TextMatrix(Grid_Servicos.Row, 1) = "" Then GoSub erro
If Grid_Servicos.TextMatrix(i, 2) = "SERVIÇO" Then MsgBox "Esse botão só permite remover produtos!", vbInformation, "Aviso do Sistema": Exit Sub
If ShowMsg("Deseja remover da lista a peça: " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 3) & " ?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    dQuantAntesRem = Val(SQLExecutaRetorno("SELECT quant_estoque FROM produtos WHERE codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 10), "quant_estoque", "0"))
    dbData.Execute "DELETE FROM pedidos_itens WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 9) & ") AND (cod_pedido = " & txtCodPedido.Text & ");"
    dbData.Execute "UPDATE produtos SET quant_estoque = quant_estoque + " & Replace(CDbl(Grid_Servicos.TextMatrix(Grid_Servicos.Row, 5)), ",", ".") & " WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 10) & ");"
    lAutoNumRem = Val(SQLExecutaRetorno("SELECT ISNULL(MAX(codigo), 0) AS cod_itens FROM produtos_quant", "cod_itens", "0")) + 1
    dbData.Execute "INSERT INTO Produtos_Quant (Codigo, COD_PRODUTO, Data, COD_ENTRADA, FORMA, QUANT, TIPO, HORA, COD_USUARIO, ESTOQUE) VALUES (" & _
       lAutoNumRem & ", " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 10) & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), 0, 'OFICINA', " & Replace(CDbl(Grid_Servicos.TextMatrix(Grid_Servicos.Row, 5)), ",", ".") & ", 'ADIÇÃO', '" & Format(Now, ocHRMN) & "', " & vCodFunc & ", " & Replace(CStr(dQuantAntesRem), ",", ".") & ");"
ElseIf vTipoOS = "Recapadora" Then
    dbData.Execute "DELETE FROM pedidos_itens WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 12) & ") AND (cod_pedido = " & txtCodPedido.Text & ");"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dQuantAntesRem = Val(SQLExecutaRetorno("SELECT quant_estoque FROM produtos WHERE codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 10), "quant_estoque", "0"))
    dbData.Execute "DELETE FROM pedidos_itens WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 9) & ") AND (cod_pedido = " & txtCodPedido.Text & ");"
    dbData.Execute "UPDATE produtos SET quant_estoque = quant_estoque + " & Replace(CDbl(Grid_Servicos.TextMatrix(Grid_Servicos.Row, 5)), ",", ".") & " WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 10) & ");"
    lAutoNumRem = Val(SQLExecutaRetorno("SELECT ISNULL(MAX(codigo), 0) AS cod_itens FROM produtos_quant", "cod_itens", "0")) + 1
    dbData.Execute "INSERT INTO Produtos_Quant (Codigo, COD_PRODUTO, Data, COD_ENTRADA, FORMA, QUANT, TIPO, HORA, COD_USUARIO, ESTOQUE) VALUES (" & _
       lAutoNumRem & ", " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 10) & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), 0, 'OFICINA', " & Replace(CDbl(Grid_Servicos.TextMatrix(Grid_Servicos.Row, 5)), ",", ".") & ", 'ADIÇÃO', '" & Format(Now, ocHRMN) & "', " & vCodFunc & ", " & Replace(CStr(dQuantAntesRem), ",", ".") & ");"
ElseIf vTipoOS = "Comunicação Visual" Then
    dbData.Execute "DELETE FROM pedidos_itens WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 9) & ") AND (cod_pedido = " & txtCodPedido.Text & ");"
End If

MostrarGrid_Servicos

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Recapadora" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Comunicação Visual" Then
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
End If
Somar_Totais
Exit Sub

erro:
   ShowMsg "Não existe nenhuma peça para ser removido!", vbExclamation
   Exit Sub
End Sub

Private Sub cmdRemoverServicosAuto_Click()
On Error GoTo erro

i = Grid_Servicos.Row
'CHECAR SE A OS ESTÁ FECHADA
Verificar_OS_Fechada
If OS_FECHADA = True Then Exit Sub

'REMOVER O ITEM DA LISTA
If Grid_Servicos.TextMatrix(Grid_Servicos.Row, 1) = "" Then GoSub erro
If Grid_Servicos.TextMatrix(i, 2) = "PRODUTO" Then MsgBox "Esse botão só permite remover serviços!", vbInformation, "Aviso do Sistema": Exit Sub
If ShowMsg("Deseja remover da lista o serviço: " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 3) & " ?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    dbData.Execute "DELETE FROM OS_Servicos_Auto WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 9) & ") AND (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Recapadora" Then
    dbData.Execute "DELETE FROM os_servicos_recapadora WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 12) & ") AND (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    dbData.Execute "DELETE FROM OS_Servicos_Auto WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 9) & ") AND (cod_os = " & txtCodOS.Text & ");"
ElseIf vTipoOS = "Comunicação Visual" Then
    dbData.Execute "DELETE FROM OS_Servicos_Comunicacao WHERE (codigo = " & Grid_Servicos.TextMatrix(Grid_Servicos.Row, 9) & ") AND (cod_os = " & txtCodOS.Text & ");"
End If

MostrarGrid_Servicos

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Recapadora" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Recapadora AS OS_Servicos_Recapadora_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
ElseIf vTipoOS = "Comunicação Visual" Then
    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
End If

Somar_Totais
Exit Sub
   
erro:
   ShowMsg "Não existe nenhum serviço para ser removido!", vbExclamation
   Exit Sub
End Sub


Private Sub cmdRemoverSituacao_Click()
   On Error GoTo erro
   
   If Grid_Situacao.TextMatrix(Grid_Situacao.Row, 1) = "" Then GoSub erro
   If ShowMsg("Deseja excluir o acessório: " & Grid_Situacao.TextMatrix(Grid_Situacao.Row, 4) & " ?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub
   
   dbData.Execute "DELETE FROM OS_situacao_Auto WHERE (codigo = " & Grid_Situacao.TextMatrix(Grid_Situacao.Row, 1) & ") AND (cod_os = " & txtCodOS.Text & ");"
   
   MostrarGrid_Situacao
   Exit Sub
   
erro:
   ShowMsg "Não existe nenhum acessório para ser excluido!", vbExclamation
   Exit Sub
End Sub

Private Sub cmdSalvarParecer_Click()
If txtCodOS.Text = "" Then Exit Sub
If txtParecerTecnico.Text = "" Then Exit Sub
dbData.Execute "UPDATE OS SET OBS = '" & txtParecerTecnico.Text & "' WHERE (COD_OS = " & txtCodOS.Text & ");"
txtParecerTecnico.Text = ""
frmParecer.Visible = False
End Sub

Private Sub Form_Load()
Set oCfg = sysConfig("TIPO_OS")
vTipoOS = oCfg.Value
Set oCfg = Nothing

If vTipoOS = "Automóveis" Then
    menu_Cadastro_Pneus.Visible = False
    frmEquipamento.Caption = "Automóvel"
    Mostrar_Equipamento_Automoveis
    'chkVeiculo.Enabled = True
    'chkVeiculo.Caption = "Mostrar Veículo"
ElseIf vTipoOS = "Motocicletas" Then
    menu_Cadastro_Pneus.Visible = False
    frmEquipamento.Caption = "Motocicleta"
    Mostrar_Equipamento_Automoveis
    'chkVeiculo.Enabled = True
    'chkVeiculo.Caption = "Mostrar Veículo"
ElseIf vTipoOS = "Motores" Then
    menu_Cadastro_Pneus.Visible = False
    frmEquipamento.Caption = "Equipamento"
ElseIf vTipoOS = "Gráfica Rápida" Then
    menu_Cadastro_Pneus.Visible = False
    frmEquipamento.Caption = "Produto"
ElseIf vTipoOS = "Informática" Then
    menu_Cadastro_Pneus.Visible = False
    frmEquipamento.Caption = "Equipamento"
    Mostrar_Equipamentos_Informatica
    'chkVeiculo.Enabled = False
    'chkVeiculo.Caption = "Mostrar Equip."
ElseIf vTipoOS = "Celular" Then
    menu_Cadastro_Pneus.Visible = False
    frmEquipamento.Caption = "Equipamento"
    Mostrar_Equipamentos_Informatica
    'chkVeiculo.Enabled = False
    'chkVeiculo.Caption = "Mostrar Equip."
ElseIf vTipoOS = "Climatização" Then
    menu_Cadastro_Pneus.Visible = False
    frmEquipamento.Caption = "Equipamento"
    Mostrar_Equipamentos_Informatica
ElseIf vTipoOS = "Recapadora" Then
    menu_Cadastro_Pneus.Visible = True
    Mostrar_Equipamento_Automoveis
    frmEquipamento.Caption = "Veículo"
    'chkVeiculo.Enabled = False
    'chkVeiculo.Caption = "Mostrar Veículo"
ElseIf vTipoOS = "Comunicação Visual" Then
    frmEquipamento.Caption = "Equipamento"
    Mostrar_Equipamentos_Informatica
    'chkVeiculo.Enabled = False
    'chkVeiculo.Caption = "Mostrar Equip."
    Menu_Cadastro_Acessorios.Visible = False
    Menu_Cadastro_Situacoes.Visible = False
    menu_Cadastro_Pneus.Visible = False
ElseIf vTipoOS = "Agrícola" Then
    menu_Cadastro_Pneus.Visible = False
    frmEquipamento.Caption = "Maquina"
End If

'veículos = Automóveis ou Motocicletas (mesmos campos) - cmdPlaca so faz sentido pra quem tem placa
cmdPlaca.Visible = (vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas")
cboCliente.Width = IIf(cmdPlaca.Visible, 6555, 7815)

'menus que so fazem sentido pra veículos (Automóveis/Motocicletas)
menu_Cadastro_Oleo.Visible = cmdPlaca.Visible
Menu_Consulta_Placa.Visible = cmdPlaca.Visible
Menu_Consulta_Oleo.Visible = cmdPlaca.Visible
Menu_Consulta_ProdutosLimites.Visible = cmdPlaca.Visible
Menu_Atendimento.Visible = (vTipoOS = "Climatização")    'atendimento externo (visita no local): so no ramo Climatizacao por enquanto
IniciarAvisoVisitas

lblMecanicoServ.Caption = IIf(cmdPlaca.Visible, "Mecânico", "Técnico")

vTipoConsPecas = 0

SSTab1.Tab = 0
cmdNovo.Enabled = True
cmdGerarEntrada.Enabled = False
cmdCancelarEntrada.Enabled = False
cmdAlterar.Enabled = False
cmdApagar.Enabled = False
menu_Impressao_Pedido.Enabled = False
'cmdEditarOS.Visible = False
'cboStatus.Enabled = False
frmSecundario.Enabled = False
txtDesc.Text = 0
LimparGrid_Servicos
LimparGrid_Acessorios
'lblTotal.Caption = Format(0, ocMONEY)
'lblTotalPeca.Caption = Format(0, ocMONEY)
MostrarGrid_OS_Situacao
lblValidade.Caption = Format(DateAdd("m", 1, Date), "dd/mm/yy")
SSTab1.TabVisible(4) = False
cmdEditarOS.Enabled = False
cmdFinanceiroOS.Enabled = False
cmdImpEntrada1.Enabled = False
cmdImpOrcamento1.Enabled = False
cmdImpEntrada2.Enabled = False
cmdImpOrcamento2.Enabled = False
cmdImpPedido1.Enabled = False
cmdImpGarantia1.Enabled = False
cmdImpPedido2.Enabled = False
'frmServicos.Visible = False
frmGridServicos.Visible = False
frmTotaisGeral.Visible = False
frmTotaisProdServ.Visible = False
ExibirObjetosServicos

'colocar o nome da maquina na barra de status
Dim var_Maquina As String
Dim var_Caixa As String

Dim oIni As ini

Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"
var_Maquina = oIni.LerTexto("DADOS_MAQUINA", "maquina")
var_Caixa = oIni.LerTexto("DADOS_CAIXA", "caixa")
Set oIni = Nothing

StatusBar1.Panels(2).Text = var_Caixa
StatusBar1.Panels(4).Text = var_Maquina

'tipos de descontos e valores
Set oCfg = sysConfig("LIMITEDESCONTO")
vLimitarDesc = oCfg.Value
Set oCfg = Nothing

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

   Set oCfg = sysConfig("COPIAS_AP")
   iCopiasAP = CInt(oCfg.Value)
   
   Set oCfg = sysConfig("ENTREGA_AP")
   bEntregaAP = CBool(oCfg.Value)
   
   Set oCfg = sysConfig("IMP_AP")
   bImprAP = CBool(oCfg.Value)
   
   Set oCfg = sysConfig("CONF_IMPRESSAO_AP")
   bConfImprAP = CBool(oCfg.Value)
    
    Set oCfg = sysConfig("CONF_FECHAMENTO_AP")
    bFechAP = CBool(oCfg.Value)
   ' Set oCfg = Nothing
   
    Set oCfg = sysConfig("CONF_FECHAMENTO_AV")
    bFechAV = CBool(oCfg.Value)
    'Set oCfg = Nothing


Verificar_Caixa

StatusBar1.Panels(5).Text = Format(Date, "dd/mm/yy")

Set moCombo = New cComboHelper
End Sub

Private Sub ConsultarCaixaAtual()
sSQL = "SELECT * " & _
       "FROM caixa_dia " & _
       "WHERE (caixa = '" & StatusBar1.Panels(2).Text & "') and caixa_dia.status = 0;"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    StatusBar1.Panels(3).Text = ValidateNull(r("codcaixa"))
Else
    StatusBar1.Panels(3).Text = 0
End If
End Sub
'OS com NFS-e autorizada: "|12|15|" (para marcar a coluna NFSe do Grid_OS)
Private Function OSComNFSe() As String
Dim rNF As ADODB.Recordset
Dim s As String
s = "|"
If NFSe_BancoPronto() Then
   Set rNF = dbData.OpenRecordset("SELECT DISTINCT i.CodOS FROM NFSeItens i INNER JOIN NFSe n ON (n.IdNFSe = i.IdNFSe) WHERE (n.Situacao = 1);")
   Do While Not rNF.EOF
      s = s & rNF("CodOS") & "|"
      rNF.MoveNext
   Loop
   rNF.Close
   Set rNF = Nothing
End If
OSComNFSe = s
End Function

Private Sub FormatarGrid_OS_Situacao(rTabela As ADODB.Recordset)
Dim i As Integer
Dim aCor As ColorConstants
Dim totalRegistros As Long
'OS terminadas (filtro Financeiro Fechado): colunas NFSe, NFCe e NFe no fim do grid (depois do PEDIDO, que tem
'largura 0, entao aparecem logo depois da ENTRADA) com o "check" (ImgMarcada, igual ao Estorno do PDV)
Dim bNotas As Boolean
Dim sNotas As String
Dim sOSNFSe As String
Dim sOSNFCe As String
Dim sOSNFe As String
Dim nColNF As Integer
bNotas = optFinanceiroFechado.Value
If bNotas Then
   sNotas = "|^NFSe|^NFCe|^NFe"
   sOSNFSe = OSComNFSe()
   sOSNFCe = NFCeOS_ComNFCe()
   sOSNFe = NFeOS_ComNFe()
End If

'o grid vai ser recarregado: nenhuma OS fica selecionada, entao os botoes que dependem da linha voltam a desabilitar
'(so um novo clique em Grid_OS_Click reabilita). Vale para qualquer chamador, nao so para os filtros opt*_Click.
cmdReabrir.Enabled = False
cmdEmitirNFSe.Enabled = False
cmdEmitirNFCe.Enabled = False
cmdEmitirNFe.Enabled = False

With Grid_OS
   .Rows = 1       'INICIA O Grid_OS COM UMA LINHA
   .FixedCols = 0  'DETERMINA QUE NÃO HAJA COLUNA FIXA
   
   'Abaixo o cabeçalho é criado
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
   .FormatString = "^CÓD.|^TIPO|^SITUAÇÃO|^PGTO|^CLIENTE|^VEICULO|^ENTRADA|^PEDIDO" & sNotas
    .ColWidth(0) = 630
    .ColWidth(1) = 1000
    .ColWidth(2) = 1200
    .ColWidth(3) = 900
    .ColWidth(4) = 4000
    .ColWidth(5) = 3200
    .ColWidth(6) = 1350
    .ColWidth(7) = 0
    
    'colocar os cabeçalho em negrito
   For i = 0 To .Cols - 1
      .Col = i
      .Row = 0
      .CellFontBold = True
   Next
   
   .Redraw = False
   
   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         'ALINHAMENTO
         .ColAlignment(3) = 2
         .ColAlignment(4) = 1
         .ColAlignment(5) = 1
         
         'A linha abaixo cria mais linha no Grid_OS
         .Rows = .Rows + 1
         
         'Preenche com os dados, e assim sucessivamente
         .TextMatrix(.Rows - 1, 0) = Format(rTabela("cod_os"), "00000")
         .TextMatrix(.Rows - 1, 1) = rTabela("TIPO_OS")
         .TextMatrix(.Rows - 1, 2) = rTabela("var_status")
         .TextMatrix(.Rows - 1, 3) = rTabela("var_status_Financeiro")
         .TextMatrix(.Rows - 1, 4) = ValidateNull(rTabela("nome"))
         .TextMatrix(.Rows - 1, 5) = ValidateNull(rTabela("fabricante")) & " | " & ValidateNull(rTabela("modelo")) & " | " & ValidateNull(rTabela("ANO")) & " | " & ValidateNull(rTabela("PLACA"))
         .TextMatrix(.Rows - 1, 6) = Format(rTabela("DATA_ENTRADA"), "dd/mm/yy") & " - " & Format(rTabela("HORA_ENTRADA"), ocHRMN)
         .TextMatrix(.Rows - 1, 7) = Format(rTabela("cod_PEDIDO"), "00000")
         rTabela.MoveNext
      Loop
   End If
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
   .FormatString = "^CÓD.|^TECNICO|^FINANCEIRO|^CLIENTE|^EQUIPAMENTO|^ENTRADA|^PEDIDO" & sNotas
   .ColWidth(0) = 650
   .ColWidth(1) = 1500
   .ColWidth(2) = 1200
   .ColWidth(3) = 4000
   .ColWidth(4) = 3000
   .ColWidth(5) = 1350
   .ColWidth(6) = 0
    
    'colocar os cabeçalho em negrito
   For i = 0 To .Cols - 1
      .Col = i
      .Row = 0
      .CellFontBold = True
   Next
   
   .Redraw = False
   
   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         'ALINHAMENTO
         .ColAlignment(2) = 2
         .ColAlignment(3) = 1
         .ColAlignment(4) = 1
         
         'A linha abaixo cria mais linha no Grid_OS
         .Rows = .Rows + 1
         
         'Preenche com os dados, e assim sucessivamente
         .TextMatrix(.Rows - 1, 0) = Format(rTabela("cod_os"), "00000")
         .TextMatrix(.Rows - 1, 1) = rTabela("var_status")
         .TextMatrix(.Rows - 1, 2) = rTabela("var_status_Financeiro")
         .TextMatrix(.Rows - 1, 3) = ValidateNull(rTabela("nome"))
         .TextMatrix(.Rows - 1, 4) = ValidateNull(rTabela("Equipamento")) & " | " & ValidateNull(rTabela("Fabricante")) & " | " & ValidateNull(rTabela("Modelo"))
         .TextMatrix(.Rows - 1, 5) = Format(rTabela("DATA_ENTRADA"), "dd/mm/yy") & " - " & Format(rTabela("HORA_ENTRADA"), ocHRMN)
         .TextMatrix(.Rows - 1, 6) = Format(rTabela("cod_PEDIDO"), "00000")
         rTabela.MoveNext
      Loop
   End If
ElseIf vTipoOS = "Comunicação Visual" Then
   .FormatString = "^CÓD.|^TECNICO|^FINANCEIRO|^CLIENTE|^ENTRADA|^PEDIDO|^PEDIDO" & sNotas
   .ColWidth(0) = 650
   .ColWidth(1) = 1500
   .ColWidth(2) = 1200
   .ColWidth(3) = 7000
   .ColWidth(4) = 1700
   .ColWidth(5) = 0
   .ColWidth(6) = 0
    
    'colocar os cabeçalho em negrito
   For i = 0 To .Cols - 1
      .Col = i
      .Row = 0
      .CellFontBold = True
   Next
   
   .Redraw = False
   
   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         'ALINHAMENTO
         .ColAlignment(2) = 2
         .ColAlignment(3) = 1
         .ColAlignment(4) = 1
         
         'A linha abaixo cria mais linha no Grid_OS
         .Rows = .Rows + 1
         
         'Preenche com os dados, e assim sucessivamente
         .TextMatrix(.Rows - 1, 0) = Format(rTabela("cod_os"), "00000")
         .TextMatrix(.Rows - 1, 1) = rTabela("var_status")
         .TextMatrix(.Rows - 1, 2) = rTabela("var_status_Financeiro")
         .TextMatrix(.Rows - 1, 3) = ValidateNull(rTabela("nome"))
         .TextMatrix(.Rows - 1, 4) = Format(rTabela("DATA_ENTRADA"), "dd/mm/yy") & " - " & Format(rTabela("HORA_ENTRADA"), ocHRMN)
         .TextMatrix(.Rows - 1, 5) = Format(rTabela("cod_PEDIDO"), "00000")
         .TextMatrix(.Rows - 1, 6) = Format(rTabela("cod_PEDIDO"), "00000")
         rTabela.MoveNext
      Loop
   End If
End If

 'Colocar a coluna em negrito
   For i = 1 To .Rows - 1
      .Row = i
      .Col = 1
      .CellFontBold = True
   Next
 
   'mudar a cor da fonte
   For i = 1 To .Rows - 1
      If UCase(Trim(.TextMatrix(i, 2))) = UCase("À COMEÇAR") Then
         aCor = vbBlack
      ElseIf UCase(Trim(.TextMatrix(i, 2))) = UCase("EM EXECUÇÃO") Then
         aCor = &H8000&
      ElseIf UCase(Trim(.TextMatrix(i, 2))) = UCase("AGUARDANDO") Then
         aCor = vbBlue
      ElseIf UCase(Trim(.TextMatrix(i, 2))) = UCase("TERMINADO") Then
         aCor = vbRed
      End If
      
      .Col = 2 'a coluna do aberto ou fechado
      .Row = i
      .CellForeColor = aCor
   Next

   'colunas das notas: estreita cliente/veiculo/equipamento para caber na largura do grid
   If bNotas And .Cols >= 3 Then
      nColNF = .Cols - 3
      If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
         .ColWidth(4) = 3200
         .ColWidth(5) = 2300
      ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
         .ColWidth(3) = 3200
         .ColWidth(4) = 2600
      ElseIf vTipoOS = "Comunicação Visual" Then
         .ColWidth(3) = 5400
      End If
      For i = nColNF To nColNF + 2
         .ColWidth(i) = 540
         .ColAlignment(i) = flexAlignCenterCenter
      Next
      'NFSe: OS com NFS-e autorizada; NFCe e NFe: pedido da OS com NFC-e / NF-e autorizada
      For i = 1 To .Rows - 1
         If InStr(1, sOSNFSe, "|" & Val(.TextMatrix(i, 0)) & "|") > 0 Then
            .Row = i
            .Col = nColNF
            Set .CellPicture = ImgMarcada.Picture
            .CellPictureAlignment = flexAlignCenterCenter
         End If
         If InStr(1, sOSNFCe, "|" & Val(.TextMatrix(i, 0)) & "|") > 0 Then
            .Row = i
            .Col = nColNF + 1
            Set .CellPicture = ImgMarcada.Picture
            .CellPictureAlignment = flexAlignCenterCenter
         End If
         If InStr(1, sOSNFe, "|" & Val(.TextMatrix(i, 0)) & "|") > 0 Then
            .Row = i
            .Col = nColNF + 2
            Set .CellPicture = ImgMarcada.Picture
            .CellPictureAlignment = flexAlignCenterCenter
         End If
      Next
   End If

   .Redraw = True
End With
End Sub
Public Function SomaGrid(var_Grid As MSFlexGrid, Col As Integer) As Currency
'Dim i As Integer
Dim Valor As Currency

Valor = 0
For i = 0 To var_Grid.Rows - 1
   If IsNumeric(var_Grid.TextMatrix(i, Col)) Then
      Valor = Valor + CDbl(var_Grid.TextMatrix(i, Col))
   End If
Next

SomaGrid = Valor
End Function



Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
If txtCodOS.Text <> "" And cmdGerarEntrada.Enabled = True Then
    MsgBox "A Ordem de Serviço iniciada ainda não foi salvo", vbInformation, "Aviso do Sistema"
    Cancel = True
    SSTab1.Tab = 1
    Exit Sub
ElseIf Not ConfirmarSaidaDaOS() Then
    Cancel = True
Else
    KillProcess "Ordem de Serviço"
End If
End Sub

Private Sub cmdCancelarEntrada_Click()
If txtCodOS.Text = "" Then Exit Sub

If ShowMsg("Cancelando a OS todos os produtos adicionado até agora serão perdidos!" & vbCrLf & "Deseja cancelar essa OS ?", vbQuestion + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub

   vVisitaAtiva = 0
   'EXCLUIR NA TABELA OS
   dbData.Execute "DELETE FROM os WHERE (cod_os = " & txtCodOS.Text & ");"
   
   'EXCLUIR NA TABELA PEDIDOS_ITENS
   dbData.Execute "DELETE FROM pedidos_itens WHERE (cod_pedido = " & txtCodPedido.Text & ");"
   
   'EXCLUIR NA TABELA PEDIDOS
   dbData.Execute "DELETE FROM pedidos WHERE (cod_pedido = " & txtCodPedido.Text & ");"
   
   'EXCLUIR NA TABELA PARCELAS
   dbData.Execute "DELETE FROM parcelas WHERE (cod_pedido = " & txtCodPedido.Text & ");"

    If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
        dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM OS_Equipamento_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"
    ElseIf vTipoOS = "Recapadora" Then
        dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM OS_Equipamento_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"
    ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
        dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM OS_Equipamento WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"
    ElseIf vTipoOS = "Comunicação Visual" Then
        'dbData.Execute "DELETE FROM OS_acessorios_Auto WHERE (cod_os = " & txtCodOS.Text & ");"
        'dbData.Execute "DELETE FROM OS_Equipamento WHERE (cod_os = " & txtCodOS.Text & ");"
        dbData.Execute "DELETE FROM OS_Servicos_Comunicacao WHERE (cod_os = " & txtCodOS.Text & ");"
        'dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"
    End If

   'EXCLUIR NA TABELA SITUAÇÃO
   'dbData.Execute "DELETE FROM os_situacao_auto WHERE (cod_os = " & txtCodOS.Text & ");"

LimparObjetos_Entrada
LimparObjetos_Servicos
LimparObjetos_Pecas
txtCodOS.Text = ""
txtCodPedido.Text = ""
Form_Load
End Sub

Private Sub Grid_OS_Click()
If Grid_OS.Col <> 0 Then Exit Sub

MostrarGrid_PecasServicos

'Dim i As Integer
'For i = 1 To Grid_OS.Rows - 1
'   If UCase(Trim(Grid_OS.TextMatrix(i, 1))) = UCase("À COMEÇAR") Then
'      cmdEditarOS.Enabled = True
'   ElseIf UCase(Trim(Grid_OS.TextMatrix(i, 1))) = UCase("EM EXECUÇÃO") Then
'      cmdEditarOS.Enabled = True
'   ElseIf UCase(Trim(Grid_OS.TextMatrix(i, 1))) = UCase("AGUARDANDO") Then
'      cmdEditarOS.Enabled = True
'   ElseIf UCase(Trim(Grid_OS.TextMatrix(i, 1))) = UCase("TERMINADO") Then
'      cmdEditarOS.Enabled = False
'   End If
'Next

Dim posit As Long
posit = Grid_OS.Row

Dim iColStatus As Integer
Dim iColFinanceiro As Integer
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
    iColStatus = 2
    iColFinanceiro = 3
Else
    iColStatus = 1
    iColFinanceiro = 2
End If

If (Trim(Grid_OS.TextMatrix(posit, iColStatus))) = ("À COMEÇAR") Then
    'MsgBox Trim(Grid_OS.TextMatrix(posit, 1))
      cmdEditarOS.Enabled = True
      cmdFinanceiroOS.Enabled = False
      cmdImpEntrada1.Enabled = True
      cmdImpOrcamento1.Enabled = False
      cmdImpPedido1.Enabled = False
   ElseIf (Trim(Grid_OS.TextMatrix(posit, iColStatus))) = ("EM EXECUÇÃO") Then
   'MsgBox Trim(Grid_OS.TextMatrix(posit, 1))
      cmdEditarOS.Enabled = True
      cmdFinanceiroOS.Enabled = False
      cmdImpEntrada1.Enabled = True
      cmdImpOrcamento1.Enabled = True
      cmdImpPedido1.Enabled = False
   ElseIf (Trim(Grid_OS.TextMatrix(posit, iColStatus))) = ("AGUARDANDO") Then
   'MsgBox Trim(Grid_OS.TextMatrix(posit, 1))
      cmdEditarOS.Enabled = True
      cmdFinanceiroOS.Enabled = False
      cmdImpEntrada1.Enabled = True
      cmdImpOrcamento1.Enabled = True
      cmdImpPedido1.Enabled = False
   ElseIf (Trim(Grid_OS.TextMatrix(posit, iColStatus))) = ("TERMINADO") Then
    If (Trim(Grid_OS.TextMatrix(posit, iColFinanceiro))) = ("ABERTO") Then
        cmdFinanceiroOS.Enabled = True
        cmdImpPedido1.Enabled = False
        cmdImpGarantia1.Enabled = False
    Else
        cmdFinanceiroOS.Enabled = False
        cmdImpPedido1.Enabled = True
        cmdImpGarantia1.Enabled = True
    End If
      cmdEditarOS.Enabled = False
      cmdImpEntrada1.Enabled = True
      cmdImpOrcamento1.Enabled = True
   End If
cmdExcluir.Enabled = (optFinanceiroAberto.Value = True And posit > 0 And Val(Grid_OS.TextMatrix(posit, 0)) > 0)

'reabrir o financeiro: so com o filtro Financeiro Fechado e uma OS realmente selecionada no grid
cmdReabrir.Enabled = (optFinanceiroFechado.Value = True And posit > 0 And Val(Grid_OS.TextMatrix(posit, 0)) > 0)
If cmdReabrir.Enabled Then cmdReabrir.Enabled = UsuarioPodeReabrirOS()

'emitir NFS-e / NFC-e / NF-e: so com o filtro Financeiro Fechado e uma OS realmente selecionada no grid
Dim bEmitirNF As Boolean
bEmitirNF = (optFinanceiroFechado.Value = True And posit > 0 And Val(Grid_OS.TextMatrix(posit, 0)) > 0)
cmdEmitirNFSe.Enabled = bEmitirNF
cmdEmitirNFCe.Enabled = bEmitirNF
cmdEmitirNFe.Enabled = bEmitirNF
End Sub




Private Sub Menu_Cadastro_Acessorios_Click()
OS_Automoveis_Acessorios.Show 1
End Sub

Private Sub menu_Cadastro_Cliente_Click()
Clientes_Cadastro.Show 1
End Sub


Private Sub menu_Cadastro_Oleo_Click()
OS_ControleOleo.Show 1
End Sub

Private Sub Menu_Cadastro_Parecer_Click()
If txtCodOS.Text = "" Then Exit Sub

sSQL = "SELECT OBS FROM os WHERE (cod_os = " & txtCodOS.Text & ");"
Set rs = dbData.OpenRecordset(sSQL)

If Not rs.BOF Then
   txtParecerTecnico.Text = ValidateNull(rs("OBS"))
End If


SSTab1.Tab = 1
frmParecer.Visible = True
End Sub

Private Sub menu_Cadastro_Pecas_Click()
Produtos_Cadastro.Show 1
End Sub

Private Sub menu_Cadastro_Pneus_Click()
OS_Recapadora_Pneus.Show 1
End Sub

Private Sub menu_Cadastro_Servicos_Click()
If vTipoOS = "Automóveis" Then
    OS_CAD_Servicos_Geral.Show 1
ElseIf vTipoOS = "Motocicletas" Then
    OS_CAD_Servicos_Geral.Show 1
ElseIf vTipoOS = "Recapadora" Then
    OS_CAD_Servicos_Recapadora.Show 1
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    OS_CAD_Servicos_Geral.Show 1
ElseIf vTipoOS = "Comunicação Visual" Then
    OS_CAD_Servicos_Geral.Show 1
End If
End Sub



Private Sub Menu_Cadastro_Situacoes_Click()
OS_Situacao.Show 1
End Sub

Private Sub Menu_Consulta_Oleo_Click()
frmHistoricoOleo.Show 1
End Sub

'Botao NFSe: gera a NFS-e da OS terminada selecionada no grid e abre o Editar (se a OS ja tem nota, abre a nota)
'Botao NFCe: NFC-e das pecas da OS terminada selecionada (modNFCeOS; servicos vao na NFS-e)
Private Sub cmdEmitirNFCe_Click()
Dim lCodOS As Long
If Grid_OS.Row < 1 Then Exit Sub
lCodOS = Val(Grid_OS.TextMatrix(Grid_OS.Row, 0))
If lCodOS = 0 Then Exit Sub
NFCeOS_Gerar lCodOS
Screen.MousePointer = vbDefault
'recarrega o grid (mesmo caminho do filtro) para o check da coluna NFCe aparecer
If optFinanceiroFechado.Value Then optFinanceiroFechado_Click
End Sub

'Botao NFe: leva o pedido da OS terminada selecionada para a NF-e do Online Commerce (modNFeOS)
Private Sub cmdEmitirNFe_Click()
Dim lCodOS As Long
If Grid_OS.Row < 1 Then Exit Sub
lCodOS = Val(Grid_OS.TextMatrix(Grid_OS.Row, 0))
If lCodOS = 0 Then Exit Sub
NFeOS_Abrir lCodOS
End Sub

Private Sub cmdEmitirNFSe_Click()
Dim lCodOS As Long
If Grid_OS.Row < 1 Then Exit Sub
lCodOS = Val(Grid_OS.TextMatrix(Grid_OS.Row, 0))
If lCodOS = 0 Then Exit Sub
If Not NFSe_BancoPronto() Then
   MsgBox "O banco de dados ainda não tem as tabelas da NFS-e." & vbCrLf & "Rode a atualização do sistema (script 178) e tente de novo.", vbExclamation, "NFS-e"
   Exit Sub
End If
frmNFSe.NovaDaOS lCodOS
'recarrega o grid (mesmo caminho do filtro) para o check da coluna NFSe aparecer
If optFinanceiroFechado.Value Then optFinanceiroFechado_Click
End Sub

'NFS-e (padrao nacional) das OS finalizadas: tela frmNFSe (modNFSe + NFSe\NFSeEmissor.exe)
Private Sub Menu_NFSe_Notas_Click()
If Not NFSe_BancoPronto() Then
   MsgBox "O banco de dados ainda não tem as tabelas da NFS-e." & vbCrLf & "Rode a atualização do sistema (script 178) e tente de novo.", vbExclamation, "NFS-e"
   Exit Sub
End If
frmNFSe.Show vbModal
End Sub

Private Sub Menu_Consulta_OS_Click()
OS_Consulta.lCodOSSelecionado = 0
OS_Consulta.Show vbModal
If OS_Consulta.lCodOSSelecionado <> 0 Then
    SSTab1.Tab = 1
    frmSecundario.Enabled = True
    cboStatus.Enabled = True
    cmdGerarEntrada.Enabled = False
    cmdCancelarEntrada.Enabled = False
    cmdAlterar.Enabled = True
    cmdApagar.Enabled = True
    cmdNovo.Enabled = True
    txtCodOS.Text = ""
    txtCodOS.Text = OS_Consulta.lCodOSSelecionado
End If
Unload OS_Consulta
End Sub

Private Sub Menu_Consulta_Placa_Click()
If vTipoOS <> "Automóveis" And vTipoOS <> "Motocicletas" And vTipoOS <> "Recapadora" Then
   MsgBox "Consulta por Placa disponível apenas para veículos!", vbInformation, "Aviso do Sistema"
   Exit Sub
End If

frmBuscarPlaca.lCodOSSelecionado = 0
frmBuscarPlaca.Show vbModal
If frmBuscarPlaca.lCodOSSelecionado <> 0 Then
    SSTab1.Tab = 1
    frmSecundario.Enabled = True
    cboStatus.Enabled = True
    cmdGerarEntrada.Enabled = False
    cmdCancelarEntrada.Enabled = False
    cmdAlterar.Enabled = True
    cmdApagar.Enabled = True
    cmdNovo.Enabled = True
    txtCodOS.Text = ""
    txtCodOS.Text = frmBuscarPlaca.lCodOSSelecionado
End If
Unload frmBuscarPlaca
End Sub

Private Sub menu_Impressao_Entrada_Click()
'abrindo arquivo .ini
Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"

'nome da maquina
var_ImpNormal = oIni.LerTexto("IMPRESSORA_NORMAL", "impressora")

If sPDFImpressoraEmail <> "" Then var_ImpNormal = sPDFImpressoraEmail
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

If txtCodOS.Text = "" Or txtCodCliente.Text = "" Then
'If txtCodOS.Text = "" Or txtCodCliente.Text = "" Or cboFabricante.Text = "" Then
   ShowMsg "Não é possível imprimir uma Ordem de Serviço em branco!", vbInformation
   Exit Sub
End If

Me.Hide

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    With REL_OS_Entrada_Automoveis
        .txtOS.Caption = " " & Format(txtCodOS.Text, "000000")
        .txtCliente.Caption = " " & UCase(cboCliente.Text)
        .txtSaida.Caption = " " & Format(mskDataSaida.Text, "dd/mm/yy") & " - " & Format(mskHoraSaida.Text, "hh:mm")
        .txtDataEntrada.Caption = " " & Format(mskDataEntrada.Text, "dd/mm/yy") & " - " & Format(mskHoraEntrada.Text, "hh:mm")
        .txtFuncionario.Caption = " " & UCase(cboFuncionario)
        .txtFabricante.Caption = " " & UCase(cboFabricante.Text)
        .txtModelo.Caption = " " & UCase(cboModelo.Text)
        .txtAno.Caption = " " & UCase(txtAno.Text)
        .txtCor.Caption = " " & UCase(cboCor.Text)
        .txtPlaca1.Caption = " " & UCase(txtPlaca.Text)
        .txtChassi.Caption = " " & UCase(txtChassi.Text)
        .txtKM.Caption = " " & UCase(txtKM.Text)
        .txtTanque.Caption = " " & UCase(cboTanque.Text)
        .txtDescricao.Caption = " " & UCase(txtPareceCliente.Text)
        '.txtEquipamento.Caption = " " & UCase(cboFabricante.Text) & " - " & UCase(cboModelo.Text) & " - " & UCase(txtAno.Text) & " - " & UCase(txtPlaca.Text)
        .Preencher_Acessorios txtCodOS.Text
        .Preencher_Situacao txtCodOS.Text
        .Relatorio.NumeroRegistros = 1
        .Relatorio.NomeImpressora = var_ImpNormal
        .Relatorio.Visualizar = Not bSemPrevia
        .Relatorio.Ativar
    End With
    Unload REL_OS_Entrada_Automoveis
ElseIf vTipoOS = "Recapadora" Then
    With REL_OS_Entrada_Automoveis
        .txtOS.Caption = " " & Format(txtCodOS.Text, "000000")
        .txtCliente.Caption = " " & UCase(cboCliente.Text)
        .txtSaida.Caption = " " & Format(mskDataSaida.Text, "dd/mm/yy") & " - " & Format(mskHoraSaida.Text, "hh:mm")
        .txtDataEntrada.Caption = " " & Format(mskDataEntrada.Text, "dd/mm/yy") & " - " & Format(mskHoraEntrada.Text, "hh:mm")
        .txtFuncionario.Caption = " " & UCase(cboFuncionario)
        .txtFabricante.Caption = " " & UCase(cboFabricante.Text)
        .txtModelo.Caption = " " & UCase(cboModelo.Text)
        .txtAno.Caption = " " & UCase(txtAno.Text)
        .txtCor.Caption = " " & UCase(cboCor.Text)
        .txtPlaca1.Caption = " " & UCase(txtPlaca.Text)
        .txtKM.Caption = " " & UCase(txtKM.Text)
        .txtTanque.Caption = " " & UCase(cboTanque.Text)
        .txtDescricao.Caption = " " & UCase(txtPareceCliente.Text)
        '.txtEquipamento.Caption = " " & UCase(cboFabricante.Text) & " - " & UCase(cboModelo.Text) & " - " & UCase(txtAno.Text) & " - " & UCase(txtPlaca.Text)
        .Preencher_Acessorios txtCodOS.Text
        .Preencher_Situacao txtCodOS.Text
        .Relatorio.NumeroRegistros = 1
        .Relatorio.NomeImpressora = var_ImpNormal
        .Relatorio.Visualizar = Not bSemPrevia
        .Relatorio.Ativar
    End With
    Unload REL_OS_Entrada_Automoveis
ElseIf vTipoOS = "Informática" Then
    With REL_OS_Entrada_Informatica
        .txtOS.Caption = " " & Format(txtCodOS.Text, "000000")
        .txtCliente.Caption = " " & UCase(cboCliente.Text)
        .txtSaida.Caption = " " & Format(mskDataSaida.Text, "dd/mm/yy") & " - " & Format(mskHoraSaida.Text, "hh:mm")
        .txtDataEntrada.Caption = " " & Format(mskDataEntrada.Text, "dd/mm/yy") & " - " & Format(mskHoraEntrada.Text, "hh:mm")
        .txtFuncionario.Caption = " " & UCase(cboFuncionario)
        
        '.txtFabricante.Caption = " " & UCase(cboFabricante.Text)
        '.txtModelo.Caption = " " & UCase(cboModelo.Text)
        '.txtEquipamento.Caption = " " & UCase(cboTanque.Text)
        
        .txtEquipamento.Caption = " " & UCase(cboTanque.Text)
        .txtMarca.Caption = " " & UCase(cboFabricante.Text)
        .txtModelo.Caption = " " & UCase(cboModelo.Text)
        
        .txtDescricao.Caption = " " & UCase(txtPareceCliente.Text)
        .Preencher_Acessorios txtCodOS.Text
        .Preencher_Situacao txtCodOS.Text
        .Relatorio.NumeroRegistros = 1
        .Relatorio.NomeImpressora = var_ImpNormal
        .Relatorio.Visualizar = Not bSemPrevia
        .Relatorio.Ativar
    End With
    Unload REL_OS_Entrada_Informatica
ElseIf vTipoOS = "Celular" Then
    With REL_OS_Entrada_Celular
        .txtOS.Caption = " " & Format(txtCodOS.Text, "000000")
        .txtCliente.Caption = " " & UCase(cboCliente.Text)
        .txtSaida.Caption = " " & Format(mskDataSaida.Text, "dd/mm/yy") & " - " & Format(mskHoraSaida.Text, "hh:mm")
        .txtDataEntrada.Caption = " " & Format(mskDataEntrada.Text, "dd/mm/yy") & " - " & Format(mskHoraEntrada.Text, "hh:mm")
        .txtFuncionario.Caption = " " & UCase(cboFuncionario)
        
        '.txtFabricante.Caption = " " & UCase(cboFabricante.Text)
        '.txtModelo.Caption = " " & UCase(cboModelo.Text)
        '.txtEquipamento.Caption = " " & UCase(cboTanque.Text)
        
        .txtEquipamento.Caption = " " & UCase(cboTanque.Text)
        .txtMarca.Caption = " " & UCase(cboFabricante.Text)
        .txtModelo.Caption = " " & UCase(cboModelo.Text)
        
        .txtDescricao.Caption = " " & UCase(txtPareceCliente.Text)
        .Preencher_Acessorios txtCodOS.Text
        .Preencher_Situacao txtCodOS.Text
        .Relatorio.NumeroRegistros = 1
        .Relatorio.NomeImpressora = var_ImpNormal
        .Relatorio.Visualizar = Not bSemPrevia
        .Relatorio.Ativar
    End With
    Unload REL_OS_Entrada_Celular

ElseIf vTipoOS = "Climatização" Then
    With REL_OS_Entrada_Informatica
        .txtOS.Caption = " " & Format(txtCodOS.Text, "000000")
        .txtCliente.Caption = " " & UCase(cboCliente.Text)
        .txtSaida.Caption = " " & Format(mskDataSaida.Text, "dd/mm/yy") & " - " & Format(mskHoraSaida.Text, "hh:mm")
        .txtDataEntrada.Caption = " " & Format(mskDataEntrada.Text, "dd/mm/yy") & " - " & Format(mskHoraEntrada.Text, "hh:mm")
        .txtFuncionario.Caption = " " & UCase(cboFuncionario)
        .txtEquipamento.Caption = " " & UCase(cboTanque.Text)
        .txtMarca.Caption = " " & UCase(cboFabricante.Text)
        .txtModelo.Caption = " " & UCase(cboModelo.Text)
        .txtDescricao.Caption = " " & UCase(txtPareceCliente.Text)
        .Preencher_Acessorios txtCodOS.Text
        .Preencher_Situacao txtCodOS.Text
        .Relatorio.NumeroRegistros = 1
        .Relatorio.NomeImpressora = var_ImpNormal
        .Relatorio.Visualizar = Not bSemPrevia
        .Relatorio.Ativar
    End With
    Unload REL_OS_Entrada_Informatica
ElseIf vTipoOS = "Comunicação Visual" Then
    With REL_OS_Entrada_Informatica
        .txtOS.Caption = " " & Format(txtCodOS.Text, "000000")
        .txtCliente.Caption = " " & UCase(cboCliente.Text)
        .txtSaida.Caption = " " & Format(mskDataSaida.Text, "dd/mm/yy") & " - " & Format(mskHoraSaida.Text, "hh:mm")
        .txtDataEntrada.Caption = " " & Format(mskDataEntrada.Text, "dd/mm/yy") & " - " & Format(mskHoraEntrada.Text, "hh:mm")
        .txtFuncionario.Caption = " " & UCase(cboFuncionario)
        
        '.txtFabricante.Caption = " " & UCase(cboFabricante.Text)
        '.txtModelo.Caption = " " & UCase(cboModelo.Text)
        '.txtEquipamento.Caption = " " & UCase(cboTanque.Text)
        
        .txtEquipamento.Caption = " " & UCase(cboTanque.Text)
        .txtMarca.Caption = " " & UCase(cboFabricante.Text)
        .txtModelo.Caption = " " & UCase(cboModelo.Text)
        
        .txtDescricao.Caption = " " & UCase(txtPareceCliente.Text)
        .Preencher_Acessorios txtCodOS.Text
        .Preencher_Situacao txtCodOS.Text
        .Relatorio.NumeroRegistros = 1
        .Relatorio.NomeImpressora = var_ImpNormal
        .Relatorio.Visualizar = Not bSemPrevia
        .Relatorio.Ativar
    End With
    Unload REL_OS_Entrada_Informatica
End If
If bSemPrevia Then Me.Show Else Me.Show 1
End Sub

Private Sub Menu_Atendimento_Externo_Click()
'abre a agenda de visitas (atendimento externo) - OS_AtendExterno; a visita e independente da OS e depois e convertida em OS
OS_AtendExterno.Abrir
If vVisitaConv > 0 Then IniciarOSDaVisita
End Sub

Private Sub IniciarAvisoVisitas()
'liga o timer de aviso das visitas (so Climatizacao); idempotente, pois o Form_Load roda de novo a cada OS salva
If vTipoOS <> "Climatização" Then Exit Sub
If tmrAvisoVisita Is Nothing Then
    On Error Resume Next
    Set tmrAvisoVisita = Me.Controls.Add("VB.Timer", "tmrAvisoVisita")
    If Err.Number <> 0 Then
        Err.Clear
        Set tmrAvisoVisita = Nothing
        Exit Sub
    End If
    On Error GoTo 0
    tmrAvisoVisita.Interval = 60000
End If
tmrAvisoVisita.Enabled = True
End Sub

Private Sub tmrAvisoVisita_Timer()
Static bEmUso As Boolean

If bEmUso Then Exit Sub
If Now < mAvisoProxTentativa Then Exit Sub
bEmUso = True
On Error Resume Next
EnviarAvisosVisitas
On Error GoTo 0
bEmUso = False
End Sub

Private Sub EnviarAvisosVisitas()
'visitas AGENDADAS de hoje, com aviso ligado e ainda nao avisadas, cujo horario cai nos proximos 15 minutos:
'manda o WhatsApp para o celular do tecnico (cadastro de funcionario) e grava AVISO_ENVIADO
Dim r As ADODB.Recordset
Dim sSQL As String
Dim sHIni As String
Dim sHFim As String
Dim dFim As Date
Dim cCod As Collection
Dim cCel As Collection
Dim cTxt As Collection
Dim sEnd As String
Dim sTxt As String
Dim sCel As String
Dim sMsg As String
Dim i As Long
Dim nMin As Long
Dim sQuando As String

dFim = DateAdd("n", 15, Now)
sHIni = Format(Time, "hh:nn")
If Format(dFim, "yyyymmdd") <> Format(Date, "yyyymmdd") Then sHFim = "23:59" Else sHFim = Format(dFim, "hh:nn")

sSQL = "SELECT V.CODIGO, V.HORA_AGENDADA, V.TELEFONE_CONTATO, V.LOCAL_DESCRICAO, V.ENDERECO, V.NUMERO, V.COMPLEMENTO, V.BAIRRO, V.CIDADE, " & _
       "V.REFERENCIA, V.PROBLEMA_RELATADO, " & _
       "(SELECT TOP 1 nome FROM cliente WHERE codigo = V.COD_CLIENTE) AS CLIENTE, " & _
       "(SELECT TOP 1 CELULAR FROM funcionario WHERE codigo = V.COD_TECNICO) AS CEL_TEC " & _
       "FROM OS_Atendimento_Externo V WHERE V.STATUS_VISITA = 'AGENDADA' AND V.AVISO_TECNICO = 1 AND V.AVISO_ENVIADO IS NULL " & _
       "AND V.COD_TECNICO IS NOT NULL AND V.DATA_AGENDADA >= '" & Format(Date, "yyyymmdd") & "' AND V.DATA_AGENDADA < '" & Format(Date + 1, "yyyymmdd") & "' " & _
       "AND V.HORA_AGENDADA >= '" & sHIni & "' AND V.HORA_AGENDADA <= '" & sHFim & "' ORDER BY V.HORA_AGENDADA;"
Set r = dbData.OpenRecordset(sSQL)

Set cCod = New Collection
Set cCel = New Collection
Set cTxt = New Collection
Do While Not r.EOF
    sCel = PDFZap_Digitos(ValidateNull(r("CEL_TEC")) & "")
    If Len(sCel) >= 10 Then
        sEnd = ValidateNull(r("ENDERECO")) & ""
        If (ValidateNull(r("NUMERO")) & "") <> "" Then sEnd = sEnd & ", " & ValidateNull(r("NUMERO"))
        If (ValidateNull(r("COMPLEMENTO")) & "") <> "" Then sEnd = sEnd & " - " & ValidateNull(r("COMPLEMENTO"))
        If (ValidateNull(r("BAIRRO")) & "") <> "" Then sEnd = sEnd & " - " & ValidateNull(r("BAIRRO"))
        If (ValidateNull(r("CIDADE")) & "") <> "" Then sEnd = sEnd & " - " & ValidateNull(r("CIDADE"))
        nMin = DateDiff("n", Time, TimeValue(ValidateNull(r("HORA_AGENDADA")) & ":00"))
        If nMin < 1 Then sQuando = "agora" Else sQuando = "daqui a " & nMin & IIf(nMin = 1, " minuto", " minutos")
        sTxt = "*VOCÊ TEM UMA VISITA TÉCNICA ÀS " & ValidateNull(r("HORA_AGENDADA")) & " hs (" & sQuando & ")*" & vbLf & _
               "Cliente: " & ValidateNull(r("CLIENTE")) & vbLf
        If (ValidateNull(r("TELEFONE_CONTATO")) & "") <> "" Then sTxt = sTxt & "Celular: " & ValidateNull(r("TELEFONE_CONTATO")) & vbLf
        sTxt = sTxt & "Endereço: " & sEnd & vbLf
        If (ValidateNull(r("REFERENCIA")) & "") <> "" Then sTxt = sTxt & "Referência: " & ValidateNull(r("REFERENCIA")) & vbLf
        If (ValidateNull(r("PROBLEMA_RELATADO")) & "") <> "" Then sTxt = sTxt & "Problema: " & ValidateNull(r("PROBLEMA_RELATADO"))
        cCod.Add CLng(r("CODIGO"))
        cCel.Add sCel
        cTxt.Add sTxt
    End If
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing

For i = 1 To cCod.Count
    If ZapOnlineEnviar(cCel(i), cTxt(i), "", sMsg) Then
        dbData.Execute "UPDATE OS_Atendimento_Externo SET AVISO_ENVIADO = GETDATE() WHERE CODIGO = " & cCod(i)
    Else
        mAvisoProxTentativa = DateAdd("n", 3, Now)
        Exit For
    End If
Next i
End Sub

Public Sub IniciarOSDaVisita()
'a agenda pediu para converter uma visita: abre uma OS nova ja com o cliente e o problema relatado
Dim lVisita As Long
Dim n As Long

lVisita = vVisitaConv
vVisitaConv = 0
If txtCodOS.Text <> "" Or Not cmdNovo.Enabled Then
    ShowMsg "Há uma OS em andamento. Conclua ou cancele essa OS antes de converter a visita.", vbInformation
    Exit Sub
End If

If Not ConfirmarSaidaDaOS() Then Exit Sub
SSTab1.Tab = 1
cmdNovo_Click
If txtCodOS.Text = "" Then Exit Sub

vVisitaAtiva = lVisita
CboCliente_GotFocus
For n = 0 To cboCliente.ListCount - 1
    If cboCliente.ItemData(n) = vClienteConv Then cboCliente.ListIndex = n: Exit For
Next n
txtCodCliente.Text = CStr(vClienteConv)
txtPareceCliente.Text = vProblemaConv
End Sub

Private Sub VincularVisitaOS()
'grava o vinculo visita x OS (ja salva), marca a visita como CONVERTIDA e oferece a taxa de visita na 1a OS
Dim lVisita As Long
Dim nJa As Long
Dim rV As ADODB.Recordset
Dim sErr As String

lVisita = vVisitaAtiva
vVisitaAtiva = 0
On Error GoTo deuErro

Set rV = dbData.OpenRecordset("SELECT COUNT(*) AS n FROM OS_Atendimento_Externo_OS WHERE COD_VISITA = " & lVisita & ";")
If Not rV.EOF Then nJa = Val(ValidateNull(rV("n")) & "")
If rV.State <> 0 Then rV.Close
Set rV = Nothing

dbData.Execute "INSERT INTO OS_Atendimento_Externo_OS (COD_VISITA, COD_OS) VALUES (" & lVisita & ", " & txtCodOS.Text & ")"
dbData.Execute "UPDATE OS_Atendimento_Externo SET STATUS_VISITA = 'CONVERTIDA' WHERE CODIGO = " & lVisita
If nJa = 0 Then OfertarTaxaVisita vTecnicoConv
Exit Sub

deuErro:
sErr = Err.Description
ShowMsg "A OS foi gravada, mas não foi possível vinculá-la à visita " & lVisita & "." & vbCr & sErr, vbExclamation
End Sub

Private Sub OfertarTaxaVisita(ByVal CodTecnico As Long)
'depois de INCLUIR um atendimento externo: oferece lancar a taxa de visita (servico apontado pelo parametro
'COD_SERVICO_TAXA_VISITA, script 200) na OS. So Climatizacao (OS_Servicos_Auto). Nao lanca se ja houver a taxa na OS.
Dim rT As ADODB.Recordset
Dim vCodServ As Long, vNome As String, vValor As Currency, vJa As Long, sMec As String

If OS_FECHADA Then Exit Sub
If txtCodOS.Text = "" Or txtCodPedido.Text = "" Then Exit Sub

Set rT = dbData.OpenRecordset("SELECT config_valor FROM configuracao WHERE config_nome = 'COD_SERVICO_TAXA_VISITA';")
If Not rT.EOF Then vCodServ = Val(ValidateNull(rT("config_valor")) & "")
If rT.State <> 0 Then rT.Close
If vCodServ = 0 Then Set rT = Nothing: Exit Sub

Set rT = dbData.OpenRecordset("SELECT servico, valor FROM OS_Servicos WHERE codigo = " & vCodServ & ";")
If rT.EOF Then
    If rT.State <> 0 Then rT.Close
    Set rT = Nothing
    Exit Sub
End If
vNome = ValidateNull(rT("servico")) & ""
vValor = CCur(Val(Replace(ValidateNull(rT("valor")) & "", ",", ".")))
If rT.State <> 0 Then rT.Close

If vValor <= 0 Then
    Set rT = Nothing
    ShowMsg "A taxa de visita não foi lançada: o serviço """ & vNome & """ está com valor zerado." & vbCr & "Cadastre o valor em Cadastro > Serviços e lance a taxa manualmente.", vbInformation
    Exit Sub
End If

Set rT = dbData.OpenRecordset("SELECT COUNT(*) AS n FROM OS_Servicos_Auto WHERE cod_os = " & txtCodOS.Text & " AND cod_servico = " & vCodServ & ";")
If Not rT.EOF Then vJa = Val(ValidateNull(rT("n")) & "")
If rT.State <> 0 Then rT.Close
Set rT = Nothing
If vJa > 0 Then Exit Sub

If ShowMsg("Adicionar a taxa de visita a esta OS?" & vbCr & vbCr & vNome & " - R$ " & Format(vValor, "#,##0.00"), vbQuestion + vbYesNo) = vbNo Then Exit Sub

AutoNumeracao_Servico
sMec = IIf(CodTecnico > 0, CStr(CodTecnico), "NULL")
dbData.Execute "INSERT INTO OS_Servicos_Auto (codigo, cod_os, descricao, preco, quantidade, subtotal, desconto, total, data, cod_mecanico, cod_servico) VALUES (" & _
   xServ & ", " & txtCodOS.Text & ", '" & Replace(Left$(vNome, 40), "'", "''") & "', " & Replace(CStr(vValor), ",", ".") & ", 1, " & Replace(CStr(vValor), ",", ".") & ", 0, " & Replace(CStr(vValor), ",", ".") & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), " & sMec & ", " & vCodServ & ")"

MostrarGrid_Servicos

    'atualizar tabela OS
    dbData.Execute "UPDATE OS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_OS = " & txtCodOS.Text & ")"
    
    'atualizar tabela PEDIDOS
    dbData.Execute "UPDATE PEDIDOS SET " & _
    "SUBTOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Subtotal), 0) FROM pedidos_itens WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "ValorDescReal = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "VALOR_DESC = (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(desconto), 0) FROM pedidos_itens AS pedidos_itens_1 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")), " & _
    "TOTAL = (SELECT ISNULL(SUM(preco * quantidade), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_2 WHERE (cod_os = " & txtCodOS.Text & ")) - (SELECT ISNULL(SUM(desconto), 0) FROM OS_Servicos_Auto AS OS_Servicos_Auto_1 WHERE (cod_os = " & txtCodOS.Text & ")) + (SELECT ISNULL(SUM(Total), 0) FROM pedidos_itens AS pedidos_itens_2 WHERE (COD_PEDIDO = " & txtCodPedido.Text & ")) " & _
    "Where (COD_PEDIDO = " & txtCodPedido.Text & ")"
End Sub

Private Sub menu_Impressao_Garantia_Click()
   'colocar o nome da maquina na barra de status
   Dim var_Impressora As String
   Dim oIni As ini
   
   Set oIni = New ini
   oIni.arquivo = appPathApp & "config.ini"
   var_Impressora = oIni.LerTexto("DADOS_IMPRESSORA", "impressora")
   Set oIni = Nothing
   
   If txtCodOS.Text = "" Or txtCodCliente.Text = "" Or cboFabricante.Text = "" Then
      ShowMsg "Não é possível imprimir uma Ordem de Serviço em branco!", vbInformation
      Exit Sub
   End If
   
   Me.Hide
   
   With REL_Garantia
      .txtNumero.Caption = " " & Format(txtCodOS.Text, "000000")
      .rfCodCliente.Caption = " " & txtCodCliente.Text
      .rfModelo.Caption = " " & UCase(cboModelo.Text) & "-" & cboFabricante.Text
      '.frCor.Caption = " " & UCase(cboCor.Text)
      '.frPlaca.Caption = " " & UCase(txtPlaca1.Text) & "-" & txtPlaca2.Text
      '.rfQuilometragem.Caption = " " & txtKM.Text
      
      '.rfQuiloPrimeira.Caption = " " & CInt(txtKM.Text) + CInt(500)
      .rfQuiloSegunda.Caption = " " & .rfQuiloPrimeira.Caption + 1000
      .rfQuiloTerceira.Caption = " " & .rfQuiloSegunda.Caption + 1000
      .rfQuiloQuarta.Caption = " " & .rfQuiloTerceira.Caption + 1000
      
      .Relatorio.NumeroRegistros = 1
      .Relatorio.NomeImpressora = var_Impressora
      .Relatorio.Ativar
   End With
   
   Unload REL_Garantia
   
   Me.Show 1
End Sub

Private Sub menu_Impressao_Orcamento_Click()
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

'buscando os dados do formulário
'i = Grid_OS.Row
vCodOS = txtCodOS.Text
codPedido = txtCodPedido.Text

'ver a quantidade de peças e serviços da ordem de serviços
If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Recapadora" Then
    vTabelaServicos = "OS_Servicos_recapadora"
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    vTabelaServicos = "OS_Servicos_Auto"
ElseIf vTipoOS = "Comunicação Visual" Then
    vTabelaServicos = "OS_Servicos_Comunicacao"
End If

'somando os produtos
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM pedidos_itens WHERE (cod_pedido = " & codPedido & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
Dim vQuantProduto As Double
Dim vTotalProduto As Currency
vQuantProduto = ValidateNull(r_Itens("VarQuant"))
vTotalProduto = ValidateNull(r_Itens("VarSoma"))
'somando os serviços
sSQL_Itens = "SELECT COUNT(*) as VarQuant, SUM(total) as VarSoma FROM " & vTabelaServicos & " WHERE (cod_os = " & vCodOS & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)
'Debug.Print sSQL_Itens
Dim vQuantServico As Double
Dim vTotalServico As Currency
vQuantServico = ValidateNull(r_Itens("VarQuant"))
vTotalServico = ValidateNull(r_Itens("VarSoma"))
Dim vSomaTotais As Currency
Dim vSomaQuant As Double
vSomaTotais = vTotalProduto + vTotalServico
vSomaQuant = vQuantProduto + vQuantServico

'TOTAIS RESUMIDO
REL_OS_Completo.txtQuantServicos.Caption = " " & Format(vQuantServico, "000")
REL_OS_Completo.txtQuantPecas.Caption = " " & Format(vQuantProduto, "000")
REL_OS_Completo.txtQuantGeral.Caption = " " & Format(vSomaQuant, "000")

REL_OS_Completo.txtTotalServicos.Caption = " " & FormatNumber(vTotalServico, 2)
REL_OS_Completo.txtTotalPecas.Caption = " " & FormatNumber(vTotalProduto, 2)
REL_OS_Completo.txtTotalPecasServicos.Caption = " " & FormatNumber(vSomaTotais, 2)

    
sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & codPedido & ")"
sSQL_Itens = sSQL_Itens & " UNION ALL "
sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & vCodOS & ")"
Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

varImpPDF = False
Me.Hide

'If r_Itens.RecordCount > 16 Then
        sSQL = "SELECT produtos.descricao as var_desc, 'PRODUTO' as vTipo, quantidade, preco, pedidos_itens.subtotal, pedidos_itens.desconto, pedidos_itens.total, produtos.codigo as vCodProd " & _
                "FROM produtos LEFT JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto " & _
                "LEFT JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
                "WHERE (pedidos_itens.cod_pedido = " & codPedido & ") "
        sSQL = sSQL & " UNION ALL "
        sSQL = sSQL & "SELECT " & DescServicoComMecanico(vTabelaServicos) & " as var_desc, 'SERVIÇO' as vTipo, quantidade, preco, subtotal, desconto, total, '0' as vCodProd " & _
                "FROM " & vTabelaServicos & " " & _
                "WHERE (cod_os = " & vCodOS & ") order by vTipo"
        Set r = dbData.OpenRecordset(sSQL)

        Set rPedido = dbData.OpenRecordset("SELECT COD_CLIENTE, DATA_COMPRA FROM pedidos WHERE (COD_PEDIDO  = " & codPedido & ");")
        Set rOS = dbData.OpenRecordset("SELECT COD_FUNCIONARIO, SUBTOTAL, VALOR_DESC, TOTAL, ValorDescReal, COD_RESPONSAVEL, TIPO_DESC FROM OS WHERE (COD_OS = " & vCodOS & ");")
        Set rCliente = dbData.OpenRecordset("SELECT codigo, nome FROM cliente WHERE (codigo = " & rPedido("COD_CLIENTE") & " );")
        Set rFunc = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_FUNCIONARIO") & " );")
        Set rTecnico = dbData.OpenRecordset("SELECT codigo, nome FROM funcionario WHERE (codigo = " & rOS("COD_RESPONSAVEL") & " );")

        Me.Hide
        
        Set REL_OS_Completo.ReportMain1.Recordset = r
        
        REL_OS_Completo.txtDHead.Caption = "ORÇAMENTO DA ORDEM DE SERVIÇO Nº " & vCodOS
        REL_OS_Completo.Mostrar_Parcelas txtCodPedido.Text
        REL_OS_Completo.rfSubTotal.Caption = FormatNumber(SubtotalItensDocumento(rOS("SUBTOTAL")), 2)
        REL_OS_Completo.txtDescontoRS.Caption = FormatNumber(rOS("ValorDescReal"), 2)
        REL_OS_Completo.rfTotal.Caption = FormatNumber(rOS("TOTAL"), 2)
        'REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        
        If rOS("TIPO_DESC") = "R" Then
            REL_OS_Completo.rfDesc.Caption = FormatNumber(0, 2)
        Else
            REL_OS_Completo.rfDesc.Caption = FormatNumber(rOS("VALOR_DESC"), 2)
        End If
        
        'DADOS DO CLIENTE
        REL_OS_Completo.rfCliente.Caption = rCliente("nome")
        REL_OS_Completo.rfData.Caption = Format(rPedido("DATA_COMPRA"), "dd/mm/yy")
        REL_OS_Completo.rfForma.Caption = "ORÇAMENTO"
        REL_OS_Completo.rfFunc.Caption = rFunc("nome")
        REL_OS_Completo.rfTecnico.Caption = rTecnico("nome")
        REL_OS_Completo.Label5.Caption = IIf((vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas"), "MECÂNICO:", "TÉCNICO:")
        
        'DADOS DO VEICULO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, PLACA, ANO, KM, COR FROM OS_Equipamento_Auto WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        ElseIf vTipoOS = "Comunicação Visual" Then
             Set rEquip = dbData.OpenRecordset("SELECT fabricante, MODELO, EQUIPAMENTO FROM OS_Equipamento WHERE (cod_os = " & vCodOS & ");")
        End If
        
        'DADOS DO VEICULO/EQUIPAMENTO
        If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Or vTipoOS = "Recapadora" Then
            REL_OS_Completo.frTitParc.Caption = "VEÍCULO:"
            REL_OS_Completo.ReportField12.Caption = "Fabricante:"
            REL_OS_Completo.ReportField14.Caption = "Modelo:"
            REL_OS_Completo.ReportField15.Caption = "Ano:"
            REL_OS_Completo.ReportField16.Caption = "Placa:"
            REL_OS_Completo.ReportField17.Caption = "Cor:"
            REL_OS_Completo.ReportField19.Caption = "KM:"
            REL_OS_Completo.ReportField24.Caption = "Chassi:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.txtPlaca.Visible = True
            REL_OS_Completo.txtCor.Visible = True
            REL_OS_Completo.txtKM.Visible = True
            REL_OS_Completo.txtChassi.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.ReportField16.Visible = True
            REL_OS_Completo.ReportField17.Visible = True
            REL_OS_Completo.ReportField19.Visible = True
            REL_OS_Completo.ReportField24.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Caption = IIf(IsNull(rEquip!Placa) = True, "", rEquip!Placa)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!ANO) = True, "", rEquip!ANO)
            REL_OS_Completo.txtCor.Caption = IIf(IsNull(rEquip!Cor) = True, "", rEquip!Cor)
            REL_OS_Completo.txtKM.Caption = IIf(IsNull(rEquip!KM) = True, "", rEquip!KM)
            REL_OS_Completo.txtChassi.Caption = ""
        ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
            REL_OS_Completo.frTitParc.Caption = "EQUIPAMENTO:"
            REL_OS_Completo.ReportField12.Caption = "Equipamento:"
            REL_OS_Completo.ReportField14.Caption = "Fabricante:"
            REL_OS_Completo.ReportField15.Caption = "Modelo:"
            REL_OS_Completo.txtFabricante.Visible = True
            REL_OS_Completo.txtModelo.Visible = True
            REL_OS_Completo.txtAno.Visible = True
            REL_OS_Completo.ReportField12.Visible = True
            REL_OS_Completo.ReportField14.Visible = True
            REL_OS_Completo.ReportField15.Visible = True
            REL_OS_Completo.txtFabricante.Caption = IIf(IsNull(rEquip!Equipamento) = True, "", rEquip!Equipamento)
            REL_OS_Completo.txtModelo.Caption = IIf(IsNull(rEquip!Fabricante) = True, "", rEquip!Fabricante)
            REL_OS_Completo.txtAno.Caption = IIf(IsNull(rEquip!Modelo) = True, "", rEquip!Modelo)
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        ElseIf vTipoOS = "Comunicação Visual" Then
            REL_OS_Completo.frTitParc.Caption = ""
            REL_OS_Completo.txtFabricante.Visible = False
            REL_OS_Completo.txtModelo.Visible = False
            REL_OS_Completo.txtAno.Visible = False
            REL_OS_Completo.txtPlaca.Visible = False
            REL_OS_Completo.txtCor.Visible = False
            REL_OS_Completo.txtKM.Visible = False
            REL_OS_Completo.txtChassi.Visible = False
            REL_OS_Completo.ReportField12.Visible = False
            REL_OS_Completo.ReportField14.Visible = False
            REL_OS_Completo.ReportField15.Visible = False
            REL_OS_Completo.ReportField16.Visible = False
            REL_OS_Completo.ReportField17.Visible = False
            REL_OS_Completo.ReportField19.Visible = False
            REL_OS_Completo.ReportField24.Visible = False
            REL_OS_Completo.txtFabricante.Caption = ""
            REL_OS_Completo.txtModelo.Caption = ""
            REL_OS_Completo.txtAno.Caption = ""
            REL_OS_Completo.txtPlaca.Caption = ""
            REL_OS_Completo.txtCor.Caption = ""
            REL_OS_Completo.txtKM.Caption = ""
            REL_OS_Completo.txtChassi.Caption = ""
            REL_OS_Completo.ReportField12.Caption = ""
            REL_OS_Completo.ReportField14.Caption = ""
            REL_OS_Completo.ReportField15.Caption = ""
            REL_OS_Completo.ReportField16.Caption = ""
            REL_OS_Completo.ReportField17.Caption = ""
            REL_OS_Completo.ReportField19.Caption = ""
            REL_OS_Completo.ReportField24.Caption = ""
        End If
        REL_OS_Completo.ReportMain1.NomeImpressora = var_ImpNormal
        REL_OS_Completo.ReportMain1.Visualizar = True
        REL_OS_Completo.ReportMain1.Ativar
        Unload REL_OS_Completo
'Else
'    With REL_Pedido_Orcamento
'        REL_Pedido_Orcamento.loadPedidos Grid_OS.TextMatrix(i, 6), "OFICINA"
'    End With
'    Unload REL_Pedido_Orcamento
'End If

Me.Show

'parte anterior
'If txtCodOS.Text = "" Then Exit Sub
'vCodOS = txtCodOS.Text

'ver a quantidade de peças e serviços da ordem de serviços
'If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
'    vTabelaServicos = "OS_Servicos_Auto"
'ElseIf vTipoOS = "Recapadora" Then
'    vTabelaServicos = "OS_Servicos_recapadora"
'ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
'    vTabelaServicos = "OS_Servicos_Auto"
'ElseIf vTipoOS = "Comunicação Visual" Then
'    vTabelaServicos = "OS_Servicos_Comunicacao"
'End If

'sSQL_Itens = "SELECT pedidos_itens.codigo FROM produtos INNER JOIN pedidos_itens ON produtos.codigo = pedidos_itens.cod_produto WHERE (pedidos_itens.cod_pedido = " & txtCodPedido.Text & ")"
'sSQL_Itens = sSQL_Itens & " UNION "
'sSQL_Itens = sSQL_Itens & "SELECT codigo FROM " & vTabelaServicos & " WHERE (cod_os = " & txtCodOS.Text & ")"
'Set r_Itens = dbData.OpenRecordset(sSQL_Itens)

'Me.Hide
'If r_Itens.RecordCount > 16 Then
'   With REL_Pedido_Orcamento_Grande
'        .txtQuantServicos.Caption = " " & Format(txtQuantServicos.Text, "000")
'        .txtQuantPecas.Caption = " " & Format(txtQuantPecas.Text, "000")
'        .txtQuantGeral.Caption = " " & Format(txtQuantGeral.Text, "000")
'
'        .txtTotalServicos.Caption = " " & FormatNumber(txtTotalServicos.Text, 2)
'        .txtTotalPecas.Caption = " " & FormatNumber(txtTotalPecas.Text, 2)
'        .txtTotalPecasServicos.Caption = " " & FormatNumber(txtTotalPecasServicos.Text, 2)
'    End With
'
'    REL_Pedido_Orcamento_Grande.loadPedidos txtCodPedido.Text, "OFICINA"
'    Unload REL_Pedido_Orcamento_Grande
'Else
'    With REL_Pedido_Orcamento
'        .txtQuantServicos.Caption = " " & Format(txtQuantServicos.Text, "000")
'        .txtQuantPecas.Caption = " " & Format(txtQuantPecas.Text, "000")
'        .txtQuantGeral.Caption = " " & Format(txtQuantGeral.Text, "000")
'
'        .txtTotalServicos.Caption = " " & FormatNumber(txtTotalServicos.Text, 2)
'        .txtTotalPecas.Caption = " " & FormatNumber(txtTotalPecas.Text, 2)
'        .txtTotalPecasServicos.Caption = " " & FormatNumber(txtTotalPecasServicos.Text, 2)
'    End With

'    REL_Pedido_Orcamento.loadPedidos txtCodPedido.Text, "OFICINA"
'    'Unload REL_Pedido_Orcamento
'    Unload REL_Pedido_Orcamento
'End If
'Me.Show
End Sub

Private Sub menu_Impressao_Pedido_Click()
cmdImpPedido1_Click
End Sub

Private Sub mskDataSaida_GotFocus()
   SelectControl mskDataSaida
End Sub

Private Sub mskDataSaida_KeyPress(KeyAscii As Integer)
   mskDataSaida.Mask = "##/##/##"
End Sub

Private Sub mskDataSaida_LostFocus()
   If mskDataSaida.Text = "" Or mskDataSaida.Text = "__/__/__" Then
      mskDataSaida.Mask = ""
      mskDataSaida.Text = ""
   Else
      If Not IsDate(mskDataSaida.Text) Then
         ShowMsg "DATA INVÁLIDA!" & vbCrLf & "A data digitada está incompleta ou errada." & vbCrLf & "Verifique e digite novamente.", vbInformation
         mskDataSaida.SetFocus
      End If
   End If
End Sub

Private Sub mskHoraSaida_GotFocus()
   SelectControl mskHoraSaida
End Sub

Private Sub mskHoraSaida_KeyPress(KeyAscii As Integer)
   mskHoraSaida.Mask = "##:##"
End Sub

Private Sub mskHoraSaida_LostFocus()
   If mskHoraSaida.Text = "" Or mskHoraSaida.Text = "__:__" Then
      mskHoraSaida.Mask = ""
      mskHoraSaida.Text = ""
   Else
      If Not IsDate(mskHoraSaida.Text) Then
         ShowMsg "HORA INVÁLIDA!" & vbCrLf & "A hora digitada está incompleta ou errada." & vbCrLf & "Verifique e digite novamente.", vbInformation
         mskHoraSaida.SetFocus
      End If
   End If
End Sub

Private Sub mskValorServicoAuto_Change()
CalcularTotalServicoAuto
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
Private Sub mskValorServicoAuto_GotFocus()
SelectControl mskValorServicoAuto
End Sub


Private Sub mskValorServicoAuto_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
If KeyAscii = 13 Then
   KeyAscii = 0
   cmdAdicionarServicosAuto_Click
End If
End Sub


Private Sub mskValorServicoAuto_LostFocus()
If mskValorServicoAuto.Text = "" Then
   mskValorServicoAuto.Text = Format(0, ocMONEY)
Else
   mskValorServicoAuto.Text = Format(mskValorServicoAuto, ocMONEY)
End If
End Sub



Private Sub optCodBarra_Click()
    txtCodBarra.Text = ""
    txtCodBarra.SetFocus
End Sub

Private Sub DesabilitarBotoesOS()
    cmdEditarOS.Enabled = False
    cmdFinanceiroOS.Enabled = False
    cmdImpEntrada1.Enabled = False
    cmdImpOrcamento1.Enabled = False
    cmdImpEntrada2.Enabled = False
    cmdImpOrcamento2.Enabled = False
    cmdImpPedido1.Enabled = False
    cmdImpGarantia1.Enabled = False
    cmdImpPedido2.Enabled = False
    cmdExcluir.Enabled = False
    cmdReabrir.Enabled = False
    cmdEmitirNFSe.Enabled = False
    cmdEmitirNFCe.Enabled = False
    cmdEmitirNFe.Enabled = False
End Sub

Private Sub optFinanceiroAberto_Click()
MostrarGrid_OS_Situacao
LimparGrid_Situacao
DesabilitarBotoesOS
End Sub
Private Sub optFinanceiroFechado_Click()
MostrarGrid_OS_Situacao
LimparGrid_Situacao
DesabilitarBotoesOS
If optFinanceiroFechado.Value = True Then cmdExcluir.Enabled = False
End Sub

Private Sub optGarantia_Click()
MostrarGrid_OS_Situacao
LimparGrid_Situacao
DesabilitarBotoesOS
End Sub

Private Sub optOrcamento_Click()
MostrarGrid_OS_Situacao
LimparGrid_Situacao
DesabilitarBotoesOS
End Sub

Private Sub optServico_Click()
MostrarGrid_OS_Situacao
LimparGrid_Situacao
DesabilitarBotoesOS
End Sub

Private Sub optTodos_Click()
MostrarGrid_OS_Situacao
LimparGrid_Situacao
DesabilitarBotoesOS
End Sub


Private Sub stProdSer_Click(PreviousTab As Integer)
If stProdSer.Tab = 0 Then
    If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
        If cboServicosAuto.Enabled = True Then cboServicosAuto.SetFocus
    ElseIf vTipoOS = "Recapadora" Then
        If cboTipo.Enabled = True Then cboTipo.SetFocus
    End If
ElseIf stProdSer.Tab = 1 Then
    If txtCodBarra.Enabled = True Then txtCodBarra.SetFocus
End If
End Sub

Private Sub txtAcresc_Change()
   'On Error GoTo Erro
   
   If txtAcresc.Text = "" Or txtSubtotal.Text = "" Then
      txtAcresc.Text = FormatNumber(0, 2)
      SelectControl txtAcresc
      Exit Sub
   End If
   
   Calcular_Desconto
   Exit Sub
   
'Erro:
'   ShowMsg "O valor digitado é inválido!", vbExclamation
'   txtAcresc.Text = 0
End Sub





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
txtAcresc.Visible = True
txtAcresc_LostFocus
txtRecebido.SetFocus
End Sub
Private Sub txtAcresc_GotFocus()
   SelectControl txtAcresc
End Sub

Private Sub txtAcresc_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
   
If KeyAscii = 13 Then
      txtAcrescDinheiro.Visible = True
      txtAcresc.Visible = False
      txtAcrescDinheiro.Text = ""
      txtAcrescDinheiro.SetFocus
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

Private Sub txtObs_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub txtObsServ_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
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
Private Sub txtAno_GotFocus()
txtAno.SelStart = 0
txtAno.SelLength = Len(txtAno)
End Sub


Private Sub txtCodBarra_GotFocus()
SelectControl txtCodBarra
End Sub


Private Sub txtCodBarra_LostFocus()
    ' Só executa se o tipo de consulta for 0 (novo) ou 1 (já em edição)
    If vTipoConsPecas = 0 Or vTipoConsPecas = 1 Then
        
        ' CASO 1: Campo vazio - Limpa tudo e libera a combo
        If Trim(txtCodBarra.Text) = "" Then
            vTipoConsPecas = 0
            txtCodPeca.Text = ""
            cboPecas.Locked = False
            cboPecas.Text = ""
            txtValorPeca.Text = Format(0, ocMONEY)
            txtCustoPeca.Text = Format(0, ocMONEY)
            txtQuantPeca.Text = "1"
            txtTotalPeca.Text = Format(0, ocMONEY)
            Exit Sub
        End If
        
        ' CASO 2: Possui texto - Formata e busca
        ' CASO 2: Possui texto - Busca baseada no Option selecionado
        
        If optCodBarra.Value = True Then
            ' Busca por COD_BARRA ou EAN tolerando zeros a esquerda
            ' (cadastrado "074130173026", digitado "74130173026") - mesma folga do F2/PDV.
            ' TRY_CONVERT so existe a partir do SQL Server 2012 - clientes com
            ' versao mais antiga (ex: 2008/2008R2) dao "Comando invalido:
            ' TRY_CONVERT nao e um nome da funcao interna reconhecido". Troca
            ' por CASE+ISNUMERIC+CONVERT, compativel desde o SQL Server 2000 -
            ' so converte quando a coluna/valor digitado e 100% numerico
            ' (NOT LIKE '%[^0-9]%') e cabe num bigint (LEN <= 18), evitando
            ' erro de overflow em dado sujo.
            Dim sCB As String
            Dim bCBNumerico As Boolean
            sCB = Replace(Trim(txtCodBarra.Text), "'", "''")
            bCBNumerico = (sCB <> "" And Not sCB Like "*[!0-9]*" And Len(sCB) <= 18)

            sSQL = "SELECT codigo AS var_codprod, descricao AS var_desc, tamanho, REF, fabricante FROM produtos " & _
                   "WHERE ativo = 1 AND (" & _
                   "COD_BARRA = '" & sCB & "' OR EAN = '" & sCB & "' "

            If bCBNumerico Then
               sSQL = sSQL & _
                   "OR (COD_BARRA NOT LIKE '%[^0-9]%' AND LEN(COD_BARRA) BETWEEN 1 AND 18 AND CONVERT(bigint, COD_BARRA) = CONVERT(bigint, '" & sCB & "')) " & _
                   "OR (EAN NOT LIKE '%[^0-9]%' AND LEN(EAN) BETWEEN 1 AND 18 AND CONVERT(bigint, EAN) = CONVERT(bigint, '" & sCB & "')) "
            End If

            sSQL = sSQL & "OR COD_BARRA = '" & Format(sCB, "00000") & "');"
        Else
            ' Busca por Código Interno (ID) - Usa VAL para garantir que é número
            sSQL = "SELECT codigo AS var_codprod, descricao AS var_desc, tamanho, REF, fabricante FROM produtos " & _
                   "WHERE (codigo = " & Val(txtCodBarra.Text) & ") AND (ativo = 1);"
        End If

        
        Set r = dbData.OpenRecordset(sSQL)
        
        If Not r.EOF Then
            ' Produto Encontrado
            txtCodPeca.Text = r("var_codprod")
            cboPecas.Text = ValidateNull(r("var_desc"))
            
            ' Seta variável para 1 (Produto identificado)
            vTipoConsPecas = 1
            cboPecas.Locked = True ' Trava para não alterar manualmente
            
            ' Fecha recordset e segue o fluxo
            If r.State <> 0 Then r.Close
            Set r = Nothing
            
            Call MostrarValorVenda
            txtQuantPeca.SetFocus
        Else
            ' Produto não encontrado
            ShowMsg "Produto Inexistente!", vbCritical
            vTipoConsPecas = 0 ' Volta para status 0
            txtCodBarra.Text = ""
            txtCodBarra.SetFocus
            Exit Sub
        End If
    End If

    On Local Error Resume Next
End Sub
Private Sub optCodigo_Click()
    txtCodBarra.Text = ""
    txtCodBarra.SetFocus
End Sub

Private Sub MostrarValorVenda()
Dim vrVenda As Currency
Dim vrCusto As Currency
If txtCodPeca.Text = "" Then Exit Sub

'mostrar o ultimo preço de compra
sSQL = "SELECT TOP 1 VALOR_VV, CUSTO FROM Produtos_Precos WHERE (COD_PRODUTO = " & txtCodPeca & ") ORDER BY codigo DESC;"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
vrVenda = r("VALOR_VV")
vrCusto = r("CUSTO")
End If

If r.State <> 0 Then r.Close
Set r = Nothing

txtValorPeca.Text = Format(vrVenda, ocMONEY)
txtCustoPeca.Text = Format(vrCusto, ocMONEY)
txtQuantPeca.Text = "1"
End Sub



Private Sub txtCodFuncAP_Change()
If txtCodFuncAP.Text = "" Then Exit Sub
txtFuncAP.Text = ""

sSQL = "SELECT codigo, nome, sobrenome FROM funcionario WHERE (codigo = " & txtCodFuncAP.Text & ");"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then txtFuncAP.Text = r("nome") & " " & r("sobrenome")
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub txtCodFuncAP_KeyPress(KeyAscii As Integer)
   KeyAscii = aNumeros(KeyAscii, True)
End Sub

Private Sub txtCodServicoAuto_Change()
If txtCodServicoAuto.Text = "" Then mskValorServicoAuto.Text = Format(0, ocMONEY): Exit Sub

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    sSQL = "SELECT * FROM os_Servicos WHERE (codigo = " & txtCodServicoAuto.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)
    
    If Not r.BOF Then mskValorServicoAuto.Text = Format(r("valor"), ocMONEY)
    If Not r.BOF Then vServico = r("servico")
ElseIf vTipoOS = "Recapadora" Then
    sSQL = "SELECT * FROM os_Servicos WHERE (codigo = " & txtCodServicoAuto.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)
    
    If Not r.BOF Then mskValorServicoAuto.Text = Format(r("valor"), ocMONEY)
    
    If Not r.BOF Then vMedida = ValidateNull(r("medida"))
    If Not r.BOF Then vAro = ValidateNull(r("aro"))
    If Not r.BOF Then vBanda = ValidateNull(r("banda"))
    If Not r.BOF Then vServico = r("servico")
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    sSQL = "SELECT * FROM os_Servicos WHERE (codigo = " & txtCodServicoAuto.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)
    
    If Not r.BOF Then mskValorServicoAuto.Text = Format(r("valor"), ocMONEY)
    If Not r.BOF Then vServico = r("servico")
ElseIf vTipoOS = "Comunicação Visual" Then
    sSQL = "SELECT * FROM os_Servicos WHERE (codigo = " & txtCodServicoAuto.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)
    
    If Not r.BOF Then mskValorServicoAuto.Text = Format(r("valor"), ocMONEY)
    If Not r.BOF Then vServico = r("servico")
End If
    If r.State <> 0 Then r.Close
    Set r = Nothing
If cboMecanico.Text = "" Then
    cboMecanicoServ.Text = ""
    vCodMecanicoServ = ""
Else
    cboMecanicoServ.Text = cboMecanico.Text
    vCodMecanicoServ = txtCodMecanico.Text
End If
End Sub

Private Sub txtDesc_Change()
On Error GoTo erro
   
If txtDesc.Text = "" Or txtSubtotal.Text = "" Then
   txtDesc.Text = FormatNumber(0, 2)
   SelectControl txtDesc
   Exit Sub
End If

Calcular_Desconto
Exit Sub
   
erro:
   ShowMsg "O valor digitado é inválido!", vbExclamation
   txtDesc.Text = 0
End Sub

Private Sub txtDesc_GotFocus()
   SelectControl txtDesc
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
txtDesc.Visible = True
txtDesc_LostFocus
txtRecebido.SetFocus
End Sub


Private Sub txtDesc_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)

If KeyAscii = 13 Then
      txtDescDinheiro.Visible = True
      txtDesc.Visible = False
      txtDescDinheiro.Text = ""
      txtDescDinheiro.SetFocus
End If
End Sub

Private Sub txtDesc_LostFocus()
'On Error GoTo erro
Dim vDesc As Double
   
If txtDesc.Text = "" Or txtSubtotal.Text = "" Then
    txtDesc.Text = FormatNumber(0, 2)
    vDesc = 0
Else
    vDesc = txtDesc.Text
End If


If vTipoDesc = "1" Then     'desconto manual
    If vLimitarDesc = 1 Then
        If cboTipoPgto.Text = "À VISTA" Then
            If vDesc > vValorDescFixoAV Then
            MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
            txtDesc.Text = FormatNumber(0, 2)
            End If
        Else
            If vDesc > vValorDescFixoAP Then
            MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
            txtDesc.Text = FormatNumber(0, 2)
            End If
        End If
    Else
    End If
ElseIf vTipoDesc = "2" Then 'desconto fixo
    If vLimitarDesc = 1 Then
        If cboTipoPgto.Text = "À VISTA" Then
            If vDesc > vValorDescFixoAV Then
            MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
            txtDesc.Text = FormatNumber(vValorDescFixoAV, 2)
            End If
        Else
            If vDesc > vValorDescFixoAP Then
            MsgBox "Desconto maior que o permitido pela empresa!", vbInformation, "Aviso do Sistema"
            txtDesc.Text = FormatNumber(vValorDescFixoAP, 2)
            End If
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
   
Calcular_Desconto

txtDesc.Text = FormatNumber(txtDesc.Text, 2)
Exit Sub
   
'erro:
'   ShowMsg "O valor digitado é inválido!", vbExclamation
'   txtDesc.Text = 0
End Sub

Private Sub txtDescPecas_GotFocus()
SelectControl txtDescPecas
End Sub

Private Sub txtDescPecas_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtDescPecas_LostFocus()
CalcularValorPeca
End Sub


Private Sub txtDescServicoAuto_GotFocus()
SelectControl txtDescServicoAuto
End Sub

Private Sub txtDescServicoAuto_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtDescServicoAuto_LostFocus()
CalcularTotalServicoAuto

If txtDescServicoAuto.Text = "" Then
   txtDescServicoAuto.Text = Format(0, ocMONEY)
Else
   txtDescServicoAuto.Text = Format(txtDescServicoAuto, ocMONEY)
End If
End Sub
Private Sub txtEntrada_Change()
   If CampoComFoco(txtEntrada) Then
      Mostrar_ValorRestanteDigitando
   Else
      txtEntrada_Click
   End If
End Sub
Private Sub txtEntrada_Click()
   If txtTotalPecasServicos.Text = "" Then
      Exit Sub
   Else
      Mostrar_ValorRestante
      Calcular_Parcelas
      Calcular_Prazo
   End If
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
   txtEntrada_Click
   If txtEntrada = "" Then txtEntrada = Format(0, ocMONEY) Else txtEntrada = Format(txtEntrada, ocMONEY)
End Sub
Private Sub txtEntrada_Validate(Cancel As Boolean)
If txtEntrada.Text = "" Then txtEntrada.Text = "0,00"
End Sub

Private Sub cboPecas_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboPecas_LostFocus()
If vTipoConsPecas <> 1 Then
    If vTipoConsPecas = 0 Or vTipoConsPecas = 2 Then
       'txtCodBarra.Text = ""
       
       'If cboPecas.Text = "" Then txtCodPeca.Text = "": Exit Sub
       'If cboPecas.ListIndex = -1 Then txtCodPeca.Text = "": Exit Sub
       
        If cboPecas.Text = "" Then
            'txtEAN.Text = ""
            txtCodPeca.Text = ""
            vTipoConsPecas = 0
            txtCodBarra.Locked = False
            txtCodBarra.Text = ""
            'txtUnid.Text = ""
            'txtCFOP.Text = ""
            'txtCST.Text = ""
            'txtNCM.Text = ""
            'txtICMS.Text = ""
            txtValorPeca.Text = "0"
            txtCustoPeca.Text = "0"
            txtQuantPeca.Text = "0"
            txtTotalPeca.Text = "0"
            Exit Sub
        End If
        
        If cboPecas.ListIndex = -1 Then txtCodPeca.Text = "": vTipoConsPecas = 0: txtCodBarra.Locked = False: cboPecas.Text = "": txtCodBarra.Text = "": Exit Sub
    
       txtCodPeca = cboPecas.ItemData(cboPecas.ListIndex)
       
        If txtCodPeca.Text = "" Then
            vTipoConsPecas = 0
            txtCodBarra.Locked = False
            cboPecas.Text = ""
            txtCodBarra.Text = ""
            Exit Sub
        End If
       
       sSQL = "SELECT codigo, descricao, EAN, COD_BARRA, unid_medida  FROM produtos WHERE (codigo = " & txtCodPeca.Text & ");"
       Set r = dbData.OpenRecordset(sSQL)
       
        If Not r.BOF Then
            txtCodBarra.Text = r("COD_BARRA")
            vTipoConsPecas = 2
            txtCodBarra.Locked = True
            MostrarValorVenda
            CalcularValorPeca
            If txtQuantPeca.Enabled = True Then txtQuantPeca.SetFocus
        ElseIf r.BOF Then
            ShowMsg "Produto não cadastrado.", vbExclamation
            vTipoConsPecas = 0
            cboPecas.Text = ""
            txtCodBarra.Text = ""
            txtValorPeca.Text = "0"
            txtCustoPeca.Text = "0"
            txtQuantPeca.Text = "0"
            txtTotalPeca.Text = "0"
            txtCodBarra.Locked = False
            If r.State <> 0 Then r.Close
        End If
    End If
End If
End Sub


Private Sub cboPecas_Validate(Cancel As Boolean)
''lstBusca.Visible = False
   
'Dim ItemLst As ListItem
'Dim fGrid As Object
'Dim bCancel As Boolean
'Dim vProd() As String
'Dim rPos As RECT
'Dim lLft As Long, lTop As Long

'Dim cCfg As ConfigItem
'Dim tipoEmpresa As Integer

'Set cCfg = sysConfig("TIPO_EMPRESA")
'tipoEmpresa = cCfg.Value
'Set cCfg = Nothing

'If cboPecas.Text = "" Then Exit Sub
'If cboPecas.Text <> "" And txtCodPeca.Text <> "" Then Exit Sub

'If cboPecas.Text <> "" And txtCodPeca.Text = "" Then
'   DoEvents
'   'lblInfoBusca.Visible = True
'   'lblInfoBusca.Refresh
'   Screen.MousePointer = vbHourglass
   
'   'Otimizando a conslta
'   sSQL = "SELECT DISTINCT produtos.codigo AS var_cod, produtos.ref AS var_ref, produtos.tamanho AS var_tam, produtos.fabricante AS var_fab, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, " & _
      "produtos.quant_estoque AS var_quant, (SELECT  TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
      "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
      "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
      "produtos_entrada.data_entrada DESC, produtos_entrada.hora_entrada) AS venda " & _
      "FROM produtos WHERE (descricao LIKE '%" & cboPecas.Text & "%') AND (produtos.ativo = 1) " & _
      "ORDER BY descricao;"
'      Debug.Print sSQL
   
'   Set r = dbData.OpenRecordset(sSQL)
'End If
   
'   GetWindowRect cboPecas.hwnd, rPos
'   lLft = rPos.Left * Screen.TwipsPerPixelX - 160
'   lTop = rPos.Top * Screen.TwipsPerPixelY + cboPecas.Height
   
'   If tipoEmpresa = 5 Then
'      Set fGrid = New BuscaGrid_Automotivo
'   Else
'      'Set fGrid = New BuscaGrid_Comum
'   End If
   
'   Load fGrid
'   LockWindowUpdate fGrid.lstBusca.hwnd
   
'If cboPecas.Text <> "" Then
'   If Not r Is Nothing Then
'      Do While Not r.EOF
'         'primeira coluna
'         Set ItemLst = fGrid.lstBusca.ListItems.Add(, , r("var_cod"))
'         'segunda e terceira coluna, que são sub itens da coluna 1
'         ItemLst.SubItems(1) = r("var_codbarra")
'         ItemLst.SubItems(2) = ValidateNull(r("var_desc")) & " /  " & ValidateNull(r("var_fab"))
      
'      If tipoEmpresa = 5 Then
'         If Not IsNull(r("var_quant")) Then ItemLst.SubItems(4) = r("var_quant")
'         If Not IsNull(r("venda")) Then ItemLst.SubItems(5) = Format(r("venda"), ocMONEY)
         
'            'Compartibilidade
'            Dim sSQL_Comp As String
'            Dim var_Comp As String
'            Dim rS2 As ADODB.Recordset
            
'            sSQL_Comp = "Select MODELO, ANO From PRODUTOS_COMP Where COD_PRODUTO = " & r("var_cod")
'            Set rS2 = dbData.OpenRecordset(sSQL_Comp)
            
'            Do While Not rS2.EOF
'            var_Comp = var_Comp & rS2!Modelo & "(" & rS2!Ano & "),  "
'            rS2.MoveNext
'            Loop
            
'            If Not IsNull(var_Comp) Then ItemLst.SubItems(3) = var_Comp
'            var_Comp = ""
'      Else
'         If Not IsNull(r("var_quant")) Then ItemLst.SubItems(3) = r("var_quant")
'         If Not IsNull(r("venda")) Then ItemLst.SubItems(4) = Format(r("venda"), ocMONEY)
'      End If
         
'         r.MoveNext
'      Loop
      
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
'   End If
'End If

'   'lblInfoBusca.Visible = False
'   Screen.MousePointer = vbDefault
   
'   LockWindowUpdate 0
'   fGrid.Move lLft, lTop
'   fGrid.Show vbModal
   
'   bCancel = fGrid.Cancelled
'   vProd = fGrid.InfoProduct
   
'   Unload fGrid
'   Set fGrid = Nothing
   
'   If Not bCancel Then
'     If tipoEmpresa = 5 Then
'         txtCodPeca.Text = vProd(1)      'lstBusca.SelectedItem
'         cboPecas.Text = vProd(3)        'lstBusca.SelectedItem.ListSubItems.Item(1).Text
'         txtValorPeca.Text = vProd(5)    'lstBusca.SelectedItem.ListSubItems.Item(2).Text
'      Else
'         txtCodPeca.Text = vProd(1)      'lstBusca.SelectedItem
'         cboPecas.Text = vProd(3)        'lstBusca.SelectedItem.ListSubItems.Item(1).Text
'         txtValorPeca.Text = vProd(4)    'lstBusca.SelectedItem.ListSubItems.Item(2).Text
'      End If
'      Cancel = True
'      'GoTo ValidarBusca
'   End If
End Sub

Private Sub txtPareceCliente_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub txtPlaca_GotFocus()
txtPlaca.SelStart = 0
txtPlaca.SelLength = Len(txtPlaca)
End Sub

Private Sub txtPlaca_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub txtQuantPeca_Change()
CalcularValorPeca
End Sub

Private Sub txtQuantPeca_GotFocus()
SelectControl txtQuantPeca
CalcularValorPeca
End Sub

Private Sub txtQuantServicoAuto_GotFocus()
SelectControl txtQuantServicoAuto
End Sub

Private Sub txtQuantServicoAuto_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
If KeyAscii = 13 Then
   If txtQuantServicoAuto.Text = "" Then txtQuantServicoAuto.Text = 1
   cmdAdicionarServicosAuto_Click
End If
End Sub
Private Sub txtQuantServicoAuto_LostFocus()
CalcularTotalServicoAuto
End Sub


Private Sub Calcular_DescontoAP()
   If txtSubtotal.Text = "" Or txtSubtotal.Text = "0,00" Then Exit Sub
   If txtDesc.Text = "" Then txtDesc.Text = FormatNumber(0, 2)
   If txtAcresc.Text = "" Then txtAcresc.Text = FormatNumber(0, 2)
   
   If txtDesc.Text <> "0,00" And txtAcresc.Text = "0,00" Then
      If optDescRS.Value = True Then
         txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) - CCur(txtDesc.Text), 2)
      ElseIf optDescPorc.Value = True Then
         txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) - ((CCur(txtSubtotal.Text) * CCur(txtDesc.Text)) / 100), 2)
      End If
      
   ElseIf txtAcresc.Text <> "0,00" And txtDesc.Text = "0,00" Then
      If optAscrescRS.Value = True Then
         txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) + CCur(txtAcresc.Text), 2)
      ElseIf optAscrescPorc.Value = True Then
         txtTotalDesc.Text = FormatNumber(CCur(txtSubtotal.Text) + ((CCur(txtSubtotal.Text) * CCur(txtAcresc.Text)) / 100), 2)
      End If
      
   Else
      txtTotalDesc.Text = FormatNumber(txtSubtotal.Text, 2)
      'optDescRS.Value = True
      'optAscrescRS.Value = True
   End If
   
   Mostrar_ValorRestante
End Sub


Private Sub Calcular_Parcelas()
Dim var_ValorRest As Currency
Dim QUANT As Integer
Dim RESULTADO As Currency

If txtTotalDesc.Text = "0,00" Or txtValorRest.Text = "0,00" Or cboQuantParc.Text = "" Then Exit Sub

var_ValorRest = txtValorRest.Text
QUANT = cboQuantParc.Text
RESULTADO = CCur(var_ValorRest / QUANT)
txtValorParc = Format(RESULTADO, ocMONEY)
End Sub

Private Sub Calcular_Troco()
Dim VAR_GERAL As Currency, VAR_RECEBIDO As Currency, var_Troco As Currency

If txtTotalDesc.Text = "" Or txtRecebido.Text = "" Then Exit Sub

If txtRecebido.Text = "0,00" Or txtRecebido.Text = "" Then
   txtTroco.Text = Format(0, ocMONEY)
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
Public Function aNumeros(ByVal KeyAscii As Integer, Optional Virgula As Boolean = False, Optional Ponto As Boolean = False) As Integer
   'FUNÇÃO PARA PERMITIR NUMEROS, VIRGULAS E PONTO
   Select Case KeyAscii
      Case IIf(Virgula = True, 44, 0), IIf(Ponto = True, 46, 0), 8, 13, 48 To 57
         aNumeros = KeyAscii
      Case Else
         aNumeros = 0
   End Select
End Function

Private Sub txtSubTotal_Validate(Cancel As Boolean)
Calcular_Desconto
End Sub

Private Sub Calcular_Desconto()
'CALCULAR O VALOR DAS PARCELAS
If txtSubtotal.Text = "" Or txtSubtotal.Text = "0,00" Then Exit Sub
If txtDesc.Text = "" Then txtDesc.Text = FormatNumber(0, 2)
If txtAcresc.Text = "" Then txtAcresc.Text = FormatNumber(0, 2)

Dim varValorSubTotalDebito As Currency
Dim varValorSubTotalCredito As Currency
Dim varSubTotalBruto As Currency
Dim varSubTotalLiquido As Currency

varSubTotalBruto = txtSubtotal.Text

    
   If txtDesc.Text <> "0,00" And txtAcresc.Text = "0,00" Then     'com desconto sem acrescimo
      
      If optDescRS.Value = True Then
         txtTotalDesc.Text = Format(CCur(txtSubtotal.Text) - CCur(txtDesc.Text), ocMONEY)
      ElseIf optDescPorc.Value = True Then
         'txtTotalDesc.Text = Format(CCur(txtSubTotal.Text) - ((CCur(txtSubTotal.Text) * CDbl(txtDesc.Text)) / 100), ocMONEY)
         txtTotalDesc.Text = Format(CCur(txtSubtotal.Text) - Round(((CCur(txtSubtotal.Text) * CCur(txtDesc.Text)) / 100), 2), ocMONEY)
      End If
     
   
   ElseIf txtAcresc.Text <> "0,00" And txtDesc.Text = "0,00" Then    'sem desconto com acrescim0
      If optAscrescRS.Value = True Then
         txtTotalDesc.Text = Format(CCur(txtSubtotal.Text) + CCur(txtAcresc.Text), ocMONEY)
      ElseIf optAscrescPorc.Value = True Then
         txtTotalDesc.Text = Format(CCur(txtSubtotal.Text) + ((CCur(txtSubtotal.Text) * CDbl(txtAcresc.Text)) / 100), ocMONEY)
      End If
      
   Else
      txtTotalDesc.Text = Format(txtSubtotal.Text, ocMONEY)
   End If
'End If
   
   Mostrar_ValorRestante

If optDescRS.Value = True Then
   MostrarDescItem
Else
    txtDescItens.Text = "0"
End If

Calcular_Troco
End Sub
Private Sub MostrarDescItem()
Dim varValorDescProc As Double

If txtTotalDesc.Text = "" Then Exit Sub
If txtSubtotal.Text = "" Then Exit Sub

Dim a As Currency
Dim b As Currency

b = txtTotalDesc.Text
a = txtSubtotal.Text

varValorDescProc = ((b - a) / a) * 100
txtDescItens.Text = Abs(FormatNumber(varValorDescProc, 6))
End Sub


Private Sub txtSubTotal_GotFocus()
   SelectControl txtSubtotal
End Sub

Private Sub txtSubTotal_LostFocus()
txtSubtotal.Text = Format(txtSubtotal, ocMONEY)
End Sub

Function ChecarLimite() As Boolean
Dim Limite As Currency
Dim Total As Currency
Dim LimiteAtual As Currency

sSQL = "SELECT * FROM cliente WHERE (codigo = " & txtCodCliente.Text & ");"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then Limite = r("limite_credito")
If r.State <> 0 Then r.Close
Set r = Nothing

If Limite = 0 Then
   ChecarLimite = True
   Exit Function
End If

Total = 0
sSQL = "SELECT os.cod_cliente, SUM(os.total) AS total FROM parcelas INNER JOIN os ON parcelas.codigo = os.codigo WHERE (os.cod_cliente = " & txtCodCliente.Text & ") AND (parcelas.status = 0) GROUP BY os.cod_cliente;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then Total = r("total")
If r.State <> 0 Then r.Close
Set r = Nothing

LimiteAtual = Limite - Total

If Left(LimiteAtual, 1) = "-" Then
   LimiteAtual = Mid(LimiteAtual, 2, Len(LimiteAtual))
End If

If LimiteAtual < (CCur(txtTotalPecasServicos.Text) - CCur(txtEntrada.Text)) Then
   ShowMsg "O CLIENTE POSSUE UM TOTAL DE R$ " & FormatNumber(Total, 2) & " EM COMPRAS NÃO PAGAS E O VALOR DA COMPRA É DE R$ " & FormatNumber(txtTotalPecasServicos.Text, 2) & " E O SALDO DELE É R$ " & FormatNumber(Limite - Total), vbExclamation
   ChecarLimite = False
Else
   ChecarLimite = True
End If
End Function

Private Sub mskDataEntrada_GotFocus()
   SelectControl mskDataEntrada
End Sub

Private Sub mskDataEntrada_KeyPress(KeyAscii As Integer)
   mskDataEntrada.Mask = "##/##/##"
End Sub

Private Sub mskDataEntrada_LostFocus()
   If mskDataEntrada.Text = "" Or mskDataEntrada.Text = "__/__/__" Then
      mskDataEntrada.Mask = ""
      mskDataEntrada.Text = ""
   Else
      If Not IsDate(mskDataEntrada.Text) Then
         ShowMsg "DATA INVÁLIDA!" & vbCrLf & "A data digitada está incompleta ou errada." & vbCrLf & "Verifique e digite novamente.", vbInformation
         mskDataEntrada.SetFocus
      End If
   End If
End Sub

Private Sub mskHoraEntrada_GotFocus()
   SelectControl mskHoraEntrada
End Sub

Private Sub mskHoraEntrada_KeyPress(KeyAscii As Integer)
   mskHoraEntrada.Mask = "##:##"
End Sub

Private Sub mskHoraEntrada_LostFocus()
   If mskHoraEntrada.Text = "" Or mskHoraEntrada.Text = "__:__" Then
      mskHoraEntrada.Mask = ""
      mskHoraEntrada.Text = ""
Else
    If Not IsDate(mskHoraEntrada.Text) Then
        MsgBox "HORA INVÁLIDA!" & vbCrLf & "A hora digitada está incompleta ou errada." & vbCrLf & "Verifique e digite novamente.", vbInformation, "Aviso do Sistema"
        mskHoraEntrada.SetFocus
    End If
End If
End Sub

Private Sub txtSubtotalPecas_GotFocus()
SelectControl txtSubtotalPecas
End Sub


Private Sub txtSubTotalServicoAuto_GotFocus()
SelectControl txtQuantServicoAuto
End Sub


Private Sub txtSubTotalServicoAuto_LostFocus()
If txtSubTotalServicoAuto.Text = "" Then
   txtSubTotalServicoAuto.Text = Format(0, ocMONEY)
Else
   txtSubTotalServicoAuto.Text = Format(txtSubTotalServicoAuto, ocMONEY)
End If
End Sub


Private Sub txtTotalPeca_GotFocus()
SelectControl txtTotalPeca
End Sub


Private Sub txtTotalPecas_Change()
Somar_Totais
End Sub

Private Sub txtTotalServicoAuto_GotFocus()
SelectControl txtQuantServicoAuto
End Sub


Private Sub txtTotalServicos_Change()
Somar_Totais
End Sub

Private Sub txtValorPeca_GotFocus()
SelectControl txtValorPeca
End Sub

Private Sub txtValorParc_GotFocus()
If txtTotalPecasServicos.Text = "" Then
   Exit Sub
Else
   Mostrar_ValorRestante
End If

SelectControl txtValorParc
End Sub

Private Sub txtValorParc_LostFocus()
   If txtValorParc = "" Then txtValorParc = Format(0, ocMONEY) Else txtValorParc = Format(txtValorParc, ocMONEY)
End Sub
Private Sub txtValorPeca_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then cmdAdicionarPecas_Click
End Sub


Private Sub SSTab1_Click(PreviousTab As Integer)
'saindo da aba da OS com alteracao nao salva: pergunta (Cancelar = volta para a OS)
If PreviousTab = 1 And SSTab1.Tab <> 1 And Not vSaindoDaOS Then
   vSaindoDaOS = True
   If Not ConfirmarSaidaDaOS() Then
      SSTab1.Tab = 1
      vSaindoDaOS = False
      Exit Sub
   End If
   vSaindoDaOS = False
End If

If SSTab1.Tab = 0 Then
   If cmdGerarEntrada.Enabled = True Then mskDataEntrada.SetFocus
ElseIf SSTab1.Tab = 1 Then
   ''If frmServico.Enabled = True Then cboServicos.SetFocus
ElseIf SSTab1.Tab = 2 Then
ElseIf SSTab1.Tab = 3 Then
'      cboStatus.SetFocus
ElseIf SSTab1.Tab = 4 Then
'      optAV.SetFocus
ElseIf SSTab1.Tab = 5 Then
'      optStatusTodos.SetFocus
End If
End Sub

Private Sub TxtCodCliente_Change()
If txtCodCliente.Text = "" Then Exit Sub

If cmdAlterar.Enabled = True Then
   sSQL = "SELECT codigo, nome, celular FROM cliente WHERE (codigo = " & txtCodCliente.Text & ");"
   Set r = dbData.OpenRecordset(sSQL)
   If Not r.BOF Then cboCliente.Text = r("nome") & IIf(Trim(ValidateNull(r("celular"))) = "", "", "     (" & Right$(ValidateNull(r("celular")), 9) & ")")
   If r.State <> 0 Then r.Close
   Set r = Nothing
End If
End Sub

Private Sub txtCodFuncionario_Change()
If txtCodFuncionario.Text = "" Then Exit Sub
If txtCodFuncionario.Text = 0 Then Exit Sub

'txtCodFunc.Text = txtCodFuncionario.Text
'txtCodFuncAP.Text = txtCodFuncionario.Text

If cmdAlterar.Enabled = True Then
   sSQL = "SELECT * FROM funcionario WHERE (codigo = " & txtCodFuncionario.Text & ");"
   Set r = dbData.OpenRecordset(sSQL)
   If Not r.BOF Then cboFuncionario.Text = r("nome")
   If r.State <> 0 Then r.Close
   Set r = Nothing
End If
End Sub

Private Sub txtCodMecanico_Change()
If txtCodMecanico.Text = "" Then Exit Sub

If cmdAlterar.Enabled = True Then
   sSQL = "SELECT * FROM funcionario WHERE (codigo = " & txtCodMecanico.Text & ");"
   Set r = dbData.OpenRecordset(sSQL)
   If Not r.BOF Then cboMecanico.Text = r("nome")
   If r.State <> 0 Then r.Close
   Set r = Nothing
End If
End Sub

Private Sub txtCodOS_Change()
If txtCodOS.Text = "" Then
   'imgCancelar.Enabled = False
   cmdGerarEntrada.Enabled = False
   cmdFinalizarAV.Visible = False
   cmdFinalizarAP.Visible = False
   Exit Sub
Else
   'imgCancelar.Enabled = True
   cmdGerarEntrada.Enabled = True
End If

LimparObjetos_Entrada

sSQL = "SELECT * FROM os WHERE (cod_os = " & txtCodOS.Text & ");"
Set rs = dbData.OpenRecordset(sSQL)

Mostrar_Entrada rs

If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
    MostrarEquipamentoAuto
    MostrarGrid_Acessorios
    MostrarGrid_Situacao
ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
    MostrarEquipamento
    MostrarGrid_Acessorios
    MostrarGrid_Situacao
ElseIf vTipoOS = "Recapadora" Then
    'MostrarEquipamento
End If

'CHECAR SE A OS ESTÁ FECHADA & PAGA
Verificar_OS_FechadaePaga

If OS_FINANCEIROABERTO = True Then
    If cboStatus.Text = "TERMINADO" Then
        frmSecundario.Enabled = True
        cmdApagar.Enabled = True
        cmdAlterar.Enabled = True
        cmdFinalizarAV.Visible = True
        cmdFinalizarAP.Visible = True
        cmdImpPedido2.Enabled = False
        menu_Impressao_Pedido.Enabled = False
    Else
        cmdImpPedido2.Enabled = False
        menu_Impressao_Pedido.Enabled = False
   End If
Else
    frmSecundario.Enabled = False
    cmdApagar.Enabled = False
    cmdAlterar.Enabled = False
    cmdFinalizarAV.Visible = False
    cmdFinalizarAP.Visible = False
    frmVendaFechamento.Visible = False
    cmdImpPedido2.Enabled = True
    menu_Impressao_Pedido.Enabled = True
   
    'pegar a forma de pagamento da os
    sSQL = "SELECT TIPO_PAGAMENTO FROM os WHERE (cod_os = " & txtCodOS.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)

    If Not r.BOF Then
        If r("TIPO_PAGAMENTO") = "À Prazo" Then
            cmdFinalizar.Enabled = False
            cmdCancelar.Enabled = False
        Else
            cmdFinalizar.Enabled = False
            cmdFinalizar.Enabled = False
        End If
    End If
    
    If r.State <> 0 Then r.Close
    Set r = Nothing

End If
  
If txtCodOS.Text <> "" Then
   'lblCarro1a.Caption = cboFabricante.Text & " /  " & cboModelo.Text & " /  " & cboModelo.Text
   'lblCarro2a.Caption = cboCliente.Text
End If

If cboStatus.Text = "À COMEÇAR" Then
    If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
        frmAcessorios.Visible = True
        frmSituacao.Visible = True
        frmParecerCliente.Visible = True
        'frmServicos.Visible = False
        frmAcessorios.Visible = True
        frmSituacao.Visible = True
        frmGridServicos.Visible = False
    ElseIf vTipoOS = "Recapadora" Then
        frmAcessorios.Visible = True
        frmSituacao.Visible = True
        frmParecerCliente.Visible = True
        'frmServicos.Visible = False
        frmAcessorios.Visible = False
        frmSituacao.Visible = False
        frmGridServicos.Visible = False
    ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
        frmAcessorios.Visible = True
        frmSituacao.Visible = True
        frmParecerCliente.Visible = True
        'frmServicos.Visible = False
        frmAcessorios.Visible = True
        frmSituacao.Visible = True
        frmGridServicos.Visible = False
    ElseIf vTipoOS = "Comunicação Visual" Then
        'frmServicos.Visible = False
        frmAcessorios.Visible = False
        frmSituacao.Visible = False
        frmParecerCliente.Visible = False
        stProdSer.Visible = True
        frmGridServicos.Visible = True
        frmTotaisGeral.Visible = True
        frmTotaisProdServ.Visible = True
    End If
    
    cmdImpEntrada2.Enabled = False
    cmdImpOrcamento2.Enabled = False
    cmdImpPedido2.Enabled = False
Else
    frmAcessorios.Visible = False
    frmSituacao.Visible = False
    frmParecerCliente.Visible = False
    frmGridServicos.Visible = True
    frmTotaisGeral.Visible = True
    frmTotaisProdServ.Visible = True
    stProdSer.Visible = True

    If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
        'frmServicos.Visible = True
    ElseIf vTipoOS = "Recapadora" Then
        'frmServicos.Visible = True
    ElseIf vTipoOS = "Informática" Or vTipoOS = "Celular" Or vTipoOS = "Climatização" Then
        'frmServicos.Visible = True
    ElseIf vTipoOS = "Comunicação Visual" Then
        'frmServicos.Visible = True
    End If
    
    cmdImpEntrada2.Enabled = True
    cmdImpOrcamento2.Enabled = True
    cmdImpPedido2.Enabled = True
End If

MostrarGrid_Servicos
Somar_Totais

cmdGerarEntrada.Enabled = False
cmdNovo.Enabled = True
If cboStatus.Enabled = True Then cboStatus.SetFocus
End Sub

Private Sub cboPecas_GotFocus()
If vTipoConsPecas <> 1 Then
    moCombo.AttachTo cboPecas
    
    If vTipoConsPecas = 0 Or vTipoConsPecas = 2 Then
    
        If cboPecas.ListIndex = -1 Then
            cboPecas.Clear
            If Len(cboPecas.Text) > 3 Then
             sSQL = "SELECT DISTINCT descricao, codigo FROM produtos where quant_estoque > 0 ORDER BY descricao;"
             'sSQL = "SELECT DISTINCT descricao, codigo FROM produtos WHERE (descricao LIKE '%" & cboPecas.Text & "%') ORDER BY descricao;"
             Set r = dbData.OpenRecordset(sSQL)
            
             Do While Not r.EOF
                cboPecas.AddItem ValidateNull(r("descricao"))
                 cboPecas.ItemData(cboPecas.NewIndex) = r("codigo")
                r.MoveNext
             Loop
            End If
        End If
    End If
    moCombo.AttachTo cboPecas
End If
End Sub

Private Sub cboPecas_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then OS_Consulta_Pecas.Show 1
End Sub

Private Sub txtQuantPeca_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
If KeyAscii = 13 Then
   If txtQuantPeca.Text = "" Then txtQuantPeca.Text = 1
   cmdAdicionarPecas_Click
End If
End Sub

Private Sub txtQuantPeca_LostFocus()
CalcularValorPeca
End Sub





Private Sub txtTotalDesc_Change()
   txtTotalPecasServicos.Text = Format(txtTotalDesc.Text, "##,##0.00")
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

Private Sub txtValorTerceira_Change()
If CampoComFoco(txtValorTerceira) Then Mostrar_ValorRestanteDigitando
End Sub

Private Sub txtValorTerceira_LostFocus()
If txtValorTerceira = "" Then txtValorTerceira = Format(0, ocMONEY) Else txtValorTerceira = Format(txtValorTerceira, ocMONEY)
If txtTotalPecasServicos.Text = "" Then Exit Sub
Mostrar_ValorRestante
End Sub

Private Sub txtValorTerceira_GotFocus()
SelectControl txtValorTerceira
vSlotForma = 3
AtualizarFormaRapida
End Sub

Private Sub txtValorTerceira_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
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
cboformaPgtoTerceira.AddItem "10 - PIX"
cboformaPgtoTerceira.Text = varTexto
AtualizarFormaRapida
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


Private Sub cboFormaPgto_GotFocus()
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
Private Sub cboQuantParc_Change()
Calcular_Parcelas
Calcular_Prazo
End Sub
Private Sub Preencher_FormaPgto()
If cboTipoPgto.Text = "À VISTA" Then
    cboFormaPgto.AddItem "1 - DINHEIRO"
    cboFormaPgto.AddItem "3 - CARTÃO - DÉBITO"
    cboFormaPgto.AddItem "4 - CARTÃO - CRÉDITO"
    cboFormaPgto.AddItem "5 - CHEQUE"
    cboFormaPgto.AddItem "7 - TRANSFERÊNCIA"
    cboFormaPgto.AddItem "8 - DEPOSITO"
    cboFormaPgto.AddItem "9 - FINANCEIRA"
    cboFormaPgto.AddItem "10 - PIX"
Else
    cboFormaPgto.AddItem "2 - PROMISSÓRIA"
    cboFormaPgto.AddItem "5 - CHEQUE"
    cboFormaPgto.AddItem "6 - BOLETO"
End If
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
   For i = 1 To 12
      cboQuantParc.AddItem i
   Next
cboQuantParc.Text = varTexto
SelectControl cboQuantParc
moCombo.AttachTo cboQuantParc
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
Private Sub optDescPorc_Click()
Calcular_Desconto
If frmVendaFechamento.Visible = True Then
    If txtDesc.Enabled = True Then
        txtDesc.SetFocus
    Else
        txtRecebido.SetFocus
    End If
End If
End Sub

Private Sub optDescRS_Click()
Calcular_Desconto
If txtDesc.Enabled = True Then txtDesc.SetFocus
End Sub
