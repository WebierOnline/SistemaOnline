VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form Produtos_Cadastro 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "PRODUTOS"
   ClientHeight    =   10170
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14430
   Icon            =   "Produtos_Cadastro.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10170
   ScaleWidth      =   14430
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   510
      Left            =   60
      ScaleHeight     =   480
      ScaleWidth      =   14265
      TabIndex        =   72
      Top             =   60
      Width           =   14295
      Begin VB.TextBox txtCodigo 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Left            =   13020
         TabIndex        =   75
         TabStop         =   0   'False
         Top             =   85
         Width           =   1155
      End
      Begin VB.Image Image1 
         Height          =   360
         Left            =   780
         Picture         =   "Produtos_Cadastro.frx":23D2
         Top             =   60
         Width           =   360
      End
      Begin VB.Label Label33 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "PRODUTOS"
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
         TabIndex        =   73
         Top             =   85
         Width           =   1770
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   74
      Top             =   9900
      Width           =   14430
      _ExtentX        =   25453
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   21114
            Text            =   "Desenv.: Online.Info Sistemas - Tel.: (89) 9 8817-7036"
            TextSave        =   "Desenv.: Online.Info Sistemas - Tel.: (89) 9 8817-7036"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "14:05"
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
      Height          =   9315
      Left            =   60
      TabIndex        =   76
      Top             =   600
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   16431
      _Version        =   393216
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      TabMaxWidth     =   3175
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
      TabPicture(0)   =   "Produtos_Cadastro.frx":2B2D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Line1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label15"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label58(0)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label58(1)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "frmComp"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "cmdSair"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "cmdNovo"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "cmdSalvar"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "cmdExcluir"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "cmdAlterar"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "cmdCancelar"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "txtUltCompra"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "frmPrecos"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "frmDados"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "txtTam"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "frmReferencia"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "frmGas"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "frmFracionado"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "SSTab2"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).ControlCount=   19
      TabCaption(1)   =   "CONSULTA"
      TabPicture(1)   =   "Produtos_Cadastro.frx":2B49
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label25"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "cmdDesativar"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "cmdApagar"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "cmdEditar"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "ccmdDuplicar"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "cmdExibir"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "cmdImprimir"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "Grid"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "frmOrdemComum"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "frmCriterios"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "frmVenda"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "frmFiltroComum"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "frmSituacao"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "frmFiltro"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "Frame6"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).ControlCount=   15
      TabCaption(2)   =   "QUANTIDADES"
      TabPicture(2)   =   "Produtos_Cadastro.frx":2B65
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame5(0)"
      Tab(2).Control(1)=   "Grid_Quant"
      Tab(2).Control(2)=   "Label40"
      Tab(2).Control(3)=   "lblEstoqueHoje"
      Tab(2).Control(4)=   "lblNomeProduto1"
      Tab(2).Control(5)=   "lblQuantAdicao"
      Tab(2).Control(6)=   "lblQuantRemocao"
      Tab(2).Control(7)=   "Label27"
      Tab(2).Control(8)=   "Label28"
      Tab(2).ControlCount=   9
      TabCaption(3)   =   "PREÇOS"
      TabPicture(3)   =   "Produtos_Cadastro.frx":2B81
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame5(1)"
      Tab(3).Control(1)=   "GridPrecos"
      Tab(3).Control(2)=   "lblNomeProduto2"
      Tab(3).ControlCount=   3
      Begin TabDlg.SSTab SSTab2 
         Height          =   2775
         Left            =   120
         TabIndex        =   216
         Top             =   3840
         Width           =   11775
         _ExtentX        =   20770
         _ExtentY        =   4895
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabMaxWidth     =   3528
         TabCaption(0)   =   "Principais"
         TabPicture(0)   =   "Produtos_Cadastro.frx":2B9D
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "frmFiscal"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Reforma Tributária"
         TabPicture(1)   =   "Produtos_Cadastro.frx":2BB9
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame7"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame Frame7 
            Caption         =   "IBS e CBS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2115
            Left            =   -74880
            TabIndex        =   239
            Top             =   420
            Width           =   11535
            Begin VB.TextBox txtISFatorConv 
               Height          =   315
               Left            =   2940
               TabIndex        =   51
               Top             =   1140
               Width           =   975
            End
            Begin VB.ComboBox cboTipoIS 
               Height          =   315
               Left            =   3960
               Style           =   2  'Dropdown List
               TabIndex        =   52
               Top             =   1140
               Width           =   960
            End
            Begin VB.ComboBox cboIBSCBSClasse 
               BackColor       =   &H00C0FFFF&
               Height          =   315
               Left            =   1800
               Style           =   2  'Dropdown List
               TabIndex        =   48
               Top             =   540
               Width           =   1275
            End
            Begin VB.ComboBox cboISClasse 
               BackColor       =   &H00FFFFFF&
               Height          =   315
               Left            =   1800
               Style           =   2  'Dropdown List
               TabIndex        =   50
               Top             =   1140
               Width           =   1095
            End
            Begin VB.ComboBox cboISCST 
               BackColor       =   &H00FFFFFF&
               Height          =   315
               Left            =   120
               Style           =   2  'Dropdown List
               TabIndex        =   49
               Top             =   1140
               Width           =   1635
            End
            Begin VB.ComboBox cboIBSCBSCST 
               BackColor       =   &H00C0FFFF&
               Height          =   315
               Left            =   120
               Style           =   2  'Dropdown List
               TabIndex        =   47
               Top             =   540
               Width           =   1635
            End
            Begin VB.Label Label60 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Fator Conv."
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   2940
               TabIndex        =   251
               Top             =   900
               Width           =   750
            End
            Begin VB.Label lblISCSTClass 
               AutoSize        =   -1  'True
               Caption         =   "IS ClassTrib"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   4920
               TabIndex        =   53
               Top             =   1260
               Width           =   765
            End
            Begin VB.Label lblIBSCBSClass 
               AutoSize        =   -1  'True
               Caption         =   "Tipo cClassTrib"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   3120
               TabIndex        =   54
               Top             =   660
               Width           =   990
            End
            Begin VB.Label lblISCST 
               AutoSize        =   -1  'True
               Caption         =   "IS CST"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   4920
               TabIndex        =   55
               Top             =   1080
               Width           =   450
            End
            Begin VB.Label lblIBSCBSCST 
               AutoSize        =   -1  'True
               Caption         =   "Tipo CBS"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   3120
               TabIndex        =   56
               Top             =   480
               Width           =   600
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "IS Classif."
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   8
               Left            =   1800
               TabIndex        =   247
               Top             =   900
               Width           =   630
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "IBS/CBS Classif."
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   7
               Left            =   1800
               TabIndex        =   246
               Top             =   300
               Width           =   1050
            End
            Begin VB.Label lblInformativo 
               AutoSize        =   -1  'True
               Caption         =   "Calculo de imposto"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   180
               TabIndex        =   245
               Top             =   1680
               Width           =   1200
            End
            Begin VB.Label Label57 
               AutoSize        =   -1  'True
               Caption         =   "*Use IS CST 01 apenas para produtos ""prejudiciais"" (bebidas açucaradas, álcool, fumo)."
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   225
               Index           =   0
               Left            =   180
               TabIndex        =   242
               Top             =   1440
               Width           =   5505
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "IS CST"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   4
               Left            =   120
               TabIndex        =   241
               Top             =   900
               Width           =   450
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "IBS/CBS CST"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   1
               Left            =   120
               TabIndex        =   240
               Top             =   300
               Width           =   870
            End
         End
         Begin VB.Frame frmFiscal 
            Caption         =   "Parametros Fiscais"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2355
            Left            =   60
            TabIndex        =   217
            Top             =   360
            Width           =   11595
            Begin VB.Frame frmPrincipal 
               Caption         =   "Saída"
               Height          =   915
               Left            =   120
               TabIndex        =   237
               Top             =   300
               Width           =   1815
               Begin ChamaleonBtn.chameleonButton cmdBuscarNCM 
                  Height          =   315
                  Left            =   1320
                  TabIndex        =   28
                  Top             =   480
                  Width           =   375
                  _ExtentX        =   661
                  _ExtentY        =   556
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
                  COLTYPE         =   2
                  FOCUSR          =   -1  'True
                  BCOL            =   15790320
                  BCOLO           =   15790320
                  FCOL            =   0
                  FCOLO           =   0
                  MCOL            =   16777215
                  MPTR            =   1
                  MICON           =   "Produtos_Cadastro.frx":2BD5
                  PICN            =   "Produtos_Cadastro.frx":2BF1
                  UMCOL           =   -1  'True
                  SOFT            =   0   'False
                  PICPOS          =   0
                  NGREY           =   0   'False
                  FX              =   0
                  HAND            =   0   'False
                  CHECK           =   0   'False
                  VALUE           =   0   'False
               End
               Begin VB.TextBox txtNCM 
                  BackColor       =   &H00C0FFFF&
                  Height          =   315
                  Left            =   120
                  TabIndex        =   27
                  Top             =   480
                  Width           =   1155
               End
               Begin VB.Label lblNCM 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "NCM"
                  Height          =   195
                  Left            =   120
                  TabIndex        =   238
                  Top             =   240
                  Width           =   360
               End
            End
            Begin VB.Frame frmICMS 
               Caption         =   "ICMS"
               Height          =   915
               Left            =   1980
               TabIndex        =   232
               Top             =   300
               Width           =   4515
               Begin VB.ComboBox cboCFOP 
                  BackColor       =   &H00C0FFFF&
                  Height          =   315
                  Left            =   120
                  Style           =   2  'Dropdown List
                  TabIndex        =   29
                  Top             =   480
                  Width           =   915
               End
               Begin VB.ComboBox cboCST 
                  BackColor       =   &H00C0FFFF&
                  Height          =   315
                  Left            =   1080
                  Style           =   2  'Dropdown List
                  TabIndex        =   30
                  Top             =   480
                  Width           =   855
               End
               Begin VB.TextBox txtICMSAliquota 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   1980
                  TabIndex        =   31
                  Top             =   480
                  Width           =   675
               End
               Begin VB.TextBox txtRedBCAliquota 
                  Height          =   315
                  Left            =   2700
                  TabIndex        =   32
                  Top             =   480
                  Width           =   855
               End
               Begin VB.ComboBox cboModBC 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Left            =   3600
                  Style           =   2  'Dropdown List
                  TabIndex        =   33
                  Top             =   480
                  Width           =   795
               End
               Begin VB.Label Label30 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "CFOP"
                  Height          =   195
                  Left            =   120
                  TabIndex        =   249
                  Top             =   240
                  Width           =   420
               End
               Begin VB.Label lblICMSAliq 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ICMS %"
                  Height          =   195
                  Left            =   1980
                  TabIndex        =   236
                  Top             =   240
                  Width           =   555
               End
               Begin VB.Label Label31 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ICMS CST"
                  Height          =   195
                  Left            =   1080
                  TabIndex        =   235
                  Top             =   240
                  Width           =   750
               End
               Begin VB.Label Label45 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Red. BC %"
                  Height          =   195
                  Left            =   2700
                  TabIndex        =   234
                  Top             =   240
                  Width           =   765
               End
               Begin VB.Label Label56 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Mob BC"
                  Height          =   195
                  Left            =   3600
                  TabIndex        =   233
                  Top             =   240
                  Width           =   570
               End
            End
            Begin VB.Frame frmPISCOFINS 
               Caption         =   "PIS e COFINS"
               Height          =   915
               Left            =   6540
               TabIndex        =   227
               Top             =   300
               Width           =   3435
               Begin VB.TextBox txtCofinsAliquota 
                  Height          =   315
                  Left            =   2460
                  TabIndex        =   37
                  Top             =   480
                  Width           =   855
               End
               Begin VB.TextBox txtPisAliquota 
                  Height          =   315
                  Left            =   840
                  TabIndex        =   35
                  Top             =   480
                  Width           =   555
               End
               Begin VB.TextBox txtPISCST 
                  Height          =   315
                  Left            =   120
                  TabIndex        =   34
                  Top             =   480
                  Width           =   675
               End
               Begin VB.TextBox txtCOFINSCST 
                  Height          =   315
                  Left            =   1440
                  TabIndex        =   36
                  Top             =   480
                  Width           =   975
               End
               Begin VB.Label Label37 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "COFINS %"
                  Height          =   195
                  Left            =   2460
                  TabIndex        =   231
                  Top             =   240
                  Width           =   750
               End
               Begin VB.Label Label35 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "PIS %"
                  Height          =   195
                  Left            =   840
                  TabIndex        =   230
                  Top             =   240
                  Width           =   420
               End
               Begin VB.Label lblPISCST 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "PIS CST"
                  Height          =   195
                  Left            =   120
                  TabIndex        =   229
                  Top             =   240
                  Width           =   615
               End
               Begin VB.Label lblCOFINSCST 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "COFINS CST"
                  Height          =   195
                  Left            =   1440
                  TabIndex        =   228
                  Top             =   240
                  Width           =   945
               End
            End
            Begin VB.Frame frmIPI 
               Caption         =   "IPI"
               Height          =   915
               Left            =   10020
               TabIndex        =   224
               Top             =   300
               Width           =   1455
               Begin VB.TextBox txtIPIAliquota 
                  Height          =   315
                  Left            =   780
                  TabIndex        =   39
                  Top             =   480
                  Width           =   555
               End
               Begin VB.TextBox txtIPICST 
                  Height          =   315
                  Left            =   120
                  TabIndex        =   38
                  Top             =   480
                  Width           =   615
               End
               Begin VB.Label Label38 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "IPI %"
                  Height          =   195
                  Index           =   0
                  Left            =   780
                  TabIndex        =   226
                  Top             =   240
                  Width           =   360
               End
               Begin VB.Label lblIPICST 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "IPI CST"
                  Height          =   195
                  Left            =   120
                  TabIndex        =   225
                  Top             =   240
                  Width           =   555
               End
            End
            Begin VB.Frame frmICMSST 
               Caption         =   "ICMSST"
               Height          =   855
               Left            =   60
               TabIndex        =   218
               Top             =   1440
               Width           =   6015
               Begin VB.TextBox txtSTAliq 
                  Height          =   315
                  Left            =   2220
                  TabIndex        =   42
                  Top             =   480
                  Width           =   1035
               End
               Begin VB.TextBox txtMVA 
                  Height          =   315
                  Left            =   120
                  TabIndex        =   40
                  Top             =   480
                  Width           =   855
               End
               Begin VB.TextBox txtRedBCST 
                  Height          =   315
                  Left            =   1020
                  TabIndex        =   41
                  Top             =   480
                  Width           =   1155
               End
               Begin VB.TextBox txtCEST 
                  Height          =   315
                  Left            =   4500
                  TabIndex        =   44
                  Top             =   480
                  Width           =   1095
               End
               Begin VB.ComboBox cboModBCST 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Left            =   3300
                  Style           =   2  'Dropdown List
                  TabIndex        =   43
                  Top             =   480
                  Width           =   1155
               End
               Begin VB.Label Label52 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Alíquota ST"
                  Height          =   195
                  Left            =   2220
                  TabIndex        =   223
                  Top             =   240
                  Width           =   855
               End
               Begin VB.Label Label53 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "MVA %"
                  Height          =   195
                  Left            =   120
                  TabIndex        =   222
                  Top             =   240
                  Width           =   510
               End
               Begin VB.Label Label54 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Red. BC ST %"
                  Height          =   195
                  Left            =   1020
                  TabIndex        =   221
                  Top             =   240
                  Width           =   1020
               End
               Begin VB.Label lblCEST 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "CEST"
                  Height          =   195
                  Left            =   4500
                  TabIndex        =   220
                  Top             =   240
                  Width           =   420
               End
               Begin VB.Label Label55 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Mob BC ST"
                  Height          =   195
                  Left            =   3300
                  TabIndex        =   219
                  Top             =   240
                  Width           =   825
               End
            End
            Begin ChamaleonBtn.chameleonButton cmdConsultarNCMean 
               Height          =   315
               Left            =   6960
               TabIndex        =   45
               TabStop         =   0   'False
               Top             =   1440
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   "Consultar NCM pelo EAN"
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
               MICON           =   "Produtos_Cadastro.frx":3143
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin ChamaleonBtn.chameleonButton cmdConsultarNCM 
               Height          =   315
               Left            =   9060
               TabIndex        =   46
               TabStop         =   0   'False
               Top             =   1440
               Width           =   2415
               _ExtentX        =   4260
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   "Consultar NCM pela Descrição"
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
               MICON           =   "Produtos_Cadastro.frx":315F
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin VB.Label lblNCMDescricao 
               AutoSize        =   -1  'True
               Caption         =   "000"
               BeginProperty Font 
                  Name            =   "Arial Narrow"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   225
               Left            =   120
               TabIndex        =   248
               Top             =   1200
               Width           =   225
            End
         End
      End
      Begin VB.Frame frmFracionado 
         Caption         =   "Relacionamento de Produtos Fracionados"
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
         Left            =   2520
         TabIndex        =   207
         Top             =   5160
         Visible         =   0   'False
         Width           =   11535
         Begin VB.ComboBox cboProdutoFracionado 
            BackColor       =   &H00C0FFC0&
            Height          =   315
            Left            =   1140
            TabIndex        =   68
            Top             =   540
            Width           =   6615
         End
         Begin VB.TextBox txtCodProdFracionado 
            BackColor       =   &H00C0FFC0&
            Height          =   315
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   540
            Width           =   975
         End
         Begin VB.TextBox txtQuantFracionado 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFC0&
            Height          =   315
            Left            =   7800
            TabIndex        =   69
            Top             =   540
            Width           =   1695
         End
         Begin VB.Label Label51 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cód. Prod."
            Height          =   195
            Left            =   120
            TabIndex        =   210
            Top             =   300
            Width           =   750
         End
         Begin VB.Label Label50 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Quant. por Embalagem"
            Height          =   195
            Left            =   7800
            TabIndex        =   209
            Top             =   300
            Width           =   1620
         End
         Begin VB.Label Label47 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição do Produto"
            Height          =   195
            Left            =   1140
            TabIndex        =   208
            Top             =   300
            Width           =   1545
         End
      End
      Begin VB.Frame frmGas 
         Caption         =   "Combustíveis"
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
         Left            =   120
         TabIndex        =   194
         Top             =   7020
         Visible         =   0   'False
         Width           =   11775
         Begin VB.TextBox txtCODIF 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   10620
            TabIndex        =   66
            Top             =   540
            Width           =   795
         End
         Begin VB.TextBox txtdescricaoANP 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1140
            MaxLength       =   8
            TabIndex        =   60
            Top             =   540
            Width           =   3975
         End
         Begin VB.TextBox txtpGLP 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5160
            TabIndex        =   61
            Top             =   540
            Width           =   975
         End
         Begin VB.TextBox txtcProdANP 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   120
            TabIndex        =   59
            Top             =   540
            Width           =   975
         End
         Begin VB.TextBox txtpMixGN 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   8280
            TabIndex        =   64
            Top             =   540
            Width           =   1035
         End
         Begin VB.TextBox txtpGNn 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6180
            TabIndex        =   62
            Top             =   540
            Width           =   975
         End
         Begin VB.TextBox txtpGNi 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   7200
            TabIndex        =   63
            Top             =   540
            Width           =   1035
         End
         Begin VB.TextBox txtValorPartida 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   9360
            TabIndex        =   65
            Top             =   540
            Width           =   1215
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "CODIF"
            Height          =   195
            Left            =   10620
            TabIndex        =   202
            Top             =   300
            Width           =   480
         End
         Begin VB.Label Label49 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição ANP"
            Height          =   195
            Left            =   1140
            TabIndex        =   201
            Top             =   300
            Width           =   1095
         End
         Begin VB.Label Label48 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "GLP (%)"
            Height          =   195
            Left            =   5160
            TabIndex        =   200
            Top             =   300
            Width           =   570
         End
         Begin VB.Label Label46 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cód. ANP"
            Height          =   195
            Left            =   120
            TabIndex        =   199
            Top             =   300
            Width           =   705
         End
         Begin VB.Label Label44 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Gás Mix (%)"
            Height          =   195
            Left            =   8280
            TabIndex        =   198
            Top             =   300
            Width           =   825
         End
         Begin VB.Label Label43 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Gás Nat. (%)"
            Height          =   195
            Left            =   6180
            TabIndex        =   197
            Top             =   300
            Width           =   885
         End
         Begin VB.Label Label42 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Gás Import.(%)"
            Height          =   195
            Left            =   7200
            TabIndex        =   196
            Top             =   300
            Width           =   1020
         End
         Begin VB.Label Label41 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor de Partida"
            Height          =   195
            Left            =   9360
            TabIndex        =   195
            Top             =   300
            Width           =   1125
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Preço"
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
         Left            =   -73140
         TabIndex        =   186
         Top             =   6900
         Width           =   1275
         Begin VB.OptionButton optTodosPreco 
            Caption         =   "Todos"
            Height          =   195
            Left            =   120
            TabIndex        =   189
            Top             =   540
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton optComPreco 
            Caption         =   "Com Preço"
            Height          =   195
            Left            =   120
            TabIndex        =   188
            Top             =   180
            Width           =   1095
         End
         Begin VB.OptionButton optSemPreco 
            Caption         =   "Sem Preço"
            Height          =   195
            Left            =   120
            TabIndex        =   187
            Top             =   360
            Width           =   1095
         End
      End
      Begin VB.Frame frmReferencia 
         Caption         =   "Referência"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2235
         Left            =   7380
         TabIndex        =   177
         Top             =   7020
         Width           =   4455
         Begin VB.TextBox txtReferencia 
            Height          =   315
            Left            =   60
            TabIndex        =   183
            Top             =   480
            Width           =   2175
         End
         Begin VB.TextBox txtCodSituacao 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1920
            TabIndex        =   178
            Top             =   180
            Visible         =   0   'False
            Width           =   675
         End
         Begin MSFlexGridLib.MSFlexGrid Grid_Referencia 
            Height          =   1035
            Left            =   60
            TabIndex        =   179
            Top             =   840
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   1826
            _Version        =   393216
            ScrollBars      =   2
            SelectionMode   =   1
            Appearance      =   0
         End
         Begin ChamaleonBtn.chameleonButton cmdRemoverReferencia 
            Height          =   315
            Left            =   2220
            TabIndex        =   180
            Top             =   1860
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
            MICON           =   "Produtos_Cadastro.frx":317B
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdAdicionarReferencia 
            Height          =   315
            Left            =   2280
            TabIndex        =   181
            Top             =   480
            Width           =   915
            _ExtentX        =   1614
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
            MICON           =   "Produtos_Cadastro.frx":3197
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin MSFlexGridLib.MSFlexGrid Grid_Referencia_Desc 
            Height          =   1035
            Left            =   2220
            TabIndex        =   184
            Top             =   840
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   1826
            _Version        =   393216
            BackColor       =   12648447
            ScrollBars      =   2
            SelectionMode   =   1
            Appearance      =   0
         End
         Begin ChamaleonBtn.chameleonButton cmdDescReferencia 
            Height          =   315
            Left            =   3240
            TabIndex        =   185
            Top             =   1860
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Descontinuar"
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
            MICON           =   "Produtos_Cadastro.frx":31B3
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Referência"
            Height          =   195
            Left            =   60
            TabIndex        =   182
            Top             =   240
            Width           =   780
         End
      End
      Begin VB.TextBox txtTam 
         Height          =   315
         Left            =   12600
         MaxLength       =   20
         TabIndex        =   166
         Top             =   4320
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Frame frmFiltro 
         Caption         =   "Quantidade"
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
         Left            =   -74880
         TabIndex        =   157
         Top             =   6900
         Width           =   1695
         Begin VB.OptionButton optMostrarTodos 
            Caption         =   "Todos"
            Height          =   195
            Left            =   120
            TabIndex        =   161
            Top             =   720
            Width           =   1095
         End
         Begin VB.OptionButton optMostrarZerados 
            Caption         =   "Zerados"
            Height          =   195
            Left            =   120
            TabIndex        =   160
            Top             =   360
            Width           =   1095
         End
         Begin VB.OptionButton optMostrarNegativos 
            Caption         =   "Negativos"
            Height          =   195
            Left            =   120
            TabIndex        =   159
            Top             =   540
            Width           =   1155
         End
         Begin VB.OptionButton optMostrarQuant 
            Caption         =   "Com quantidade"
            Height          =   195
            Left            =   120
            TabIndex        =   158
            Top             =   180
            Value           =   -1  'True
            Width           =   1455
         End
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
         Height          =   975
         Left            =   -71820
         TabIndex        =   152
         Top             =   6900
         Width           =   1455
         Begin VB.OptionButton optSitTodos 
            Caption         =   "Todos"
            Height          =   195
            Left            =   120
            TabIndex        =   252
            Top             =   540
            Width           =   975
         End
         Begin VB.OptionButton optDesabilitados 
            Caption         =   "Desabilitados"
            Height          =   195
            Left            =   120
            TabIndex        =   154
            Top             =   360
            Width           =   1275
         End
         Begin VB.OptionButton optHabilitado 
            Caption         =   "Habilitados"
            Height          =   195
            Left            =   120
            TabIndex        =   153
            Top             =   180
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.Frame frmFiltroComum 
         Caption         =   "Filtro"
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
         Height          =   915
         Left            =   -69660
         TabIndex        =   138
         Top             =   7920
         Visible         =   0   'False
         Width           =   5715
         Begin VB.OptionButton optPorPalavra 
            Caption         =   "Palavra"
            Height          =   195
            Left            =   3180
            TabIndex        =   193
            Top             =   240
            Width           =   915
         End
         Begin VB.OptionButton optPalavrasDuplas 
            Caption         =   "Palavras Duplas"
            Height          =   195
            Left            =   4140
            TabIndex        =   192
            Top             =   240
            Width           =   1515
         End
         Begin VB.OptionButton optPorIniciais 
            Caption         =   "Iniciais"
            Height          =   195
            Left            =   2340
            TabIndex        =   191
            Top             =   240
            Width           =   795
         End
         Begin VB.OptionButton optCompleto 
            Caption         =   "Completo"
            Height          =   195
            Left            =   1320
            TabIndex        =   190
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.ComboBox cboConsProduto 
            Height          =   315
            Left            =   120
            TabIndex        =   139
            Top             =   480
            Visible         =   0   'False
            Width           =   5475
         End
         Begin VB.Label lblNomeCombo 
            Caption         =   "Nome"
            Height          =   195
            Left            =   120
            TabIndex        =   140
            Top             =   240
            Visible         =   0   'False
            Width           =   1515
         End
      End
      Begin VB.Frame frmVenda 
         Caption         =   "Totais"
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
         Height          =   975
         Left            =   -70320
         TabIndex        =   130
         Top             =   6900
         Width           =   9315
         Begin ChamaleonBtn.chameleonButton cmdExportar 
            Height          =   315
            Left            =   7980
            TabIndex        =   206
            Top             =   360
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Exportar"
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
            MICON           =   "Produtos_Cadastro.frx":31CF
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdImportar 
            Height          =   315
            Left            =   6780
            TabIndex        =   261
            Top             =   360
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Importar"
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
            MICON           =   "Produtos_Cadastro.frx":31EB
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            Caption         =   "Custo/Total:"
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
            Left            =   3600
            TabIndex        =   156
            Top             =   240
            Width           =   1080
         End
         Begin VB.Label lblValorTotalCusto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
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
            Left            =   4860
            TabIndex        =   155
            Top             =   240
            Width           =   1545
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            Caption         =   "Quant. de produtos:"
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
            Left            =   100
            TabIndex        =   136
            Top             =   480
            Width           =   1710
         End
         Begin VB.Label lblProdutos 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1920
            TabIndex        =   135
            Top             =   480
            Width           =   1425
         End
         Begin VB.Label lblValorTotal 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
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
            Left            =   4860
            TabIndex        =   134
            Top             =   480
            Width           =   1545
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            Caption         =   "Venda/Total:"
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
            Left            =   3600
            TabIndex        =   133
            Top             =   480
            Width           =   1140
         End
         Begin VB.Label lblTipos 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1920
            TabIndex        =   132
            Top             =   240
            Width           =   1425
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            Caption         =   "Quant. de tipos:"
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
            Left            =   100
            TabIndex        =   131
            Top             =   240
            Width           =   1380
         End
      End
      Begin VB.Frame frmDados 
         Caption         =   "Dados"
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
         Left            =   120
         TabIndex        =   110
         Top             =   420
         Width           =   12315
         Begin VB.Frame fraCaixa 
            Caption         =   "Caixa"
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   855
            Left            =   9300
            TabIndex        =   254
            Top             =   780
            Width           =   2955
            Begin VB.TextBox txtEANCaixa 
               Height          =   315
               Left            =   60
               MaxLength       =   90
               TabIndex        =   14
               Top             =   480
               Width           =   1395
            End
            Begin VB.TextBox txtFracao 
               Height          =   315
               Left            =   1500
               MaxLength       =   90
               TabIndex        =   15
               Top             =   480
               Width           =   615
            End
            Begin VB.ComboBox cboUnidMedCX 
               Height          =   315
               Left            =   2160
               Style           =   2  'Dropdown List
               TabIndex        =   16
               Top             =   480
               Width           =   735
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "EAN (caixa)"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   257
               Top             =   240
               Width           =   840
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Fração"
               Height          =   195
               Index           =   2
               Left            =   1500
               TabIndex        =   256
               Top             =   240
               Width           =   495
            End
            Begin VB.Label Label61 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Unid."
               Height          =   195
               Left            =   2160
               TabIndex        =   255
               Top             =   240
               Width           =   375
            End
         End
         Begin VB.ComboBox cboTAGs 
            Height          =   315
            Left            =   3000
            TabIndex        =   8
            Top             =   1140
            Width           =   1635
         End
         Begin VB.CheckBox chkFracionado 
            Caption         =   "Fracionado"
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
            Left            =   6240
            TabIndex        =   215
            TabStop         =   0   'False
            Top             =   1560
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.CheckBox chkMateriaPrima 
            Caption         =   "Matéria Prima"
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
            Left            =   1560
            TabIndex        =   205
            TabStop         =   0   'False
            Top             =   1500
            Width           =   1515
         End
         Begin VB.CheckBox ckkImobilizado 
            Caption         =   "Imobilizado"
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
            Left            =   3120
            TabIndex        =   204
            TabStop         =   0   'False
            Top             =   1500
            Width           =   1275
         End
         Begin VB.CheckBox chkCombustivel 
            Caption         =   "Combustível"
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
            TabIndex        =   203
            TabStop         =   0   'False
            Top             =   1500
            Width           =   1395
         End
         Begin VB.TextBox txtRef 
            Height          =   315
            Left            =   7020
            TabIndex        =   12
            Top             =   1140
            Width           =   1035
         End
         Begin VB.CheckBox chkPedirPeso 
            Caption         =   "Pedir Peso"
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
            Left            =   9780
            TabIndex        =   165
            TabStop         =   0   'False
            Top             =   1630
            Width           =   1275
         End
         Begin VB.CheckBox chkUsoConsumo 
            Caption         =   "Uso/Consumo"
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
            Left            =   4440
            TabIndex        =   162
            TabStop         =   0   'False
            Top             =   1500
            Width           =   1515
         End
         Begin VB.ComboBox cboCategoria 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   1140
            Width           =   2535
         End
         Begin VB.TextBox txtDescricao 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   3180
            MaxLength       =   90
            TabIndex        =   4
            Top             =   480
            Width           =   6195
         End
         Begin VB.ComboBox cboUnidMedida 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   11520
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   480
            Width           =   735
         End
         Begin VB.ComboBox cboFabricante 
            Height          =   315
            Left            =   9420
            TabIndex        =   5
            Top             =   480
            Width           =   2055
         End
         Begin VB.TextBox txtCodBarra 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   120
            MaxLength       =   90
            TabIndex        =   1
            Top             =   480
            Width           =   1395
         End
         Begin VB.CheckBox chkDestaque 
            Caption         =   "Destaque"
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
            Left            =   11040
            TabIndex        =   111
            TabStop         =   0   'False
            Top             =   1630
            Width           =   1215
         End
         Begin VB.TextBox txtObs 
            Height          =   315
            Left            =   8100
            MaxLength       =   90
            TabIndex        =   13
            Top             =   1140
            Width           =   1155
         End
         Begin VB.TextBox txtQuant 
            Height          =   315
            Left            =   5520
            TabIndex        =   10
            Top             =   1140
            Width           =   915
         End
         Begin VB.TextBox txtQuantMin 
            Height          =   315
            Left            =   4680
            TabIndex        =   9
            Top             =   1140
            Width           =   795
         End
         Begin VB.TextBox txtPrateleira 
            Height          =   315
            Left            =   6480
            MaxLength       =   4
            TabIndex        =   11
            Top             =   1140
            Width           =   495
         End
         Begin VB.TextBox txtEAN 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1740
            MaxLength       =   90
            TabIndex        =   3
            Top             =   480
            Width           =   1395
         End
         Begin ChamaleonBtn.chameleonButton chameleonButton1 
            Height          =   315
            Left            =   1530
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   480
            Width           =   195
            _ExtentX        =   344
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   ">"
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
            MICON           =   "Produtos_Cadastro.frx":3207
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdAddCategoria 
            Height          =   315
            Left            =   2660
            TabIndex        =   253
            TabStop         =   0   'False
            Top             =   1140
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
            MICON           =   "Produtos_Cadastro.frx":3223
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label Label59 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Tags"
            Height          =   195
            Left            =   3000
            TabIndex        =   250
            Top             =   900
            Width           =   360
         End
         Begin VB.Label lblRef 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Ref."
            Height          =   195
            Left            =   7020
            TabIndex        =   168
            Top             =   900
            Width           =   300
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Categoria"
            Height          =   195
            Left            =   120
            TabIndex        =   121
            Top             =   900
            Width           =   675
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição"
            Height          =   195
            Left            =   3180
            TabIndex        =   120
            Top             =   240
            Width           =   720
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Unid."
            Height          =   195
            Left            =   11520
            TabIndex        =   119
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fabricante"
            Height          =   195
            Left            =   9420
            TabIndex        =   118
            Top             =   240
            Width           =   750
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cód. de Venda"
            Height          =   195
            Left            =   120
            TabIndex        =   117
            Top             =   240
            Width           =   1065
         End
         Begin VB.Label Observação 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Inf. Adicionais"
            Height          =   195
            Left            =   8160
            TabIndex        =   116
            Top             =   900
            Width           =   990
         End
         Begin VB.Label lblQuantAtual 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Qtde. Atual"
            Height          =   195
            Left            =   5580
            TabIndex        =   115
            Top             =   900
            Width           =   795
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "EAN (embalagem)"
            Height          =   195
            Index           =   1
            Left            =   1740
            TabIndex        =   114
            Top             =   240
            Width           =   1275
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Qtde. Min."
            Height          =   195
            Left            =   4680
            TabIndex        =   113
            Top             =   900
            Width           =   735
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Local"
            Height          =   195
            Left            =   6480
            TabIndex        =   112
            Top             =   900
            Width           =   390
         End
      End
      Begin VB.Frame frmPrecos 
         Caption         =   "Preços"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1395
         Left            =   120
         TabIndex        =   94
         Top             =   2400
         Width           =   12315
         Begin VB.Frame Frame11 
            Caption         =   "Caixa"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   10920
            TabIndex        =   258
            Top             =   180
            Width           =   1305
            Begin VB.TextBox txtValorCX 
               Alignment       =   1  'Right Justify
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
               TabIndex        =   259
               Top             =   480
               Width           =   1155
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Index           =   9
               Left            =   120
               TabIndex        =   260
               Top             =   240
               Width           =   360
            End
         End
         Begin VB.Frame Frame1 
            Caption         =   "Varejo - À vista"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   1800
            TabIndex        =   106
            Top             =   180
            Width           =   2415
            Begin VB.TextBox txtMargemVV 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   120
               TabIndex        =   18
               Top             =   480
               Width           =   895
            End
            Begin VB.TextBox txtValorVV 
               Alignment       =   1  'Right Justify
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
               Left            =   1080
               TabIndex        =   19
               Top             =   480
               Width           =   975
            End
            Begin ChamaleonBtn.chameleonButton cmdRepetir 
               Height          =   315
               Left            =   2100
               TabIndex        =   20
               TabStop         =   0   'False
               Top             =   480
               Width           =   195
               _ExtentX        =   344
               _ExtentY        =   556
               BTYPE           =   3
               TX              =   ">"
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
               MICON           =   "Produtos_Cadastro.frx":323F
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Margem %"
               Height          =   195
               Index           =   0
               Left            =   180
               TabIndex        =   108
               Top             =   240
               Width           =   735
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Index           =   1
               Left            =   1140
               TabIndex        =   107
               Top             =   240
               Width           =   360
            End
         End
         Begin VB.Frame Frame2 
            Caption         =   "Varejo - À Prazo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   4260
            TabIndex        =   103
            Top             =   180
            Width           =   2175
            Begin VB.TextBox txtValorVP 
               Alignment       =   1  'Right Justify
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
               Left            =   1080
               TabIndex        =   22
               Top             =   480
               Width           =   975
            End
            Begin VB.TextBox txtMargemVP 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   120
               TabIndex        =   21
               Top             =   480
               Width           =   895
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Index           =   3
               Left            =   1140
               TabIndex        =   105
               Top             =   240
               Width           =   360
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Margem %"
               Height          =   195
               Index           =   2
               Left            =   180
               TabIndex        =   104
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "Atacado - À Vista"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   6480
            TabIndex        =   100
            Top             =   180
            Width           =   2175
            Begin VB.TextBox txtMargemAV 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   120
               TabIndex        =   23
               Top             =   480
               Width           =   895
            End
            Begin VB.TextBox txtValorAV 
               Alignment       =   1  'Right Justify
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
               Left            =   1080
               TabIndex        =   24
               Top             =   480
               Width           =   975
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Margem %"
               Height          =   195
               Index           =   4
               Left            =   180
               TabIndex        =   102
               Top             =   240
               Width           =   735
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Index           =   5
               Left            =   1140
               TabIndex        =   101
               Top             =   240
               Width           =   360
            End
         End
         Begin VB.Frame Frame4 
            Caption         =   "Atacado - À Prazo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   8700
            TabIndex        =   97
            Top             =   180
            Width           =   2175
            Begin VB.TextBox txtValorAP 
               Alignment       =   1  'Right Justify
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
               Left            =   1080
               TabIndex        =   26
               Top             =   480
               Width           =   975
            End
            Begin VB.TextBox txtMargemAP 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   120
               TabIndex        =   25
               Top             =   480
               Width           =   895
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Index           =   7
               Left            =   1140
               TabIndex        =   99
               Top             =   240
               Width           =   360
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Margem %"
               Height          =   195
               Index           =   6
               Left            =   180
               TabIndex        =   98
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.Frame frmCusto 
            Caption         =   "Custo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   60
            TabIndex        =   95
            Top             =   180
            Width           =   1695
            Begin VB.TextBox txtCusto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   60
               TabIndex        =   17
               Top             =   480
               Width           =   1515
            End
            Begin VB.Label lblPreco 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Último Vlr Custo"
               Height          =   195
               Index           =   8
               Left            =   120
               TabIndex        =   96
               Top             =   240
               Width           =   1110
            End
         End
         Begin VB.Label lblAviso 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Pressione [ F2 ]  para obter o lucro estimado"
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
            Height          =   315
            Left            =   1920
            TabIndex        =   109
            Top             =   1080
            Visible         =   0   'False
            Width           =   3960
            WordWrap        =   -1  'True
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Consulta"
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
         Index           =   0
         Left            =   -74880
         TabIndex        =   89
         Top             =   7920
         Width           =   13875
         Begin VB.ComboBox cboAnoCons 
            Height          =   315
            Left            =   3480
            Sorted          =   -1  'True
            TabIndex        =   91
            Top             =   240
            Width           =   1335
         End
         Begin VB.ComboBox cboMes 
            Height          =   315
            Left            =   1740
            TabIndex        =   90
            Top             =   240
            Width           =   1695
         End
         Begin ChamaleonBtn.chameleonButton cmdExibirQuant 
            Height          =   315
            Left            =   4980
            TabIndex        =   92
            Top             =   240
            Width           =   1935
            _ExtentX        =   3413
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
            MICON           =   "Produtos_Cadastro.frx":325B
            PICN            =   "Produtos_Cadastro.frx":3277
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label lblCONmes 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "E&scolha o mês/ano:"
            Height          =   195
            Left            =   180
            TabIndex        =   93
            Top             =   300
            Width           =   1425
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Consulta"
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
         Index           =   1
         Left            =   -74880
         TabIndex        =   84
         Top             =   7920
         Width           =   13875
         Begin VB.ComboBox cboAnoPreco 
            Height          =   315
            Left            =   3480
            Sorted          =   -1  'True
            TabIndex        =   86
            Top             =   240
            Width           =   1335
         End
         Begin VB.ComboBox cboMesPreco 
            Height          =   315
            Left            =   1680
            TabIndex        =   85
            Top             =   240
            Width           =   1755
         End
         Begin ChamaleonBtn.chameleonButton cmdExibirPreco 
            Height          =   315
            Left            =   4980
            TabIndex        =   87
            Top             =   240
            Width           =   1935
            _ExtentX        =   3413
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
            MICON           =   "Produtos_Cadastro.frx":5009
            PICN            =   "Produtos_Cadastro.frx":5025
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "E&scolha o mês/ano:"
            Height          =   195
            Left            =   180
            TabIndex        =   88
            Top             =   300
            Width           =   1425
         End
      End
      Begin VB.TextBox txtUltCompra 
         Enabled         =   0   'False
         Height          =   315
         Left            =   12600
         Locked          =   -1  'True
         TabIndex        =   83
         TabStop         =   0   'False
         Top             =   4680
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Frame frmCriterios 
         Caption         =   "Critérios"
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
         Height          =   915
         Left            =   -74940
         TabIndex        =   80
         Top             =   7920
         Width           =   2055
         Begin VB.ComboBox cboCriterios 
            Height          =   315
            Left            =   120
            TabIndex        =   81
            Top             =   480
            Width           =   1815
         End
         Begin VB.Label Label32 
            Caption         =   "Escolha:"
            Height          =   195
            Left            =   120
            TabIndex        =   82
            Top             =   240
            Visible         =   0   'False
            Width           =   795
            WordWrap        =   -1  'True
         End
      End
      Begin VB.Frame frmOrdemComum 
         Caption         =   "Ordem"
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
         Height          =   915
         Left            =   -72840
         TabIndex        =   77
         Top             =   7920
         Width           =   3135
         Begin VB.ComboBox cboOrdem2 
            Height          =   315
            Left            =   1920
            TabIndex        =   163
            Top             =   480
            Width           =   1155
         End
         Begin VB.ComboBox cboOrdem 
            Height          =   315
            Left            =   120
            TabIndex        =   78
            Top             =   480
            Width           =   1755
         End
         Begin VB.Label Label34 
            Caption         =   "Escolha:"
            Height          =   195
            Left            =   120
            TabIndex        =   79
            Top             =   240
            Visible         =   0   'False
            Width           =   795
            WordWrap        =   -1  'True
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid_Quant 
         Height          =   6315
         Left            =   -74880
         TabIndex        =   137
         Top             =   840
         Width           =   13875
         _ExtentX        =   24474
         _ExtentY        =   11139
         _Version        =   393216
         AllowBigSelection=   0   'False
         FocusRect       =   0
         HighLight       =   0
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin MSFlexGridLib.MSFlexGrid Grid 
         Height          =   6015
         Left            =   -74880
         TabIndex        =   141
         Top             =   420
         Width           =   13875
         _ExtentX        =   24474
         _ExtentY        =   10610
         _Version        =   393216
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin MSFlexGridLib.MSFlexGrid GridPrecos 
         Height          =   6915
         Left            =   -74880
         TabIndex        =   142
         Top             =   840
         Width           =   13875
         _ExtentX        =   24474
         _ExtentY        =   12197
         _Version        =   393216
         AllowBigSelection=   0   'False
         FocusRect       =   0
         HighLight       =   0
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin ChamaleonBtn.chameleonButton cmdCancelar 
         Height          =   615
         Left            =   12540
         TabIndex        =   58
         Top             =   1860
         Width           =   1635
         _ExtentX        =   2884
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
         MICON           =   "Produtos_Cadastro.frx":6DB7
         PICN            =   "Produtos_Cadastro.frx":6DD3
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
         Left            =   12540
         TabIndex        =   70
         Top             =   2520
         Visible         =   0   'False
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   1085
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
         MICON           =   "Produtos_Cadastro.frx":8B65
         PICN            =   "Produtos_Cadastro.frx":8B81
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
         Left            =   12540
         TabIndex        =   71
         Top             =   3180
         Visible         =   0   'False
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   1085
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
         MICON           =   "Produtos_Cadastro.frx":A913
         PICN            =   "Produtos_Cadastro.frx":A92F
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
         Left            =   12540
         TabIndex        =   57
         Top             =   1200
         Width           =   1635
         _ExtentX        =   2884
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
         MICON           =   "Produtos_Cadastro.frx":C6C1
         PICN            =   "Produtos_Cadastro.frx":C6DD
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
         Left            =   12540
         TabIndex        =   0
         Top             =   540
         Width           =   1635
         _ExtentX        =   2884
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
         MICON           =   "Produtos_Cadastro.frx":E46F
         PICN            =   "Produtos_Cadastro.frx":E48B
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdSair 
         Height          =   615
         Left            =   12000
         TabIndex        =   143
         Top             =   8580
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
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
         MICON           =   "Produtos_Cadastro.frx":1021D
         PICN            =   "Produtos_Cadastro.frx":10239
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdImprimir 
         Height          =   855
         Left            =   -62460
         TabIndex        =   144
         Top             =   7980
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   1508
         BTYPE           =   3
         TX              =   "Imprimir"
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
         MICON           =   "Produtos_Cadastro.frx":11FCB
         PICN            =   "Produtos_Cadastro.frx":11FE7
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
         Height          =   855
         Left            =   -63900
         TabIndex        =   145
         Top             =   7980
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   1508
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
         MICON           =   "Produtos_Cadastro.frx":13D79
         PICN            =   "Produtos_Cadastro.frx":13D95
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton ccmdDuplicar 
         Height          =   315
         Left            =   -70560
         TabIndex        =   211
         Top             =   6480
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Duplicar"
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
         MICON           =   "Produtos_Cadastro.frx":15B27
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdEditar 
         Height          =   315
         Left            =   -74880
         TabIndex        =   212
         Top             =   6480
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Editar"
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
         MICON           =   "Produtos_Cadastro.frx":15B43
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
         Height          =   315
         Left            =   -73440
         TabIndex        =   213
         Top             =   6480
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Excluir"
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
         MICON           =   "Produtos_Cadastro.frx":15B5F
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdDesativar 
         Height          =   315
         Left            =   -72000
         TabIndex        =   214
         Top             =   6480
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Desativar"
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
         MICON           =   "Produtos_Cadastro.frx":15B7B
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Frame frmComp 
         Caption         =   "Compartibilidade"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2235
         Left            =   120
         TabIndex        =   122
         Top             =   7020
         Width           =   5955
         Begin VB.PictureBox Picture15 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            ForeColor       =   &H80000008&
            Height          =   1935
            Left            =   60
            ScaleHeight     =   1905
            ScaleWidth      =   2145
            TabIndex        =   123
            Top             =   240
            Width           =   2175
            Begin VB.ComboBox cboFab 
               Height          =   315
               Left            =   60
               TabIndex        =   170
               Top             =   300
               Width           =   1995
            End
            Begin VB.TextBox Text1 
               Appearance      =   0  'Flat
               Height          =   225
               Left            =   1380
               TabIndex        =   169
               Top             =   120
               Visible         =   0   'False
               Width           =   675
            End
            Begin VB.TextBox txtCodComp 
               Appearance      =   0  'Flat
               Height          =   225
               Left            =   1380
               TabIndex        =   124
               Top             =   660
               Visible         =   0   'False
               Width           =   675
            End
            Begin VB.ComboBox cboModelo 
               Height          =   315
               Left            =   60
               TabIndex        =   172
               Top             =   900
               Width           =   1695
            End
            Begin VB.ComboBox cboAno 
               Height          =   315
               Left            =   60
               TabIndex        =   174
               Top             =   1500
               Width           =   1155
            End
            Begin ChamaleonBtn.chameleonButton cmdAddModelo 
               Height          =   315
               Left            =   1755
               TabIndex        =   173
               ToolTipText     =   "Salvar um novo modelo."
               Top             =   900
               Width           =   315
               _ExtentX        =   556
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
               MICON           =   "Produtos_Cadastro.frx":15B97
               UMCOL           =   -1  'True
               SOFT            =   0   'False
               PICPOS          =   0
               NGREY           =   0   'False
               FX              =   0
               HAND            =   0   'False
               CHECK           =   0   'False
               VALUE           =   0   'False
            End
            Begin VB.Label Label39 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Fabricante"
               Height          =   195
               Left            =   60
               TabIndex        =   171
               Top             =   60
               Width           =   750
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Modelo"
               Height          =   195
               Left            =   60
               TabIndex        =   126
               Top             =   660
               Width           =   525
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Ano"
               Height          =   195
               Left            =   60
               TabIndex        =   125
               Top             =   1260
               Width           =   285
            End
         End
         Begin MSFlexGridLib.MSFlexGrid Grid_Comp 
            Height          =   1575
            Left            =   2280
            TabIndex        =   127
            Top             =   240
            Width           =   3555
            _ExtentX        =   6271
            _ExtentY        =   2778
            _Version        =   393216
            ScrollBars      =   2
            SelectionMode   =   1
            Appearance      =   0
         End
         Begin ChamaleonBtn.chameleonButton cmdRemoverComp 
            Height          =   315
            Left            =   4560
            TabIndex        =   128
            Top             =   1860
            Width           =   1275
            _ExtentX        =   2249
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
            MICON           =   "Produtos_Cadastro.frx":15BB3
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdAdicionarComp 
            Height          =   315
            Left            =   3180
            TabIndex        =   129
            Top             =   1860
            Width           =   1335
            _ExtentX        =   2355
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
            MICON           =   "Produtos_Cadastro.frx":15BCF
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
      Begin VB.Label Label58 
         AutoSize        =   -1  'True
         Caption         =   "Em caso de dúvida, consulte sua assessoria contábil para obter orientações sobre o preenchimento correto de cada campo."
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004080&
         Height          =   225
         Index           =   1
         Left            =   120
         TabIndex        =   244
         Top             =   6780
         Width           =   8535
      End
      Begin VB.Label Label58 
         AutoSize        =   -1  'True
         Caption         =   "IMPORTANTE: Os dados preenchidos nos campos de ""Parâmetros Fiscais"" e ""IBS e CBS"" é de total responsabilidade do usuário."
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004080&
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   243
         Top             =   6600
         Width           =   8850
      End
      Begin VB.Label Label40 
         AutoSize        =   -1  'True
         Caption         =   "ESTOQUE DESSE PRODUTO HOJE:"
         Height          =   195
         Left            =   -74880
         TabIndex        =   176
         Top             =   7200
         Width           =   2730
      End
      Begin VB.Label lblEstoqueHoje 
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
         Left            =   -72060
         TabIndex        =   175
         Top             =   7200
         Width           =   225
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tam."
         Height          =   195
         Left            =   12840
         TabIndex        =   167
         Top             =   4080
         Visible         =   0   'False
         Width           =   360
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         Caption         =   "Dê um duplo-clique para ver mais informações"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   195
         Left            =   -67320
         TabIndex        =   164
         Top             =   60
         Width           =   4035
         WordWrap        =   -1  'True
      End
      Begin VB.Line Line1 
         X1              =   12480
         X2              =   12480
         Y1              =   420
         Y2              =   8580
      End
      Begin VB.Label lblNomeProduto1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Produto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   315
         Left            =   -74880
         TabIndex        =   151
         Top             =   420
         Width           =   13875
      End
      Begin VB.Label lblNomeProduto2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Produto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   315
         Left            =   -74880
         TabIndex        =   150
         Top             =   420
         Width           =   13875
      End
      Begin VB.Label lblQuantAdicao 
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
         Left            =   -61260
         TabIndex        =   149
         Top             =   7200
         Width           =   225
      End
      Begin VB.Label lblQuantRemocao 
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
         Left            =   -61260
         TabIndex        =   148
         Top             =   7440
         Width           =   225
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         Caption         =   "ADIÇÃO:"
         Height          =   195
         Left            =   -62280
         TabIndex        =   147
         Top             =   7200
         Width           =   645
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         Caption         =   "REMOÇÃO:"
         Height          =   195
         Left            =   -62460
         TabIndex        =   146
         Top             =   7440
         Width           =   855
      End
   End
End
Attribute VB_Name = "Produtos_Cadastro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 'Option Explicit
Private moCombo As cComboHelper
Private printSQL As String
Private cboAnexoSN As VB.ComboBox      'criados por codigo em PreencheSimplesProduto
Private cboCAtivSN As VB.ComboBox
Private lblAnexoSN As VB.Label
Private lblCAtivSN As VB.Label
Private mTemSNProd As Boolean     'colunas AnexoSN/cAtivSN existem (scripts 196/198)
Private sCategoriaRef As String   'categoria usada na ultima aplicacao dos padroes PIS/COFINS/reforma
Dim var_cod_Preco As Long
Dim cCfg As ConfigItem
Dim tipoEmpresa As Integer
Dim VarIncluirPreco As Integer
Dim vTipoOS As String
Dim vMultiplasRef As String
Dim vUltimaReferencia As Integer
Dim sSQL As String
Dim r As ADODB.Recordset
'Dim vModoEdicao As Boolean

'ver o regime da empresa
Dim var_CRT As Integer
Dim var_Regime As Integer
Public var_AliqInterna As Double    'buscar aliquota do estado para calcular icms
Dim var_UF_Empresa As String
Dim gCBSpAliq As Double
Dim gIBSUFpAliq As Double
Dim gIBSMunpAliq As Double

'abrir site para consultar ncm
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, _
ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, _
ByVal nShowCmd As Long) As Long
Private Const conSwNormal = 1

' --- SUB AUXILIAR PARA ECONOMIZAR CÓDIGO ---
Private Sub HabilitarCamposST(ByVal Status As Boolean)
    Dim Cor As Long
    Cor = IIf(Status, vbWhite, &H8000000F)
    
    txtMVA.Enabled = Status:      txtMVA.BackColor = Cor
    txtRedBCST.Enabled = Status:  txtRedBCST.BackColor = Cor
    txtSTAliq.Enabled = Status:   txtSTAliq.BackColor = Cor
    cboModBCST.Enabled = Status
End Sub
Private Sub LimparObjeto_Gas()
txtcProdANP.Text = ""
txtdescricaoANP.Text = ""
txtpGLP.Text = ""
txtpGNn.Text = ""
txtpGNi.Text = ""
txtpMixGN.Text = ""
'txtValorPartida.Text = ""
txtCODIF.Text = ""
If txtpGLP.Text = "" Or txtpGLP.Text = "0" Then txtpGLP.Text = FormatNumber(0, 2) & "%"
If txtpGNn.Text = "" Or txtpGNn.Text = "0" Then txtpGNn.Text = FormatNumber(0, 2) & "%"
If txtpGNi.Text = "" Or txtpGNi.Text = "0" Then txtpGNi.Text = FormatNumber(0, 2) & "%"
If txtpMixGN.Text = "" Or txtpMixGN.Text = "0" Then txtpMixGN.Text = FormatNumber(0, 2) & "%"
txtValorPartida.Text = Format(0, ocMONEY)
frmGas.Visible = False
End Sub

'--- Simples Nacional (NT 2026.005): anexo e atividade do produto ---
Private Sub PreencheSimplesProduto()
    Dim r As ADODB.Recordset, vAtiv As Variant
    On Error GoTo erro
    Set cboAnexoSN = Controls.Add("VB.ComboBox", "cboAnexoSN", Frame7)
    Set cboCAtivSN = Controls.Add("VB.ComboBox", "cboCAtivSN", Frame7)
    Set lblAnexoSN = Controls.Add("VB.Label", "lblAnexoSN", Frame7)
    Set lblCAtivSN = Controls.Add("VB.Label", "lblCAtivSN", Frame7)
    lblAnexoSN.Caption = "Anexo do Simples Nacional (NT 2026.005)"
    lblAnexoSN.Move 6300, 300, 3600, 225
    cboAnexoSN.Move 6300, 540, 3000
    lblCAtivSN.Caption = "Atividade do Simples (cAtivSN)"
    lblCAtivSN.Move 6300, 900, 3600, 225
    cboCAtivSN.Move 6300, 1140, 5100
    lblAnexoSN.Visible = True: cboAnexoSN.Visible = True
    lblCAtivSN.Visible = True: cboCAtivSN.Visible = True
    cboAnexoSN.Clear
    cboAnexoSN.AddItem "Padrao da empresa"
    cboAnexoSN.AddItem "I - Comercio"
    cboAnexoSN.AddItem "II - Industria"
    cboAnexoSN.AddItem "III - Locacao e servicos"
    cboAnexoSN.AddItem "IV - Servicos"
    cboAnexoSN.AddItem "V - Servicos (fator r < 28%)"
    cboCAtivSN.Clear
    cboCAtivSN.AddItem "Padrao da empresa"
    For Each vAtiv In Array("01", "02", "03", "04", "90")
        cboCAtivSN.AddItem CStr(vAtiv) & " - " & SN_DescricaoCAtivSN(CStr(vAtiv))
    Next vAtiv
    cboAnexoSN.ListIndex = 0
    cboCAtivSN.ListIndex = 0
    mTemSNProd = False
    Set r = dbData.OpenRecordset("SELECT COL_LENGTH('Produtos', 'AnexoSN') AS a, COL_LENGTH('Produtos', 'cAtivSN') AS b")
    If Not r Is Nothing Then
        If Not r.EOF Then
            If Not IsNull(r("a")) And Not IsNull(r("b")) Then mTemSNProd = True
        End If
    End If
    cboAnexoSN.Enabled = mTemSNProd
    cboCAtivSN.Enabled = mTemSNProd
    Exit Sub
erro:
    mTemSNProd = False
    cboAnexoSN.Enabled = False
    cboCAtivSN.Enabled = False
End Sub

Private Sub LimpaSimplesProduto()
    If cboAnexoSN.ListCount > 0 Then cboAnexoSN.ListIndex = 0
    If cboCAtivSN.ListCount > 0 Then cboCAtivSN.ListIndex = 0
End Sub

Private Sub CarregaSimplesProduto(ByRef r As ADODB.Recordset)
    Dim sAnexo As String, sAtiv As String, i As Long
    LimpaSimplesProduto
    If Not mTemSNProd Then Exit Sub
    sAnexo = Trim$(ValidateNull(r("AnexoSN")))
    sAtiv = Trim$(ValidateNull(r("cAtivSN")))
    For i = 1 To cboAnexoSN.ListCount - 1
        If Split(cboAnexoSN.List(i), " ")(0) = sAnexo Then cboAnexoSN.ListIndex = i
    Next i
    For i = 1 To cboCAtivSN.ListCount - 1
        If Left$(cboCAtivSN.List(i), 2) = sAtiv Then cboCAtivSN.ListIndex = i
    Next i
End Sub

'Grava anexo e cAtivSN do produto (NULL = usa o padrao da empresa). Chamada depois do INSERT/UPDATE do produto.
Private Sub GravarSimplesProduto()
    Dim sAnexo As String, sAtiv As String
    If Not mTemSNProd Then Exit Sub
    sAnexo = "NULL": sAtiv = "NULL"
    If cboAnexoSN.ListIndex > 0 Then sAnexo = "'" & Split(cboAnexoSN.Text, " ")(0) & "'"
    If cboCAtivSN.ListIndex > 0 Then sAtiv = "'" & Left$(cboCAtivSN.Text, 2) & "'"
    dbData.Execute "UPDATE produtos SET AnexoSN = " & sAnexo & ", cAtivSN = " & sAtiv & " WHERE (codigo = " & txtCodigo.Text & ");"
End Sub

Private Sub PreencheIBSCBS()
    Dim rCST As ADODB.Recordset
    cboIBSCBSCST.Clear
    RsOpen rCST, "SELECT CST, DescricaoIBSCBS FROM TbIBSCBS ORDER BY CST"
    Do While Not rCST.EOF
        cboIBSCBSCST.AddItem rCST("CST") & " - " & rCST("DescricaoIBSCBS")
        rCST.MoveNext
    Loop
    If rCST.State <> 0 Then rCST.Close

    ' CST Imposto Seletivo
    cboISCST.AddItem "00 - Incidência na Origem (Indústria/Importador)"
    cboISCST.AddItem "01 - Saída Tributada (Comércio/Varejo)"
    cboISCST.AddItem "99 - Outras Operações"
    ' Tipo de calculo IS
    cboTipoIS.AddItem "1 - Ad Valorem (%)"
    cboTipoIS.AddItem "2 - Ad Rem (R$/unid)"
    cboTipoIS.AddItem "3 - Misto (% + R$/unid)"

    ' Imposto Seletivo - Classificação (tbISClassTrib vigentes hoje)
    Dim rIS As ADODB.Recordset
    cboISClasse.Clear
    RsOpen rIS, "SELECT cClassTrib_IS, Descricao FROM tbISClassTrib " _
        & "WHERE GETDATE() BETWEEN dIniVig AND ISNULL(dFimVig,'9999-12-31') " _
        & "ORDER BY cClassTrib_IS"
    Do While Not rIS.EOF
        cboISClasse.AddItem rIS("cClassTrib_IS") & " - " & rIS("Descricao")
        rIS.MoveNext
    Loop
    If rIS.State <> 0 Then rIS.Close
End Sub

Private Sub PreencherClasseTrib(ByVal sCST As String)
    Dim rCls As ADODB.Recordset
    cboIBSCBSClasse.Clear
    If Trim(sCST) = "" Then Exit Sub
    RsOpen rCls, "SELECT cClassTrib FROM TbIBSCBSClassTrib WHERE CST = '" & sCST & "' ORDER BY cClassTrib"
    Do While Not rCls.EOF
        cboIBSCBSClasse.AddItem rCls("cClassTrib")
        rCls.MoveNext
    Loop
    If rCls.State <> 0 Then rCls.Close
    If cboIBSCBSClasse.ListCount > 0 Then cboIBSCBSClasse.ListIndex = 0
End Sub

Private Sub cboIBSCBSClasse_Click()
    Dim sCST As String
    Dim sCls As String
    Dim rDesc As ADODB.Recordset
    If cboIBSCBSClasse.ListIndex < 0 Then lblIBSCBSClass.Caption = "": Exit Sub
    sCST = Left(cboIBSCBSCST.Text, 3)
    sCls = Trim(cboIBSCBSClasse.Text)
    RsOpen rDesc, "SELECT NomecClassTrib FROM TbIBSCBSClassTrib WHERE CST = '" & sCST & "' AND cClassTrib = '" & sCls & "'"
    If Not rDesc.EOF Then
        lblIBSCBSClass.Caption = rDesc("NomecClassTrib")
    Else
        lblIBSCBSClass.Caption = ""
    End If
    If rDesc.State <> 0 Then rDesc.Close
    AplicarModoIBSCBS
End Sub

Private Sub cboISCST_Click()
    Dim sCST As String
    If cboISCST.ListIndex < 0 Then Exit Sub
    sCST = Left(cboISCST.Text, 2)
    Select Case sCST
        Case "00"
            lblISCST.Caption = "Incidência na Origem (Indústria/Importador)"
            cboISClasse.Enabled = True
            cboISClasse.ListIndex = -1
            lblISCSTClass.Caption = ""
        Case "01"
            lblISCST.Caption = "Saída Tributada (Comércio/Varejo)"
            cboISClasse.Enabled = True
        Case "99"
            lblISCST.Caption = "Outras Operações"
            cboISClasse.Enabled = False
            cboISClasse.ListIndex = -1
            lblISCSTClass.Caption = ""
    End Select
End Sub

Private Sub cboISClasse_Click()
    If cboISClasse.ListIndex < 0 Then lblISCSTClass.Caption = "": Exit Sub
    Dim sCod As String
    Dim rTipo As ADODB.Recordset
    sCod = Left(cboISClasse.Text, 6)
    lblISCSTClass.Caption = Mid(cboISClasse.Text, 10)
    RsOpen rTipo, "SELECT tipo_calculo_is FROM tbISClassTrib WHERE cClassTrib_IS = '" & sCod & "'"
    If Not rTipo.EOF Then
        SelecionarNoCombo cboTipoIS, CStr(IIf(IsNull(rTipo("tipo_calculo_is")), 1, rTipo("tipo_calculo_is"))), True
    End If
    If rTipo.State <> 0 Then rTipo.Close
    AplicarModoIS
End Sub

Private Sub AplicarModoIS()
    AplicarModoIBSCBS
    Dim iTipo As Integer
    iTipo = Val(Left(cboTipoIS.Text & "0", 1))
    If iTipo = 2 Or iTipo = 3 Then
        txtISFatorConv.Enabled = True
        If Trim(txtISFatorConv.Text) = "" Then txtISFatorConv.Text = "1,0000"
    Else
        txtISFatorConv.Enabled = False
        txtISFatorConv.Text = ""
    End If
End Sub

Private Sub cboTipoIS_Click()
    AplicarModoIS
End Sub

Private Sub AplicarModoIBSCBS()
    Dim sCls   As String
    Dim sCat   As String
    Dim sISCls As String
    Dim bAdRem As Boolean
    Dim bMisto As Boolean

    sCls = Left(cboIBSCBSClasse.Text & "      ", 6)
    sCat = UCase(cboCategoria.Text)
    sISCls = Left(cboISClasse.Text & "      ", 6)

    bAdRem = False: bMisto = False

    ' Regra por cClassTrib IBS/CBS: iniciado em 600 = Ad Rem por UN
    If Left(sCls, 3) = "600" Or Left(sCls, 3) = "620" Then bAdRem = True

    ' Regra por cClassTrib IS
    Select Case Trim(sISCls)
        Case "900010", "900011": bAdRem = True
        Case "900040":           bMisto = True
    End Select

    ' Regra por categoria
    If sCat = "COMBUSTÍVEIS" Or sCat = "LUBRIFICANTES" Then bAdRem = True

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
Public Sub CriarNovoProduto()
HabilitarFrames
cmdNovo.Enabled = False
cmdSalvar.Enabled = True
cmdCancelar.Enabled = True
vTipoEdicao = "Novo" 'desativei para teste
cmdExcluir.Enabled = False

LimparObjetos_Produtos

If frmComp.Visible = True Then LimparGrid_Comp

AutoNumeracao

cboUnidMedida.Text = "UN"
cboUnidMedCX.Text = "CX"
txtQuant.Text = "0"
PreencherCategoriaPadrao
txtEANCaixa.Text = ""
txtFracao.Text = "1"
'txtCodBarra.SetFocus
End Sub

' Abre o form ja em modo edicao para o produto informado.
' Chama os subs de carregamento diretamente (sem depender do evento txtCodigo_Change).
Public Sub EditarProduto(lCodigo As Long)
   ' Define o codigo sem acionar txtCodigo_Change (vTipoEdicao ainda vazio)
   txtCodigo.Text = CStr(lCodigo)
   vTipoEdicao = "Edicao"
   SSTab1.Tab = 0
   SSTab2.Tab = 0
   HabilitarFrames
   cmdNovo.Enabled = False
   cmdSalvar.Enabled = True
   cmdCancelar.Enabled = True
   cmdExcluir.Enabled = False
   LimparObjetos_Produtos
   MostrarDados_Produto
   MostrarObjetosPrecos
   Mostrar_HistoricoQuant
   Mostrar_Precos
   MostrarGrid_Referencia
   frmPrecos.Enabled = False
   txtQuant.Enabled = False: lblQuantAtual.Enabled = False
   If frmComp.Visible = True Then Mostrar_Comp
End Sub

Private Sub FormatarGrid_Historico(rTabela As ADODB.Recordset)
   Dim i As Integer, j As Integer
   Dim x As Integer
   
   With Grid_Quant
      .Clear
      .Cols = 7
      .rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 500
      .ColWidth(2) = 1500
      .ColWidth(3) = 1500
      .ColWidth(4) = 7000
      .ColWidth(5) = 1500
      .ColWidth(6) = 1500
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "DATA"
      .TextMatrix(0, 3) = "No. FISCAL"
      .TextMatrix(0, 4) = "FORNECEDOR"
      .TextMatrix(0, 5) = "QUANT"
      .TextMatrix(0, 6) = "COMPRA"
      
      'colocar os cabeçalho em negrito
      For x = 0 To .Cols - 1
         .Col = x
         .Row = 0
         .CellFontBold = True
      Next
      
      'centralizar o titulo
      For j = 0 To .Cols - 1
         .Row = 0
         .Col = j
         .CellAlignment = flexAlignCenterCenter
      Next
      
      .Redraw = False
      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            'mudar a cor da coluna
            'For i = 1 To .Rows - 1
            '   .Row = i
            '   .Col = 6
            '   .CellBackColor = &HC0FFFF
            'Next
            
            'ALINHAMENTO
            '.ColAlignment(2) = 1
            
            .TextMatrix(.rows - 1, 1) = rTabela("var_codigo")
            .TextMatrix(.rows - 1, 2) = Format$(rTabela("data_entrada"), "dd/mm/yy")
            .TextMatrix(.rows - 1, 3) = rTabela("NumeroNota")
            .TextMatrix(.rows - 1, 4) = ValidateNull(rTabela("razao"))
            .TextMatrix(.rows - 1, 5) = ValidateNull(rTabela("quant"))
'            .TextMatrix(.Rows - 1, 6) = Format$(rTabela("custo"), ocMONEY)
            
            rTabela.MoveNext
            .rows = .rows + 1
         Loop
      End If
      
      .Redraw = True
      .rows = .rows - 1
   End With
End Sub
Private Sub CalcularPrecos()
Dim varValorCusto As Currency
If txtCusto.Text = "" Then Exit Sub
varValorCusto = txtCusto.Text

'CALCULAR PREÇO - VAREJO A VISTA
Dim varMargemVV As Currency
Dim varValorVV As Currency

If txtMargemVV.Text = "" Then Exit Sub
If txtMargemVV.Text = "0" Then Exit Sub

varMargemVV = Left$(txtMargemVV.Text, Len(txtMargemVV.Text) - 1)

varValorVV = (varValorCusto * varMargemVV) / 100
varValorVV = varValorCusto + varValorVV
txtValorVV.Text = Format(varValorVV, ocMONEY)

'CALCULAR PREÇO - VAREJO A PRAZO
Dim varMargemVP As Currency
Dim varValorVP As Currency

If txtMargemVP.Text = "" Then Exit Sub
If txtMargemVP.Text = "0" Then Exit Sub

varMargemVP = Left$(txtMargemVP.Text, Len(txtMargemVP.Text) - 1)

varValorVP = (varValorCusto * varMargemVP) / 100
varValorVP = varValorCusto + varValorVP
txtValorVP.Text = Format(varValorVP, ocMONEY)

'CALCULAR PREÇO - ATACADO A VISTA
Dim varMargemAV As Currency
Dim varValorAV As Currency

If txtMargemAV.Text = "" Then Exit Sub
If txtMargemAV.Text = "0" Then Exit Sub

varMargemAV = Left$(txtMargemAV.Text, Len(txtMargemAV.Text) - 1)

varValorAV = (varValorCusto * varMargemAV) / 100
varValorAV = varValorCusto + varValorAV
txtValorAV.Text = Format(varValorAV, ocMONEY)

'CALCULAR PREÇO - ATACADO A PRAZO
Dim varMargemAP As Currency
Dim varValorAP As Currency

If txtMargemAP.Text = "" Then Exit Sub
If txtMargemAP.Text = "0" Then Exit Sub

varMargemAP = Left$(txtMargemAP.Text, Len(txtMargemAP.Text) - 1)

varValorAP = (varValorCusto * varMargemAP) / 100
varValorAP = varValorCusto + varValorAP
txtValorAP.Text = Format(varValorAP, ocMONEY)
End Sub

Private Sub DesabilitarBotoes()
cmdNovo.Enabled = True
cmdSalvar.Enabled = False
cmdCancelar.Enabled = False
vTipoEdicao = "Novo" 'desativei para teste
cmdExcluir.Enabled = False
End Sub

Private Sub DesabilitarFrames()
frmDados.Enabled = False
frmPrecos.Enabled = False
frmFiscal.Enabled = False
Frame7.Enabled = False
frmComp.Enabled = False
End Sub

Private Sub MostrarObjetosPrecos()
Dim sSQL As String
Dim r As ADODB.Recordset

If txtCodigo.Text = "" Then Exit Sub

sSQL = "SELECT TOP 1 * FROM Produtos_Precos WHERE (COD_PRODUTO = " & txtCodigo.Text & ") order by CODIGO desc;"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    txtCusto.Text = Format$(r("CUSTO"), ocMONEY)
    txtValorVV.Text = Format$(r("VALOR_VV"), ocMONEY)
    txtValorVP.Text = Format$(r("VALOR_VP"), ocMONEY)
    txtValorAV.Text = Format$(r("VALOR_AV"), ocMONEY)
    txtValorAP.Text = Format$(r("VALOR_AP"), ocMONEY)
    If IsNull(r("VALOR_CX")) Then txtValorCX.Text = Format$(0, ocMONEY) Else txtValorCX.Text = Format$(r("VALOR_CX"), ocMONEY)
    txtMargemVV.Text = FormatNumber(r("MARGEM_VV"), 2) & "%"
    txtMargemVP.Text = FormatNumber(r("MARGEM_VP"), 2) & "%"
    txtMargemAV.Text = FormatNumber(r("MARGEM_AV"), 2) & "%"
    txtMargemAP.Text = FormatNumber(r("MARGEM_AP"), 2) & "%"
End If
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub Quant_Entrada()
Dim sSQL As String
Dim r As ADODB.Recordset

'ENTRADA DO PRODUTO
If cmdSalvar.Enabled = True Then
   Dim AutoNumeracao As Long
   
   'AUTONUMERAÇÃO
   sSQL = "SELECT ISNULL(MAX(codigo), 0) AS cod_itens FROM produtos_quant;"
   Set r = dbData.OpenRecordset(sSQL)
   
   If Not r.BOF Then AutoNumeracao = r("cod_itens") + 1
   If r.State <> 0 Then r.Close
   Set r = Nothing

   
   sSQL = "INSERT INTO produtos_quant (Codigo, COD_PRODUTO, Data, COD_ENTRADA, FORMA, QUANT, TIPO, HORA, COD_USUARIO) VALUES (" & _
      AutoNumeracao & ", " & txtCodigo.Text & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), 0, 'CADASTRO', " & Replace(CDbl(txtQuant.Text), ",", ".") & ", 'ADIÇÃO', '" & Format(Now, ocHORA) & "', " & vCodFunc & ");"
   dbData.Execute sSQL
End If
End Sub

Private Sub Preco_Entrada()
Dim sSQL As String
Dim r As ADODB.Recordset

'ENTRADA DO PRODUTO
If cmdSalvar.Enabled = True Then
   Dim AutoNumeracao As Long
   
   'AUTONUMERAÇÃO
   sSQL = "SELECT ISNULL(MAX(codigo), 0) AS cod_itens FROM produtos_precos;"
   Set r = dbData.OpenRecordset(sSQL)
   
   If Not r.BOF Then AutoNumeracao = r("cod_itens") + 1
   If r.State <> 0 Then r.Close
   Set r = Nothing

    Dim varMargemVV As Double
    Dim varMargemVP As Double
    Dim varMargemAV As Double
    Dim varMargemAP As Double
    
    varMargemVV = Left$(txtMargemVV.Text, Len(txtMargemVV.Text) - 1)
    varMargemVP = Left$(txtMargemVP.Text, Len(txtMargemVP.Text) - 1)
    varMargemAV = Left$(txtMargemAV.Text, Len(txtMargemAV.Text) - 1)
    varMargemAP = Left$(txtMargemAP.Text, Len(txtMargemAP.Text) - 1)
   
   sSQL = "INSERT INTO produtos_precos (Codigo, COD_PRODUTO, Data, COD_ENTRADA, FORMA, MARGEM_VV, VALOR_VV, MARGEM_VP, VALOR_VP, MARGEM_AV, VALOR_AV, MARGEM_AP, VALOR_AP, CUSTO, VALOR_CX) VALUES (" & _
      AutoNumeracao & ", " & txtCodigo.Text & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), " & txtCodigo.Text & ", 'CADASTRO', " & Replace(CDbl(varMargemVV), ",", ".") & ", " & Replace(CCur(txtValorVV.Text), ",", ".") & ", " & Replace(CDbl(varMargemVP), ",", ".") & ", " & Replace(CCur(txtValorVP.Text), ",", ".") & ", " & Replace(CDbl(varMargemAV), ",", ".") & ", " & Replace(CCur(txtValorAV.Text), ",", ".") & ", " & Replace(CDbl(varMargemAP), ",", ".") & ", " & Replace(CCur(txtValorAP.Text), ",", ".") & ", " & Replace(CCur(txtCusto.Text), ",", ".") & ", " & Replace(CCur(IIf(Trim$(txtValorCX.Text) = "", "0", txtValorCX.Text)), ",", ".") & "  );"
   dbData.Execute sSQL
End If
End Sub
Private Sub FormatarGrid_Comp(rTabela As ADODB.Recordset)
Dim i As Integer, j As Integer
Dim x As Integer

With Grid_Comp
   .Clear
   .Cols = 5
   .rows = 2
   
   .ColWidth(0) = 0
   .ColWidth(1) = 0
   .ColWidth(2) = 0
   .ColWidth(3) = 2300
   .ColWidth(4) = 900
   
   .TextMatrix(0, 1) = "COD"
   .TextMatrix(0, 2) = "COD_PRODUTO"
   .TextMatrix(0, 3) = "FAB/MODELO"
   .TextMatrix(0, 4) = "ANO"
   
   'colocar os cabeçalho em negrito
   For x = 0 To .Cols - 1
      .Col = x
      .Row = 0
      .CellFontBold = True
   Next
   
   'centralizar o titulo
   For j = 0 To .Cols - 1
      .Row = 0
      .Col = j
      .CellAlignment = flexAlignCenterCenter
   Next
   
   .Redraw = False
   
   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         
         .TextMatrix(.rows - 1, 1) = rTabela("CODIGO")
         .TextMatrix(.rows - 1, 2) = ValidateNull(rTabela("COD_PRODUTO"))
         .TextMatrix(.rows - 1, 3) = ValidateNull(rTabela("MODELO"))
         .TextMatrix(.rows - 1, 4) = ValidateNull(rTabela("ANO"))
        
         rTabela.MoveNext
         .rows = .rows + 1
      Loop
   End If
   
   .Redraw = True
   .rows = .rows - 1
End With
End Sub
Private Sub FormatarGrid_Quant(rTabela As ADODB.Recordset)
Dim x As Integer

With Grid_Quant
   .Clear
   .Cols = 10
   .rows = 2

   .ColWidth(0) = 0
   .ColWidth(1) = 0
   .ColWidth(2) = 1000
   .ColWidth(3) = 900
   .ColWidth(4) = 0
   .ColWidth(5) = 1200
   .ColWidth(6) = 750
   .ColWidth(7) = 1260
   .ColWidth(8) = 1260
   .ColWidth(9) = 1000

   .ColAlignment(2) = 3
   .ColAlignment(3) = 3
   .ColAlignment(6) = 3

   .TextMatrix(0, 1) = "COD"
   .TextMatrix(0, 2) = "DATA"
   .TextMatrix(0, 3) = "HORA"
   .TextMatrix(0, 4) = "COD_PRODUTO"
   .TextMatrix(0, 5) = "USUÁRIO"
   .TextMatrix(0, 6) = "DOC."
   .TextMatrix(0, 7) = "TIPO"
   .TextMatrix(0, 8) = "FORMA"
   .TextMatrix(0, 9) = "QUANT"

   'colocar os cabeçalho em negrito
   For x = 0 To .Cols - 1
      .Col = x
      .Row = 0
      .CellFontBold = True
   Next

   'centralizar o titulo
   For j = 0 To .Cols - 1
      .Row = 0
      .Col = j
      .CellAlignment = flexAlignCenterCenter
   Next

   .Redraw = False

   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         .TextMatrix(.rows - 1, 1) = ValidateNull(rTabela("Codigo"))
         .TextMatrix(.rows - 1, 2) = Format$(rTabela("Data"), "dd/mm/yy")
         If Trim(ValidateNull(rTabela("HORA"))) = "" Then
            .TextMatrix(.rows - 1, 3) = ""
         Else
            .TextMatrix(.rows - 1, 3) = Format$(rTabela("HORA"), ocHORA)
         End If
         .TextMatrix(.rows - 1, 4) = rTabela("COD_PRODUTO")
         .TextMatrix(.rows - 1, 5) = ValidateNull(rTabela("varNomeUsuario"))
         .TextMatrix(.rows - 1, 6) = ValidateNull(rTabela("NumeroNota"))
         .TextMatrix(.rows - 1, 7) = ValidateNull(rTabela("TIPO"))
         .TextMatrix(.rows - 1, 8) = rTabela("FORMA")
         .TextMatrix(.rows - 1, 9) = rTabela("QUANT")


         rTabela.MoveNext
         .rows = .rows + 1
      Loop
   End If


    'Deixar negrito quando vencido
    For i = 1 To .rows - 1
       For j = 0 To .Cols - 1
          .Col = j
          .Row = i

          If .TextMatrix(i, 7) = "REMOÇÃO" Then
             .CellForeColor = vbRed
             .CellFontBold = True
          End If
       Next
    Next


    'MUDAR COR DE FONTE DA COLUNA
     For i = 1 To .rows - 1
        .Row = i
        .Col = 8
        .CellBackColor = &HC0FFFF
        .CellFontBold = True
     Next

   .Redraw = True
   .rows = .rows - 1
End With
End Sub

Private Sub FormatarGrid_Precos(rTabela As ADODB.Recordset)
Dim i As Integer, j As Integer
Dim x As Integer

With GridPrecos
   .Clear
   .Cols = 13
   .rows = 2
   
   .ColWidth(0) = 0
   .ColWidth(1) = 600
   .ColWidth(2) = 1000
   .ColWidth(3) = 1200
   .ColWidth(4) = 1000
   .ColWidth(5) = 900
   .ColWidth(6) = 1150
   .ColWidth(7) = 900
   .ColWidth(8) = 1150
   .ColWidth(9) = 900
   .ColWidth(10) = 1150
   .ColWidth(11) = 900
   .ColWidth(12) = 1150

   .TextMatrix(0, 1) = "COD"
   .TextMatrix(0, 2) = "DATA"
   .TextMatrix(0, 3) = "FORMA"
   .TextMatrix(0, 4) = "CUSTO"
   .TextMatrix(0, 5) = "% VV"
   .TextMatrix(0, 6) = "VALOR VV"
   .TextMatrix(0, 7) = "% VP "
   .TextMatrix(0, 8) = "VALOR VP"
   .TextMatrix(0, 9) = "% AV"
   .TextMatrix(0, 10) = "VALOR AV"
   .TextMatrix(0, 11) = "% AP"
   .TextMatrix(0, 12) = "VALOR AP"
   
   'colocar os cabeçalho em negrito
   For x = 0 To .Cols - 1
      .Col = x
      .Row = 0
      .CellFontBold = True
   Next
   
   'centralizar o titulo
   For j = 0 To .Cols - 1
      .Row = 0
      .Col = j
      .CellAlignment = flexAlignCenterCenter
   Next
   
   .Redraw = False
   
   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         .TextMatrix(.rows - 1, 1) = rTabela("Codigo")
         .TextMatrix(.rows - 1, 2) = Format$(rTabela("Data"), "dd/mm/yy")
         .TextMatrix(.rows - 1, 3) = rTabela("FORMA")
         .TextMatrix(.rows - 1, 4) = Format$(rTabela("custo"), ocMONEY)
         .TextMatrix(.rows - 1, 5) = FormatNumber(rTabela("MARGEM_VV"), 2) & "%"
         .TextMatrix(.rows - 1, 6) = Format$(rTabela("VALOR_VV"), ocMONEY)
         .TextMatrix(.rows - 1, 7) = FormatNumber(rTabela("MARGEM_VP"), 2) & "%"
         .TextMatrix(.rows - 1, 8) = Format$(rTabela("VALOR_VP"), ocMONEY)
         .TextMatrix(.rows - 1, 9) = FormatNumber(rTabela("MARGEM_AV"), 2) & "%"
         .TextMatrix(.rows - 1, 10) = Format$(rTabela("VALOR_AV"), ocMONEY)
         .TextMatrix(.rows - 1, 11) = FormatNumber(rTabela("MARGEM_AP"), 2) & "%"
         .TextMatrix(.rows - 1, 12) = Format$(rTabela("VALOR_AP"), ocMONEY)
         
         rTabela.MoveNext
         .rows = .rows + 1
      Loop
   End If
   
        'MUDAR COR DE FONTE DA COLUNA
         For i = 1 To .rows - 1
            .Row = i
            .Col = 6
            .CellBackColor = &HC0FFFF
            .CellFontBold = True
         Next
         
        'COLUNA EM NEGRITO
         For i = 1 To .rows - 1
            .Row = i
            .Col = 5
            .CellFontBold = True
         Next
         
        'COLUNA EM NEGRITO
         For i = 1 To .rows - 1
            .Row = i
            .Col = 7
            .CellFontBold = True
         Next
         
        'COLUNA EM NEGRITO
         For i = 1 To .rows - 1
            .Row = i
            .Col = 9
            .CellFontBold = True
         Next
         
        'COLUNA EM NEGRITO
         For i = 1 To .rows - 1
            .Row = i
            .Col = 11
            .CellFontBold = True
         Next
   
   .Redraw = True
   .rows = .rows - 1
End With
End Sub



Private Sub FormatarGrid_Produtos(rTabela As ADODB.Recordset)
'Dim cCfg As ConfigItem
'Dim tipoEmpresa As Integer
            
'Set cCfg = sysConfig("TIPO_EMPRESA")
'tipoEmpresa = cCfg.Value
'Set cCfg = Nothing

Dim i As Integer, j As Integer
Dim x As Integer

 Dim VarTotalGrid As Currency
 VarTotalGrid = 0
 Dim VarTotalCustoGrid As Currency
 VarTotalCustoGrid = 0
   
'If tipoEmpresa = 4 Then
'   With Grid
'      .Clear
'      .Cols = 11
'      .Rows = 2
      
'      .ColWidth(0) = 0
'      .ColWidth(1) = 0
'      .ColWidth(2) = 1600 '1600
'      .ColWidth(3) = 4645 '4445
'      .ColWidth(4) = 850
'      .ColWidth(5) = 850
'      .ColWidth(6) = 1500
'      .ColWidth(7) = 850
'      .ColWidth(8) = 850
'      .ColWidth(9) = 850
'      .ColWidth(10) = 850
      
'      .TextMatrix(0, 1) = "COD"
'      .TextMatrix(0, 2) = "CÓD. BARRA"
'      .TextMatrix(0, 3) = "PRODUTO"
'      .TextMatrix(0, 4) = "TAM."
'      .TextMatrix(0, 5) = "REF."
'      .TextMatrix(0, 6) = "FABRICANTE"
'      .TextMatrix(0, 7) = "QUANT"
'      .TextMatrix(0, 8) = "MED."
'      .TextMatrix(0, 9) = "VENDA"
'      .TextMatrix(0, 10) = "TOTAL"
      
'      'colocar os cabeçalho em negrito
'      For x = 0 To .Cols - 1
'         .Col = x
'         .Row = 0
'         .CellFontBold = True
'      Next
      
'      'centralizar o titulo
'      For j = 0 To .Cols - 1
'         .Row = 0
'         .Col = j
'         .CellAlignment = flexAlignCenterCenter
'      Next
      
 '     .Redraw = False
      
'      If Not rTabela Is Nothing Then
'         Do While Not rTabela.EOF
'            'mudar a cor da coluna
'            'For i = 1 To .Rows - 1
'            '   .Row = i
'            '   .Col = 6
'            '   .CellBackColor = &HC0FFFF
'            'Next
            
'            'ALINHAMENTO
'            '.ColAlignment(2) = 1
'            VarTotalGrid = 0
'            .TextMatrix(.Rows - 1, 1) = ValidateNull(rTabela("var_codent"))
'            .TextMatrix(.Rows - 1, 2) = ValidateNull(rTabela("var_codbarra"))
'            .TextMatrix(.Rows - 1, 3) = ValidateNull(rTabela("var_desc"))
'            .TextMatrix(.Rows - 1, 4) = ValidateNull(rTabela("var_TAM"))
'            .TextMatrix(.Rows - 1, 5) = ValidateNull(rTabela("var_REF"))
'            .TextMatrix(.Rows - 1, 6) = ValidateNull(rTabela("var_fab"))
'            .TextMatrix(.Rows - 1, 7) = ValidateNull(rTabela("var_quant"))
'            .TextMatrix(.Rows - 1, 8) = ValidateNull(rTabela("var_med"))
'            .TextMatrix(.Rows - 1, 9) = Format$(ValidateNull(rTabela("venda")), ocMONEY)
'            VarTotalGrid = .TextMatrix(.Rows - 1, 9) * .TextMatrix(.Rows - 1, 7)
'            .TextMatrix(.Rows - 1, 10) = Format(VarTotalGrid, ocMONEY)
            
 '           rTabela.MoveNext
 '           .Rows = .Rows + 1
 '        Loop
  '    End If
  '
  '    .Redraw = True
  '    .Rows = .Rows - 1
  ' End With
   
  ' 'calcular quantidade
  ' Dim Col As Integer
  ' Dim Valor As Currency
   'Col = 7
  ' Valor = 0
   
 '  For i = 0 To Grid.Rows - 1
  '    If IsNumeric(Grid.TextMatrix(i, Col)) And Grid.TextMatrix(i, Col) <> "0" Then
 '        Valor = Valor + CCur(Grid.TextMatrix(i, Col))
 '     End If
 '  Next
   
'   lblProdutos.Caption = Format(Valor, ocMONEY)
   
'   lblValorTotal.Caption = Format(SomaGrid(Grid, 10), ocMONEY)
 '  lblProdutos.Caption = SomaGrid(Grid, 7)
'   lblTipos.Caption = Grid.Rows - 1  'contar o numeros de linhas no grid

'Else
   With Grid
      .Clear
      .Cols = 13
      .rows = 2
      
      .ColWidth(0) = 0
      .ColWidth(1) = 0
      .ColWidth(2) = 1300 '1600
      .ColWidth(3) = 4745 '4445
      .ColWidth(4) = 1350
      .ColWidth(5) = 450 'MED
      .ColWidth(6) = 550 'LOC
      .ColWidth(7) = 800
      .ColWidth(8) = 850
      .ColWidth(9) = 1000
      .ColWidth(10) = 850
      .ColWidth(11) = 1000
      .ColWidth(12) = 1000
      
      .TextMatrix(0, 1) = "COD"
      .TextMatrix(0, 2) = "CÓD. BARRA"
      .TextMatrix(0, 3) = "PRODUTO / REF"
      .ColAlignment(3) = flexAlignLeftCenter   'texto à esquerda (começando com número o grid alinharia à direita)
      .TextMatrix(0, 4) = "FABRICANTE"
      .ColAlignment(4) = flexAlignLeftCenter   'texto à esquerda (começando com número o grid alinharia à direita)
      .TextMatrix(0, 5) = "UN"
      .TextMatrix(0, 6) = "LOC"
      .TextMatrix(0, 7) = "QTDE"
      .TextMatrix(0, 8) = "CUSTO"
      .TextMatrix(0, 9) = "TOTAL"
      .TextMatrix(0, 10) = "VENDA"
      .TextMatrix(0, 11) = "TOTAL"
      .TextMatrix(0, 12) = "SITUAÇÃO"

      
      'colocar os cabeçalho em negrito
      For x = 0 To .Cols - 1
         .Col = x
         .Row = 0
         .CellFontBold = True
      Next
      
      'centralizar o titulo
      For j = 0 To .Cols - 1
         .Row = 0
         .Col = j
         .CellAlignment = flexAlignCenterCenter
      Next
      
      .Redraw = False
      

      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            'mudar a cor da coluna
            'For i = 1 To .Rows - 1
            '   .Row = i
            '   .Col = 1
            '   .CellBackColor = &HC0FFFF
            'Next
            
            
'sSQL = "SELECT TOP 1 Produtos_Precos.VALOR_VV as varVenda, produtos.codigo as varCodProd, produtos.ref AS var_Ref, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, produtos.*, Produtos_Precos.* " & _
'    "produtos.fabricante AS var_fab, produtos.NCM AS var_NCM, produtos.CFOP AS var_CFOP, produtos.unid_medida AS var_med, produtos.quant_estoque AS var_quant  " & _

            'ALINHAMENTO
            '.ColAlignment(2) = 1
             VarTotalGrid = 0
            .TextMatrix(.rows - 1, 1) = Format$(ValidateNull(rTabela("varCodProd")), "000000")
            .TextMatrix(.rows - 1, 2) = ValidateNull(rTabela("var_codbarra"))
            .TextMatrix(.rows - 1, 3) = ValidateNull(rTabela("var_desc")) & " / " & ValidateNull(rTabela("var_Ref"))
            .TextMatrix(.rows - 1, 4) = ValidateNull(rTabela("var_fab"))
            .TextMatrix(.rows - 1, 5) = ValidateNull(rTabela("var_med"))
            .TextMatrix(.rows - 1, 6) = ValidateNull(rTabela("var_LOCAL"))

            '.TextMatrix(.rows - 1, 7) = Format$(ValidateNull(rTabela("var_quant")), ocPESO)
            
            If rTabela("var_med") = "KG" Or rTabela("var_med") = "GR" Or rTabela("var_med") = "MG" Then
                .TextMatrix(.rows - 1, 7) = Format(rTabela("var_quant"), ocPESO)
            Else
                .TextMatrix(.rows - 1, 7) = Format(rTabela("var_quant"), "###,###,##0")
            End If
            
            .TextMatrix(.rows - 1, 8) = Format$(ValidateNull(rTabela("CUSTO")), ocMONEY)
            VarTotalCustoGrid = .TextMatrix(.rows - 1, 8) * .TextMatrix(.rows - 1, 7)
            .TextMatrix(.rows - 1, 9) = Format(VarTotalCustoGrid, ocMONEY)
            
            .TextMatrix(.rows - 1, 10) = Format$(ValidateNull(rTabela("Venda")), ocMONEY)
            VarTotalGrid = .TextMatrix(.rows - 1, 10) * .TextMatrix(.rows - 1, 7)
            .TextMatrix(.rows - 1, 11) = Format(VarTotalGrid, ocMONEY)
            .TextMatrix(.rows - 1, 12) = ValidateNull(rTabela("vAtivo"))
            .Row = .rows - 1
            .Col = 0
            .ColSel = .Cols - 1
            .FillStyle = 1
            If .TextMatrix(.rows - 1, 12) = "DESATIVO" Then
                .CellForeColor = RGB(139, 0, 0)
            Else
                .CellForeColor = vbBlack
            End If
            .FillStyle = 0
            
            rTabela.MoveNext
            .rows = .rows + 1
         Loop
      End If
      
      .Redraw = True
      .rows = .rows - 1
   End With
   
   lblValorTotalCusto.Caption = Format(SomaGrid(Grid, 9), ocMONEY)
   lblValorTotal.Caption = Format(SomaGrid(Grid, 11), ocMONEY)
   lblProdutos.Caption = Format(SomaGrid(Grid, 7), ocMONEY)
   lblTipos.Caption = Grid.rows - 1  'contar o numeros de linhas no grid
'End If
End Sub

Private Sub HabilitarFrames()
frmDados.Enabled = True
frmPrecos.Enabled = True
frmFiscal.Enabled = True
Frame7.Enabled = True
frmComp.Enabled = True
End Sub
Private Sub LimparGrid_Ref()
sSQL = "Select * FROM Produtos_Referencias WHERE 0 = 1;"

Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Referencia r
FormatarGrid_Referencia_Desc r

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub LimparGrid_Comp()
sSQL = "Select * FROM PRODUTOS_COMP WHERE 0 = 1;"

Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Comp r

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub
Private Sub LimparGrid_Produtos()
Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT TOP 1 Produtos_Precos.VALOR_VV as varVenda, produtos.*, Produtos_Precos.* " & _
  "FROM Produtos_Precos INNER JOIN produtos ON Produtos_Precos.cod_produto = produtos.codigo " & _
  "WHERE 0 = 1;"

Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Produtos r

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Public Function TiraAcentos(ByVal sTexto As String) As String
   Dim sAcentos(2, 9) As String
   Dim sCaracter As String
   Dim bAcentos As Boolean
   Dim i As Integer, j As Integer
   
   sAcentos(1, 1) = "Á"
   sAcentos(2, 1) = "A"
   sAcentos(1, 2) = "É"
   sAcentos(2, 2) = "E"
   sAcentos(1, 3) = "Í"
   sAcentos(2, 3) = "I"
   sAcentos(1, 4) = "Ó"
   sAcentos(2, 4) = "O"
   sAcentos(1, 5) = "Ú"
   sAcentos(2, 5) = "U"
   sAcentos(1, 6) = "Ê"
   sAcentos(2, 6) = "E"
   sAcentos(1, 7) = "Ô"
   sAcentos(2, 7) = "O"
   sAcentos(1, 8) = "Ã"
   sAcentos(2, 8) = "A"
   sAcentos(1, 9) = "Õ"
   sAcentos(2, 9) = "O"
   
   TiraAcentos = sTexto 'Coloca o texto original como retorno
   
   For i = 1 To Len(sTexto)
      sCaracter = Mid$(sTexto, i, 1) 'Testa cada caracter
      If Asc(sCaracter) >= 192 And Asc(sCaracter) <= 255 Then
         bAcentos = True 'Indica a presença de acentos
         Exit For
      End If
   Next
   
   If bAcentos = True Then
      'Comparamos cada caracter com os elementos da matriz
      For i = 1 To Len(sTexto)
         For j = 1 To 9
            sCaracter = Mid$(sTexto, i, 1)
            If Asc(sCaracter) >= 192 And Asc(sCaracter) <= 255 Then
               If sCaracter = sAcentos(1, j) Then
                  Mid$(sTexto, i, 1) = sAcentos(2, j)
                  TiraAcentos = sTexto
               End If
            End If
         Next
      Next
   End If
End Function

Private Sub MostrarDados_Produto()
    Dim i As Integer
    Dim sValorBusca As String

    sSQL = "SELECT * FROM produtos WHERE (codigo = " & txtCodigo.Text & ");"
    Set r = dbData.OpenRecordset(sSQL)

    ' --- Dados Básicos e Checkboxes ---
    txtCodBarra.Text = ValidateNull(r("cod_barra"))
    txtEAN.Text = ValidateNull(r("EAN"))
    txtEANCaixa.Text = ValidateNull(r("EANCaixa"))
    txtFracao.Text = ValidateNull(r("Fracionamento"))
    txtDescricao.Text = ValidateNull(r("descricao"))
    txtRef.Text = ValidateNull(r("ref"))
    txtTam.Text = ValidateNull(r("tamanho"))
    txtPrateleira.Text = ValidateNull(r("PRATELEIRA"))
    txtObs.Text = ValidateNull(r("INF_ADICIONA"))
    txtNCM.Text = ValidateNull(r("NCM"))
    BuscarDescricaoNCM
    txtCEST.Text = ValidateNull(r("CEST"))
    txtQuantMin.Text = ValidateNull(r("quant_min"))
    
    ' Datas e Estoque
    txtUltCompra.Text = Format$(r("ult_compra"), "dd/mm/yy")
    If vTipoEdicao = "Duplicar" Then
        txtQuant.Text = 0
        lblEstoqueHoje.Caption = 0
    Else
        txtQuant.Text = ValidateNull(r("quant_estoque"))
        lblEstoqueHoje.Caption = ValidateNull(r("quant_estoque"))
    End If

    ' Flags (Abs converte True/False para 1/0)
    chkFracionado.Value = Abs(CBool(ValidateNull(r("FRACIONADO"))))
    chkDestaque.Value = Abs(CBool(ValidateNull(r("destaque"))))
    chkPedirPeso.Value = Abs(CBool(ValidateNull(r("PEDIRPESO"))))
    chkUsoConsumo.Value = Abs(CBool(ValidateNull(r("USOCONSUMO"))))
    chkCombustivel.Value = Abs(CBool(ValidateNull(r("COMBUSTIVEL"))))
    chkMateriaPrima.Value = Abs(CBool(ValidateNull(r("MATERIAPRIMA"))))
    ckkImobilizado.Value = Abs(CBool(ValidateNull(r("IMOBILIZADO"))))
    
    frmFracionado.Visible = CBool(ValidateNull(r("FRACIONADO")))
    txtCodProdFracionado.Text = ValidateNull(r("CODPROD_FRACAO"))
    txtQuantFracionado.Text = ValidateNull(r("QUANT_FRACAO"))

    ' --- Impostos Atuais (Valores Numéricos) ---
    txtICMSAliquota.Text = FormatNumber(ValidateNull(r("ICMSAliq")), 2)
    txtPisAliquota.Text = FormatNumber(ValidateNull(r("PISAliq")), 2)
    txtCofinsAliquota.Text = FormatNumber(ValidateNull(r("COFINSAliq")), 2)
    txtIPIAliquota.Text = FormatNumber(ValidateNull(r("IPIAliq")), 2)
    txtRedBCAliquota.Text = FormatNumber(ValidateNull(r("pRedBc")), 2)
    txtMVA.Text = FormatNumber(ValidateNull(r("pMVAST")), 2)
    txtRedBCST.Text = FormatNumber(ValidateNull(r("pRedBCST")), 2)
    txtSTAliq.Text = FormatNumber(ValidateNull(r("pICMSST")), 2)
    
    txtPISCST.Text = ValidateNull(r("PISCST"))
    txtCOFINSCST.Text = ValidateNull(r("COFINSCST"))
    txtIPICST.Text = ValidateNull(r("IPICST"))

    ' --- COMBOS (Seleção por Início do Texto ou Valor Exato) ---
    
    ' CFOP e CST/CSOSN (Busca o valor exato)
    SelecionarNoCombo cboCFOP, ValidateNull(r("cfop"))
    SelecionarNoCombo cboCST, ValidateNull(r("icmscst"))
    
    ' Modalidades (Busca apenas o primeiro caractere: 0, 1, 2, 3...)
    SelecionarNoCombo cboModBC, ValidateNull(r("modBC")), True
    SelecionarNoCombo cboModBCST, ValidateNull(r("modBCST")), True
    
    ' Combos da Reforma (Busca os 2 primeiros caracteres do CST)
    SelecionarNoCombo cboIBSCBSCST, Left(ValidateNull(r("IBSCBSCST")) & "   ", 3), True
    SelecionarNoCombo cboIBSCBSClasse, ValidateNull(r("cClassTrib"))
    Dim sISCSTLoad As String
    sISCSTLoad = Trim(ValidateNull(r("ISCST")))
    If sISCSTLoad = "" Then sISCSTLoad = "99"
    SelecionarNoCombo cboISCST, sISCSTLoad, True
    SelecionarNoCombo cboISClasse, ValidateNull(r("cClassTrib_IS")), True
    CarregaSimplesProduto r
    If Not IsNull(r("tipo_calculo_is")) Then SelecionarNoCombo cboTipoIS, CStr(r("tipo_calculo_is")), True
    Dim dFatorIS As Double
    dFatorIS = CDbl(ValidateNull(r("fator_conversao_IS")))
    If dFatorIS = 0 Then
        txtISFatorConv.Text = "1,0000"
    Else
        txtISFatorConv.Text = Format(dFatorIS, "##,##0.0000")
    End If
    AplicarModoIS

    ' Combos de Texto Simples
    cboFabricante.Text = ValidateNull(r("fabricante"))
    ' Popula cboCategoria pela tabela Categorias e seleciona o valor salvo
    Dim rCat As ADODB.Recordset
    cboCategoria.Clear
    Set rCat = dbData.OpenRecordset("SELECT Categoria FROM Categorias WHERE Tipo_Empresa = " & tipoEmpresa & " ORDER BY Categoria")
    Do While Not rCat.EOF
        cboCategoria.AddItem ValidateNull(rCat("Categoria"))
        rCat.MoveNext
    Loop
    If rCat.State <> 0 Then rCat.Close
    SelecionarNoCombo cboCategoria, ValidateNull(r("categoria"))
    SelecionarNoCombo cboUnidMedida, ValidateNull(r("unid_medida"))
    SelecionarNoCombo cboUnidMedCX, ValidateNull(r("UnidMedCX"))
    cboTAGs.Text = ValidateNull(r("TAGS"))

    ' Os cliques nos combos (cboCST, categoria) refazem PIS/COFINS e ICMS com os padroes; restaura o que esta gravado no produto
    txtPISCST.Text = ValidateNull(r("PISCST"))
    txtCOFINSCST.Text = ValidateNull(r("COFINSCST"))
    txtPisAliquota.Text = FormatNumber(ValidateNull(r("PISAliq")), 2)
    txtCofinsAliquota.Text = FormatNumber(ValidateNull(r("COFINSAliq")), 2)
    txtICMSAliquota.Text = FormatNumber(ValidateNull(r("ICMSAliq")), 2)
    txtRedBCAliquota.Text = FormatNumber(ValidateNull(r("pRedBc")), 2)
    txtMVA.Text = FormatNumber(ValidateNull(r("pMVAST")), 2)
    txtRedBCST.Text = FormatNumber(ValidateNull(r("pRedBCST")), 2)
    txtSTAliq.Text = FormatNumber(ValidateNull(r("pICMSST")), 2)
    sCategoriaRef = UCase(cboCategoria.Text)

End Sub

' Função Auxiliar para não repetir código de busca nos Combos
Private Sub SelecionarNoCombo(Combo As ComboBox, Valor As String, Optional PorInicio As Boolean = False)
    Dim i As Integer
    Combo.ListIndex = -1
    If Valor = "" Then Exit Sub
    
    For i = 0 To Combo.ListCount - 1
        If PorInicio Then
            If Left(Combo.List(i), Len(Valor)) = Valor Then
                Combo.ListIndex = i
                Exit Sub
            End If
        Else
            If Combo.List(i) = Valor Then
                Combo.ListIndex = i
                Exit Sub
            End If
        End If
    Next i
End Sub
Private Sub AutoNumeracao()
sSQL = "SELECT ISNULL(MAX(codigo), 0) AS cod_produto FROM produtos;"
Set r = dbData.OpenRecordset(sSQL)

If Not r.BOF Then txtCodigo.Text = r("cod_produto") + 1
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub LimparObjetos_Produtos()
If vTipoEdicao = "Novo" Or vTipoEdicao = "Cancela" Or vTipoEdicao = "Duplicar" Then txtCodigo.Text = ""
txtCodBarra.Text = ""
txtEAN.Text = ""
txtEANCaixa.Text = ""
txtFracao.Text = ""
txtDescricao.Text = ""
cboFabricante.Text = ""
cboTAGs.Text = ""
'cboCategoria.Text = ""
cboCategoria.ListIndex = -1
'cboUnidMedida.Text = ""
txtPrateleira.Text = ""
txtQuant.Text = ""
txtQuantMin.Text = ""
txtUltCompra.Text = ""
txtObs.Text = ""
txtRef.Text = ""
txtTam.Text = ""
chkDestaque.Value = Unchecked
chkUsoConsumo.Value = Unchecked
chkCombustivel.Value = Unchecked
chkMateriaPrima.Value = Unchecked
ckkImobilizado.Value = Unchecked
txtICMSAliquota.Text = FormatNumber(0, 2)
txtPisAliquota.Text = FormatNumber(0, 2)
txtCofinsAliquota.Text = FormatNumber(0, 2)
txtIPIAliquota.Text = FormatNumber(0, 2)
txtRedBCAliquota.Text = FormatNumber(0, 2)
txtPISCST.Text = "49"
txtCOFINSCST.Text = "49"
txtIPICST.Text = "99"
txtNCM.Text = ""
cboModBC.ListIndex = -1
cboModBCST.ListIndex = -1
txtMVA.Text = FormatNumber(0, 2)
txtRedBCST.Text = FormatNumber(0, 2)
txtSTAliq.Text = FormatNumber(0, 2)
cboIBSCBSCST.ListIndex = 0
SelecionarNoCombo cboISCST, "99", True
cboISClasse.ListIndex = -1
cboTipoIS.ListIndex = -1
txtISFatorConv.Text = "1,0000"
LimpaSimplesProduto
txtISFatorConv.Enabled = False
'cboCFOP.Text = ""
'cboCST.Text = ""
txtCEST.Text = "0"
txtMargemVV.Text = Format(0, ocMONEY)
txtMargemVP.Text = Format(0, ocMONEY)
txtMargemAV.Text = Format(0, ocMONEY)
txtMargemAP.Text = Format(0, ocMONEY)
txtValorVV.Text = Format(0, ocMONEY)
txtValorVP.Text = Format(0, ocMONEY)
txtValorAV.Text = Format(0, ocMONEY)
txtValorAP.Text = Format(0, ocMONEY)
txtValorCX.Text = Format(0, ocMONEY)
txtCusto.Text = Format(0, ocMONEY)
chkFracionado.Value = Unchecked
txtCodProdFracionado.Text = ""
cboProdutoFracionado.Text = ""
txtQuantFracionado.Text = ""
lblNCMDescricao.Caption = "0"
frmFracionado.Visible = False
If frmComp.Visible = True Then LimparGrid_Comp
End Sub

Private Sub cboAnoCons_GotFocus()
Dim iAno As Integer, FirstYear As Integer, LastYear As Integer
Dim i As Integer

cboAnoCons.Clear

iAno = Year(Date)
FirstYear = iAno - 2
LastYear = iAno + 2

For i = LastYear To FirstYear Step -1
   cboAnoCons.AddItem i
Next
End Sub


Private Sub cboAnoPreco_GotFocus()
Dim iAno As Integer, FirstYear As Integer, LastYear As Integer
Dim i As Integer

cboAnoPreco.Clear

iAno = Year(Date)
FirstYear = iAno - 2
LastYear = iAno + 2

For i = LastYear To FirstYear Step -1
   cboAnoPreco.AddItem i
Next
End Sub


Private Sub cmdAddCategoria_Click()
#If TEM_CATEGORIAS_CADASTRO Then
    Categorias_Cadastro.Show 1
#Else
    MsgBox "Cadastro de categorias disponível apenas no módulo OnlineCommerce.", vbInformation, "Aviso do Sistema"
#End If
End Sub

Private Sub cboCategoria_GotFocus()
Dim sSQL As String
Dim r As ADODB.Recordset
Dim sSelAtual As String
sSelAtual = cboCategoria.Text
cboCategoria.Clear
sSQL = "SELECT Categoria FROM Categorias WHERE Tipo_Empresa = " & tipoEmpresa & " ORDER BY Categoria"
Set r = dbData.OpenRecordset(sSQL)
Do While Not r.EOF
   cboCategoria.AddItem ValidateNull(r("Categoria"))
   r.MoveNext
Loop
If r.State <> 0 Then r.Close
If sSelAtual <> "" Then SelecionarNoCombo cboCategoria, sSelAtual
End Sub

Private Sub PreencherCategoriaPadrao()
' Produto novo: popula o combo e ja seleciona a categoria marcada como padrao (se houver).
' Sem categoria padrao cadastrada -> combo fica vazio esperando a escolha.
Dim rc As ADODB.Recordset
Dim rP As ADODB.Recordset
Dim sPad As String
cboCategoria.Clear
Set rc = dbData.OpenRecordset("SELECT Categoria FROM Categorias WHERE Tipo_Empresa = " & tipoEmpresa & " ORDER BY Categoria")
Do While Not rc.EOF
   cboCategoria.AddItem ValidateNull(rc("Categoria"))
   rc.MoveNext
Loop
If rc.State <> 0 Then rc.Close
On Error Resume Next   ' base ainda sem a coluna Padrao (script 111 nao rodado) -> segue sem padrao
Set rP = dbData.OpenRecordset("SELECT TOP 1 Categoria FROM Categorias WHERE Tipo_Empresa = " & tipoEmpresa & " AND Padrao = 1")
If Err.Number = 0 Then
   If Not rP.EOF Then sPad = ValidateNull(rP("Categoria"))
   If rP.State <> 0 Then rP.Close
End If
On Error GoTo 0
If sPad <> "" Then SelecionarNoCombo cboCategoria, sPad
End Sub

Private Sub cboCategoria_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub cboCategoria_LostFocus()
'cboCategoria.Text = TirarEspaco(cboCategoria.Text)
' --- 3. REFINAMENTO PELA CATEGORIA ---
' Chama a sub centralizada para preencher alíquotas de IBS/CBS e Imposto Seletivo
'so refaz PIS/COFINS/reforma se a categoria mudou (evita sobrescrever o que esta gravado no produto)
If UCase(cboCategoria.Text) <> sCategoriaRef Then AtualizarReforma
End Sub




Private Sub cboCFOP_Click()
    Dim sCfop As String
    sCfop = cboCFOP.Text

    ' 1. Limpa o combo para remover opções do CFOP anterior
    cboCST.Clear

    If var_CRT = 1 Then
        ' --- LÓGICA SIMPLES NACIONAL (CSOSN) ---
    Select Case sCfop
        Case "5102", "5202" ' Venda ou Devolução de mercadoria normal
            cboCST.AddItem "102" ' Tributada sem permissão de crédito (Padrão)
            cboCST.AddItem "101" ' Com permissão de crédito
            cboCST.AddItem "900" ' Outros (USAR PARA DEVOLUÇÕES COM DESTAQUE)
            cboCST.ListIndex = 0 ' Define o 102 como padrão

        Case "5405" ' Venda de mercadoria com ST já retido
            cboCST.AddItem "500" ' ICMS cobrado anteriormente por ST
            cboCST.AddItem "900" ' Outros
            cboCST.ListIndex = 0

        Case "5403" ' Venda com ST (Indústria ou Substituto)
            cboCST.AddItem "201"
            cboCST.AddItem "202"
            cboCST.AddItem "900"
            cboCST.ListIndex = 0

        Case Else
            cboCST.AddItem "400" ' Não tributada
            cboCST.AddItem "900" ' Outros
            cboCST.ListIndex = 0
    End Select
    
ElseIf var_CRT = 3 Then
    ' --- LÓGICA LUCRO PRESUMIDO (FILTRADO POR CFOP) ---
    Select Case sCfop
        Case "5102" ' REVENDA DE MERCADORIA (O mais comum)
            cboCST.Clear
            cboCST.AddItem "000" ' Tributada integralmente (Padrão)
            cboCST.AddItem "020" ' Com redução de BC
            cboCST.AddItem "040" ' Isenta
            cboCST.AddItem "041" ' Não tributada
            cboCST.AddItem "070" ' Com redução de BC e cobrança de ST
            cboCST.AddItem "090" ' Outras
            cboCST.ListIndex = 0 ' Já sugere o 000

        Case "5101" ' FABRICAÇÃO PRÓPRIA (Indústria)
            cboCST.Clear
            cboCST.AddItem "000"
            cboCST.AddItem "010" ' Tributada com cobrança de ST
            cboCST.AddItem "051" ' Diferimento
            cboCST.AddItem "090"
            cboCST.ListIndex = 0

        Case "5401", "5403" ' VENDAS COM ST (Indústria/Importação)
            cboCST.Clear
            cboCST.AddItem "010" ' Tributada e com cobrança de ST
            cboCST.AddItem "030" ' Isenta/Não trib. com cobrança de ST
            cboCST.AddItem "070" ' Com redução de BC e cobrança de ST
            cboCST.AddItem "090"
            cboCST.ListIndex = 0

        Case "5405" ' REVENDA COM ST (Substituído)
            cboCST.Clear
            cboCST.AddItem "060" ' Padrão absoluto para 5405
            cboCST.AddItem "090"
            cboCST.ListIndex = 0

        Case "5949" ' OUTRAS SAÍDAS
            cboCST.Clear
            cboCST.AddItem "041": cboCST.AddItem "050": cboCST.AddItem "090"
            cboCST.ListIndex = 2 ' Sugere o 090
    End Select
End If
    ' 2. Seleciona automaticamente o primeiro item da lista filtrada
    'If cboCST.ListCount > 0 Then cboCST.ListIndex = 0
End Sub


Private Sub cboConsProduto_Change()
If cboCriterios.Text = "CÓD. BARRA" And Len(cboConsProduto) = 13 Then
  cmdExibir_Click
End If
End Sub

Private Sub cboConsProduto_GotFocus()
   Dim sSQL As String
   Dim r As ADODB.Recordset

   If cboCriterios.Text = "CÓD. BARRA" Then
      cboConsProduto.Clear
   
   ElseIf cboCriterios.Text = "DESCRIÇÃO" Then
      cboConsProduto.Clear
      
      If optCompleto.Value = True Then
        sSQL = "SELECT DISTINCT descricao FROM produtos ORDER BY descricao;"
        Set r = dbData.OpenRecordset(sSQL)
        
        Do While Not r.EOF
           cboConsProduto.AddItem ValidateNull(r("descricao"))
           r.MoveNext
        Loop
      End If
      
   ElseIf cboCriterios.Text = "CATEGORIA" Then
      cboConsProduto.Clear
      
      sSQL = "SELECT DISTINCT categoria FROM produtos ORDER BY categoria;"
      Set r = dbData.OpenRecordset(sSQL)
      
      Do While Not r.EOF
         cboConsProduto.AddItem ValidateNull(r("categoria"))
         r.MoveNext
      Loop
      
   ElseIf cboCriterios.Text = "REFERÊNCIA" Then
      cboConsProduto.Clear
      
      If vMultiplasRef = "SIM" Then
        sSQL = "SELECT DISTINCT referencia FROM produtos_referencias ORDER BY referencia;"
        Set r = dbData.OpenRecordset(sSQL)
        
        Do While Not r.EOF
           cboConsProduto.AddItem ValidateNull(r("referencia"))
           r.MoveNext
        Loop
      Else
        sSQL = "SELECT DISTINCT ref FROM produtos ORDER BY ref;"
        Set r = dbData.OpenRecordset(sSQL)
        
        Do While Not r.EOF
           cboConsProduto.AddItem ValidateNull(r("ref"))
           r.MoveNext
        Loop
      End If
      
   ElseIf cboCriterios.Text = "FABRICANTE" Then
      cboConsProduto.Clear
      
      sSQL = "SELECT DISTINCT fabricante FROM produtos ORDER BY fabricante;"
      Set r = dbData.OpenRecordset(sSQL)
      
      Do While Not r.EOF
         cboConsProduto.AddItem ValidateNull(r("fabricante"))
         r.MoveNext
      Loop
   End If
   
   
    SelectControl cboConsProduto
    moCombo.AttachTo cboConsProduto
End Sub

Private Sub cboConsProduto_KeyPress(KeyAscii As Integer)
If cboCriterios.Text = "CÓD. BARRA" Or cboCriterios.Text = "NCM" Then
    If KeyAscii <> 8 And (KeyAscii < 48 Or KeyAscii > 57) Then
        KeyAscii = 0
    End If
Else
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End If
End Sub

Private Sub cboConsProduto_LostFocus()
If cboCriterios.Text = "CÓD. BARRA" Then
    cboConsProduto.Text = Replace(Replace(Trim(cboConsProduto.Text), Chr(160), ""), " ", "")
    If Len(cboConsProduto) < 13 And cboConsProduto.Text <> "" Then
        If Len(cboConsProduto) < 6 Then
            cboConsProduto.Text = Format(cboConsProduto.Text, "00000")
        Else
            cboConsProduto.Text = cboConsProduto.Text
        End If
    End If
ElseIf cboCriterios.Text = "NCM" Then
    Dim sLFncm As String, iLFncm As Integer
    sLFncm = ""
    For iLFncm = 1 To Len(cboConsProduto.Text)
        If Mid(cboConsProduto.Text, iLFncm, 1) >= "0" And Mid(cboConsProduto.Text, iLFncm, 1) <= "9" Then
            sLFncm = sLFncm & Mid(cboConsProduto.Text, iLFncm, 1)
        End If
    Next iLFncm
    cboConsProduto.Text = sLFncm
End If
End Sub

Private Sub cboCriterios_Click()
cboCriterios_LostFocus
End Sub

Private Sub cboCriterios_GotFocus()
Dim var_Texto As String
var_Texto = cboCriterios.Text

cboCriterios.Clear
cboCriterios.AddItem "TODOS"
cboCriterios.AddItem "DESCRIÇÃO"
cboCriterios.AddItem "CÓD. BARRA"
cboCriterios.AddItem "CATEGORIA"
cboCriterios.AddItem "REFERÊNCIA"
cboCriterios.AddItem "FABRICANTE"
cboCriterios.AddItem "NCM"
moCombo.AttachTo cboCriterios
   
cboCriterios.Text = var_Texto
cboCriterios.SelStart = 0
cboCriterios.SelLength = Len(cboCriterios)
End Sub


Private Sub cboCriterios_LostFocus()
If cboCriterios.Text = "CÓD. BARRA" Then
   cboConsProduto.Visible = True
   lblNomeCombo.Visible = True
   lblNomeCombo.Caption = "Cód. de Barra"
   optTodosPreco.Value = True
   optMostrarTodos.Value = True
    optCompleto.Visible = False
    optPorIniciais.Visible = False
    optPorPalavra.Visible = False
    optPalavrasDuplas.Visible = False
   cboConsProduto.SetFocus
ElseIf cboCriterios.Text = "TODOS" Then
    cboConsProduto.Visible = False
    cboConsProduto.Visible = False
    lblNomeCombo.Visible = False
    optMostrarQuant.Value = True
    optCompleto.Visible = False
    optPorIniciais.Visible = False
    optPorPalavra.Visible = False
    optPalavrasDuplas.Visible = False
ElseIf cboCriterios.Text = "CATEGORIA" Then
   cboConsProduto.Visible = True
   lblNomeCombo.Visible = True
   lblNomeCombo.Caption = "Categoria"
    optTodosPreco.Value = True
    optMostrarTodos.Value = True
    optCompleto.Visible = False
    optPorIniciais.Visible = False
    optPorPalavra.Visible = False
    optPalavrasDuplas.Visible = False
   cboConsProduto.SetFocus
ElseIf cboCriterios.Text = "REFERÊNCIA" Then
    cboConsProduto.Visible = True
    lblNomeCombo.Visible = True
    lblNomeCombo.Caption = "Referência"
    optTodosPreco.Value = True
    optMostrarTodos.Value = True
    optCompleto.Visible = False
    optPorIniciais.Visible = False
    optPorPalavra.Visible = False
    optPalavrasDuplas.Visible = False
    cboConsProduto.SetFocus
ElseIf cboCriterios.Text = "DESCRIÇÃO" Then
   cboConsProduto.Visible = True
   lblNomeCombo.Visible = True
   lblNomeCombo.Caption = "Produto"
    optMostrarTodos.Value = True
    optTodosPreco.Value = True
    optCompleto.Visible = True
    optPorIniciais.Visible = True
    optPorPalavra.Visible = True
    optPalavrasDuplas.Visible = True
    optPorPalavra.Value = True
   cboConsProduto.SetFocus
ElseIf cboCriterios.Text = "FABRICANTE" Then
    cboConsProduto.Visible = True
    lblNomeCombo.Visible = True
    lblNomeCombo.Caption = "Fabricante"
    optTodosPreco.Value = True
    optMostrarTodos.Value = True
    optCompleto.Visible = False
    optPorIniciais.Visible = False
    optPorPalavra.Visible = False
    optPalavrasDuplas.Visible = False
    cboConsProduto.SetFocus
ElseIf cboCriterios.Text = "NCM" Then
    cboConsProduto.Visible = True
    lblNomeCombo.Visible = True
    lblNomeCombo.Caption = "NCM"
    optTodosPreco.Value = True
    optMostrarTodos.Value = True
    optCompleto.Visible = False
    optPorIniciais.Visible = False
    optPorPalavra.Visible = False
    optPalavrasDuplas.Visible = False
    cboConsProduto.SetFocus
End If
If cboCriterios.Text = "TODOS" Then
    optHabilitado.Value = True
Else
    optSitTodos.Value = True
End If
End Sub



Private Sub cboCST_Validate(Cancel As Boolean)
'cboCST_Click
End Sub


Private Sub cboFab_GotFocus()
cboFab.Clear

If vTipoOS = "Automóveis" Then
    sSQL = "SELECT DISTINCT FABRICANTE FROM OS_Fabricantes_Carro ORDER BY FABRICANTE"
ElseIf vTipoOS = "Motocicletas" Then
    sSQL = "SELECT DISTINCT FABRICANTE FROM OS_Fabricante_Moto ORDER BY FABRICANTE"
End If
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboFab.AddItem ValidateNull(r("FABRICANTE"))
   r.MoveNext
Loop

moCombo.AttachTo cboFab
End Sub


Private Sub cboFabricante_GotFocus()
Dim vTextoAntes As String

vTextoAntes = cboFabricante.Text
'Limpa a lista
cboFabricante.Clear

sSQL = "SELECT DISTINCT fabricante FROM produtos ORDER BY fabricante;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboFabricante.AddItem ValidateNull(r("fabricante"))
   r.MoveNext
Loop

cboFabricante.Text = vTextoAntes

moCombo.AttachTo cboFabricante
End Sub

Private Function ValidarEANCaixa() As Boolean
    'Venda por caixa fechada no PDV: o EAN da caixa localiza o produto da unidade e vende "Fracionamento" unidades.
    'Por isso precisa de Fracionamento > 1 e nao pode repetir o EAN (cod_barra ou EANCaixa) de outro produto.
    Dim s As String, sCB As String, sQ As String, sOutro As String
    Dim bSemValor As Boolean
    Dim r As ADODB.Recordset
    ValidarEANCaixa = True
    s = Replace(Trim$(txtEANCaixa.Text), "'", "")
    sCB = Replace(Trim$(txtCodBarra.Text), "'", "")
    If UCase$(s) = "SEM GTIN" Or UCase$(s) = "SEMGTIN" Then s = ""
    If vTipoEdicao = "Edicao" And txtCodigo.Text <> "" Then sOutro = " AND codigo <> " & Val(txtCodigo.Text)

    If s <> "" Then
        If Val(Replace(txtFracao.Text, ",", ".")) <= 1 Then
            ShowMsg "Com EAN da caixa informado, o Fracionamento (unidades por caixa) precisa ser maior que 1.", vbInformation
            txtFracao.SetFocus
            ValidarEANCaixa = False
            Exit Function
        End If
        If s = sCB Then
            ShowMsg "O EAN da caixa não pode ser igual ao código de barras da unidade.", vbInformation
            txtEANCaixa.SetFocus
            ValidarEANCaixa = False
            Exit Function
        End If
        sQ = "SELECT TOP 1 codigo, descricao FROM produtos WHERE (cod_barra = '" & s & "' OR EANCaixa = '" & s & "')" & sOutro
        Set r = dbData.OpenRecordset(sQ)
        If Not r.EOF Then
            ShowMsg "O EAN da caixa " & s & " já está cadastrado no produto " & r("codigo") & " - " & r("descricao") & ".", vbInformation
            If r.State <> 0 Then r.Close
            Set r = Nothing
            txtEANCaixa.SetFocus
            ValidarEANCaixa = False
            Exit Function
        End If
        If r.State <> 0 Then r.Close
    End If

    'EAN da caixa informado: o valor da caixa (Produtos_Precos.VALOR_CX) e obrigatorio
    If s <> "" Then
        If Val(Replace(Replace(txtValorCX.Text, ".", ""), ",", ".")) <= 0 Then
            bSemValor = True
            If vTipoEdicao = "Edicao" And txtCodigo.Text <> "" Then
                'produto antigo que ja tinha esse EAN e ainda nao tem valor: nao trava o resto da edicao
                Set r = dbData.OpenRecordset("SELECT ISNULL(EANCaixa, '') AS e FROM produtos WHERE (codigo = " & Val(txtCodigo.Text) & ")")
                If Not r.EOF Then
                    If r("e") = s Then bSemValor = False
                End If
                If r.State <> 0 Then r.Close
            End If
            If bSemValor And vTipoEdicao = "Edicao" Then
                'produto ja cadastrado: o valor da caixa so pode ser informado no Ajuste de Preco (frmPrecos fica desabilitado aqui),
                'e o Ajuste de Preco exige o EAN ja gravado. Por isso NAO trava: avisa e deixa salvar; o Ajuste de Preco passa a exigir o valor.
                ShowMsg "EAN da caixa informado, mas o valor da caixa ainda está zerado." & vbCrLf & "Informe-o em Ajuste de Preço depois de salvar. Enquanto isso o PDV usa o valor de atacado na venda da caixa.", vbInformation
                bSemValor = False
            End If
            If bSemValor Then
                ShowMsg "Com EAN da caixa informado, o valor da caixa e obrigatorio.", vbInformation
                On Error Resume Next
                txtValorCX.SetFocus
                On Error GoTo 0
                Set r = Nothing
                ValidarEANCaixa = False
                Exit Function
            End If
        End If
    End If

    'o codigo de barras da unidade tambem nao pode ser o EAN de caixa de outro produto
    If sCB <> "" Then
        sQ = "SELECT TOP 1 codigo, descricao FROM produtos WHERE (EANCaixa = '" & sCB & "')" & sOutro
        Set r = dbData.OpenRecordset(sQ)
        If Not r.EOF Then
            ShowMsg "O código de barras " & sCB & " já é o EAN da caixa do produto " & r("codigo") & " - " & r("descricao") & ".", vbInformation
            If r.State <> 0 Then r.Close
            Set r = Nothing
            txtCodBarra.SetFocus
            ValidarEANCaixa = False
            Exit Function
        End If
        If r.State <> 0 Then r.Close
    End If
    Set r = Nothing
End Function

Private Sub txtEANCaixa_LostFocus()
    Dim s As String
    s = Replace(txtEANCaixa.Text, " ", "")
    'EAN da caixa e opcional: vazio fica vazio (a entrada por XML espera vazio quando nao ha EAN valido)
    If s = "" Then
        txtEANCaixa.Text = ""
        Exit Sub
    End If
    If UCase(s) = "SEMGTIN" Then
        txtEANCaixa.Text = ""
        Exit Sub
    End If
    txtEANCaixa.Text = s
    If Len(s) = 8 Or Len(s) = 13 Then
        Dim i As Integer, soma As Long, w As Integer
        soma = 0
        For i = 1 To Len(s) - 1
            If Len(s) = 13 Then
                If i Mod 2 = 1 Then w = 1 Else w = 3
            Else
                If i Mod 2 = 1 Then w = 3 Else w = 1
            End If
            soma = soma + Val(Mid(s, i, 1)) * w
        Next i
        If (10 - (soma Mod 10)) Mod 10 <> Val(Right(s, 1)) Then
            ShowMsg "EAN inválido: dígito verificador incorreto.", vbExclamation
            txtEANCaixa.SetFocus
        End If
    End If
End Sub

Private Sub txtISFatorConv_LostFocus()
    Dim sFator As String
    sFator = Trim(txtISFatorConv.Text)
    If sFator = "" Then
        txtISFatorConv.Text = "1,0000"
    Else
        txtISFatorConv.Text = Format(Val(Replace(Replace(sFator, ".", ""), ",", ".")), "##,##0.0000")
    End If
End Sub

Private Sub cboTAGs_Change()
    Dim iPos As Integer
    iPos = cboTAGs.SelStart
    cboTAGs.Text = UCase(cboTAGs.Text)
    cboTAGs.SelStart = iPos
End Sub


Private Sub cboTAGs_GotFocus()
Dim vTextoAntes As String
Dim rTags As ADODB.Recordset

vTextoAntes = cboTAGs.Text
cboTAGs.Clear
RsOpen rTags, "SELECT ct.Tags FROM Categorias_Tags ct INNER JOIN Categorias c ON ct.ID_Categoria = c.ID_Categoria WHERE c.Categoria = '" & Replace(cboCategoria.Text, "'", "''") & "' ORDER BY ct.Tags"
Do While Not rTags.EOF
    cboTAGs.AddItem rTags("Tags")
    rTags.MoveNext
Loop
If rTags.State <> 0 Then rTags.Close
cboTAGs.Text = vTextoAntes
End Sub


Private Sub cboCategoria_Click()
    cboTAGs_GotFocus
End Sub


Private Sub cboCST_Click()
    ' --- 1. RESET PADRÃO ---
    txtICMSAliquota.Text = "0,00": txtICMSAliquota.Enabled = False
    txtRedBCAliquota.Text = "0,00": txtRedBCAliquota.Enabled = False: txtRedBCAliquota.BackColor = &H8000000F
    
    cboModBC.Enabled = False
    If cboModBC.ListCount > 0 Then cboModBC.ListIndex = -1
    
    ' Campos ICMS ST
    txtMVA.Text = "0,00": txtMVA.Enabled = False: txtMVA.BackColor = &H8000000F
    txtRedBCST.Text = "0,00": txtRedBCST.Enabled = False: txtRedBCST.BackColor = &H8000000F
    txtSTAliq.Text = "0,00": txtSTAliq.Enabled = False: txtSTAliq.BackColor = &H8000000F
    
    cboModBCST.Enabled = False
    If cboModBCST.ListCount > 0 Then cboModBCST.ListIndex = -1

    ' --- 2. LÓGICA POR REGIME (FISCAL ATUAL: ICMS, PIS, COFINS) ---
    If var_CRT = 1 Then
        ' --- SIMPLES NACIONAL (ICMS) ---
        Select Case cboCST.Text
            Case "201", "202", "203", "900"
                HabilitarCamposST True
                txtSTAliq.Text = Format(var_AliqInterna, "##0.00")
                If cboModBCST.ListCount >= 5 Then cboModBCST.ListIndex = 4
                If cboCST.Text = "900" Then
                    txtICMSAliquota.Enabled = True: txtICMSAliquota.BackColor = vbWhite
                    txtRedBCAliquota.Enabled = True: txtRedBCAliquota.BackColor = vbWhite
                    cboModBC.Enabled = True
                    If cboModBC.ListCount >= 4 Then cboModBC.ListIndex = 3
                End If
            Case "101"
                txtICMSAliquota.Enabled = True: txtICMSAliquota.BackColor = vbWhite
        End Select

        ' --- SIMPLES NACIONAL (PIS/COFINS) ---
        Select Case cboCST.Text
            Case "101", "102", "201", "202": txtPISCST.Text = "49": txtCOFINSCST.Text = "49"
            Case "500": txtPISCST.Text = "04": txtCOFINSCST.Text = "04"
            Case "400": txtPISCST.Text = "07": txtCOFINSCST.Text = "07"
            Case "900": txtPISCST.Text = "49": txtCOFINSCST.Text = "49"
        End Select
        txtPisAliquota.Text = "0,00": txtCofinsAliquota.Text = "0,00"

        ' --- REFORMA TRIBUTÁRIA (CSTs INICIAIS) ---
        Select Case cboCST.Text
            Case "101", "102", "103", "400", "900"
                SelecionarNoCombo cboIBSCBSCST, "000", True
            Case "500", "201", "202", "203"
                SelecionarNoCombo cboIBSCBSCST, "600", True
        End Select

    Else
        ' --- REGIME NORMAL (ICMS) ---
        Select Case cboCST.Text
            Case "000", "010", "020", "070"
                cboModBC.Enabled = True
                If cboModBC.ListCount >= 4 Then cboModBC.ListIndex = 3
                txtICMSAliquota.Text = Format(var_AliqInterna, "##0.00"): txtICMSAliquota.Enabled = True
                If cboCST.Text = "010" Or cboCST.Text = "070" Then
                    HabilitarCamposST True: txtSTAliq.Text = Format(var_AliqInterna, "##0.00")
                    If cboModBCST.ListCount >= 5 Then cboModBCST.ListIndex = 4
                End If
                If cboCST.Text = "020" Or cboCST.Text = "070" Then
                    txtRedBCAliquota.Enabled = True: txtRedBCAliquota.BackColor = vbWhite
                End If
            Case "090"
                txtICMSAliquota.Enabled = True: txtRedBCAliquota.Enabled = True: txtRedBCAliquota.BackColor = vbWhite
                HabilitarCamposST True: cboModBC.Enabled = True
                If cboModBC.ListCount >= 4 Then cboModBC.ListIndex = 3
        End Select
        
        ' --- REGIME NORMAL (PIS/COFINS) ---
        Select Case cboCST.Text
            Case "000", "010", "020", "030", "070"
                txtPISCST.Text = "01": txtPisAliquota.Text = "0,65"
                txtCOFINSCST.Text = "01": txtCofinsAliquota.Text = "3,00"
            Case "060"
                txtPISCST.Text = "04": txtPisAliquota.Text = "0,00"
                txtCOFINSCST.Text = "04": txtCofinsAliquota.Text = "0,00"
            Case "040", "041"
                txtPISCST.Text = "07": txtPisAliquota.Text = "0,00"
                txtCOFINSCST.Text = "07": txtCofinsAliquota.Text = "0,00"
        End Select

        ' --- REFORMA TRIBUTÁRIA (CSTs INICIAIS) ---
        Select Case Left(cboCST.Text, 2)
            Case "00", "20": SelecionarNoCombo cboIBSCBSCST, "000", True
            Case "60": SelecionarNoCombo cboIBSCBSCST, "600", True
            Case "10", "70": SelecionarNoCombo cboIBSCBSCST, "200", True
            Case Else: SelecionarNoCombo cboIBSCBSCST, "000", True
        End Select
    End If

    ' --- 3. REFINAMENTO PELA CATEGORIA ---
    ' Chama a sub centralizada para preencher alíquotas de IBS/CBS e Imposto Seletivo
    AtualizarReforma
End Sub
Private Sub AtualizarReforma()
    Dim sCat As String
    Dim sPISCST As String
    Dim sCOFINSCST As String
    Dim dPISAliq As String
    Dim dCOFINSAliq As String
    sCat = UCase(cboCategoria.Text)

    Select Case sCat

        ' --- IBS/CBS 400 (Isenção 0%): Cesta Básica, Hortifrúti, Carnes ---
        Case "ALIMENTOS (CESTA BÁSICA)", "HORTIFRÚTI", "CARNES"
            sPISCST = "06": sCOFINSCST = "06"
            dPISAliq = "0,00": dCOFINSAliq = "0,00"

        ' --- IBS/CBS 200 (Reduzida 60%): Limpeza, Higiene, Bebidas não-alcoolícas ---
        Case "LIMPEZA", "HIGIENE E PERFUMARIA", "BEBIDAS"
            sPISCST = "04": sCOFINSCST = "04"
            dPISAliq = "0,00": dCOFINSAliq = "0,00"

        ' --- IBS/CBS 000 + IS: Bebidas alcoólicas e açucaradas ---
        Case "BEBIDAS (ALCOÓLICAS)", "BEBIDAS (AÇUCARADAS)", "TABACARIA"
            sPISCST = "04": sCOFINSCST = "04"
            dPISAliq = "0,00": dCOFINSAliq = "0,00"

        ' --- IBS/CBS 000 (Padrão 1%): demais categorias ---
        Case "ALIMENTOS", "ALIMENTOS (GERAL)", "FRIOS E LATICÍNIOS", _
             "PADARIA E CONFEITARIA", "PET SHOP", "BAZAR E UTILIDADES", _
             "LATICÍNIOS", "CONGELADOS"
            sPISCST = "01": sCOFINSCST = "01"
            If var_CRT = 3 Then
                dPISAliq = "0,65": dCOFINSAliq = "3,00"
            Else
                dPISAliq = "0,00": dCOFINSAliq = "0,00"
            End If

        ' --- Case Else: genérico ---
        Case Else
            sPISCST = "01": sCOFINSCST = "01"
            If var_CRT = 3 Then
                dPISAliq = "0,65": dCOFINSAliq = "3,00"
            Else
                dPISAliq = "0,00": dCOFINSAliq = "0,00"
            End If

    End Select

    txtPISCST.Text = sPISCST
    txtCOFINSCST.Text = sCOFINSCST
    txtPisAliquota.Text = dPISAliq
    txtCofinsAliquota.Text = dCOFINSAliq
    sCategoriaRef = sCat
End Sub

Private Sub cboIBSCBSCST_Click()
    Dim sCST As String
    sCST = Left(cboIBSCBSCST.Text, 3)
    PreencherClasseTrib sCST
    lblIBSCBSCST.Caption = Mid(cboIBSCBSCST.Text, 7)
    Select Case sCST
        Case "400", "410", "510", "550"
            SelecionarNoCombo cboISCST, "99", True
    End Select
    AtualizarCargaReforma
    If cboIBSCBSClasse.ListIndex >= 0 Then cboIBSCBSClasse_Click
End Sub

Private Sub cboFabricante_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboFabricante_LostFocus()
cboFabricante.Text = TirarEspaco(cboFabricante.Text)
End Sub

Private Sub cboMes_GotFocus()
Dim vMes As Integer

cboMes.Clear

For vMes = 1 To 12
   cboMes.AddItem StrConv(MonthName(vMes), vbProperCase)
Next

moCombo.AttachTo cboMes
End Sub


Private Sub cboMesPreco_GotFocus()
Dim vMes As Integer

cboMesPreco.Clear

For vMes = 1 To 12
   cboMesPreco.AddItem StrConv(MonthName(vMes), vbProperCase)
Next

moCombo.AttachTo cboMesPreco
End Sub


Private Sub cboModelo_GotFocus()
cboModelo.Clear
If vTipoOS = "Automóveis" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Modelo_Carro ORDER BY MODELO"
ElseIf vTipoOS = "Motocicletas" Then
    sSQL = "SELECT DISTINCT MODELO FROM OS_Modelo_Moto ORDER BY MODELO"
End If

Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboModelo.AddItem ValidateNull(r("MODELO"))
   r.MoveNext
Loop

moCombo.AttachTo cboModelo
End Sub


Private Sub cboModelo_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub cboOrdem_Click()
cmdExibir_Click
End Sub

Private Sub cboOrdem_GotFocus()
Dim var_Texto As String
var_Texto = cboOrdem.Text

cboOrdem.Clear
cboOrdem.AddItem "DESCRIÇÃO"
cboOrdem.AddItem "CÓD. BARRA"
cboOrdem.AddItem "FABRICANTE"
cboOrdem.AddItem "VENDA"
cboOrdem.AddItem "TOTAL VENDA"
cboOrdem.AddItem "CUSTO"
cboOrdem.AddItem "TOTAL VENDA"
moCombo.AttachTo cboOrdem
   
cboOrdem.Text = var_Texto
cboOrdem.SelStart = 0
cboOrdem.SelLength = Len(cboOrdem)
End Sub


Private Sub cboOrdem_LostFocus()
cmdExibir_Click
End Sub


Private Sub cboOrdem2_Click()
cmdExibir_Click
End Sub

Private Sub cboOrdem2_GotFocus()
Dim var_Texto As String
var_Texto = cboOrdem2.Text

cboOrdem2.Clear
cboOrdem2.AddItem "ASC"
cboOrdem2.AddItem "DESC"
moCombo.AttachTo cboOrdem2
   
cboOrdem2.Text = var_Texto
cboOrdem2.SelStart = 0
cboOrdem2.SelLength = Len(cboOrdem2)
End Sub


Private Sub cboOrdem2_LostFocus()
cmdExibir_Click
End Sub

Private Sub cboProdutoFracionado_GotFocus()
Dim itemAtual As String
Dim codAtual As String

itemAtual = cboProdutoFracionado.Text
codAtual = txtCodProdFracionado.Text
cboProdutoFracionado.Clear

sSQL = "SELECT DISTINCT DESCRICAO, codigo FROM produtos ORDER BY DESCRICAO;"
Set r = dbData.OpenRecordset(sSQL)

Do While Not r.EOF
   cboProdutoFracionado.AddItem r("DESCRICAO")
   cboProdutoFracionado.ItemData(cboProdutoFracionado.NewIndex) = r("codigo")
   r.MoveNext
Loop

If r.State <> 0 Then r.Close
Set r = Nothing

cboProdutoFracionado.Text = itemAtual
txtCodProdFracionado.Text = codAtual

SelectControl cboProdutoFracionado

moCombo.AttachTo cboProdutoFracionado
End Sub


Private Sub cboProdutoFracionado_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboProdutoFracionado_LostFocus()
If cboProdutoFracionado.Text = "" Then txtCodProdFracionado.Text = "": Exit Sub
If cboProdutoFracionado.Locked = True Then Exit Sub

On Error GoTo TrataErro

    If cboProdutoFracionado.ListIndex = -1 Then
        txtCodProdFracionado.Text = ""
        cboProdutoFracionado.Text = ""
        Exit Sub
    Else
         txtCodProdFracionado = cboProdutoFracionado.ItemData(cboProdutoFracionado.ListIndex)
         Exit Sub
    End If

TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub


Private Sub cboUnidMedida_GotFocus()
'feito por mim
'Dim var_Texto As String
'var_Texto = cboUnidMedida.Text

'   cboUnidMedida.Clear
'   cboUnidMedida.AddItem "UN"
'   cboUnidMedida.AddItem "CX"
'   cboUnidMedida.AddItem "M"
'   cboUnidMedida.AddItem "M2"
'   cboUnidMedida.AddItem "M3"
'   cboUnidMedida.AddItem "ML"
'   cboUnidMedida.AddItem "KG"
'   cboUnidMedida.AddItem "GR"
 '  cboUnidMedida.AddItem "CT"
 '  cboUnidMedida.AddItem "PO"
'   cboUnidMedida.AddItem "SC"
'   cboUnidMedida.AddItem "PA"
'   cboUnidMedida.AddItem "EX"
'   cboUnidMedida.AddItem "BJ"
'   cboUnidMedida.AddItem "DZ"
'   cboUnidMedida.AddItem "PC"
'   cboUnidMedida.AddItem "DI"
'   cboUnidMedida.AddItem "FD"
'   cboUnidMedida.AddItem "PT"

'   moCombo.AttachTo cboUnidMedida
   
'cboUnidMedida.Text = var_Texto
'SelectControl cboUnidMedida

    ' No foco, apenas anexa o componente de estilo e seleciona o texto (criado por IA)
    'moCombo.AttachTo cboUnidMedida
    'SelectControl cboUnidMedida
End Sub

Public Function SomaGrid(Grid As MSFlexGrid, Col As Integer) As Currency
   Dim i As Integer, Valor As Currency
   
   Valor = 0
   For i = 0 To Grid.rows - 1
      If IsNumeric(Grid.TextMatrix(i, Col)) Then
         Valor = Valor + CCur(Grid.TextMatrix(i, Col))
      End If
   Next
   
   SomaGrid = Valor
End Function

Private Sub cboUnidMedida_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboUnidMedida_LostFocus()
cboUnidMedida.Text = TirarEspaco(cboUnidMedida.Text)
cboUnidMedida.Text = Left(cboUnidMedida.Text, 2)
End Sub

Private Sub ccmdDuplicar_Click()
If Grid.Row = 0 Then MsgBox "Selecione um produto na lista!", vbInformation, "Aviso do Sistema": Exit Sub
SSTab1.Tab = 0
SSTab2.Tab = 0
cmdNovo.Enabled = False
cmdSalvar.Enabled = True
cmdCancelar.Enabled = True
vTipoEdicao = "Duplicar"
cmdExcluir.Enabled = False
LimparObjetos_Produtos
txtCodigo.Text = (Grid.TextMatrix(Grid.Row, 1))
HabilitarFrames
MostrarDados_Produto
'cmdSalvar.Enabled = False
'cmdCancelar.Enabled = False
txtCodigo.Text = ""
txtCodBarra.Text = ""
txtEAN.Text = ""
txtCodBarra.SetFocus
'vModoEdicao = True
End Sub

Private Sub chameleonButton1_Click()
   Dim sCod As String
   sCod = Trim(txtCodBarra.Text)
   If sCod = "" Then Exit Sub
   Dim sEANDet As String
   sEANDet = ""
   If IsNumeric(sCod) Then
      Dim nLen As Integer
      nLen = Len(sCod)
      If nLen = 13 And ValidarEAN13(sCod) Then
         sEANDet = sCod
      ElseIf nLen = 8 And ValidarEAN8(sCod) Then
         sEANDet = sCod
      ElseIf nLen = 14 And ValidarEAN13(Mid(sCod, 2, 13)) Then
         sEANDet = Mid(sCod, 2, 13)
      End If
   End If
   txtEAN.Text = IIf(sEANDet <> "", sEANDet, "SEM GTIN")
End Sub



Private Sub chkCombustivel_Click()
If txtDescricao.Text = "" Then Exit Sub
If vTipoEdicao = "Edicao" Then
    dbData.Execute "UPDATE Produtos SET COMBUSTIVEL = " & Abs(chkCombustivel.Value) & " WHERE (codigo = " & txtCodigo.Text & ");"
    If chkCombustivel.Value = Checked Then
        frmGas.Visible = True
    Else
        frmGas.Visible = False
    End If
End If
End Sub

Private Sub chkDestaque_Click()
If txtDescricao.Text = "" Then Exit Sub
If vTipoEdicao = "Edicao" Then
    dbData.Execute "UPDATE Produtos SET DESTAQUE = " & Abs(chkDestaque.Value) & " WHERE (codigo = " & txtCodigo.Text & ");"
End If
End Sub


Private Sub chkFracionado_Click()
If txtDescricao.Text = "" Then chkFracionado.Value = Unchecked: Exit Sub
If txtCodigo.Text = "" Or txtCodigo.Text = "0" Then chkFracionado.Value = Unchecked: Exit Sub
'If txtDescricao.Text = "" Then MsgBox "Precisa cadastrar o produto primeiro antes de fracionar!", vbInformation, "Aviso do Sistema": chkFracionado.Value = Unchecked: Exit Sub

'dbData.Execute "UPDATE Produtos SET FRACIONADO = " & Abs(chkFracionado.Value) & " WHERE (codigo = " & txtCodigo.Text & ");"

If chkFracionado.Value = Checked Then
    frmFracionado.Visible = True
Else
    frmFracionado.Visible = False
End If
End Sub

Private Sub chkMateriaPrima_Click()
If txtDescricao.Text = "" Then Exit Sub
If vTipoEdicao = "Edicao" Then
    dbData.Execute "UPDATE Produtos SET MATERIAPRIMA = " & Abs(chkMateriaPrima.Value) & " WHERE (codigo = " & txtCodigo.Text & ");"
End If
End Sub

Private Sub chkUsoConsumo_Click()
If txtDescricao.Text = "" Then Exit Sub
If vTipoEdicao = "Edicao" Then
    dbData.Execute "UPDATE Produtos SET USOCONSUMO = " & Abs(chkUsoConsumo.Value) & " WHERE (codigo = " & txtCodigo.Text & ");"
End If
End Sub

Private Sub chkPedirPeso_Click()
If txtDescricao.Text = "" Then Exit Sub
If vTipoEdicao = "Edicao" Then
    dbData.Execute "UPDATE Produtos SET PEDIRPESO = " & Abs(chkPedirPeso.Value) & " WHERE (codigo = " & txtCodigo.Text & ");"
End If
End Sub

Private Sub Desativa_Objetos()
   If chkProduto.Value = Unchecked Then lblConsProduto.Enabled = False: cboConsProdutoRoupas.Enabled = False Else lblConsProduto.Enabled = True: cboConsProdutoRoupas.Enabled = True
   If chkCodBarra.Value = Unchecked Then lblConsCodBarra.Enabled = False: txtConsCodBarra.Enabled = False Else lblConsCodBarra.Enabled = True: txtConsCodBarra.Enabled = True
   If chkFab.Value = Unchecked Then lblConsFab.Enabled = False: cboConsFab.Enabled = False Else lblConsFab.Enabled = True: cboConsFab.Enabled = True
   If chkRef.Value = Unchecked Then lblConsRef.Enabled = False: cboConsRef.Enabled = False Else lblConsRef.Enabled = True: cboConsRef.Enabled = True
   If chkTam.Value = Unchecked Then lblConsTam.Enabled = False: cboConsTam.Enabled = False Else lblConsTam.Enabled = True: cboConsTam.Enabled = True
   If chkLinha.Value = Unchecked Then lblConsLinha.Enabled = False: cboConsLinha.Enabled = False Else lblConsLinha.Enabled = True: cboConsLinha.Enabled = True
End Sub

Private Sub ckkImobilizado_Click()
If txtDescricao.Text = "" Then Exit Sub
If vTipoEdicao = "Edicao" Then
    dbData.Execute "UPDATE Produtos SET IMOBILIZADO = " & Abs(ckkImobilizado.Value) & " WHERE (codigo = " & txtCodigo.Text & ");"
End If
End Sub

Private Sub cmd_Click()
Dim sSQL As String
Dim r As ADODB.Recordset
Dim texto As String

sSQL = "SELECT COD_BARRA, DESCRICAO,  (SELECT  TOP (1) VALOR_VV FROM  Produtos_Precos WHERE (COD_PRODUTO = produtos.CODIGO) ORDER BY CODIGO DESC) AS venda FROM  produtos WHERE LEN(COD_BARRA) > 6 ORDER BY DESCRICAO"
Set r = dbData.OpenRecordset(sSQL)

texto = ""

Open "C:\sistema\arquivo.txt" For Output As #1

Do While Not r.EOF
    texto = r.GetString(, 1, "|")
    Print #1, texto
 '  If Not r.EOF Then r.MoveNext
Loop

Close #1
End Sub

Private Sub cmdAddModelo_Click()
Dim vNovoCodigo As Long
If vTipoOS = "Motocicletas" Then
    sSQL = "SELECT ISNULL(MAX(CODIGO), 0) AS vCodigo FROM OS_Modelo_Moto;"
    Set r = dbData.OpenRecordset(sSQL)
    
    If Not r.BOF Then vNovoCodigo = r("vCodigo") + 1
    If r.State <> 0 Then r.Close
    Set r = Nothing
       
    sSQL = "INSERT INTO OS_Modelo_Moto (CODIGO, modelo) VALUES (" & vNovoCodigo & ", '" & cboModelo.Text & "');"
ElseIf vTipoOS = "Automóveis" Then
    sSQL = "SELECT ISNULL(MAX(CODIGO), 0) AS vCodigo FROM OS_Modelo_Carro;"
    Set r = dbData.OpenRecordset(sSQL)
    
    If Not r.BOF Then vNovoCodigo = r("vCodigo") + 1
    If r.State <> 0 Then r.Close
    Set r = Nothing
       
    sSQL = "INSERT INTO OS_Modelo_Carro (CODIGO, modelo) VALUES (" & vNovoCodigo & ", '" & cboModelo.Text & "');"
End If
dbData.Execute (sSQL)
MsgBox "Modelo Salvo!", vbInformation, "Aviso do Sistema"
End Sub

Private Sub cmdAdicionarComp_Click()
If cmdSalvar.Enabled = False And vTipoEdicao = "Novo" Then Exit Sub
AutoNumeracao_Comp

If txtCodComp.Text = "" Then Exit Sub

'ADICIONAR NA TABELA COMP
If Not Inserir_Dados_Comp Then
   ShowMsg "Não foi possível cadastrar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
   Exit Sub
End If

Mostrar_Comp

txtCodComp.Text = ""
cboFab.Text = ""
cboModelo.Text = ""
cboAno.Text = ""
cboModelo.SetFocus
End Sub

Private Sub AutoNumeracao_Comp()
Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT MAX(CODIGO) as ULTIMO FROM PRODUTOS_COMP"
Set r = dbData.OpenRecordset(sSQL)

txtCodComp.Text = IIf(IsNull(r!ULTIMO) = True, 1, r!ULTIMO + 1)
End Sub

Private Sub cmdAdicionarReferencia_Click()
If txtReferencia.Text = "" Or txtCodBarra.Text = "" Then Exit Sub

'ADICIONAR NA TABELA OS SERVIÇOS
AutoNumeracao_Referencia
dbData.Execute "INSERT INTO Produtos_Referencias (codigo, cod_produto, referencia, descontinuado, COD_BARRA) VALUES(" & vUltimaReferencia & ", " & txtCodigo.Text & ", '" & txtReferencia.Text & "', 0, '" & txtCodBarra.Text & "')"

MostrarGrid_Referencia

txtReferencia.Text = ""
txtReferencia.SetFocus
End Sub


Private Sub AutoNumeracao_Referencia()
sSQL = "SELECT ISNULL(MAX(codigo), 0) AS ultimo FROM Produtos_referenciaS;"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then vUltimaReferencia = Format(r("ultimo") + 1, "000000")
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub


Private Sub MostrarGrid_Referencia()
Dim vCodProdRef As String
If txtCodBarra.Text = "" Then
    vCodProdRef = 0
Else
    vCodProdRef = txtCodBarra.Text
End If

sSQL = "SELECT * FROM Produtos_Referencias WHERE (cod_barra = '" & vCodProdRef & "') AND DESCONTINUADO = 0;"
Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Referencia r

If r.State <> 0 Then r.Close

sSQL = "SELECT * FROM Produtos_Referencias WHERE (cod_barra = '" & vCodProdRef & "') AND DESCONTINUADO = 1;"
Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Referencia_Desc r

If r.State <> 0 Then r.Close
End Sub

Private Sub cmdAlterar_Click()


If txtEAN.Text <> "" Then
    If Len(txtEAN.Text) < 6 Then MsgBox "O EAN não pode ser um codigo criado", vbInformation, "Aviso do Sistema": txtEAN.Text = "": Exit Sub
End If
If EANInvalidoNoCadastro() Then Exit Sub

If txtCodigo.Text = "" Then
   ShowMsg "FORMULÁRIO INCOMPLETO!" & vbCrLf & "Consulte o produto na guia CONSULTA.", vbInformation
   Exit Sub
End If

If txtCodBarra.Text = "" Then MsgBox "Não será permitido cadastrar produto sem código de barra", vbInformation, "Aviso do Sistema": Exit Sub

If Not ConferirCFOPCST Then Exit Sub

If Not Atualizar_Dados Then
   ShowMsg "Não foi possível atualizar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
   Exit Sub
End If

If chkFracionado.Value = Checked And cboProdutoFracionado.Text = "" Then ShowMsg "Você selecionou a opção de fracionamento de produto!." & vbCr & "Escolha um produto ou desmarque a opção.", vbExclamation: Exit Sub

'alterar o nome dos produtos da tabela de entrada de pedidos
dbData.Execute "UPDATE produtos_entrada_itens SET NomeProduto = '" & txtDescricao.Text & "' WHERE (CodigoProduto = " & txtCodigo.Text & ");"

'alterar o nome dos produtos da tabela de entrada de pedidos
'sSQL = "UPDATE produtos_entrada_itens SET VENDA = " & Replace(CCur(txtValorAtual.Text), ",", ".") & " WHERE (codigo = " & _
'   "(SELECT codigo FROM (SELECT TOP 1 codigo FROM produtos_entrada_itens WHERE (codigo_produto = " & txtCodigo.Text & ") ORDER BY codigo DESC) as tempTabela));"
'dbData.Execute sSQL

'alterar alguns campos da tabela TbNFCe_Itens
dbData.Execute "UPDATE TbNFCe_Itens SET DescricaoProduto = '" & txtDescricao.Text & "', CodNcm = '" & txtNCM.Text & "', cfop = '" & cboCFOP.Text & "', ICMSCST = '" & cboCST.Text & "', CodBarras = '" & txtEAN.Text & "' WHERE (IDProduto = " & txtCodigo.Text & ");"

'alterar alguns campos da tabela NotaFiscalItens
'dbData.Execute "UPDATE NotaFiscalItens SET NomeProduto = '" & txtDescricao.Text & "', NCM = '" & txtNCM.Text & "', EAN = '" & txtEAN.Text & "'  WHERE (CodigoProduto = " & txtCodigo.Text & ");"
    'Mudar as referencias pra o codigo do produto criado
dbData.Execute "Update tb1 " & _
                "Set tb1.NomeProduto=tb2.DESCRICAO, tb1.EAN=tb2.EAN, tb1.NCM=tb2.NCM, tb1.CFOP=tb2.CFOP, tb1.UnidadeComercial=tb2.Unid_medida, tb1.CST=tb2.icmsCST, tb1.PISCST=tb2.PISCST, tb1.COFINSCST=tb2.COFINSCST " & _
                "FROM NotaFiscalItens as tb1 INNER JOIN NotaFiscal as tb0 ON tb1.CodigoNota = tb0 .CodigoNota INNER JOIN produtos as tb2 ON tb1.CodigoProduto = tb2 .CODIGO" & _
                "WHERE (tb0 .Enviada = 0)"
 
DesabilitarFrames
DesabilitarBotoes
LimparObjetos_Produtos
LimparObjeto_Gas
LimparGrid_Ref
LimparGrid_Comp

cmdExibir_Click
Mostrar_HistoricoQuant
End Sub
Private Sub PopularModalidades()
    ' --- Modalidade de Determinação da BC do ICMS (Normal) ---
    cboModBC.Clear
    cboModBC.AddItem "0 - Margem Valor Agregado (%)"
    cboModBC.AddItem "1 - Pauta (Valor)"
    cboModBC.AddItem "2 - Preço Tabelado Máx. (valor)"
    cboModBC.AddItem "3 - Valor da operação"
    ' Define o padrão como "Valor da Operação" (o mais usado)
    cboModBC.ListIndex = 3

    ' --- Modalidade de Determinação da BC do ICMS ST ---
    cboModBCST.Clear
    cboModBCST.AddItem "0 - Preço tabelado ou máximo sugerido"
    cboModBCST.AddItem "1 - Lista Negativa (valor)"
    cboModBCST.AddItem "2 - Lista Positiva (valor)"
    cboModBCST.AddItem "3 - Lista Neutra (valor)"
    cboModBCST.AddItem "4 - Margem de Valor Agregado (%)"
    cboModBCST.AddItem "5 - Pauta (valor)"
    cboModBCST.AddItem "6 - Valor da Operação"
    ' Define o padrão como "MVA" (o mais usado para ST)
    cboModBCST.ListIndex = 4
End Sub
'Aviso quando o CFOP e o CST/CSOSN de venda nao combinam com o regime da empresa (funcao dbo.CFOPCSTCoerente, script
'172): ex. CFOP de entrada (1405) no lugar do de venda, 5405 com CSOSN 102, CST no Simples. So avisa - o usuario decide.
Private Function ConferirCFOPCST() As Boolean
Dim sMsg As String
On Error Resume Next
sMsg = Trim(CStr(SQLExecutaRetorno("SELECT dbo.CFOPCSTCoerente((SELECT TOP 1 ISNULL(CRT, 1) FROM empresa), " & Val(cboCFOP.Text) & ", '" & Replace(cboCST.Text, "'", "") & "') AS r", "r", "")))
Err.Clear
On Error GoTo 0
If sMsg = "" Then
   ConferirCFOPCST = True
   Exit Function
End If
ConferirCFOPCST = (MsgBox("O CFOP/CST do produto não combina com o regime da empresa:" & vbCrLf & vbCrLf & sMsg & vbCrLf & vbCrLf & _
                          "As regras ficam em Fiscal > Conversão CFOP/CST." & vbCrLf & "Salvar assim mesmo?", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes)
End Function

Private Function ValidarCampos() As Boolean
    ValidarCampos = False
    
    ' --- ABA REFORMA TRIBUTÁRIA ---
    ' Valida o CST do IBS/CBS
    If cboIBSCBSCST.ListIndex = -1 Then
        SSTab2.Tab = 1 ' Aba Reforma
        MsgBox "Selecione o CST do IBS/CBS!", vbExclamation, "Reforma Tributária"
        cboIBSCBSCST.SetFocus
        Exit Function
    End If
    
    ' Valida o CST do Imposto Seletivo
    If cboISCST.ListIndex = -1 Then
        SSTab2.Tab = 1 ' Aba Reforma
        MsgBox "Selecione o CST do Imposto Seletivo!", vbExclamation, "Reforma Tributária"
        cboISCST.SetFocus
        Exit Function
    End If
    
    ' --- ABA PRINCIPAL / FISCAL ATUAL ---
    ' Verifica Categoria
    If Trim(cboCategoria.Text) = "" Then
        SSTab1.Tab = 0
        MsgBox "Selecione a Categoria do produto!", vbExclamation, "Atenção"
        cboCategoria.SetFocus
        Exit Function
    End If

    ' Verifica CFOP
    If cboCFOP.ListIndex = -1 Then
        SSTab1.Tab = 0 ' Volta para a aba principal se necessário
        MsgBox "Selecione o CFOP do produto!", vbExclamation, "Atenção"
        cboCFOP.SetFocus
        Exit Function
    End If
    
    ' Verifica CST/CSOSN
    If cboCST.ListIndex = -1 Then
        SSTab1.Tab = 0 ' Volta para a aba principal se necessário
        MsgBox "Selecione o CST/CSOSN!", vbExclamation, "Atenção"
        cboCST.SetFocus
        Exit Function
    End If


    ' Se chegou aqui, está tudo OK
    ValidarCampos = True
End Function
Private Function Inserir_Dados_Comp() As Boolean
Dim sSQL As String
Dim vJuncao As String

vJuncao = cboFab.Text & " / " & cboModelo.Text
'Comando de inclusão
sSQL = "INSERT INTO produtos_comp (" & _
   "Codigo, COD_PRODUTO, MODELO, ANO, COD_BARRA) VALUES (" & _
   txtCodComp.Text & ", " & txtCodigo.Text & ", '" & vJuncao & "', '" & cboAno.Text & "', '" & txtCodBarra.Text & "');"

'Retorna o resultado da inclusão
Inserir_Dados_Comp = dbData.Execute(sSQL)
End Function

Private Function Inserir_Dados_Gas() As Boolean
If Trim(txtValorPartida.Text) = "" Then txtValorPartida.Text = Format(0, ocMONEY)

Dim vpGLP As Double
Dim vpGNn As Double
Dim vpGNi As Double
Dim vpMixGN As Double

If txtpGLP.Text = "" Or txtpGLP.Text = "0" Then txtpGLP.Text = FormatNumber(0, 2) & "%"
If txtpGNn.Text = "" Or txtpGNn.Text = "0" Then txtpGNn.Text = FormatNumber(0, 2) & "%"
If txtpGNi.Text = "" Or txtpGNi.Text = "0" Then txtpGNi.Text = FormatNumber(0, 2) & "%"
If txtpMixGN.Text = "" Or txtpMixGN.Text = "0" Then txtpMixGN.Text = FormatNumber(0, 2) & "%"

vpGLP = Left$(txtpGLP.Text, Len(txtpGLP.Text) - 1)
vpGNn = Left$(txtpGNn.Text, Len(txtpGNn.Text) - 1)
vpGNi = Left$(txtpGNi.Text, Len(txtpGNi.Text) - 1)
vpMixGN = Left$(txtpMixGN.Text, Len(txtpMixGN.Text) - 1)

'Comando de inclusão
sSQL = "INSERT INTO Produtos_Gas (" & _
   "Cod_Produto, CODIF, cProdANP, descricaoANP, pGLP, pGNi, pGNn, pMixGN, ValorPartida) VALUES (" & _
   txtCodigo.Text & ",  " & txtCODIF.Text & ", " & txtcProdANP.Text & ", '" & txtdescricaoANP.Text & "', " & _
   Replace(CDbl(vpGLP), ",", ".") & ", " & Replace(CDbl(vpGNi), ",", ".") & ", " & Replace(CDbl(vpGNn), ",", ".") & ", " & Replace(CDbl(vpMixGN), ",", ".") & ", " & _
   Replace(CCur(txtValorPartida.Text), ",", ".") & ");"

'Retorna o resultado da inclusão
Inserir_Dados_Gas = dbData.Execute(sSQL)
End Function
Private Function Inserir_Dados() As Boolean
'Valida os campos
If Trim(txtQuant.Text) = "" Then txtQuant.Text = 0
If Trim(txtQuantMin.Text) = "" Then txtQuantMin.Text = 0
If Trim(txtICMSAliquota.Text) = "" Then txtICMSAliquota.Text = 0
If var_CRT = 1 Then
    Select Case Trim(cboCST.Text)
        Case "102", "103", "300", "400", "500": txtICMSAliquota.Text = FormatNumber(0, 2)
    End Select
End If

Dim varMargemVV As Double
Dim varMargemVP As Double
Dim varMargemAV As Double
Dim varMargemAP As Double

If txtMargemVV.Text = "" Or txtMargemVV.Text = "0" Then txtMargemVV.Text = FormatNumber(0, 2) & "%"
If txtMargemVP.Text = "" Or txtMargemVP.Text = "0" Then txtMargemVP.Text = FormatNumber(0, 2) & "%"
If txtMargemAV.Text = "" Or txtMargemAV.Text = "0" Then txtMargemAV.Text = FormatNumber(0, 2) & "%"
If txtMargemAP.Text = "" Or txtMargemAP.Text = "0" Then txtMargemAP.Text = FormatNumber(0, 2) & "%"

varMargemVV = Left$(txtMargemVV.Text, Len(txtMargemVV.Text) - 1)
varMargemVP = Left$(txtMargemVP.Text, Len(txtMargemVP.Text) - 1)
varMargemAV = Left$(txtMargemAV.Text, Len(txtMargemAV.Text) - 1)
varMargemAP = Left$(txtMargemAP.Text, Len(txtMargemAP.Text) - 1)

Dim vModBC As Variant
Dim vModBCST As Variant

' Se não houver nada selecionado (ListIndex = -1), gravamos 0 ou outro valor padrão
If cboModBC.ListIndex = -1 Then
    vModBC = 0 ' Ou use Null se o seu banco permitir campos nulos na SQL
Else
    vModBC = Val(Left(cboModBC.Text, 1))
End If

If cboModBCST.ListIndex = -1 Then
    vModBCST = 0
Else
    vModBCST = Val(Left(cboModBCST.Text, 1))
End If

Dim bTrans As Boolean
On Error GoTo ErrHandlerInserirProduto
dbData.Execute "BEGIN TRANSACTION"
bTrans = True

'recalcula o codigo dentro da transacao (com lock) para evitar que 2
'terminais peguem o mesmo numero ao cadastrar produtos ao mesmo tempo
sSQL = "SELECT ISNULL(MAX(codigo), 0) AS cod_produto FROM produtos WITH (UPDLOCK, HOLDLOCK);"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then txtCodigo.Text = r("cod_produto") + 1
If r.State <> 0 Then r.Close
Set r = Nothing
'Comando de inclusão
sSQL = "INSERT INTO produtos (" & _
   "codigo, ativo, destaque, USOCONSUMO, COMBUSTIVEL, MATERIAPRIMA, IMOBILIZADO, FRACIONADO, cod_barra, ean, descricao, fabricante, unid_medida, " & _
   "categoria, PRATELEIRA, quant_min, INF_ADICIONA, quant_estoque, ref, tamanho, ICMSCST, ICMSAliq, PISCST, COFINSCST, IPICST, NCM, CEST, CFOP, Alterado, PedirPeso, IPIALIQ, COFINSALIQ, PISALIQ, pRedBc, CODPROD_FRACAO, QUANT_FRACAO, modBC, modBCST, pMVAST, pRedBCST, pICMSST, IBSCBSCST, cClassTrib, ISCST, cClassTrib_IS, tipo_calculo_is, fator_conversao_IS, TAGS, EANCaixa, UnidMedCX, Fracionamento) VALUES (" & _
   txtCodigo.Text & ", 1, " & Abs(chkDestaque.Value) & ", " & Abs(chkUsoConsumo.Value) & ", " & Abs(chkCombustivel.Value) & ", " & Abs(chkMateriaPrima.Value) & ", " & Abs(ckkImobilizado.Value) & ", " & Abs(chkFracionado.Value) & ", '" & _
   txtCodBarra.Text & "', '" & txtEAN.Text & "', '" & txtDescricao.Text & "', '" & cboFabricante.Text & "', '" & cboUnidMedida.Text & "', '" & _
   cboCategoria.Text & "', '" & txtPrateleira.Text & "', " & Replace(CDbl(txtQuantMin.Text), ",", ".") & ", '" & _
   txtObs.Text & "', " & Replace(CDbl(txtQuant.Text), ",", ".") & ", '" & txtRef.Text & "', '" & txtTam.Text & "', '" & IIf((cboCST.Text = ""), 0, cboCST.Text) & "', " & Replace(CDbl(txtICMSAliquota.Text), ",", ".") & ", '" & txtPISCST.Text & "', '" & _
   txtCOFINSCST.Text & "', '" & txtIPICST.Text & "', '" & IIf((txtNCM.Text = ""), 0, txtNCM.Text) & "', '" & txtCEST.Text & "', '" & IIf((cboCFOP.Text = ""), 0, cboCFOP.Text) & "', 0, " & Abs(chkPedirPeso.Value) & ", " & Replace(CDbl(txtIPIAliquota.Text), ",", ".") & ", " & Replace(CDbl(txtCofinsAliquota.Text), ",", ".") & ", " & Replace(CDbl(txtPisAliquota.Text), ",", ".") & ", " & Replace(CDbl(txtRedBCAliquota.Text), ",", ".") & ", " & IIf((chkFracionado.Value = Checked), txtCodProdFracionado.Text, 0) & ", " & Replace(CDbl(IIf((chkFracionado.Value = Checked), txtQuantFracionado.Text, 0)), ",", ".") & ", " & _
   vModBC & " , " & vModBCST & ", " & Replace(CDbl(txtMVA.Text), ",", ".") & ", " & Replace(CDbl(txtRedBCST.Text), ",", ".") & ", " & Replace(CDbl(txtSTAliq.Text), ",", ".") & ", '" & Left(cboIBSCBSCST.Text, 3) & "', " & IIf(cboIBSCBSClasse.ListIndex >= 0, "'" & Trim(cboIBSCBSClasse.Text) & "'", "NULL") & ", '" & Left(cboISCST.Text, 2) & "', " & IIf(cboISClasse.ListIndex >= 0, "'" & Left(cboISClasse.Text, 6) & "'", "NULL") & ", " & IIf(cboTipoIS.ListIndex >= 0, Val(Left(cboTipoIS.Text, 1)), "NULL") & ", " & Replace(CStr(CDbl(IIf(Trim(txtISFatorConv.Text) = "", "0", txtISFatorConv.Text))), ",", ".") & ", " & IIf(Trim(cboTAGs.Text) = "", "NULL", "'" & Replace(Trim(cboTAGs.Text), "'", "''") & "'") & ", '" & IIf(txtEANCaixa.Text = "SEM GTIN", "", txtEANCaixa.Text) & "', '" & cboUnidMedCX.Text & "', " & Replace(CDbl(txtFracao.Text), ",", ".") & ");"
'Debug.Print sSQL
'Retorna o resultado da inclusão
Inserir_Dados = dbData.Execute(sSQL)
If Inserir_Dados Then GravarSimplesProduto

dbData.Execute "COMMIT TRANSACTION"
bTrans = False
Exit Function

ErrHandlerInserirProduto:
   If bTrans Then dbData.Execute "ROLLBACK TRANSACTION"
   Inserir_Dados = False
End Function

Private Sub cmdApagar_Click()
If Grid.Row = 0 Then MsgBox "Selecione um produto na lista!", vbInformation, "Aviso do Sistema": Exit Sub
Dim bRet As Boolean

'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub

'If txtCodigo.Text = "" Then ShowMsg "FORMULÁRIO INCOMPLETO!" & vbCrLf & "Consulte o produto na guia CONSULTA", vbInformation: Exit Sub
If Grid.TextMatrix(Grid.Row, 2) = "00001" Then ShowMsg "SEM PERMISSÃO!" & vbCrLf & "Você não tem permissão para excluir esse produto", vbInformation: Exit Sub

sSQL = "SELECT * " & _
       "FROM pedidos_itens " & _
       "WHERE (COD_PRODUTO = " & Grid.TextMatrix(Grid.Row, 1) & ");"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    ShowMsg "Não é permitido excluir esse produto!" & vbCrLf & "Esse produto já foi usado em vendas anteriores!", vbInformation
    Exit Sub
End If

'Solicita ao usuário confirmação da exclusão
If ShowMsg("Deseja excluir o produto " & Grid.TextMatrix(Grid.Row, 3) & " ?", vbInformation + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub
 
'Faz a exclusão usando o comando DELETE do SQL
sSQL = "DELETE FROM produtos WHERE (codigo = " & Grid.TextMatrix(Grid.Row, 1) & ");"
bRet = dbData.Execute(sSQL)

If Not bRet Then
   ShowMsg "Não foi possível excluir o registro.", vbCritical
   Exit Sub
End If

cmdExibir_Click
End Sub

Private Sub cmdCancelar_Click()
vTipoEdicao = "Cancela"
LimparObjetos_Produtos
Mostrar_Precos
Mostrar_HistoricoQuant
LimparObjeto_Gas
DesabilitarFrames
DesabilitarBotoes
LimparGrid_Ref
LimparGrid_Comp
SSTab2.Tab = 0
End Sub

Private Sub cmdBuscarNCM_Click()
    With frmBuscarNCM
        .sCatInicial = cboCategoria.Text
        .sTagInicial = cboTAGs.Text
        .Show vbModal
        If .sNCMSelecionado <> "" Then
            txtNCM.Text = .sNCMSelecionado
            BuscarDescricaoNCM
        End If
        Unload frmBuscarNCM
    End With
End Sub

Private Sub cmdConsultarNCM_Click()
Dim varNomeProduto As String
varNomeProduto = Replace(txtDescricao, " ", "+")
ShellExecute hwnd, "open", "https://cosmos.bluesoft.com.br/pesquisar?utf8=" + Chr(95) + "&q=" & varNomeProduto & "", vbNullString, vbNullString, conSwNo


End Sub

Private Function Atualizar_Dados() As Boolean
    Dim sSQL As String
    Dim vModBC As Integer
    Dim vModBCST As Integer

    ' Trata as modalidades para não dar erro se estiverem vazias
    vModBC = IIf(cboModBC.ListIndex = -1, 0, Val(Left(cboModBC.Text, 1)))
    vModBCST = IIf(cboModBCST.ListIndex = -1, 0, Val(Left(cboModBCST.Text, 1)))

    ' Simples/MEI com CSOSN sem ICMS (102/103/300/400/500): grava aliquota zerada (aliquota aqui gerava
    ' BC de ICMS no cabecalho da NFC-e sem BC nos itens -> rejeicao "Total da BC ICMS difere do somatorio dos itens")
    If var_CRT = 1 Then
        Select Case Trim(cboCST.Text)
            Case "102", "103", "300", "400", "500": txtICMSAliquota.Text = FormatNumber(0, 2)
        End Select
    End If

    ' --- Bloco 1: Dados Gerais ---
    sSQL = "UPDATE produtos SET "
    sSQL = sSQL & "destaque = " & Abs(chkDestaque.Value) & ", "
    sSQL = sSQL & "USOCONSUMO = " & Abs(chkUsoConsumo.Value) & ", "
    sSQL = sSQL & "COMBUSTIVEL = " & Abs(chkCombustivel.Value) & ", "
    sSQL = sSQL & "MATERIAPRIMA = " & Abs(chkMateriaPrima.Value) & ", "
    sSQL = sSQL & "IMOBILIZADO = " & Abs(ckkImobilizado.Value) & ", "
    sSQL = sSQL & "FRACIONADO = " & Abs(chkFracionado.Value) & ", "
    sSQL = sSQL & "pedirpeso = " & Abs(chkPedirPeso.Value) & ", "
    sSQL = sSQL & "cod_barra = '" & txtCodBarra.Text & "', "
    sSQL = sSQL & "ean = '" & txtEAN.Text & "', "
    sSQL = sSQL & "EANCaixa = '" & IIf(txtEANCaixa.Text = "SEM GTIN", "", txtEANCaixa.Text) & "', "
    sSQL = sSQL & "UnidMedCX = '" & cboUnidMedCX.Text & "', "
    sSQL = sSQL & "Fracionamento = '" & txtFracao.Text & "', "
    sSQL = sSQL & "descricao = '" & txtDescricao.Text & "', "
    sSQL = sSQL & "fabricante = '" & cboFabricante.Text & "', "
    sSQL = sSQL & "unid_medida = '" & cboUnidMedida.Text & "', "
    sSQL = sSQL & "categoria = '" & cboCategoria.Text & "', "
    sSQL = sSQL & "tamanho = '" & txtTam.Text & "', "
    sSQL = sSQL & "ref = '" & txtRef.Text & "', "
    sSQL = sSQL & "PRATELEIRA = '" & txtPrateleira.Text & "', "
    sSQL = sSQL & "quant_min = " & Replace(CDbl(txtQuantMin.Text), ",", ".") & ", "
    sSQL = sSQL & "INF_ADICIONA = '" & txtObs.Text & "', "
    sSQL = sSQL & "quant_estoque = " & Replace(CDbl(txtQuant.Text), ",", ".") & ", "

    ' --- Bloco 2: Impostos Atuais ---
    sSQL = sSQL & "ICMSAliq = " & Replace(CDbl(txtICMSAliquota.Text), ",", ".") & ", "
    sSQL = sSQL & "pisAliq = " & Replace(CDbl(txtPisAliquota.Text), ",", ".") & ", "
    sSQL = sSQL & "cOFINSAliq = " & Replace(CDbl(txtCofinsAliquota.Text), ",", ".") & ", "
    sSQL = sSQL & "ipiAliq = " & Replace(CDbl(txtIPIAliquota.Text), ",", ".") & ", "
    sSQL = sSQL & "pRedBc = " & Replace(CDbl(txtRedBCAliquota.Text), ",", ".") & ", "
    sSQL = sSQL & "PISCST = '" & txtPISCST.Text & "', "
    sSQL = sSQL & "COFINSCST = '" & txtCOFINSCST.Text & "', "
    sSQL = sSQL & "CODPROD_FRACAO = " & IIf((chkFracionado.Value = Checked), txtCodProdFracionado.Text, 0) & ", "
    sSQL = sSQL & "QUANT_FRACAO = " & Replace(CDbl(IIf((chkFracionado.Value = Checked), txtQuantFracionado.Text, 0)), ",", ".") & ", "
    sSQL = sSQL & "IPICST = '" & txtIPICST.Text & "', "
    sSQL = sSQL & "NCM = '" & txtNCM.Text & "', "
    sSQL = sSQL & "CFOP = '" & cboCFOP.Text & "', "
    sSQL = sSQL & "ICMSCST = '" & cboCST.Text & "', "
    sSQL = sSQL & "CEST = '" & txtCEST.Text & "', "
    sSQL = sSQL & "modBC = " & vModBC & ", "
    sSQL = sSQL & "modBCST = " & vModBCST & ", "
    sSQL = sSQL & "pMVAST = " & Replace(CDbl(txtMVA.Text), ",", ".") & ", "
    sSQL = sSQL & "pRedBCST = " & Replace(CDbl(txtRedBCST.Text), ",", ".") & ", "
    sSQL = sSQL & "pICMSST = " & Replace(CDbl(txtSTAliq.Text), ",", ".") & ", "

    ' --- Bloco 3: Reforma Tributária ---
    sSQL = sSQL & "IBSCBSCST = '" & Left(cboIBSCBSCST.Text, 3) & "', "
    sSQL = sSQL & "cClassTrib = " & IIf(cboIBSCBSClasse.ListIndex >= 0, "'" & Trim(cboIBSCBSClasse.Text) & "'", "NULL") & ", "
    sSQL = sSQL & "ISCST = '" & Left(cboISCST.Text, 2) & "', "
    sSQL = sSQL & "cClassTrib_IS = " & IIf(cboISClasse.ListIndex >= 0, "'" & Left(cboISClasse.Text, 6) & "'", "NULL") & ", "
    sSQL = sSQL & "tipo_calculo_is = " & IIf(cboTipoIS.ListIndex >= 0, Val(Left(cboTipoIS.Text, 1)), "NULL") & ", "
    sSQL = sSQL & "fator_conversao_IS = " & Replace(CStr(CDbl(IIf(Trim(txtISFatorConv.Text) = "", "0", txtISFatorConv.Text))), ",", ".") & ", "
    sSQL = sSQL & "TAGS = " & IIf(Trim(cboTAGs.Text) = "", "NULL", "'" & Replace(Trim(cboTAGs.Text), "'", "''") & "'")

    ' --- Condição Final ---
    sSQL = sSQL & " WHERE (codigo = " & txtCodigo.Text & ");"

    ' Execução
    Atualizar_Dados = dbData.Execute(sSQL)
    If Atualizar_Dados Then GravarSimplesProduto
End Function
Private Sub cmdConsultarNCMean_Click()
Dim varNomeProduto As String
varNomeProduto = txtEAN.Text
ShellExecute hwnd, "open", "https://cosmos.bluesoft.com.br/pesquisar?utf8=" + Chr(95) + "&q=" & varNomeProduto & "", vbNullString, vbNullString, conSwNo
End Sub


Private Sub cmdDesativar_Click()
i = Grid.Row
If Grid.Row = 0 Then MsgBox "Selecione um produto na lista!", vbInformation, "Aviso do Sistema": Exit Sub

If Grid.TextMatrix(i, 12) = "ATIVO" Then
    dbData.Execute "UPDATE Produtos SET ativo = 0 WHERE (codigo = " & Grid.TextMatrix(Grid.Row, 1) & ");"
Else
    dbData.Execute "UPDATE Produtos SET ativo = 1 WHERE (codigo = " & Grid.TextMatrix(Grid.Row, 1) & ");"
End If

cmdExibir_Click
End Sub

Private Sub cmdDescReferencia_Click()
On Error GoTo erro

If Not IsNumeric(Grid_Referencia.TextMatrix(Grid_Referencia.Row, 1)) = True Then GoSub erro
If ShowMsg("Deseja descontinuar a referência: " & Grid_Referencia.TextMatrix(Grid_Referencia.Row, 2) & " ?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub

dbData.Execute "UPDATE Produtos_Referencias SET DESCONTINUADO = 1 WHERE (codigo = " & Grid_Referencia.TextMatrix(Grid_Referencia.Row, 1) & ") AND (cod_produto = " & txtCodigo.Text & ");"

MostrarGrid_Referencia
Exit Sub
   
erro:
   ShowMsg "Não existe nenhuma referência para ser descontinuada!", vbExclamation
   Exit Sub
End Sub

Private Sub cmdEditar_Click()
If Grid.Row = 0 Then MsgBox "Selecione um produto na lista!", vbInformation, "Aviso do Sistema": Exit Sub
vTipoEdicao = "Edicao"
txtCodBarra.Enabled = True   'produto ja cadastrado sempre pode editar o cod. barra
SSTab1.Tab = 0
SSTab2.Tab = 0
cmdNovo.Enabled = False
cmdSalvar.Enabled = True
cmdCancelar.Enabled = True
'cmdAlterar.Enabled = True
'cmdExcluir.Enabled = True
'txtCodigo.Text = ""
'vModoEdicao = True
txtCodigo.Text = (Grid.TextMatrix(Grid.Row, 1))
End Sub

Private Sub cmdExcluir_Click()
Dim sSQL As String
Dim bRet As Boolean

'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub

If txtCodigo.Text = "" Then ShowMsg "FORMULÁRIO INCOMPLETO!" & vbCrLf & "Consulte o produto na guia CONSULTA", vbInformation: Exit Sub
If txtCodBarra.Text = "00001" Then ShowMsg "SEM PERMISSÃO!" & vbCrLf & "Você não tem permissão para excluir esse produto", vbInformation: Exit Sub

Dim r As ADODB.Recordset
sSQL = "SELECT * " & _
       "FROM pedidos_itens " & _
       "WHERE (COD_PRODUTO = " & txtCodigo.Text & ");"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    ShowMsg "Não é permitido excluir esse produto!" & vbCrLf & "Esse produto já foi usado em vendas posteriores", vbInformation
    Exit Sub
End If

'Solicita ao usuário confirmação da exclusão
If ShowMsg("Excluir esse produto?", vbInformation + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub
 
'dbData.Execute "UPDATE produtos SET desabilitado = 1 WHERE (codigo = " & txtCodigo.Text & ");"

'Faz a exclusão usando o comando DELETE do SQL
sSQL = "DELETE FROM produtos WHERE (codigo = " & txtCodigo.Text & ");"
bRet = dbData.Execute(sSQL)

If Not bRet Then
   ShowMsg "Não foi possível excluir o registro.", vbCritical
   Exit Sub
End If

'sSQL = "DELETE FROM produtos_comp WHERE (cod_produto = " & txtCodigo.Text & ");"
'dbData.Execute (sSQL)

LimparObjetos_Produtos

If frmComp.Visible = True Then LimparGrid_Comp

DesabilitarFrames
DesabilitarBotoes
LimparGrid_Produtos
LimparObjeto_Gas
LimparGrid_Ref
LimparGrid_Comp
Mostrar_HistoricoQuant
End Sub

Private Sub cmdExibirPreco_Click()
Dim sSQL As String
Dim r As ADODB.Recordset

'Monta a consulta básica
sSQL = "SELECT * " & _
   "FROM produtos_precos "

'Define o filtro
If txtCodigo.Text = "" Then
   sSQL = sSQL & "WHERE 1 = 0 "
   
Else
   sSQL = sSQL & "WHERE (cod_produto = " & txtCodigo.Text & ") and (MONTH(data) = " & cboMesPreco.ListIndex + 1 & ") AND (YEAR(data) = " & cboAnoPreco & ")"
End If

'Monta a ordem de exibição
sSQL = sSQL & "ORDER BY codigo "

Set r = dbData.OpenRecordset(sSQL)
FormatarGrid_Precos r

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub cmdExibirQuant_Click()
Dim sSQL As String
Dim r As ADODB.Recordset

'Monta a consulta básica (mesma união de fontes de Mostrar_HistoricoQuant,
'aqui com filtro adicional de mês/ano)
sSQL = "SELECT mv.*, funcionario.NOME AS varNomeUsuario FROM (" & _
   "SELECT Produtos_Quant.codigo AS codigo, Produtos_Quant.Hora AS Hora, Produtos_Quant.DATA AS DATA, " & _
      "ABS(Produtos_Quant.QUANT) AS QUANT, Produtos_Quant.cod_usuario AS cod_usuario, " & _
      "Produtos_Quant.TIPO AS TIPO, Produtos_Quant.FORMA AS FORMA, Produtos_Quant.COD_ENTRADA AS COD_ENTRADA, " & _
      "Produtos_Quant.COD_PRODUTO AS COD_PRODUTO, produtos_entrada.NumeroNota AS NumeroNota " & _
      "FROM Produtos_Quant LEFT JOIN produtos_entrada ON Produtos_Quant.cod_entrada = produtos_entrada.codigo " & _
   "UNION ALL " & _
   "SELECT pedidos_itens.codigo, CASE WHEN pedidos.HORA_COMPRA = '00:00:00' THEN '' ELSE CONVERT(VARCHAR(8), pedidos.HORA_COMPRA) END, pedidos.DATA_COMPRA, pedidos_itens.quantidade, " & _
      "ISNULL(CONVERT(VARCHAR(10), pedidos.cod_funcionario), ''), " & _
      "'REMOÇÃO', 'VENDA', 0, pedidos_itens.cod_produto, CONVERT(VARCHAR(20), pedidos_itens.cod_pedido) " & _
      "FROM pedidos_itens INNER JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
      "WHERE (pedidos.CANCELADO = 0) AND (pedidos.tipo_pedido <> 'ORÇAMENTO') AND (pedidos.tipo_pagamento IN ('À Vista', 'À prazo')) AND (ISNULL(pedidos_itens.tipo_venda,'') <> 'OFICINA') " & _
   ") AS mv LEFT JOIN funcionario ON funcionario.CODIGO = mv.cod_usuario "

'Define o filtro
If txtCodigo.Text = "" Then
   sSQL = sSQL & "WHERE 1 = 0 "
Else
   sSQL = sSQL & "WHERE (mv.COD_PRODUTO = " & txtCodigo.Text & ") and (MONTH(mv.DATA) = " & cboMes.ListIndex + 1 & ") AND (YEAR(mv.DATA) = " & cboAnoCons & ")"
End If

'Monta a ordem de exibição
sSQL = sSQL & "ORDER BY mv.DATA "
Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Quant r
SomaQuantAdicao
SomaQuantRemocao

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub



Private Sub cmdImprimir_Click()
   Dim r As ADODB.Recordset
   Dim var_Impressora As String
   Dim oIni As ini
   
   Set oIni = New ini
   oIni.arquivo = appPathApp & "config.ini"
   
   var_Impressora = oIni.LerTexto("DADOS_IMPRESSORA", "impressora")
   
   Set oIni = Nothing
   
   Me.Hide
   
   Set r = dbData.OpenRecordset(printSQL)
   
   Dim cCfg As ConfigItem
   Dim tipoEmpresa As Integer
   Set cCfg = sysConfig("TIPO_EMPRESA")
   tipoEmpresa = cCfg.Value
   Set cCfg = Nothing
   
If tipoEmpresa = 4 Then
   Set REL_Prod_Cad_Imp.Relatorio.Recordset = r
   REL_Prod_Cad_Imp.rfTipo.Caption = lblProdutos.Caption
   'REL_Prod_Cad_Imp.rfITENS.Caption = lblTotalUnid.Caption
   REL_Prod_Cad_Imp.rfVENDA.Caption = lblValorTotal.Caption
   
   'REL_Produtos.Relatorio.NomeImpressora = var_Impressora
   REL_Prod_Cad_Imp.Relatorio.Ativar
   Unload REL_Prod_Cad_Imp
Else
   Set REL_Produtos.Relatorio.Recordset = r
   REL_Produtos.rfTipo.Caption = lblTipos.Caption
   REL_Produtos.rfITENS.Caption = lblProdutos.Caption
   REL_Produtos.rfVENDA.Caption = lblValorTotal.Caption
   REL_Produtos.rfCUSTO.Caption = lblValorTotalCusto.Caption
   REL_Produtos.rfData.Caption = Format(Date, "dd/mm/yyyy")
   REL_Produtos.rfHora.Caption = Format(Time(), "HH:MM:ss")
   'REL_Produtos.Relatorio.NomeImpressora = var_Impressora
   REL_Produtos.Relatorio.Ativar
   Unload REL_Produtos
End If
   Me.Show 1
End Sub

Private Sub cmdNovo_Click()
HabilitarFrames
vTipoEdicao = "Novo" 'desativei para teste
cmdNovo.Enabled = False
cmdSalvar.Enabled = True
cmdCancelar.Enabled = True
'vTipoEdicao = "Novo"
cmdExcluir.Enabled = False
frmGas.Visible = False

LimparObjetos_Produtos
LimparObjeto_Gas
LimparGrid_Ref
LimparGrid_Comp
txtCodigo.Text = "0"
'AutoNumeracao

'If Not Inserir_Dados Then
'   ShowMsg "Não foi possível cadastrar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
'   Exit Sub
'End If

If frmComp.Visible = True Then LimparGrid_Comp
SSTab2.Tab = 0
cboUnidMedida.Text = "UN"
cboUnidMedCX.Text = "CX"
txtQuant.Text = "0"
SelecionarNoCombo cboISCST, "99", True
PreencherCategoriaPadrao
txtEANCaixa.Text = ""
txtFracao.Text = "1"

'ALTERAR_CODBARRA = 0 (NÃO) trava o campo e ja gera o codigo
'sequencial na hora - antes so gerava ao perder o foco do campo
Dim oCfgCodBarra As ConfigItem
Set oCfgCodBarra = sysConfig("ALTERAR_CODBARRA")
If CBool(oCfgCodBarra.Value) = False Then
   txtCodBarra.Enabled = False

   txtCodBarra.Text = GerarProximoCodBarraAuto()
   txtEAN.Text = "SEM GTIN"
Else
   txtCodBarra.Enabled = True
   txtCodBarra.SetFocus
End If
Set oCfgCodBarra = Nothing
End Sub

Private Sub cmdRemoverComp_Click()
If cmdSalvar.Enabled = False And vTipoEdicao = "Novo" Then Exit Sub
On Error GoTo erro
Dim bRet As Boolean
Dim sSQL As String

If Not IsNumeric(Grid_Comp.TextMatrix(Grid_Comp.Row, 1)) = True Then GoSub erro
If MsgBox("Deseja remover o composto: " & Grid_Comp.TextMatrix(Grid_Comp.Row, 3) & " ?", vbYesNo + vbQuestion + vbDefaultButton2, "Aviso do Sistema") = vbNo Then Exit Sub

'Faz a exclusão usando o comando DELETE do SQL
sSQL = "DELETE FROM PRODUTOS_COMP WHERE CODIGO = " & Grid_Comp.TextMatrix(Grid_Comp.Row, 1) & " AND COD_PRODUTO = " & txtCodigo.Text
bRet = dbData.Execute(sSQL)
   
If Not bRet Then
   ShowMsg "Não foi possível excluir o registro.", vbCritical
   Exit Sub
End If
   
Mostrar_Comp

Exit Sub

erro:
MsgBox "Não existe nenhum acessório para ser excluido!", vbExclamation, "Aviso do Sistema"
Exit Sub
End Sub

Private Sub Mostrar_Comp()
If txtCodComp.Text = "" Then txtCodComp.Text = 0
    
Dim sSQL As String
Dim rs As ADODB.Recordset

'Monta a consulta básica
sSQL = "Select * FROM PRODUTOS_COMP WHERE COD_BARRA = '" & txtCodBarra.Text & "'"

Set rs = dbData.OpenRecordset(sSQL)

FormatarGrid_Comp rs

If rs.State <> 0 Then rs.Close
Set rs = Nothing
End Sub

Private Sub cmdRemoverReferencia_Click()
On Error GoTo erro

If Not IsNumeric(Grid_Referencia.TextMatrix(Grid_Referencia.Row, 1)) = True Then GoSub erro
If ShowMsg("Deseja remover a referência: " & Grid_Referencia.TextMatrix(Grid_Referencia.Row, 2) & " ?", vbYesNo + vbQuestion + vbDefaultButton2) = vbNo Then Exit Sub

dbData.Execute "DELETE FROM Produtos_Referencias WHERE (codigo = " & Grid_Referencia.TextMatrix(Grid_Referencia.Row, 1) & ") AND (cod_produto = " & txtCodigo.Text & ");"

MostrarGrid_Referencia
Exit Sub
   
erro:
   ShowMsg "Não existe nenhuma referência para ser excluida!", vbExclamation
   Exit Sub
End Sub

Private Sub FormatarGrid_Referencia_Desc(rTabela As ADODB.Recordset)
Dim i As Integer, j As Integer
Dim x As Integer

With Grid_Referencia_Desc
   .Clear
   .Cols = 3
   .rows = 2
   
   .ColWidth(0) = 0
   .ColWidth(1) = 0
   .ColWidth(2) = 1600
   
   .TextMatrix(0, 1) = "COD"
   .TextMatrix(0, 2) = "REFERÊNCIA"
   
   'colocar os cabeçalho em negrito
   For x = 0 To .Cols - 1
      .Col = x
      .Row = 0
      .CellFontBold = True
   Next
   
   'centralizar o titulo
   For j = 0 To .Cols - 1
      .Row = 0
      .Col = j
      .CellAlignment = flexAlignCenterCenter
   Next
   
   .Redraw = False
   
   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         
         .TextMatrix(.rows - 1, 1) = rTabela("CODIGO")
         .TextMatrix(.rows - 1, 2) = ValidateNull(rTabela("REFERENCIA"))
        
         rTabela.MoveNext
         .rows = .rows + 1
      Loop
   End If
   
   .Redraw = True
   .rows = .rows - 1
End With
End Sub
Private Sub FormatarGrid_Referencia(rTabela As ADODB.Recordset)
Dim i As Integer, j As Integer
Dim x As Integer

With Grid_Referencia
   .Clear
   .Cols = 3
   .rows = 2
   
   .ColWidth(0) = 0
   .ColWidth(1) = 0
   .ColWidth(2) = 1600
   
   .TextMatrix(0, 1) = "COD"
   .TextMatrix(0, 2) = "REFERÊNCIA"
   
   'colocar os cabeçalho em negrito
   For x = 0 To .Cols - 1
      .Col = x
      .Row = 0
      .CellFontBold = True
   Next
   
   'centralizar o titulo
   For j = 0 To .Cols - 1
      .Row = 0
      .Col = j
      .CellAlignment = flexAlignCenterCenter
   Next
   
   .Redraw = False
   
   If Not rTabela Is Nothing Then
      Do While Not rTabela.EOF
         
         .TextMatrix(.rows - 1, 1) = rTabela("CODIGO")
         .TextMatrix(.rows - 1, 2) = ValidateNull(rTabela("REFERENCIA"))
        
         rTabela.MoveNext
         .rows = .rows + 1
      Loop
   End If
   
   .Redraw = True
   .rows = .rows - 1
End With
End Sub


Private Sub cmdRepetir_Click()
txtMargemVP.Text = txtMargemVV.Text
txtMargemAV = txtMargemVV.Text
txtMargemAP = txtMargemVV.Text
CalcularPrecos
End Sub

Private Sub cmdSair_Click()
   Unload Me
End Sub

Private Sub cmdSalvar_Click()
Dim sSaveTag As String
Dim sSaveCat As String
sSaveTag = Trim(cboTAGs.Text)
sSaveCat = Trim(cboCategoria.Text)
If txtEAN.Text <> "" Then
    If Len(txtEAN.Text) < 6 Then MsgBox "O EAN não pode ser um codigo criado", vbInformation, "Aviso do Sistema": txtEAN.Text = "": Exit Sub
End If
If EANInvalidoNoCadastro() Then Exit Sub

If txtCodBarra.Text = "" Then MsgBox "Não será permitido cadastrar produto sem código de barra", vbInformation, "Aviso do Sistema": Exit Sub
If txtDescricao.Text = "" Then ShowMsg "Digite a Descrição do produto", vbInformation: txtDescricao.SetFocus: Exit Sub

'não permitir 2 produtos com a mesma descrição - exclui o proprio registro na edição
sSQL = "SELECT COUNT(*) AS vTotal FROM produtos WHERE descricao = '" & Replace(txtDescricao.Text, "'", "''") & "'"
If vTipoEdicao = "Edicao" And txtCodigo.Text <> "" Then sSQL = sSQL & " AND codigo <> " & txtCodigo.Text
Set r = dbData.OpenRecordset(sSQL)
If r("vTotal") > 0 Then
   ShowMsg "Já existe um produto cadastrado com essa descrição!", vbInformation
   txtDescricao.SetFocus
   Exit Sub
End If
If r.State <> 0 Then r.Close
Set r = Nothing

If cboUnidMedida.Text = "" Then ShowMsg "Digite a Unidade de medida do produto", vbInformation: cboUnidMedida.SetFocus: Exit Sub
If txtFracao.Text = "" Then ShowMsg "Digite a quantidade de produtos que vem na caixa do produto", vbInformation: txtFracao.SetFocus: Exit Sub
If Not ValidarEANCaixa() Then Exit Sub
If txtNCM.Text = "" Then ShowMsg "Digite o NCM do produto", vbInformation: txtNCM.SetFocus: Exit Sub
If cboCFOP.Text = "" Then ShowMsg "Digite o CFOP do produto", vbInformation: cboCFOP.SetFocus: Exit Sub
If cboCST.Text = "" Then ShowMsg "Digite o ICMS CST do produto", vbInformation: cboCST.SetFocus: Exit Sub

If ValidarCampos = False Then Exit Sub
If Not ConferirCFOPCST Then Exit Sub

If vTipoEdicao = "Novo" Or vTipoEdicao = "Duplicar" Then
    
    If txtMargemVV.Text = "" Or txtMargemVP.Text = "" Or txtMargemAV.Text = "" Or txtMargemAP.Text = "" Then
       ShowMsg "Produtos estão sem margens de vendas", vbInformation
       txtCusto.SetFocus
       Exit Sub
    End If
    
    'If txtCodBarra.Text = "" Then MsgBox "Não será permitido cadastrar produto sem código de barra", vbInformation, "Aviso do Sistema": Exit Sub
    
    AutoNumeracao
    
    'Faz a inserção de forma direta e verifica se houve algum erro
    If Not Inserir_Dados Then
       ShowMsg "Não foi possível cadastrar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
       Exit Sub
    End If
    
    Preco_Entrada
    Quant_Entrada
    
    'Mudar as referencias pra o codigo do produto criado
    dbData.Execute "UPDATE Produtos_Referencias SET cod_produto = " & txtCodigo.Text & " WHERE (cod_barra = '" & txtCodBarra.Text & "');"
    
    'Mudar as referencias pra o codigo do produto criado
    'dbData.Execute "Update tb1 " & _
                    "Set tb1.EAN=tb2.EAN, tb1.NCM=tb2.NCM, tb1.CFOP=tb2.CFOP, tb1.UnidadeComercial=tb2.Unid_medida, tb1.CST=tb2.icmsCST, tb1.PISCST=tb2.PISCST, tb1.COFINSCST=tb2.COFINSCST " & _
                    "FROM NotaFiscalItens as tb1 INNER JOIN NotaFiscal as tb0 ON tb1.CodigoNota = tb0 .CodigoNota INNER JOIN produtos as tb2 ON tb1.CodigoProduto = tb2 .CODIGO" & _
                    "WHERE (tb0 .Enviada = 0)"

    'Mudar as referencias pra o codigo do produto criado
    dbData.Execute "UPDATE Produtos_COMP SET cod_produto = " & txtCodigo.Text & " WHERE (cod_barra = '" & txtCodBarra.Text & "');"
    
    If chkCombustivel.Value = Checked Then
        If Not Inserir_Dados_Gas Then
           ShowMsg "Não foi possível cadastrar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
           Exit Sub
        End If
    End If
    
    LimparGrid_Produtos
    LimparObjeto_Gas
    Mostrar_HistoricoQuant
    LimparGrid_Ref
    LimparGrid_Comp
    
    DesabilitarFrames
    DesabilitarBotoes
    LimparObjetos_Produtos
ElseIf vTipoEdicao = "Edicao" Then
    'If txtEAN.Text <> "" Then
    '    If Len(txtEAN.Text) < 6 Then MsgBox "O EAN não pode ser um codigo criado", vbInformation, "Aviso do Sistema": txtEAN.Text = "": Exit Sub
    'End If
    
    If txtCodigo.Text = "" Then ShowMsg "FORMULÁRIO INCOMPLETO!" & vbCrLf & "Consulte o produto na guia CONSULTA.", vbInformation: Exit Sub
    
    If Not Atualizar_Dados Then
       ShowMsg "Não foi possível atualizar o registro." & vbCr & "Verifique os dados informados e tente novamente.", vbExclamation
       Exit Sub
    End If
    
    If chkFracionado.Value = Checked And cboProdutoFracionado.Text = "" Then ShowMsg "Você selecionou a opção de fracionamento de produto!." & vbCr & "Escolha um produto ou desmarque a opção.", vbExclamation: Exit Sub
    
    'alterar o nome dos produtos da tabela de entrada de pedidos
    dbData.Execute "UPDATE produtos_entrada_itens SET NomeProduto = '" & txtDescricao.Text & "' WHERE (CodigoProduto = " & txtCodigo.Text & ");"
    
    'alterar alguns campos da tabela TbNFCe_Itens
    dbData.Execute "UPDATE TbNFCe_Itens SET DescricaoProduto = '" & txtDescricao.Text & "', CodNcm = '" & txtNCM.Text & "', cfop = '" & cboCFOP.Text & "', ICMSCST = '" & cboCST.Text & "', CodBarras = '" & txtEAN.Text & "' WHERE (IDProduto = " & txtCodigo.Text & ");"
    
    'alterar alguns campos da tabela NotaFiscalItens
    'dbData.Execute "UPDATE NotaFiscalItens SET NomeProduto = '" & txtDescricao.Text & "', NCM = '" & txtNCM.Text & "', EAN = '" & txtEAN.Text & "'  WHERE (CodigoProduto = " & txtCodigo.Text & ");"
    dbData.Execute "Update tb1 " & _
                "Set tb1.NomeProduto = tb2.DESCRICAO, tb1.EAN = tb2.EAN, tb1.NCM = tb2.NCM, tb1.CFOP = tb2.CFOP, tb1.UnidadeComercial = tb2.Unid_medida, tb1.CST = tb2.icmsCST, tb1.PISCST = tb2.PISCST, tb1.COFINSCST = tb2.COFINSCST " & _
                "FROM NotaFiscalItens as tb1 INNER JOIN NotaFiscal as tb0 ON tb1.CodigoNota = tb0 .CodigoNota INNER JOIN produtos as tb2 ON tb1.CodigoProduto = tb2.CODIGO " & _
                "WHERE (tb0.Enviada = 0)"
     
    DesabilitarFrames
    DesabilitarBotoes
    LimparObjetos_Produtos
    Mostrar_Precos
    Mostrar_HistoricoQuant
    LimparObjeto_Gas
    LimparGrid_Ref
    LimparGrid_Comp
    SSTab2.Tab = 0
    cmdExibir_Click
End If
If Len(sSaveTag) > 0 And Len(sSaveCat) > 0 Then
   Dim rAutoTag As ADODB.Recordset
   Dim lCatID As Long
   RsOpen rAutoTag, "SELECT ID_Categoria FROM Categorias WHERE Categoria = '" & Replace(sSaveCat, "'", "''") & "'"
   If Not rAutoTag.EOF Then lCatID = CLng(rAutoTag("ID_Categoria"))
   If rAutoTag.State <> 0 Then rAutoTag.Close
   If lCatID > 0 Then
      RsOpen rAutoTag, "SELECT COUNT(*) AS qtd FROM Categorias_Tags WHERE Tags = '" & Replace(sSaveTag, "'", "''") & "' AND ID_Categoria = " & lCatID
      If Not rAutoTag.EOF Then
         If CLng(rAutoTag("qtd")) = 0 Then
            dbData.Execute "INSERT INTO Categorias_Tags (Tags, ID_Categoria) VALUES ('" & Replace(sSaveTag, "'", "''") & "', " & lCatID & ");"
         End If
      End If
      If rAutoTag.State <> 0 Then rAutoTag.Close
   End If
End If
End Sub

Private Sub Text2_Change()

End Sub


Private Sub Text3_Change()

End Sub

Private Sub Text3_GotFocus()

End Sub



Private Sub AtualizarCargaReforma()
    Dim dCBS As Double
    Dim dIBSUF As Double
    Dim dIBSMun As Double
    Dim dIS As Double
    Dim dIBS As Double
    Dim dTotal As Double
    dIBS = dIBSUF + dIBSMun
    dTotal = dCBS + dIBS + dIS
    lblInformativo.Caption = "Reforma: CBS " & Format(dCBS, "0.00") & "% + IBS " & Format(dIBS, "0.00") & "% + IS " & Format(dIS, "0.00") & "% = " & Format(dTotal, "0.00") & "% total"
End Sub

Public Sub SomenteNumeros(KeyAscii As Integer)
    ' Permite números (0-9), Backspace (8) e Vírgula (44)
    If Not (KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 44) Then
        KeyAscii = 0
    End If
End Sub

' Exemplo de uso no evento do TextBox:
Private Sub cmdExibir_Click()
Dim sSQL As String
Dim r As ADODB.Recordset

Dim tipoEmpresa As Integer
            
Set cCfg = sysConfig("TIPO_EMPRESA")
tipoEmpresa = cCfg.Value
Set cCfg = Nothing

Dim varProdutoHabilitado As String

If cboCriterios.Text = "TODOS" Or cboCriterios.Text = "DESCRIÇÃO" Or _
   cboCriterios.Text = "CÓD. BARRA" Or cboCriterios.Text = "CATEGORIA" Or _
   cboCriterios.Text = "REFERÊNCIA" Then
    If optDesabilitados.Value = True Then
        varProdutoHabilitado = "produtos.ativo = 0 and "
    ElseIf optHabilitado.Value = True Then
        varProdutoHabilitado = "produtos.ativo = 1 and "
    Else
        varProdutoHabilitado = "produtos.codigo > 1 and "
    End If
Else
        varProdutoHabilitado = "produtos.codigo > 1 and "
End If

If cboCriterios.Text = "TODOS" Or cboCriterios.Text = "CATEGORIA" Then
    If optMostrarQuant.Value = True Then
        varTipoMostrar = "  produtos.quant_estoque > 0 AND "
    ElseIf optMostrarNegativos.Value = True Then
        varTipoMostrar = "  produtos.quant_estoque < 0 AND "
    ElseIf optMostrarZerados.Value = True Then
        varTipoMostrar = "  produtos.quant_estoque = 0 AND "
    ElseIf optMostrarTodos.Value = True Then
        varTipoMostrar = " "
    End If
Else
        varTipoMostrar = "produtos.codigo > 1 and "
End If

Dim vDescricao As String
vDescricao = ""

If optCompleto.Value = True Then
    vDescricao = "(produtos.descricao = '" & cboConsProduto.Text & "')"
ElseIf optPorIniciais.Value = True Then
    vDescricao = "(produtos.descricao  LIKE '" & cboConsProduto.Text & "%')"   'wildcard estava no lado errado - 'Iniciais' buscava quem TERMINA com o texto, nao quem COMECA
ElseIf optPorPalavra.Value = True Then
    vDescricao = "(produtos.descricao  LIKE  '%" & cboConsProduto.Text & "%')"
ElseIf optPalavrasDuplas.Value = True Then
    Dim aPalavras() As String
    Dim iPal As Integer
    Dim sPartes As String
    aPalavras = Split(Trim(cboConsProduto.Text), " ")
    sPartes = ""
    For iPal = 0 To UBound(aPalavras)
        If Trim(aPalavras(iPal)) <> "" Then
            If sPartes <> "" Then sPartes = sPartes & " AND "
            sPartes = sPartes & "(produtos.descricao LIKE '%" & Trim(aPalavras(iPal)) & "%')"
        End If
    Next iPal
    If sPartes <> "" Then vDescricao = "(" & sPartes & ")"
End If

'If tipoEmpresa = 4 Then   'sapataria
'       'INDICE
'       Dim var_Criterio As String
'       var_Criterio = ""
'       var_Criterio = var_Criterio & IIf(ckkORDRef.Value, IIf(var_Criterio <> "", ", ", "") & "produtos.ref", "")
'       var_Criterio = var_Criterio & IIf(ckkORDDesc.Value, IIf(var_Criterio <> "", ", ", "") & "produtos.descricao", "")
'       var_Criterio = var_Criterio & IIf(ckkORDFab.Value, IIf(var_Criterio <> "", ", ", "") & "produtos.fabricante", "")
'       var_Criterio = var_Criterio & IIf(ckkORDTam.Value, IIf(var_Criterio <> "", ", ", "") & "produtos.tamanho", "")
'       var_Criterio = var_Criterio & IIf(ckkORDLinha.Value, IIf(var_Criterio <> "", ", ", "") & "produtos.categoria", "")
'       var_Criterio = var_Criterio & IIf(ckkORDQuant.Value, IIf(var_Criterio <> "", ", ", "") & "produtos.quant_estoque", "")
       
'       If var_Criterio <> "" Then var_Criterio = " ORDER BY " & var_Criterio
       
'   If chkTodos.Value = Checked Then
'       sSQL = "SELECT DISTINCT produtos.ref AS var_Ref, produtos.fabricante AS var_Fab, produtos.tamanho AS var_Tam, produtos.categoria AS var_linha, produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Prat, produtos.unid_medida AS var_Med, " & _
'         "produtos.quant_estoque AS var_Quant, (SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) AS venda " & _
'         "FROM produtos  " & _
'         "WHERE (produtos.codigo <> 1) " & varTipoMostrar & " " & var_Criterio
      
'      Set r = dbData.OpenRecordset(sSQL)
'      FormatarGrid_Produtos r
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
       
'   ElseIf chkProduto.Value = Checked Then
'       sSQL = "SELECT produtos.ref AS var_Ref, produtos.fabricante AS var_Fab, produtos.tamanho AS var_Tam, produtos.categoria AS var_linha, produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Prat, produtos.unid_medida AS var_Med, " & _
'         "produtos.quant_estoque AS var_Quant, ((SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) * produtos.quant_estoque) as var_Total, (SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) AS venda " & _
'         "FROM produtos  " & _
'         "WHERE (produtos.descricao = '" & cboConsProdutoRoupas.Text & "') AND (produtos.codigo <> 1) " & varTipoMostrar & " " & var_Criterio
      
'      Set r = dbData.OpenRecordset(sSQL)
'      FormatarGrid_Produtos r
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
       
'   ElseIf chkCodBarra.Value = Checked Then
'       sSQL = "SELECT produtos.ref AS var_Ref, produtos.fabricante AS var_Fab, produtos.tamanho AS var_Tam, produtos.categoria AS var_linha, produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Prat, produtos.unid_medida AS var_Med, " & _
'         "produtos.quant_estoque AS var_Quant, (SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) AS venda " & _
'         "FROM produtos  " & _
'         "WHERE (produtos.cod_barra = '" & txtConsCodBarra.Text & "') AND (produtos.codigo <> 1) " & var_Criterio
      
'      Set r = dbData.OpenRecordset(sSQL)
'      FormatarGrid_Produtos r
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
      
'   ElseIf chkFab.Value = Checked Then
'       sSQL = "SELECT produtos.ref AS var_Ref, produtos.fabricante AS var_Fab, produtos.tamanho AS var_Tam, produtos.categoria AS var_linha, produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Prat, produtos.unid_medida AS var_Med, " & _
'         "produtos.quant_estoque AS var_Quant, (SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) AS venda " & _
'         "FROM produtos  " & _
'         "WHERE (produtos.fabricante = '" & cboConsFab.Text & "') AND (produtos.codigo <> 1) " & var_Criterio
      
'      Set r = dbData.OpenRecordset(sSQL)
'      FormatarGrid_Produtos r
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
      
'   ElseIf chkRef.Value = Checked And chkTam.Value = Unchecked Then
'       sSQL = "SELECT produtos.ref AS var_Ref, produtos.fabricante AS var_Fab, produtos.tamanho AS var_Tam, produtos.categoria AS var_linha, produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Prat, produtos.unid_medida AS var_Med, " & _
'         "produtos.quant_estoque AS var_Quant, (SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) AS venda " & _
'         "FROM produtos  " & _
'         "WHERE (produtos.ref = '" & cboConsRef.Text & "') AND (produtos.codigo <> 1) " & var_Criterio
      
'      Set r = dbData.OpenRecordset(sSQL)
'      FormatarGrid_Produtos r
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
      
'   ElseIf chkTam.Value = Checked And chkRef.Value = Unchecked Then
'       sSQL = "SELECT produtos.ref AS var_Ref, produtos.fabricante AS var_Fab, produtos.tamanho AS var_Tam, produtos.categoria AS var_linha, produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Prat, produtos.unid_medida AS var_Med, " & _
'         "produtos.quant_estoque AS var_Quant, (SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) AS venda " & _
'         "FROM produtos  " & _
'         "WHERE (produtos.tamanho = '" & cboConsTam.Text & "') AND (produtos.codigo <> 1) " & var_Criterio
      
'      Set r = dbData.OpenRecordset(sSQL)
'      FormatarGrid_Produtos r
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
   
'   ElseIf chkTam.Value = Checked And chkRef.Value = Checked Then
'       sSQL = "SELECT produtos.ref AS var_Ref, produtos.fabricante AS var_Fab, produtos.tamanho AS var_Tam, produtos.categoria AS var_linha, produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Prat, produtos.unid_medida AS var_Med, " & _
'         "produtos.quant_estoque AS var_Quant, (SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) AS venda " & _
'         "FROM produtos  " & _
'         "WHERE (produtos.ref = '" & cboConsRef.Text & "') and (produtos.tamanho = '" & cboConsTam.Text & "') AND (produtos.codigo <> 1) " & var_Criterio
      
'      Set r = dbData.OpenRecordset(sSQL)
'      FormatarGrid_Produtos r
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
      
'   ElseIf chkLinha.Value = Checked Then
'       sSQL = "SELECT produtos.ref AS var_Ref, produtos.fabricante AS var_Fab, produtos.tamanho AS var_Tam, produtos.categoria AS var_linha, produtos.codigo AS var_codEnt, produtos.cod_barra AS var_CodBarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Prat, produtos.unid_medida AS var_Med, " & _
'         "produtos.quant_estoque AS var_Quant, (SELECT TOP 1 produtos_entrada_itens.venda FROM produtos_entrada_itens " & _
'         "LEFT JOIN produtos_entrada ON produtos_entrada_itens.codigo_entrada = produtos_entrada.codigo " & _
'         "WHERE produtos_entrada_itens.codigo_produto = produtos.codigo ORDER BY " & _
'         "produtos_entrada_itens.CODIGO DESC) AS venda " & _
'         "FROM produtos  " & _
'         "WHERE (produtos.categoria = '" & cboConsLinha.Text & "') AND (produtos.codigo <> 1) " & var_Criterio
      
'      Set r = dbData.OpenRecordset(sSQL)
'      FormatarGrid_Produtos r
'      If r.State <> 0 Then r.Close
'      Set r = Nothing
'
'   End If
   
'   If chkTodos.Value = False Then
'      cboConsProduto.SelStart = 0
'      cboConsProduto.SelLength = Len(cboConsProduto)
'   End If

'Else  '..............outros tipos de empresa

   'Indice
   Dim INDICE As String
   If cboOrdem.Text = "CÓD. BARRA" Then
      INDICE = "produtos.cod_barra "
   ElseIf cboOrdem.Text = "DESCRIÇÃO" Then
      INDICE = "produtos.descricao "
   ElseIf cboOrdem.Text = "VENDA" Then
      INDICE = "venda "
   ElseIf cboOrdem.Text = "CUSTO" Then
      INDICE = "Custo "
   ElseIf cboOrdem.Text = "FABRICANTE" Then
      INDICE = "produtos.fabricante "
   Else
      INDICE = "produtos.descricao "
   End If

   'Indice2
   Dim INDICE2 As String
   If cboOrdem2.Text = "ASC" Then
      INDICE2 = "ASC;"
   ElseIf cboOrdem2.Text = "DESC" Then
      INDICE2 = "DESC;"
   Else
      INDICE2 = "ASC;"
   End If

    Dim vUltimoValorVenda As String     '===================TER QUE COLOCAR DEPOIS PARA TODOS OS TIPOS DE VENDAS
    
    If optComPreco.Value = True Then
        vUltimoValorVenda = " (SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) > 0 "
    ElseIf optSemPreco.Value = True Then
        vUltimoValorVenda = " (SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) = 0"
    ElseIf optTodosPreco.Value = True Then
        vUltimoValorVenda = " 1=1 "
    End If
   
   'Monta a consulta básica para não repetir várias linhas
   If vMultiplasRef = "SIM" Then
    sSQL = "SELECT DISTINCT produtos.codigo AS varCodProd, produtos.ref AS var_Ref, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Local, " & _
      "produtos.fabricante AS var_fab, produtos.NCM AS var_NCM, produtos.CFOP AS var_CFOP, produtos.unid_medida AS var_med, produtos.quant_estoque AS var_quant, " & _
      "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS Custo, " & _
      "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, (CASE WHEN ATIVO = 1 THEN 'ATIVO' ELSE 'DESATIVO' END) as vAtivo " & _
      "FROM  produtos  LEFT OUTER JOIN Produtos_Referencias ON produtos.CODIGO = Produtos_Referencias.COD_PRODUTO " & _
      "WHERE " & varProdutoHabilitado & " " & varTipoMostrar & " " & vUltimoValorVenda & "  and "
    Else
        sSQL = "SELECT DISTINCT produtos.codigo AS varCodProd, produtos.ref AS var_Ref, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, produtos.PRATELEIRA AS var_Local, " & _
      "produtos.fabricante AS var_fab, produtos.NCM AS var_NCM, produtos.CFOP AS var_CFOP, produtos.unid_medida AS var_med, produtos.quant_estoque AS var_quant, " & _
      "(SELECT TOP 1 Produtos_Precos.CUSTO FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS Custo, " & _
      "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, (CASE WHEN ATIVO = 1 THEN 'ATIVO' ELSE 'DESATIVO' END) as vAtivo " & _
      "FROM produtos " & _
      "WHERE " & varProdutoHabilitado & " " & varTipoMostrar & " " & vUltimoValorVenda & "  and "
    End If

   Dim sConsProd As String
   sConsProd = Replace(Replace(Trim(cboConsProduto.Text), Chr(160), ""), " ", "")
   If cboCriterios.Text = "NCM" Then
       Dim sNCMfilt As String, iNCMfilt As Integer
       sNCMfilt = ""
       For iNCMfilt = 1 To Len(sConsProd)
           If Mid(sConsProd, iNCMfilt, 1) >= "0" And Mid(sConsProd, iNCMfilt, 1) <= "9" Then
               sNCMfilt = sNCMfilt & Mid(sConsProd, iNCMfilt, 1)
           End If
       Next iNCMfilt
       sConsProd = sNCMfilt
   End If

   If cboCriterios.Text = "CÓD. BARRA" Then
        'cboConsProduto = Replace(cboConsProduto.Text, " ", "")
        If Len(cboConsProduto) < 13 And cboConsProduto.Text <> "" Then
            If Len(cboConsProduto) < 6 Then
                cboConsProduto.Text = Format(cboConsProduto.Text, "00000")
            Else
                cboConsProduto.Text = cboConsProduto.Text
            End If
        End If
      'filtro vazio virava EANCaixa = '' e trazia a tabela inteira (estourava a memoria do grid)
      If sConsProd = "" Then
         sSQL = sSQL & "(1 = 0) ORDER BY " & INDICE
      Else
         sSQL = sSQL & "((produtos.cod_barra = '" & sConsProd & "') OR (produtos.EANCaixa = '" & sConsProd & "')) AND (produtos.codigo <> 1) ORDER BY " & INDICE
      End If
      Set r = dbData.OpenRecordset(sSQL)
      FormatarGrid_Produtos r
      If r.State <> 0 Then r.Close
      Set r = Nothing
   
   ElseIf cboCriterios.Text = "TODOS" Then
      'sSQL = sSQL & "(produtos.codigo <> 1) ORDER BY produtos.codigo"
      sSQL = sSQL & " (produtos.codigo <> 1) ORDER BY " & INDICE & " " & INDICE2 & " "
      'Debug.Print sSQL
      Set r = dbData.OpenRecordset(sSQL)
      FormatarGrid_Produtos r
      If r.State <> 0 Then r.Close
      Set r = Nothing
   
   ElseIf cboCriterios.Text = "CATEGORIA" Then
      sSQL = sSQL & "(produtos.categoria = '" & cboConsProduto.Text & "') AND (produtos.codigo <> 1) ORDER BY " & INDICE
      Set r = dbData.OpenRecordset(sSQL)
      FormatarGrid_Produtos r
      If r.State <> 0 Then r.Close
      Set r = Nothing

   ElseIf cboCriterios.Text = "REFERÊNCIA" Then
    If vMultiplasRef = "NÃO" Then
      sSQL = sSQL & "(produtos.ref = '" & cboConsProduto.Text & "') AND (produtos.codigo <> 1) ORDER BY " & INDICE
    Else
      sSQL = sSQL & "(Produtos_Referencias.REFERENCIA = '" & cboConsProduto.Text & "') AND (produtos.codigo <> 1) ORDER BY " & INDICE
    End If
      Set r = dbData.OpenRecordset(sSQL)
      FormatarGrid_Produtos r
      If r.State <> 0 Then r.Close
      Set r = Nothing
   
   ElseIf cboCriterios.Text = "DESCRIÇÃO" Then
      'escolher o criterio ja dispara a busca: com o filtro vazio, LIKE '%%' trazia a tabela inteira e travava a tela
      If Trim(cboConsProduto.Text) = "" Then vDescricao = "(1 = 0)"
      sSQL = sSQL & "(produtos.codigo <> 1) and " & vDescricao & " ORDER BY " & INDICE
      Set r = dbData.OpenRecordset(sSQL)
      FormatarGrid_Produtos r
      If r.State <> 0 Then r.Close
      Set r = Nothing

   ElseIf cboCriterios.Text = "FABRICANTE" Then
      sSQL = sSQL & "(produtos.fabricante = '" & cboConsProduto.Text & "') AND (produtos.codigo <> 1) ORDER BY " & INDICE
      Set r = dbData.OpenRecordset(sSQL)

      FormatarGrid_Produtos r
      If r.State <> 0 Then r.Close
      Set r = Nothing
      
   ElseIf cboCriterios.Text = "NCM" Then
      sSQL = sSQL & "(produtos.NCM = '" & sConsProd & "') AND (produtos.codigo <> 1) ORDER BY " & INDICE
      Set r = dbData.OpenRecordset(sSQL)

      FormatarGrid_Produtos r
      If r.State <> 0 Then r.Close
      Set r = Nothing
   End If
   
   If cboCriterios.Text = "TODOS" Then
      SelectControl cboConsProduto
   End If
'End If

'Debug.Print sSQL
printSQL = sSQL
End Sub



Private Sub Form_Load()
'Importar planilha de produtos: só o usuário 1 (programador)
cmdImportar.Enabled = (vCodFunc = 1)
SSTab1.Tab = 0
SSTab2.Tab = 0
LimparGrid_Produtos
LimparObjeto_Gas
Mostrar_HistoricoQuant
Mostrar_Precos

Dim vUsarOS As Boolean
vTipoEdicao = ""

Set oCfg = sysConfig("OS")    'Recupera a config deseja
bStatus = CBool(oCfg.Value)   'Converte o valor para booleano
Set oCfg = Nothing            'Destroi o objeto

If bStatus = True Then
    Set oCfg = sysConfig("TIPO_OS")
    vTipoOS = oCfg.Value
    Set oCfg = Nothing
    
    Dim vTabelaServico As String
    If vTipoOS = "Automóveis" Or vTipoOS = "Motocicletas" Then
        frmComp.Visible = True
        frmReferencia.Visible = True
    Else
        frmComp.Visible = False
        frmReferencia.Visible = False
    End If
Else
    frmComp.Visible = False
    frmReferencia.Visible = False
End If

Set cCfg = sysConfig("TIPO_EMPRESA")
tipoEmpresa = cCfg.Value
Set cCfg = Nothing

'If tipoEmpresa = 4 Then
      'frmCriterioRoupas.Visible = True
      'frmOrdemRoupas.Visible = True
      'frmFiltroRoupas.Visible = True
      'Label3.Caption = "Linha"
      'frmComp.Visible = True
'ElseIf tipoEmpresa = 5 Then
'      frmCriterios.Visible = True
'      frmOrdemComum.Visible = True
'      frmFiltroComum.Visible = True
'      Label3.Caption = "Categoria"
'      'frmComp.Visible = True
'Else
      frmCriterios.Visible = True
      frmOrdemComum.Visible = True
      frmFiltroComum.Visible = True
      Label3.Caption = "Categoria"
'      'frmComp.Visible = False
'End If

'If Tela_Principal.txtNivel.Text <> "1" Then chkAtivo.Enabled = False: Exit Sub

'If Tela_Principal.txtNivel.Text <> "1" Then
'   frmEstoque.Visible = False
'   frmCompra.Visible = False
'   frmVenda.Visible = False
'Else
'   frmEstoque.Visible = True
'   frmCompra.Visible = True
'   frmVenda.Visible = True
'End If

Set cCfg = sysConfig("MULTIPLASREF")
vMultiplasRef = cCfg.Value
Set cCfg = Nothing

If vMultiplasRef = "SIM" Then
    frmReferencia.Visible = True
    lblRef.Visible = False
    txtRef.Visible = False
Else
    frmReferencia.Visible = False
    lblRef.Visible = True
    txtRef.Visible = True
End If

optCompleto.Visible = False
optPorIniciais.Visible = False
optPorPalavra.Visible = False
optPalavrasDuplas.Visible = False

    ' Preenche as unidades apenas no início
    With cboUnidMedida
        .Clear
        .AddItem "BJ": .AddItem "CT": .AddItem "CX": .AddItem "DI"
        .AddItem "DZ": .AddItem "EX": .AddItem "FD": .AddItem "GL"
        .AddItem "GR": .AddItem "KG": .AddItem "M":  .AddItem "M2"
        .AddItem "M3": .AddItem "ML": .AddItem "PA": .AddItem "PC"
        .AddItem "PO": .AddItem "PT": .AddItem "SC": .AddItem "UN"
    End With

    ' Unidade de medida da CAIXA - so unidades de volume grande/atacado (sem UN/KG/GR/M/ML)
    With cboUnidMedCX
        .Clear
        .AddItem "BJ": .AddItem "CT": .AddItem "CX": .AddItem "DI"
        .AddItem "DZ": .AddItem "EX": .AddItem "FD": .AddItem "GL"
        .AddItem "PA": .AddItem "PT": .AddItem "SC"
    End With

DesabilitarFrames
DesabilitarBotoes
cboCriterios.Text = "TODOS"
StatusBar1.Panels(3).Text = Format(Date, "dd/mm/yy")

'ver o regime da empresa (DESATIVEI para ver se iria fazer falta o pAliqUF)
'sSQL = "SELECT CRT, pAliqUF FROM empresa"
'Set r = dbData.OpenRecordset(sSQL)

'If Not r.EOF Then
'    var_CRT = IIf(IsNull(r!CRT), 1, r!CRT)
'    var_AliqInterna = IIf(IsNull(r!pAliqUF), 0, r!pAliqUF)
'Else
'    var_CRT = 1 ' Valor padrão caso a tabela esteja vazia
'    var_AliqInterna = FormatNumber(0, 2)
'End If




' Fazemos um INNER JOIN entre a Empresa e a tabela de Alíquotas pela UF
sSQL = "SELECT E.CRT, E.RegimeTributario, E.ESTADO, T.AliquotaInterna " & _
       "FROM Empresa E " & _
       "LEFT JOIN TribRegraDifalUF T ON E.ESTADO = T.UF_Destino"   'LEFT JOIN - CRT/Regime da empresa nao pode depender de existir regra de DIFAL pra UF
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    var_CRT = IIf(IsNull(r!CRT), 1, r!CRT)
    var_Regime = IIf(IsNull(r!RegimeTributario), 1, r!RegimeTributario)
    'CRT 2 (Simples - excesso de sublimite) e 4 (MEI) tambem sao Simples Nacional: CFOP/CSOSN iguais ao CRT 1.
    'Sem isto o combo de CFOP ficava vazio para MEI.
    If var_CRT = 2 Or var_CRT = 4 Then var_CRT = 1
    var_UF_Empresa = IIf(IsNull(r!Estado), "", r!Estado)
    
    ' Aqui está o valor que você precisava:
    var_AliqInterna = IIf(IsNull(r!AliquotaInterna), 0, r!AliquotaInterna)
Else
    ' Valores padrão caso não encontre ou a UF não esteja na tabela de tributação
    var_CRT = 1
    var_Regime = 1
    var_AliqInterna = 18 ' Padrão genérico se falhar
End If

r.Close
Set r = Nothing


'AGORA CHAMA O PREENCHIMENTO DO COMBO
Call PopularModalidades
Call PreencherCFOP
Call PreencheIBSCBS
Call PreencheSimplesProduto

'muda o label
If var_CRT = 1 Then
    Label31.Caption = "CSOSN"
ElseIf var_CRT = 3 Then
    Label31.Caption = "ICMS CST"
End If
Set moCombo = New cComboHelper
End Sub
Private Sub PreencherCFOP()
    cboCFOP.Clear

    ' Usamos var_CRT para saber se é Simples (1) ou var_Regime para saber se é Normal (3 ou 4)
    ' No seu SQL anterior, var_CRT identifica o regime tributário para o e-Social/NFe
    
    If var_CRT = 1 Then
        ' --- SIMPLES NACIONAL ---
        cboCFOP.AddItem "5102" ' Revenda
        cboCFOP.AddItem "5101" ' Fabricação
        cboCFOP.AddItem "5405" ' Revenda ST (Substituído - já pago)
        cboCFOP.AddItem "5403" ' Venda ST (Substituto - retendo agora)
        
    ElseIf var_CRT = 3 Then
        ' --- REGIME NORMAL (Lucro Presumido ou Real) ---
        cboCFOP.AddItem "5102" ' Revenda
        cboCFOP.AddItem "5101" ' Fabricação
        cboCFOP.AddItem "5401" ' Venda ST (Industrial/Substituto)
        cboCFOP.AddItem "5403" ' Venda ST (Comercial/Substituto)
        cboCFOP.AddItem "5405" ' Revenda ST (Substituído)
        cboCFOP.AddItem "5949" ' Outras Saídas
    End If

    ' Seleciona o primeiro por padrão para não ficar vazio
    If cboCFOP.ListCount > 0 Then cboCFOP.ListIndex = 0
End Sub
Private Sub SomaQuantRemocao()
   On Error GoTo errorhandeler
   Dim soma As Currency
   Dim i As Integer
   
   soma = 0
   With Grid_Quant
      For i = 1 To .rows - 1
         If .TextMatrix(i, 7) = "REMOÇÃO" And IsNumeric(.TextMatrix(i, 9)) Then
            soma = soma + CCur(.TextMatrix(i, 9))
         End If
      Next
   End With
   
   lblQuantRemocao.Caption = soma
   
errorhandeler:
End Sub
Private Sub SomaQuantAdicao()
   On Error GoTo errorhandeler
   Dim soma As Currency
   Dim i As Integer
   
   soma = 0
   With Grid_Quant
      For i = 1 To .rows - 1
         If .TextMatrix(i, 7) = "ADIÇÃO" And IsNumeric(.TextMatrix(i, 9)) Then
            soma = soma + CCur(.TextMatrix(i, 9))
         End If
      Next
   End With
   
   lblQuantAdicao.Caption = soma
   
errorhandeler:
End Sub

Private Sub Mostrar_Precos()
Dim sSQL As String
Dim r As ADODB.Recordset

'Monta a consulta básica
sSQL = "SELECT * " & _
   "FROM produtos_precos "

'Define o filtro
If txtCodigo.Text = "" Then
   sSQL = sSQL & "WHERE 1 = 0 "
   
Else
   sSQL = sSQL & "WHERE (cod_produto = " & txtCodigo.Text & ") "
End If

'Monta a ordem de exibição
sSQL = sSQL & "ORDER BY codigo "

Set r = dbData.OpenRecordset(sSQL)
FormatarGrid_Precos r

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub Mostrar_HistoricoQuant()
Dim sSQL As String
Dim r As ADODB.Recordset

'Monta a consulta básica - une Produtos_Quant (CADASTRO/ENTRADA/AJUSTE/
'SAÍDA, já logados ali) com VENDA (pedidos/pedidos_itens, que não tem
'log em Produtos_Quant - mesmo filtro usado em Vendas_Consulta_
'PorProdutos.frm e em Saida_Consulta_PorProdutos.frm). ABS() no QUANT
'mantém a convenção já usada aqui (quantidade sempre positiva, TIPO
'que indica ADIÇÃO/REMOÇÃO)
sSQL = "SELECT mv.*, funcionario.NOME AS varNomeUsuario FROM (" & _
   "SELECT Produtos_Quant.codigo AS codigo, Produtos_Quant.Hora AS Hora, Produtos_Quant.DATA AS DATA, " & _
      "ABS(Produtos_Quant.QUANT) AS QUANT, Produtos_Quant.cod_usuario AS cod_usuario, " & _
      "Produtos_Quant.TIPO AS TIPO, Produtos_Quant.FORMA AS FORMA, Produtos_Quant.COD_ENTRADA AS COD_ENTRADA, " & _
      "Produtos_Quant.COD_PRODUTO AS COD_PRODUTO, produtos_entrada.NumeroNota AS NumeroNota " & _
      "FROM Produtos_Quant LEFT JOIN produtos_entrada ON Produtos_Quant.cod_entrada = produtos_entrada.codigo " & _
   "UNION ALL " & _
   "SELECT pedidos_itens.codigo, CASE WHEN pedidos.HORA_COMPRA = '00:00:00' THEN '' ELSE CONVERT(VARCHAR(8), pedidos.HORA_COMPRA) END, pedidos.DATA_COMPRA, pedidos_itens.quantidade, " & _
      "ISNULL(CONVERT(VARCHAR(10), pedidos.cod_funcionario), ''), " & _
      "'REMOÇÃO', 'VENDA', 0, pedidos_itens.cod_produto, CONVERT(VARCHAR(20), pedidos_itens.cod_pedido) " & _
      "FROM pedidos_itens INNER JOIN pedidos ON pedidos_itens.cod_pedido = pedidos.cod_pedido " & _
      "WHERE (pedidos.CANCELADO = 0) AND (pedidos.tipo_pedido <> 'ORÇAMENTO') AND (pedidos.tipo_pagamento IN ('À Vista', 'À prazo')) AND (ISNULL(pedidos_itens.tipo_venda,'') <> 'OFICINA') " & _
   ") AS mv LEFT JOIN funcionario ON funcionario.CODIGO = mv.cod_usuario "

'Define o filtro
If txtCodigo.Text = "" Then
   sSQL = sSQL & "WHERE 1 = 0 "
Else
   sSQL = sSQL & "WHERE (mv.COD_PRODUTO = " & txtCodigo.Text & ") "
End If

'Monta a ordem de exibição
sSQL = sSQL & "ORDER BY mv.DATA, mv.Hora "
Debug.Print sSQL
Set r = dbData.OpenRecordset(sSQL)

FormatarGrid_Quant r
SomaQuantAdicao
SomaQuantRemocao

If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set moCombo = Nothing
End Sub

Private Sub Grid_Click()
i = Grid.Row
If Grid.TextMatrix(i, 12) = "ATIVO" Then
    cmdDesativar.Caption = "Desativar"
Else
    cmdDesativar.Caption = "Ativar"
End If

End Sub

Private Sub Grid_DblClick()
'SSTab1.Tab = 0
'cmdNovo.Enabled = False
'cmdSalvar.Enabled = False
'cmdCancelar.Enabled = False
'cmdAlterar.Enabled = True
'cmdExcluir.Enabled = True
'txtCodigo.Text = ""
''vModoEdicao = True
'txtCodigo.Text = (Grid.TextMatrix(Grid.Row, 1))
End Sub

Private Sub Grid_Estoque_DblClick()
   Me.Hide
   'PRODUTOS_ENTRADA.Show
   'PRODUTOS_ENTRADA.frmPrincipal.Enabled = True
   'PRODUTOS_ENTRADA.frmSecundario.Enabled = True
   'PRODUTOS_ENTRADA.cmdSalvar.Visible = False
   'PRODUTOS_ENTRADA.cmdCancelar.Visible = False
   'PRODUTOS_ENTRADA.cmdAlterar.Visible = True
   'PRODUTOS_ENTRADA.cmdExcluir.Visible = True
   'PRODUTOS_ENTRADA.cmdNovo.Enabled = True
   'PRODUTOS_ENTRADA.frmPrincipal.Enabled = False
   'PRODUTOS_ENTRADA.frmSecundario.Enabled = False
   'PRODUTOS_ENTRADA.cmdAdicionar.Enabled = False
   'PRODUTOS_ENTRADA.cmdRemover.Enabled = False
   'PRODUTOS_ENTRADA.txtCodigo.Text = ""
   'PRODUTOS_ENTRADA.txtCodigo.Text = (Grid.TextMatrix(Grid.Row, 1))
End Sub


Private Sub optDesabilitados_Click()
cmdExibir_Click
If optHabilitado.Value = True Then
    cmdDesativar.Caption = "Desativar"
ElseIf optDesabilitados.Value = True Then
    cmdDesativar.Caption = "Ativar"
Else
    cmdDesativar.Caption = "Desativar"
End If
End Sub

Private Sub optHabilitado_Click()
cmdExibir_Click
If optHabilitado.Value = True Then
    cmdDesativar.Caption = "Desativar"
ElseIf optDesabilitados.Value = True Then
    cmdDesativar.Caption = "Ativar"
Else
    cmdDesativar.Caption = "Desativar"
End If
End Sub

Private Sub optSitTodos_Click()
cmdExibir_Click
cmdDesativar.Caption = "Desativar"
End Sub









Private Sub txtCEST_GotFocus()
txtCEST.SelStart = 0
txtCEST.SelLength = Len(txtCEST)
End Sub

Private Sub txtCEST_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "Online Commerce": Exit Sub
End Sub

Private Sub txtCEST_LostFocus()
txtCEST = Replace(txtCEST, ".", "")
txtCEST = Trim(txtCEST.Text)
End Sub










Private Function GerarProximoCodBarraAuto() As String
'gera o proximo codigo da sequencia automatica (00001-99999) sem
'depender do MAX(COD_BARRA) da tabela produtos - evita que uma
'digitacao manual de 5 digitos (ex: codigo de balanca) 'sequestre' o
'proximo numero gerado. O contador fica guardado isolado em
'configuracao (ULTIMO_CODBARRA_AUTO), so avanca quando o PROPRIO
'sistema gera um codigo.
Dim lUltimo As Long
Dim lProximo As Long
Dim sSQL As String
Dim r As ADODB.Recordset

sSQL = "SELECT config_valor FROM configuracao WHERE config_nome = 'ULTIMO_CODBARRA_AUTO';"
Set r = dbData.OpenRecordset(sSQL)
If Not r.BOF Then
   lUltimo = Val(r("config_valor"))
Else
   lUltimo = 0
End If
If r.State <> 0 Then r.Close
Set r = Nothing

lProximo = lUltimo + 1

'pula qualquer numero ja usado manualmente por coincidencia - o
'contador e independente dos dados, entao pode colidir com um
'codigo que algum usuario tenha digitado manualmente por conta propria
Do While lProximo <= 99999
   sSQL = "SELECT COUNT(*) AS qtd FROM produtos WHERE COD_BARRA = '" & Format(lProximo, "00000") & "';"
   Set r = dbData.OpenRecordset(sSQL)
   If r("qtd") = 0 Then
      If r.State <> 0 Then r.Close
      Set r = Nothing
      Exit Do
   End If
   If r.State <> 0 Then r.Close
   Set r = Nothing
   lProximo = lProximo + 1
Loop

If lProximo > 99999 Then
   MsgBox "A sequência automática de códigos de barra (00001 a 99999) se esgotou!" & vbCrLf & "Digite o código manualmente.", vbExclamation, "Sequência Esgotada"
   GerarProximoCodBarraAuto = ""
   Exit Function
End If

'persiste o novo "ultimo gerado" - so avanca por aqui, nunca pelo
'MAX(COD_BARRA) da tabela
dbData.Execute "UPDATE configuracao SET config_valor = '" & lProximo & "' WHERE (config_nome = 'ULTIMO_CODBARRA_AUTO');"
sysConfig("ULTIMO_CODBARRA_AUTO").Value = lProximo

GerarProximoCodBarraAuto = Format(lProximo, "00000")
End Function

Private Sub txtCodBarra_GotFocus()
SelectControl txtCodBarra
End Sub


Private Sub txtCodBarra_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtCodBarra_LostFocus()
   Dim sCod As String
   sCod = Trim(txtCodBarra.Text)

   If sCod = "" Then
      'Auto-gera codigo criado (sequencial 5 digitos) - contador
      'proprio, independente do MAX(COD_BARRA) da tabela
      txtCodBarra.Text = GerarProximoCodBarraAuto()
      txtEAN.Text = "SEM GTIN"
      Exit Sub
   End If

   'Detecta se e EAN verdadeiro (8, 13 ou 14 digitos com prefixo do fornecedor)
   Dim sEANDet As String
   sEANDet = ""
   If IsNumeric(sCod) Then
      Dim nLen As Integer
      nLen = Len(sCod)
      If nLen = 13 And ValidarEAN13(sCod) Then
         sEANDet = sCod
      ElseIf nLen = 8 And ValidarEAN8(sCod) Then
         sEANDet = sCod
      ElseIf nLen = 14 And ValidarEAN13(Mid(sCod, 2, 13)) Then
         sEANDet = Mid(sCod, 2, 13)   'EAN-13 real sem o prefixo do fornecedor
      End If
   End If

   'Codigo com cara de EAN (8, 12, 13 ou 14 digitos) mas com digito verificador errado: antes virava SEM GTIN em
   'silencio. Agora pergunta (provavel erro de digitacao do EAN).
   If sEANDet = "" And CodigoSoDigitos(sCod) Then
      Dim nLenAv As Integer
      nLenAv = Len(sCod)
      If nLenAv = 8 Or nLenAv = 12 Or nLenAv = 13 Or nLenAv = 14 Then
         If Not GTINConfere(sCod) Then
            If MsgBox("O codigo " & sCod & " parece um EAN (" & nLenAv & " digitos), mas o digito verificador nao confere" & _
                      " (o ultimo digito deveria ser " & DigitoVerificadorGTIN(sCod) & ")." & vbCrLf & vbCrLf & _
                      "SIM = usar como codigo interno (EAN fica SEM GTIN)" & vbCrLf & _
                      "NAO = voltar e corrigir o codigo", _
                      vbQuestion + vbYesNo + vbDefaultButton2, "Codigo de barras") = vbNo Then
               txtEAN.Text = ""
               On Error Resume Next
               txtCodBarra.SetFocus
               Exit Sub
            End If
         End If
      End If
   End If
   If sEANDet <> "" Then
      txtEAN.Text = sEANDet
   Else
      'Codigo criado: formata e marca EAN como SEM GTIN
      If Len(sCod) < 6 Then txtCodBarra.Text = Format(sCod, "00000")
      txtEAN.Text = "SEM GTIN"
   End If

   'Verificacao de duplicidade apenas no cadastro de novo produto
   If vTipoEdicao = "Novo" Then
      Dim sEANChk As String
      sEANChk = txtEAN.Text
      If sEANChk <> "" And sEANChk <> "SEM GTIN" Then
         Dim sEsc As String
         sEsc = Replace(sEANChk, "'", "''")
         Dim lQtd As Long
         lQtd = SQLExecutaRetorno("SELECT COUNT(*) r FROM Produtos WHERE LTRIM(RTRIM(ISNULL(COD_BARRA,''))) = '" & sEsc & "' OR LTRIM(RTRIM(ISNULL(EAN,''))) = '" & sEsc & "'", "r", 0)
         If lQtd > 0 Then
            Dim lCodDup As Long
            lCodDup = SQLExecutaRetorno("SELECT TOP 1 Codigo r FROM Produtos WHERE LTRIM(RTRIM(ISNULL(COD_BARRA,''))) = '" & sEsc & "' OR LTRIM(RTRIM(ISNULL(EAN,''))) = '" & sEsc & "'", "r", 0)
            Dim sDescDup As String
            sDescDup = SQLExecutaRetorno("SELECT ISNULL(DESCRICAO,'') r FROM Produtos WHERE Codigo = " & lCodDup, "r", "")
            MsgBox "Ja existe um produto cadastrado com este codigo de barras:" & vbCrLf & vbCrLf & _
                   "EAN: " & sEANChk & vbCrLf & _
                   "Descricao: " & sDescDup & vbCrLf & vbCrLf & _
                   "Verifique se o produto ja esta cadastrado antes de criar um novo.", _
                   vbExclamation, "Codigo de Barras Duplicado"
            txtCodBarra.Text = ""
            txtEAN.Text = ""
            txtCodBarra.SetFocus
         End If
      End If
   End If
End Sub

'True se a string tem so digitos 0-9 (e nao e vazia)
Private Function CodigoSoDigitos(ByVal s As String) As Boolean
   Dim i As Integer
   If Len(s) = 0 Then Exit Function
   For i = 1 To Len(s)
      If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
   Next i
   CodigoSoDigitos = True
End Function

'Digito verificador (modulo 10) que o GTIN de 8/12/13/14 digitos deveria ter (considera todos os digitos menos o ultimo)
Private Function DigitoVerificadorGTIN(ByVal s As String) As Integer
   Dim i As Integer, n As Integer, soma As Long, peso As Integer
   n = Len(s)
   For i = 1 To n - 1
      If ((n - i) Mod 2) = 1 Then peso = 3 Else peso = 1
      soma = soma + Val(Mid$(s, i, 1)) * peso
   Next i
   DigitoVerificadorGTIN = (10 - (soma Mod 10)) Mod 10
End Function

Private Function GTINConfere(ByVal s As String) As Boolean
   GTINConfere = (DigitoVerificadorGTIN(s) = Val(Right$(s, 1)))
End Function
Private Function ValidarEAN13(sEAN As String) As Boolean
   If Len(sEAN) <> 13 Then ValidarEAN13 = False: Exit Function
   Dim i As Integer, soma As Long, peso As Integer
   soma = 0
   For i = 1 To 12
      peso = IIf(i Mod 2 = 0, 3, 1)
      soma = soma + Val(Mid(sEAN, i, 1)) * peso
   Next i
   ValidarEAN13 = ((10 - (soma Mod 10)) Mod 10 = Val(Mid(sEAN, 13, 1)))
End Function

Private Function ValidarEAN8(sEAN As String) As Boolean
   If Len(sEAN) <> 8 Then ValidarEAN8 = False: Exit Function
   Dim i As Integer, soma As Long, peso As Integer
   soma = 0
   For i = 1 To 7
      peso = IIf(i Mod 2 = 0, 1, 3)
      soma = soma + Val(Mid(sEAN, i, 1)) * peso
   Next i
   ValidarEAN8 = ((10 - (soma Mod 10)) Mod 10 = Val(Mid(sEAN, 8, 1)))
End Function


Private Sub txtCodBarra_Validate(Cancel As Boolean)
Dim sSQL As String
Dim r As ADODB.Recordset

If txtCodBarra.Text = "" Then Exit Sub
txtCodBarra.Text = Trim(txtCodBarra.Text)

'Verifica se existe o código de barras cadastrado
sSQL = "SELECT codigo, ativo, cod_barra, descricao FROM produtos WHERE (cod_barra = '" & txtCodBarra.Text & "');"
Set r = dbData.OpenRecordset(sSQL)

If vTipoEdicao = "Novo" Or vTipoEdicao = "Duplicar" Then
   If r.RecordCount > 0 Then
        If r("ativo") = True Then
            ShowMsg "Já existe um produto cadastrado com esse cód. de barra!" & vbCrLf & "Produto: " & r("descricao"), vbInformation
            Cancel = True           'Cancela a entrada e permanece com o foco no campo
            txtCodBarra.Text = ""   'Limpa a entrada
            txtCodBarra.SetFocus
            Exit Sub                'Evita a saída do campo
        ElseIf r("ativo") = False Then
            ShowMsg "Existe um produto DESABILITADO com esse cód. de barra!" & vbCrLf & "Produto: " & r("descricao"), vbInformation
            Cancel = True           'Cancela a entrada e permanece com o foco no campo
            txtCodBarra.Text = ""   'Limpa a entrada
            txtCodBarra.SetFocus
            Exit Sub
        End If
   End If
End If
End Sub

Private Sub txtCODIF_GotFocus()
SelectControl txtCODIF
End Sub

Private Sub txtCODIF_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtCodigo_Change()
If vTipoEdicao = "Edicao" Then
   If txtCodigo.Text = "" Then Exit Sub
   LimparObjetos_Produtos
   cmdSalvar.Enabled = True
   cmdCancelar.Enabled = True
   'cmdAlterar.Enabled = True
   'cmdExcluir.Enabled = True
   cmdNovo.Enabled = False
   HabilitarFrames
   MostrarDados_Produto
   MostrarObjetosPrecos
   Mostrar_HistoricoQuant
   Mostrar_Precos
   MostrarGrid_Referencia
   If vTipoEdicao = "Edicao" Then frmPrecos.Enabled = False
   If vTipoEdicao = "Edicao" Then txtQuant.Enabled = False: lblQuantAtual.Enabled = False
   If frmComp.Visible = True Then Mostrar_Comp
End If
End Sub

Private Sub txtCodProdFracionado_Change()
If txtCodProdFracionado.Text = "" Or txtCodProdFracionado.Text = "0" Then Exit Sub

If cboProdutoFracionado.Text = "" Then
   sSQL = "SELECT * FROM produtos WHERE (codigo= " & txtCodProdFracionado.Text & ");"
   Set r = dbData.OpenRecordset(sSQL)
   
   If Not r.BOF Then cboProdutoFracionado.Text = r("DESCRICAO")
   If r.State <> 0 Then r.Close
   Set r = Nothing
End If
End Sub

Private Sub txtCofinsAliquota_GotFocus()
txtCofinsAliquota.SelStart = 0
txtCofinsAliquota.SelLength = Len(txtCofinsAliquota.Text)
End Sub


Private Sub txtCofinsAliquota_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtCofinsAliquota_LostFocus()
If txtCofinsAliquota.Text = "" Then
    txtCofinsAliquota.Text = FormatNumber(0, 2)
Else
    txtCofinsAliquota.Text = FormatNumber(txtCofinsAliquota.Text, 2)
End If
End Sub

Private Sub txtCOFINSCST_GotFocus()
txtCOFINSCST.SelStart = 0
txtCOFINSCST.SelLength = Len(txtCOFINSCST)
End Sub

Private Sub txtCOFINSCST_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "Online Commerce": Exit Sub
End Sub


Private Sub txtcProdANP_GotFocus()
SelectControl txtcProdANP
End Sub


Private Sub txtcProdANP_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub











Private Sub txtCusto_GotFocus()
txtCusto.SelStart = 0
txtCusto.SelLength = Len(txtCusto)
End Sub


Private Sub txtCusto_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtCusto_LostFocus()
Dim varLucro As Currency

If txtCusto.Text = "" Then Exit Sub
varLucro = txtCusto.Text

txtCusto.Text = FormatNumber(varLucro, 2)

CalcularPrecos
End Sub


Private Sub txtDescricao_Change()
lblNomeProduto1.Caption = txtDescricao.Text
lblNomeProduto2.Caption = txtDescricao.Text
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub



Private Sub txtDescricao_LostFocus()
txtDescricao.Text = TirarEspaco(txtDescricao.Text)
txtDescricao.Text = UCase(txtDescricao.Text)
End Sub

Private Sub txtdescricaoANP_GotFocus()
SelectControl txtdescricaoANP
End Sub

Private Sub txtdescricaoANP_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtdescricaoANP_LostFocus()
txtdescricaoANP.Text = TirarEspaco(txtdescricaoANP.Text)
End Sub


'Valida o EAN/GTIN digitado: 8, 12, 13 ou 14 digitos e digito verificador (modulo 10). Vazio e "SEM GTIN" passam.
'Devolve True (e avisa) quando o EAN esta invalido - a SEFAZ rejeita a NFC-e/NF-e com "cEAN invalido".
Private Function EANInvalidoNoCadastro() As Boolean
   Dim sEAN As String, n As Integer, i As Integer, soma As Long, peso As Integer, dv As Integer, sMsg As String
   sEAN = Trim(txtEAN.Text)
   If sEAN = "" Or UCase(sEAN) = "SEM GTIN" Then Exit Function

   n = Len(sEAN)
   For i = 1 To n
      If Mid$(sEAN, i, 1) < "0" Or Mid$(sEAN, i, 1) > "9" Then sMsg = "O EAN deve ter somente numeros.": Exit For
   Next i

   If sMsg = "" Then
      If n <> 8 And n <> 12 And n <> 13 And n <> 14 Then
         sMsg = "O EAN deve ter 8, 12, 13 ou 14 digitos (este tem " & n & ")."
      Else
         soma = 0
         For i = 1 To n - 1
            If ((n - i) Mod 2) = 1 Then peso = 3 Else peso = 1
            soma = soma + Val(Mid$(sEAN, i, 1)) * peso
         Next i
         dv = (10 - (soma Mod 10)) Mod 10
         If dv <> Val(Mid$(sEAN, n, 1)) Then sMsg = "O digito verificador nao confere (o ultimo digito deveria ser " & dv & ")."
      End If
   End If

   If sMsg <> "" Then
      MsgBox "EAN invalido: " & sEAN & vbCrLf & vbCrLf & sMsg & vbCrLf & vbCrLf & _
             "Confira o codigo na embalagem ou use SEM GTIN se o produto nao tiver codigo de barras valido.", vbExclamation, "Aviso do Sistema"
      EANInvalidoNoCadastro = True
      On Error Resume Next
      txtEAN.SetFocus
   End If
End Function
Private Sub txtEAN_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub

Private Sub txtEAN_LostFocus()
If txtEAN.Text = "" Then txtEAN.Text = "SEM GTIN": Exit Sub
If txtEAN.Text <> "SEM GTIN" Then
    If Len(txtEAN.Text) < 6 Then MsgBox "O EAN não pode ser um codigo criado", vbInformation, "Aviso do Sistema": txtEAN.Text = "": Exit Sub
    If Len(txtEAN) > 13 Then
        MsgBox "Esse EAN possui mais números que o permitido", vbInformation, "Aviso do Sistema"
        txtCodBarra.SetFocus
        Exit Sub
    End If
    EANInvalidoNoCadastro
End If
End Sub
























Private Sub txtICMSAliquota_GotFocus()
txtICMSAliquota.SelStart = 0
txtICMSAliquota.SelLength = Len(txtICMSAliquota.Text)
End Sub

Private Sub txtICMSAliquota_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii = Asc(".") Then KeyAscii = Asc(",")
    ElseIf KeyAscii = Asc(",") Then KeyAscii = Asc(",")
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "Online Commerce": Exit Sub
End Sub

Private Sub txtICMSAliquota_LostFocus()
If txtICMSAliquota.Text = "" Then
    txtICMSAliquota.Text = FormatNumber(0, 2)
Else
    txtICMSAliquota.Text = FormatNumber(txtICMSAliquota.Text, 2)
End If
End Sub

Private Sub txtIPIAliquota_GotFocus()
txtIPIAliquota.SelStart = 0
txtIPIAliquota.SelLength = Len(txtIPIAliquota.Text)
End Sub


Private Sub txtIPIAliquota_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtIPIAliquota_LostFocus()
If txtIPIAliquota.Text = "" Then
    txtIPIAliquota.Text = FormatNumber(0, 2)
Else
    txtIPIAliquota.Text = FormatNumber(txtIPIAliquota.Text, 2)
End If
End Sub

Private Sub txtIPICST_GotFocus()
txtIPICST.SelStart = 0
txtIPICST.SelLength = Len(txtIPICST)
End Sub

Private Sub txtIPICST_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "Online Commerce": Exit Sub
End Sub










Private Sub txtMargemAP_GotFocus()
If txtMargemAP.Text = "" Then Exit Sub
Dim varMargemAP As Currency

If Right(txtMargemAP.Text, 1) = "%" Then
   varMargemAP = Left$(txtMargemAP.Text, Len(txtMargemAP.Text) - 1)
Else
    varMargemAP = txtMargemAP.Text
End If

txtMargemAP.Text = varMargemAP

txtMargemAP.SelStart = 0
txtMargemAP.SelLength = Len(txtMargemAP.Text)
lblAviso.Visible = True
End Sub


Private Sub txtMargemAP_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
    If txtCusto.Text = "" Then Exit Sub
    varValorEstimado = Empty
    varCustoEstimado = CCur(txtCusto)
    Produtos_ValorEstimado.Show vbModal
    Unload Produtos_ValorEstimado
    txtMargemAP.Text = varValorEstimado
End If
End Sub


Private Sub txtMargemAP_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtMargemAP_LostFocus()
Dim varMargemAP As Currency

If txtMargemAP.Text = "" Then txtMargemAP.Text = 0
varMargemAP = txtMargemAP.Text

txtMargemAP.Text = FormatNumber(varMargemAP, 2) & "%"

CalcularPrecos
lblAviso.Visible = False
End Sub


Private Sub txtMargemAV_GotFocus()
If txtMargemAV.Text = "" Then Exit Sub
Dim varMargemAV As Currency

If Right(txtMargemAV.Text, 1) = "%" Then
   varMargemAV = Left$(txtMargemAV.Text, Len(txtMargemAV.Text) - 1)
Else
    varMargemAV = txtMargemAV.Text
End If

txtMargemAV.Text = varMargemAV

txtMargemAV.SelStart = 0
txtMargemAV.SelLength = Len(txtMargemAV.Text)
lblAviso.Visible = True
End Sub


Private Sub txtMargemAV_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
    If txtCusto.Text = "" Then Exit Sub
    varValorEstimado = Empty
    varCustoEstimado = CCur(txtCusto)
    Produtos_ValorEstimado.Show vbModal
    Unload Produtos_ValorEstimado
    txtMargemAV.Text = varValorEstimado
End If
End Sub


Private Sub txtMargemAV_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtMargemAV_LostFocus()
Dim varMargemAV As Currency

If txtMargemAV.Text = "" Then txtMargemAV.Text = 0
varMargemAV = txtMargemAV.Text

txtMargemAV.Text = FormatNumber(varMargemAV, 2) & "%"

CalcularPrecos
lblAviso.Visible = False
End Sub


Private Sub txtMargemVP_GotFocus()
If txtMargemVP.Text = "" Then Exit Sub
Dim varMargemVP As Currency

If Right(txtMargemVP.Text, 1) = "%" Then
   varMargemVP = Left$(txtMargemVP.Text, Len(txtMargemVP.Text) - 1)
Else
    varMargemVP = txtMargemVP.Text
End If

txtMargemVP.Text = varMargemVP

txtMargemVP.SelStart = 0
txtMargemVP.SelLength = Len(txtMargemVP.Text)
lblAviso.Visible = True
End Sub


Private Sub txtMargemVP_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
    If txtCusto.Text = "" Then Exit Sub
    varValorEstimado = Empty
    varCustoEstimado = CCur(txtCusto)
    Produtos_ValorEstimado.Show vbModal
    Unload Produtos_ValorEstimado
    txtMargemVP.Text = varValorEstimado
End If
End Sub


Private Sub txtMargemVP_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtMargemVP_LostFocus()
Dim varMargemVP As Currency

If txtMargemVP.Text = "" Then txtMargemVP.Text = 0
varMargemVP = txtMargemVP.Text

txtMargemVP.Text = FormatNumber(varMargemVP, 2) & "%"

CalcularPrecos
lblAviso.Visible = False
End Sub


Private Sub txtMargemVV_GotFocus()
If txtMargemVV.Text = "" Then Exit Sub
Dim varMargemVV As Currency

If Right(txtMargemVV.Text, 1) = "%" Then
   varMargemVV = Left$(txtMargemVV.Text, Len(txtMargemVV.Text) - 1)
Else
    varMargemVV = txtMargemVV.Text
End If

txtMargemVV.Text = varMargemVV

txtMargemVV.SelStart = 0
txtMargemVV.SelLength = Len(txtMargemVV.Text)
lblAviso.Visible = True
End Sub

Private Sub txtMargemVV_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
    If txtCusto.Text = "" Then Exit Sub
    varValorEstimado = Empty
    varCustoEstimado = CCur(txtCusto)
    Produtos_ValorEstimado.Show vbModal
    Unload Produtos_ValorEstimado
    txtMargemVV.Text = varValorEstimado
End If
End Sub


Private Sub txtMargemVV_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtMargemVV_LostFocus()
Dim varMargemVV As Currency

If txtMargemVV.Text = "" Then txtMargemVV.Text = 0
varMargemVV = txtMargemVV.Text

txtMargemVV.Text = FormatNumber(varMargemVV, 2) & "%"
If txtMargemVP.Text = "" Then txtMargemVP.Text = txtMargemVV.Text
If txtMargemAV.Text = "" Then txtMargemAV.Text = txtMargemVV.Text
If txtMargemAP.Text = "" Then txtMargemAP.Text = txtMargemVV.Text
CalcularPrecos
lblAviso.Visible = False
End Sub


Private Sub BuscarDescricaoNCM()
    If Len(Trim(txtNCM.Text)) = 8 Then
        lblNCMDescricao.Caption = SQLExecutaRetorno( _
            "SELECT descricao FROM tbNCM WHERE NCM='" & Trim(txtNCM.Text) & "'", _
            "descricao", "")
    Else
        lblNCMDescricao.Caption = ""
    End If
End Sub

Private Sub PreencherReformaDoNCM()
    Dim rNCM As ADODB.Recordset
    Dim rCST As ADODB.Recordset
    Dim sClassIBS As String, sClassIS As String
    Dim iTipoIS As Integer
    Dim sIBSCST As String, sISCST As String
    If Len(Trim(txtNCM.Text)) <> 8 Then Exit Sub
    RsOpen rNCM, "SELECT cClassTrib_IBS, cClassTrib_IS, tipo_calculo_is FROM tbNCM WHERE NCM='" & Trim(txtNCM.Text) & "'"
    If rNCM.EOF Then
        If rNCM.State <> 0 Then rNCM.Close
        Exit Sub
    End If
    sClassIBS = ""
    If Not IsNull(rNCM("cClassTrib_IBS")) Then sClassIBS = Trim(CStr(rNCM("cClassTrib_IBS")))
    sClassIS = ""
    If Not IsNull(rNCM("cClassTrib_IS")) Then sClassIS = Trim(CStr(rNCM("cClassTrib_IS")))
    iTipoIS = 0
    If Not IsNull(rNCM("tipo_calculo_is")) Then iTipoIS = CInt(rNCM("tipo_calculo_is"))
    If rNCM.State <> 0 Then rNCM.Close
    ' IBS/CBS: busca CST pelo cClassTrib na TbIBSCBSClassTrib
    If Len(sClassIBS) = 6 Then
        RsOpen rCST, "SELECT CST FROM TbIBSCBSClassTrib WHERE cClassTrib = '" & sClassIBS & "'"
        If Not rCST.EOF Then
            sIBSCST = Trim(CStr(rCST("CST")))
            SelecionarNoCombo cboIBSCBSCST, sIBSCST, True
            SelecionarNoCombo cboIBSCBSClasse, sClassIBS
        End If
        If rCST.State <> 0 Then rCST.Close
    End If
    ' IS: busca ISCST pelo cClassTrib_IS na tbISClassTrib
    If Len(sClassIS) = 6 And iTipoIS > 0 Then
        RsOpen rCST, "SELECT ISNULL(ISCST,'01') AS ISCST FROM tbISClassTrib WHERE cClassTrib_IS = '" & sClassIS & "'"
        If Not rCST.EOF Then
            sISCST = Trim(CStr(rCST("ISCST")))
            SelecionarNoCombo cboISCST, sISCST, True
            SelecionarNoCombo cboISClasse, sClassIS, True
            SelecionarNoCombo cboTipoIS, CStr(iTipoIS), True
        End If
        If rCST.State <> 0 Then rCST.Close
    End If
End Sub

Private Sub txtNCM_GotFocus()
txtNCM.SelStart = 0
txtNCM.SelLength = Len(txtNCM)
End Sub

Private Sub txtNCM_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "Online Commerce": Exit Sub
End Sub

Private Sub txtNCM_LostFocus()
txtNCM = Replace(txtNCM, ".", "")
txtNCM = Trim(txtNCM.Text)

If txtNCM.Text <> "" Then
    If Len(txtNCM.Text) < 8 Or Len(txtNCM.Text) > 8 Then
        MsgBox "NCM Inválido!", vbInformation, "Aviso do Sistema"
        'txtNCM.SetFocus
        lblNCMDescricao.Caption = ""
        Exit Sub
    End If
End If
BuscarDescricaoNCM
If vTipoEdicao = "Novo" Then PreencherReformaDoNCM
End Sub

Private Sub txtOBS_LostFocus()
   If cmdSalvar.Enabled = True And cmdCancelar.Enabled = True Then
      'cmdSalvar.SetFocus
   ElseIf cmdAlterar.Enabled = True Then
      'cmdAlterar.SetFocus
   Else
      Exit Sub
   End If
End Sub

Private Sub txtpGLP_GotFocus()
If txtpGLP.Text = "" Then Exit Sub
Dim vpGLP As Currency

If Right(txtpGLP.Text, 1) = "%" Then
   vpGLP = Left$(txtpGLP.Text, Len(txtpGLP.Text) - 1)
Else
    vpGLP = txtpGLP.Text
End If

txtpGLP.Text = vpGLP

SelectControl txtpGLP
lblAviso.Visible = True
End Sub


Private Sub txtpGLP_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtpGLP_LostFocus()
Dim vpGLP As Currency

If txtpGLP.Text = "" Then txtpGLP.Text = 0
vpGLP = txtpGLP.Text

txtpGLP.Text = FormatNumber(vpGLP, 2) & "%"
End Sub

Private Sub txtpGNi_GotFocus()
If txtpGNi.Text = "" Then Exit Sub
Dim vpGNi As Currency

If Right(txtpGNi.Text, 1) = "%" Then
   vpGNi = Left$(txtpGNi.Text, Len(txtpGNi.Text) - 1)
Else
    vpGNi = txtpGNi.Text
End If

txtpGNi.Text = vpGNi

SelectControl txtpGNi
End Sub


Private Sub txtpGNi_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtpGNi_LostFocus()
Dim vpGNi As Currency

If txtpGNi.Text = "" Then txtpGNi.Text = 0
vpGNi = txtpGNi.Text

txtpGNi.Text = FormatNumber(vpGNi, 2) & "%"
End Sub

Private Sub txtpGNn_GotFocus()
If txtpGNn.Text = "" Then Exit Sub
Dim vpGNn As Currency

If Right(txtpGNn.Text, 1) = "%" Then
   vpGNn = Left$(txtpGNn.Text, Len(txtpGNn.Text) - 1)
Else
    vpGNn = txtpGNn.Text
End If

txtpGNn.Text = vpGNn

SelectControl txtpGNn
End Sub


Private Sub txtpGNn_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtpGNn_LostFocus()
Dim vpGNn As Currency

If txtpGNn.Text = "" Then txtpGNn.Text = 0
vpGNn = txtpGNn.Text

txtpGNn.Text = FormatNumber(vpGNn, 2) & "%"
End Sub

Private Sub txtPisAliquota_GotFocus()
txtPisAliquota.SelStart = 0
txtPisAliquota.SelLength = Len(txtPisAliquota.Text)
End Sub


Private Sub txtPisAliquota_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtPisAliquota_LostFocus()
If txtPisAliquota.Text = "" Then
    txtPisAliquota.Text = FormatNumber(0, 2)
Else
    txtPisAliquota.Text = FormatNumber(txtPisAliquota.Text, 2)
End If
End Sub

Private Sub txtPISCST_GotFocus()
txtPISCST.SelStart = 0
txtPISCST.SelLength = Len(txtPISCST)
End Sub

Private Sub txtPISCST_KeyPress(KeyAscii As Integer)
On Error GoTo erro
    If KeyAscii = 8 Then
    ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
        KeyAscii = 0
    End If
    Exit Sub
erro:
    MsgBox "Erro no sistema: " & Err.Number & " - " & Err.Description, vbCritical, "Online Commerce": Exit Sub
End Sub

Private Sub txtpMixGN_GotFocus()
If txtpMixGN.Text = "" Then Exit Sub
Dim vpMixGN As Currency

If Right(txtpMixGN.Text, 1) = "%" Then
   vpMixGN = Left$(txtpMixGN.Text, Len(txtpMixGN.Text) - 1)
Else
    vpMixGN = txtpMixGN.Text
End If

txtpMixGN.Text = vpMixGN

SelectControl txtpMixGN
End Sub


Private Sub txtpMixGN_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtpMixGN_LostFocus()
Dim varMargemVP As Currency

If txtpMixGN.Text = "" Then txtpMixGN.Text = 0
varMargemVP = txtpMixGN.Text

txtpMixGN.Text = FormatNumber(varMargemVP, 2) & "%"
End Sub

Private Sub txtPrateleira_KeyPress(KeyAscii As Integer)
   KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtQuant_GotFocus()
   SelectControl txtQuant
End Sub

Private Sub txtQuantFracionado_GotFocus()
SelectControl txtQuantFracionado
End Sub


Private Sub txtQuantFracionado_LostFocus()
txtQuantFracionado.Text = Format(txtQuantFracionado.Text, ocPESO)
End Sub


Private Sub txtRedBCAliquota_GotFocus()
txtRedBCAliquota.SelStart = 0
txtRedBCAliquota.SelLength = Len(txtRedBCAliquota.Text)
End Sub


Private Sub txtRedBCAliquota_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtRedBCAliquota_LostFocus()
' Formata com duas casas decimais ao sair
If IsNumeric(txtRedBCAliquota.Text) Then
    txtRedBCAliquota.Text = Format(txtRedBCAliquota.Text, "##0.00")
Else
    txtRedBCAliquota.Text = "0,00"
End If
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub


Private Sub txtValorAP_Click()
SelectControl txtValorAP
End Sub

Private Sub txtValorAP_GotFocus()
SelectControl txtValorAP
End Sub


Private Sub txtValorAP_LostFocus()
If txtCusto.Text = "" Then Exit Sub
If txtValorAP.Text = "" Then Exit Sub

Dim a As Currency
Dim b As Currency
Dim c As Currency

a = txtCusto.Text
b = txtValorAP.Text
If a = "0,00" Or b = "0,00" Then Exit Sub
c = ((b - a) / a) * 100

txtMargemAP.Text = FormatNumber(c, 2) & "%"
txtValorAP.Text = Format(txtValorAP.Text, ocMONEY)
End Sub


Private Sub txtValorCX_Click()
SelectControl txtValorCX
End Sub

Private Sub txtValorCX_GotFocus()
SelectControl txtValorCX
End Sub

Private Sub txtValorCX_LostFocus()
'valor da caixa fechada: so formata (nao tem margem)
If Trim$(txtValorCX.Text) = "" Then Exit Sub
If Not IsNumeric(txtValorCX.Text) Then txtValorCX.Text = Format(0, ocMONEY): Exit Sub
txtValorCX.Text = Format(txtValorCX.Text, ocMONEY)
End Sub

Private Sub txtValorAV_Click()
SelectControl txtValorAV
End Sub

Private Sub txtValorAV_GotFocus()
SelectControl txtValorAV
End Sub


Private Sub txtValorAV_LostFocus()
If txtCusto.Text = "" Then Exit Sub
If txtValorAV.Text = "" Then Exit Sub

Dim a As Currency
Dim b As Currency
Dim c As Currency

a = txtCusto.Text
b = txtValorAV.Text
If a = "0,00" Or b = "0,00" Then Exit Sub
c = ((b - a) / a) * 100

txtMargemAV.Text = FormatNumber(c, 2) & "%"
txtValorAV.Text = Format(txtValorAV.Text, ocMONEY)
End Sub


Private Sub txtValorPartida_GotFocus()
SelectControl txtValorPartida
End Sub


Private Sub txtValorPartida_KeyPress(KeyAscii As Integer)
KeyAscii = aNumeros(KeyAscii, True)
End Sub


Private Sub txtValorPartida_LostFocus()
txtValorPartida.Text = Format(txtValorPartida.Text, ocMONEY)
End Sub

Private Sub txtValorVP_Click()
SelectControl txtValorVP
End Sub

Private Sub txtValorVP_GotFocus()
SelectControl txtValorVP
End Sub


Private Sub txtValorVP_LostFocus()
If txtCusto.Text = "" Then Exit Sub
If txtValorVP.Text = "" Then Exit Sub

Dim a As Currency
Dim b As Currency
Dim c As Currency

a = txtCusto.Text
b = txtValorVP.Text
If a = "0,00" Or b = "0,00" Then Exit Sub
c = ((b - a) / a) * 100

txtMargemVP.Text = FormatNumber(c, 2) & "%"
txtValorVP.Text = Format(txtValorVP.Text, ocMONEY)
End Sub


Private Sub txtValorVV_Click()
SelectControl txtValorVV
End Sub

Private Sub txtValorVV_GotFocus()
SelectControl txtValorVV
End Sub


Private Sub txtValorVV_LostFocus()
If txtCusto.Text = "" Then Exit Sub
If txtValorVV.Text = "" Then Exit Sub

Dim a As Currency
Dim b As Currency
Dim c As Currency

a = txtCusto.Text
b = txtValorVV.Text
If a = "0,00" Or b = "0,00" Then Exit Sub
c = ((b - a) / a) * 100

txtMargemVV.Text = FormatNumber(c, 2) & "%"
txtValorVV.Text = Format(txtValorVV.Text, ocMONEY)

If txtMargemVP = "0,00" Then txtMargemVP = txtMargemVV: txtValorVP = txtValorVV
If txtMargemAV = "0,00" Then txtMargemAV = txtMargemVV: txtValorAV = txtValorVV
If txtMargemAP = "0,00" Then txtMargemAP = txtMargemVV: txtValorAP = txtValorVV
End Sub



Private Sub cmdExportar_Click()
'Planilha com todos os produtos (último custo e preço de venda): salvar .csv, e-mail ou WhatsApp
ExportarProdutos
End Sub

Private Sub cmdImportar_Click()
'Atualizar a lista pela planilha (ex.: tributos corrigidos pelo contador) ou importar produtos de outro sistema
ImportarProdutos
End Sub
