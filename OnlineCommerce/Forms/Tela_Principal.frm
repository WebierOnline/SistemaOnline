VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.MDIForm Tela_Principal 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ONLINE COMMERCE - Automação Comercial"
   ClientHeight    =   9945
   ClientLeft      =   1065
   ClientTop       =   -855
   ClientWidth     =   16755
   Icon            =   "Tela_Principal.frx":0000
   LinkTopic       =   "MDIForm1"
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BackColor       =   &H00C0C0C0&
      Height          =   840
      Left            =   0
      ScaleHeight     =   780
      ScaleWidth      =   16695
      TabIndex        =   1
      Top             =   0
      Width           =   16755
      Begin VB.TextBox txtNivel 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   16080
         TabIndex        =   3
         Top             =   360
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtCodFuncionario 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   16080
         TabIndex        =   2
         Top             =   60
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
      Begin ChamaleonBtn.chameleonButton cmdVendasConsRapida 
         Height          =   750
         Left            =   3120
         TabIndex        =   7
         ToolTipText     =   "Consulta Rápida"
         Top             =   10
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
         BCOL            =   13160660
         BCOLO           =   13160660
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
      Begin ChamaleonBtn.chameleonButton cmdConsulta 
         Height          =   750
         Left            =   2340
         TabIndex        =   8
         ToolTipText     =   "Consultas"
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
         MICON           =   "Tela_Principal.frx":E8AE
         PICN            =   "Tela_Principal.frx":E8CA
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
         TabIndex        =   11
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
         MICON           =   "Tela_Principal.frx":13D8E
         PICN            =   "Tela_Principal.frx":13DAA
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdCadProdutos 
         Height          =   750
         Left            =   13260
         TabIndex        =   12
         ToolTipText     =   "Cadastro de Produtos"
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
         MICON           =   "Tela_Principal.frx":19766
         PICN            =   "Tela_Principal.frx":19782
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
         Left            =   15
         TabIndex        =   13
         ToolTipText     =   "Backup Nuvem"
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
         MICON           =   "Tela_Principal.frx":1A0D0
         PICN            =   "Tela_Principal.frx":1A0EC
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
         Left            =   5460
         TabIndex        =   14
         ToolTipText     =   "Contas á Pagar"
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
         MICON           =   "Tela_Principal.frx":1ACE0
         PICN            =   "Tela_Principal.frx":1ACFC
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdParcelas 
         Height          =   750
         Left            =   6240
         TabIndex        =   15
         ToolTipText     =   "Parcelas"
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
         MICON           =   "Tela_Principal.frx":1BA2C
         PICN            =   "Tela_Principal.frx":1BA48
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
         MICON           =   "Tela_Principal.frx":1C69A
         PICN            =   "Tela_Principal.frx":1C6B6
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdResumoFiscal 
         Height          =   750
         Left            =   1560
         TabIndex        =   4
         ToolTipText     =   "Resumo Fiscal"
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
         MICON           =   "Tela_Principal.frx":1CAB0
         PICN            =   "Tela_Principal.frx":1CACC
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdXML 
         Height          =   750
         Left            =   7020
         TabIndex        =   5
         ToolTipText     =   "Entrada de NFe pela XML"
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
         MICON           =   "Tela_Principal.frx":1D75F
         PICN            =   "Tela_Principal.frx":1D77B
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdPreco 
         Height          =   750
         Left            =   7800
         TabIndex        =   9
         ToolTipText     =   "Ajuste de estoque"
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
         MICON           =   "Tela_Principal.frx":1E2D7
         PICN            =   "Tela_Principal.frx":1E2F3
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdNFe 
         Height          =   750
         Left            =   8580
         TabIndex        =   10
         ToolTipText     =   "Nota Fiscal Eletronica"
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
         MICON           =   "Tela_Principal.frx":1ECC4
         PICN            =   "Tela_Principal.frx":1ECE0
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   4
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   0
      Top             =   9690
      Width           =   16755
      _ExtentX        =   29554
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   5
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   18336
            Text            =   "Desenv.: Online.Info Sistemas - Tel.: (89) 9 8817-7036"
            TextSave        =   "Desenv.: Online.Info Sistemas - Tel.: (89) 9 8817-7036"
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
            TextSave        =   "10:33"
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
   Begin VB.Timer tmrNFeOS 
      Interval        =   2000
      Left            =   0
      Top             =   0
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
      Begin VB.Menu Menu_SIS_WhatsApp 
         Caption         =   "&WhatsApp"
      End
      Begin VB.Menu Menu_SIS_Contadores 
         Caption         =   "Contabilidade"
         Begin VB.Menu Menu_SIS_Contador 
            Caption         =   "Contador"
         End
         Begin VB.Menu Menu_SIS_ExportarXML 
            Caption         =   "Exportar XML"
         End
      End
      Begin VB.Menu Menu_CAD_Empresa 
         Caption         =   "&Licença"
      End
      Begin VB.Menu Menu_SIS_Atualizacao 
         Caption         =   "Verificar &atualização"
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
      Begin VB.Menu Menu_CAD_Fornecedores 
         Caption         =   "&Fornecedores"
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
      Begin VB.Menu Menu_CAD_Transportadora 
         Caption         =   "&Transportadora"
      End
   End
   Begin VB.Menu Menu_PROD 
      Caption         =   "&Produtos"
      Begin VB.Menu Menu_PROD_Cadastro 
         Caption         =   "&Cadastro"
      End
      Begin VB.Menu Menu_PROD_Simples 
         Caption         =   "&Ajuste de Estoque"
      End
      Begin VB.Menu Menu_Prod_AjusteTributos 
         Caption         =   "Ajuste de Tributos"
      End
      Begin VB.Menu Menu_Prod_AjusteReforma 
         Caption         =   "Reforma Tributaria - Ajustes"
      End
      Begin VB.Menu Menu_PROD_Categoria 
         Caption         =   "Categorias"
      End
      Begin VB.Menu Menu_PROD_Tags 
         Caption         =   "Tags"
      End
      Begin VB.Menu Menu_PROD_Saida 
         Caption         =   "&Retirada do Estoque Justificada"
      End
      Begin VB.Menu Menu_PROD_Contagem 
         Caption         =   "Contagem de Produtos"
      End
      Begin VB.Menu Menu_CONS_EstoqueMinimo 
         Caption         =   "E&stoque Minimo"
      End
      Begin VB.Menu Menu_PROD_Compra 
         Caption         =   "Lista de C&ompra"
      End
      Begin VB.Menu Menu_PROD_BuscaRapida 
         Caption         =   "&Busca Rápida"
      End
      Begin VB.Menu Menu_Prod_Divisao1 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_Entrada_Estoque 
         Caption         =   "&Entrada de Estoque XML"
      End
      Begin VB.Menu Menu_Prod_EANCaixa 
         Caption         =   "EAN Caixa / Embalagem"
      End
      Begin VB.Menu Menu_Prod_VinculosXML 
         Caption         =   "Vinculos de Produtos (XML)"
      End
      Begin VB.Menu Menu_Prod_NotasManifestadas 
         Caption         =   "Monitor de NFe"
      End
      Begin VB.Menu Menu_Prod_Divisao2 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_Prod_Cashback 
         Caption         =   "Cashback"
      End
   End
   Begin VB.Menu MENU_SERV 
      Caption         =   "&Ordem de Serviços"
      Visible         =   0   'False
      Begin VB.Menu MENU_SERV_OS 
         Caption         =   "&Cadastro"
         Enabled         =   0   'False
      End
      Begin VB.Menu MENU_SERV_Consulta 
         Caption         =   "&Consulta"
         Enabled         =   0   'False
      End
      Begin VB.Menu MENU_SERV_Servicos 
         Caption         =   "&Serviços"
      End
      Begin VB.Menu MENU_SERV_Veiculos 
         Caption         =   "&Veículos"
      End
      Begin VB.Menu MENU_SERV_Acessorios 
         Caption         =   "&Acessórios"
      End
      Begin VB.Menu MENU_SERV_Pneus 
         Caption         =   "&Pneus"
      End
   End
   Begin VB.Menu MENU_ALUGUEL 
      Caption         =   "&Aluguel"
      Begin VB.Menu MENU_ALU_Cad_Equipamentos 
         Caption         =   "Cadastro de Equipamentos"
      End
      Begin VB.Menu MENU_ALU_Aluguel 
         Caption         =   "Controle de Aluguel"
      End
   End
   Begin VB.Menu Menu_FISCAL 
      Caption         =   "F&iscal"
      Begin VB.Menu Menu_FAT_NFeCompeta 
         Caption         =   "N&Fe"
      End
      Begin VB.Menu Menu_FAT_Linha4 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_FAT_MDFe 
         Caption         =   "MDFe"
         Enabled         =   0   'False
      End
      Begin VB.Menu Menu_FAT_Linha1 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_FAT_SPED_Fiscal 
         Caption         =   "SPED Fiscal"
      End
      Begin VB.Menu Menu_FISCAL_ConversaoCFOP 
         Caption         =   "Conversão CFOP/CST (entrada > venda)"
      End
      Begin VB.Menu Menu_FAT_Linha2 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_FISCAL_Reforma 
         Caption         =   "Reforma Tributária"
         Begin VB.Menu Menu_FISCAL_Reforma_IBSCBS 
            Caption         =   "IBS/CBS CST"
         End
         Begin VB.Menu Menu_FISCAL_Reforma_IBSAliq 
            Caption         =   "IBS Aliquotas"
         End
         Begin VB.Menu Menu_FISCAL_Reforma_CBSAliq 
            Caption         =   "CBS Aliquotas"
         End
         Begin VB.Menu Menu_FISCAL_Reforma_AliqNuvem 
            Caption         =   "Atualizar Aliquotas CBS/IBS (nuvem)"
         End
         Begin VB.Menu Menu_FISCAL_Reforma_ISAliq 
            Caption         =   "IS Aliquotas"
         End
         Begin VB.Menu Menu_FISCAL_Reforma_NCM 
            Caption         =   "NCM e Aliquotas"
         End
         Begin VB.Menu Menu_FISCAL_Reforma_IBPT 
            Caption         =   "Tabela IBPT"
         End
         Begin VB.Menu Menu_FISCAL_Reforma_IBPTNuvem 
            Caption         =   "Tabela IBPT (da nuvem)"
         End
      End
      Begin VB.Menu Menu_FAT_Difal 
         Caption         =   "Difal"
      End
      Begin VB.Menu Menu_FAT_Inventario 
         Caption         =   "Inventário"
      End
      Begin VB.Menu Menu_FAT_Linha3 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_FAT_StatusWS 
         Caption         =   "Consulta do Serviço - SEFAZ"
      End
      Begin VB.Menu Menu_FAT_NET 
         Caption         =   "Consulta Conexão de Internet"
      End
   End
   Begin VB.Menu Menu_Contas 
      Caption         =   "&Financeiro"
      Begin VB.Menu Menu_Fin_Parcelas 
         Caption         =   "&Parcelas"
      End
      Begin VB.Menu Menu_Fin_Suprimentos 
         Caption         =   "&Suprimentos"
      End
      Begin VB.Menu Menu_Fin_Sangria 
         Caption         =   "S&angria"
      End
      Begin VB.Menu Menu_Fin_Retirada 
         Caption         =   "Reirada"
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
         Caption         =   "Contas Retroativas"
      End
      Begin VB.Menu Menu_Fin_traco3 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_Fin_Cobranca 
         Caption         =   "Cobrança por &WhatsApp"
      End
      Begin VB.Menu Menu_Fin_Promocao 
         Caption         =   "Promoções por WhatsApp"
      End
   End
   Begin VB.Menu Menu_FAT 
      Caption         =   "Fatura&mento"
      Begin VB.Menu Menu_CONS_Fluxo 
         Caption         =   "&Gerenciamento de Caixas"
      End
      Begin VB.Menu Menu_CONS_Lancamentos 
         Caption         =   "&Fluxo de Caixa Consolidado"
      End
      Begin VB.Menu Menu_Fin_traco 
         Caption         =   "-"
      End
   End
   Begin VB.Menu Menu_CON 
      Caption         =   "&Consultas"
      Begin VB.Menu MenuVendas 
         Caption         =   "Vendas"
         Begin VB.Menu Menu_CONS_VendasServicos 
            Caption         =   "Venda e Ordem Serviço - Detalhado"
         End
         Begin VB.Menu Menu_CONS_VendasServicosAgrupada 
            Caption         =   "Venda e Ordem Serviço - Resumo Diário"
         End
         Begin VB.Menu Menu_CONS_VendasPorProdutos 
            Caption         =   "Vendas por Produtos e Serviços"
         End
         Begin VB.Menu Menu_CONS_VendasPorProdutosAgrupados 
            Caption         =   "Vendas por Produtos Agrupados"
         End
      End
      Begin VB.Menu MenuFinanceiro 
         Caption         =   "Financeiro"
         Begin VB.Menu Menu_CONS_VendasRecebiveis 
            Caption         =   "&Recebimentos"
         End
         Begin VB.Menu Menu_CONS_Parcelas 
            Caption         =   "&Parcelas"
         End
         Begin VB.Menu Menu_CONS_VendasLucro 
            Caption         =   "&Lucro por Produtos Agrupados"
         End
      End
      Begin VB.Menu MenuEstoque 
         Caption         =   "Estoque"
         Begin VB.Menu Menu_CONS_EntradaPorProdutos 
            Caption         =   "Entradas por Produtos"
         End
         Begin VB.Menu Menu_CONS_EntradaPorProdAgrupadas 
            Caption         =   "Entradas por Produtos Agrupados"
         End
         Begin VB.Menu Menu_PROD_Entrada 
            Caption         =   "&Entrada do Estoque"
         End
         Begin VB.Menu menuseparar10 
            Caption         =   "-"
         End
         Begin VB.Menu Menu_CONS_SaidasPorProdutos 
            Caption         =   "Saídas por Produtos"
         End
         Begin VB.Menu Menu_CONS_SaidaPorProdAgrupadas 
            Caption         =   "Saídas por Produtos Agrupados"
         End
         Begin VB.Menu menuseparar13a 
            Caption         =   "-"
         End
         Begin VB.Menu Menu_CONS_AjustesPorProdutos 
            Caption         =   "Ajustes por Produtos"
         End
         Begin VB.Menu Menu_CONS_HistoricoProduto 
            Caption         =   "Histórico do Produto (Estoque)"
         End
         Begin VB.Menu Menu_CONS_EntradavsSaida 
            Caption         =   "Comparativo - Entradas vs Saídas"
         End
      End
      Begin VB.Menu MenuGeral 
         Caption         =   "Geral"
         Begin VB.Menu Menu_CONS_Comissoes 
            Caption         =   "Vendedores - Comissões"
         End
      End
   End
   Begin VB.Menu Menu_IMP 
      Caption         =   "&Impressões"
      Begin VB.Menu Menu_IMP_Etiquetas 
         Caption         =   "&Etiquetas"
      End
      Begin VB.Menu Menu_IMP_EtiquetasGondola 
         Caption         =   "Etiquetas de Gôndola"
      End
      Begin VB.Menu Menu_IMP_Carne 
         Caption         =   "Carnê"
      End
      Begin VB.Menu Menu_IMP_Recibo 
         Caption         =   "&Recibo"
      End
      Begin VB.Menu Menu_IMP_RecAvulso 
         Caption         =   "Recibo A&vulso"
      End
      Begin VB.Menu Menu_IMP_Produtos 
         Caption         =   "&Lista de Produtos"
      End
      Begin VB.Menu Menu_IMP_Aniversariantes 
         Caption         =   "&Aniversariantes"
      End
      Begin VB.Menu Menu_IMP_Clientes 
         Caption         =   "L&ista de Clientes"
      End
   End
   Begin VB.Menu Menu_Diversos 
      Caption         =   "&Diversos"
      Begin VB.Menu Menu_Diversos_Calculadora 
         Caption         =   "&Calculadora"
         Enabled         =   0   'False
      End
      Begin VB.Menu Menu_Diversos_Almoxerifado 
         Caption         =   "&Almoxarifado"
         Enabled         =   0   'False
      End
   End
   Begin VB.Menu Menu_Ajuda 
      Caption         =   "Aj&uda"
      Begin VB.Menu menuajudaonline 
         Caption         =   "&Sobre Nós"
         Enabled         =   0   'False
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
Dim sSQL As String
Dim r As ADODB.Recordset
Dim vCodUsuario As Long
Dim vTipoOS As String
'traz a Tela_Principal para a frente quando a OS pede a NF-e (tmrNFeOS)
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hwnd As Long) As Long

Private Sub Conf_TipoEmpresa()
Dim varTipoEmpresa As String
   Set oCfg = sysConfig("TIPO_EMPRESA")
   varTipoEmpresa = oCfg.Value
   
   'Tipos 1..8 (todos varejo em Configuracao_Geral) mostram produtos. Os ElseIf de "6"/"7"/"8"
   'abaixo viraram codigo morto (nao ha opcao Escola/Curso no sistema) - mantidos so por historico.
   If Val(varTipoEmpresa) >= 1 And Val(varTipoEmpresa) <= 18 Then
      cmdCadClientes.ToolTipText = "Cadastro de Clientes"
      
      Menu_CAD_Clientes.Caption = "Clientes"
      Menu_PROD.Visible = True
      'Menu_CONS_Vendas.Visible = True
      Menu_PROD_BuscaRapida.Visible = True
      Menu_IMP_Produtos.Visible = True

      cmdLogon.Visible = True
      cmdLogon.Left = 10
      cmdCadClientes.Visible = True
      cmdCadClientes.Left = 780
      cmdCadProdutos.Visible = True
      cmdCadProdutos.Left = 1560
      cmdConsulta.Visible = True
      cmdConsulta.Left = 2340
      cmdVendasConsRapida.Visible = True
      cmdVendasConsRapida.Left = 3900
      cmdCaixa.Visible = True
      cmdCaixa.Left = 4680
      cmdContasApagar.Visible = True
      cmdContasApagar.Left = 5460
      cmdParcelas.Visible = True
      cmdParcelas.Left = 6240
      cmdCalculadora.Visible = True
      cmdCalculadora.Left = 9360
      If varTipoEmpresa = "5" Then
        cmdResumoFiscal.Visible = True
        cmdResumoFiscal.Left = 11700
      Else
        cmdResumoFiscal.Visible = True
        cmdResumoFiscal.Left = 10140
      End If
      
      'cmdResumoFiscal.Visible = False

   ElseIf varTipoEmpresa = "6" Or varTipoEmpresa = "7" Then
      cmdCadClientes.ToolTipText = "Cadastro de Alunos"
   
      Menu_CAD_Clientes.Caption = "Alunos"
      Menu_PROD.Visible = False
      'Menu_CONS_Vendas.Visible = False
      Menu_PROD_BuscaRapida.Visible = False
      Menu_IMP_Produtos.Visible = False
      
      cmdLogon.Visible = True
      cmdLogon.Left = 10
      cmdCadClientes.Visible = True
      cmdCadClientes.Left = 780
      cmdConsulta.Visible = True
      cmdConsulta.Left = 3900
      cmdCaixa.Visible = True
      cmdCaixa.Left = 4680
      cmdContasApagar.Visible = True
      cmdContasApagar.Left = 5460
      cmdParcelas.Visible = True
      cmdParcelas.Left = 6240
      cmdCalculadora.Visible = True
      cmdCalculadora.Left = 9360

      cmdCadProdutos.Visible = False
      cmdVendasConsRapida.Visible = False
      cmdResumoFiscal.Visible = False
      
   ElseIf varTipoEmpresa = "8" Then
      cmdCadClientes.ToolTipText = "Cadastro de Clientes"

      Menu_CAD_Clientes.Caption = "Alunos"
      Menu_PROD.Visible = False
      'Menu_CONS_Vendas.Visible = False
      Menu_PROD_BuscaRapida.Visible = False
      Menu_IMP_Produtos.Visible = False

      cmdLogon.Visible = True
      cmdLogon.Left = 10
      cmdCadClientes.Visible = True
      cmdCadClientes.Left = 780
      cmdResumoFiscal.Visible = True
      cmdResumoFiscal.Left = 2340
      cmdConsulta.Visible = True
      cmdConsulta.Left = 3900
      cmdCaixa.Visible = True
      cmdCaixa.Left = 4680
      cmdContasApagar.Visible = True
      cmdContasApagar.Left = 5460
      cmdParcelas.Visible = True
      cmdParcelas.Left = 6240
      cmdCalculadora.Visible = True
      cmdCalculadora.Left = 9360
      If varTipoEmpresa = "5" Then
        cmdResumoFiscal.Visible = True
        cmdResumoFiscal.Left = 11700
      Else
        cmdResumoFiscal.Visible = True
        cmdResumoFiscal.Left = 10140
      End If

      cmdCadProdutos.Visible = False
      cmdVendasConsRapida.Visible = False

      
      cmdCadProdutos.Visible = False
      cmdVendasConsRapida.Visible = False

      cmdResumoFiscal.Visible = True
   End If
   Set oCfg = Nothing
End Sub
Private Sub Habilitar_Aluguel()
Dim oCfg As ConfigItem
Dim bStatus As Boolean

Set oCfg = sysConfig("aluguel")     'Recupera a config deseja
bStatus = CBool(oCfg.Value)         'Converte o valor para booleano
Set oCfg = Nothing                  'Destroi o objeto

'Habilita/desabilida conforme valor
MENU_ALUGUEL.Visible = bStatus

Set oCfg = Nothing
End Sub
Private Sub Habilitar_OS()
Dim oCfg As ConfigItem
Dim bStatus As Boolean

Set oCfg = sysConfig("OS")    'Recupera a config deseja
bStatus = CBool(oCfg.Value)   'Converte o valor para booleano
Set oCfg = Nothing            'Destroi o objeto

'Habilita/desabilida conforme valor
MENU_SERV.Visible = False   'menu Ordem de Servicos oculto

'Captions das consultas de vendas conforme o cliente use ou nao Ordem de Servico
If TemTabelasOS() Then
   Menu_CONS_VendasServicos.Caption = "Vendas e Ordem Serviço - Detalhado"
   Menu_CONS_VendasServicosAgrupada.Caption = "Vendas e Ordem Serviço - Resumo Diário"
   Menu_CONS_VendasPorProdutos.Caption = "Vendas por Produtos e Serviços"
Else
   Menu_CONS_VendasServicos.Caption = "Vendas - Detalhado"
   Menu_CONS_VendasServicosAgrupada.Caption = "Vendas - Resumo Diário"
   Menu_CONS_VendasPorProdutos.Caption = "Vendas por Produtos"
End If



Dim varTipoOS As String
Set oCfg = sysConfig("TIPO_OS")
varTipoOS = oCfg.Value

If varTipoOS = "Automóveis" Then
    MENU_SERV_Veiculos.Visible = True
    MENU_SERV_Acessorios.Visible = True
    MENU_SERV_Pneus.Visible = False
ElseIf varTipoOS = "Motocicletas" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf varTipoOS = "Informática" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf varTipoOS = "Motores" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf varTipoOS = "Gráfica Rápida" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf varTipoOS = "Recapadora" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = True
End If

Set oCfg = Nothing
End Sub
Private Sub cmdCadClientes_Click()
   Clientes_Cadastro.Show 1
End Sub



Private Sub cmdCadProdutos_Click()
   Menu_PROD_Cadastro_Click
End Sub

Private Sub cmdCalculadora_Click()
   Menu_Diversos_Calculadora_Click
End Sub



Private Sub cmdNFe_Click()
Menu_FAT_NFeCompeta_Click
End Sub

Private Sub cmdPreco_Click()
Menu_PROD_Simples_Click
End Sub

Private Sub cmdResumoFiscal_Click()
Notas_Adesivas.Show
'abre ao lado do ultimo popup de aviso (ou na posicao do primeiro, se nao houver popup aberto)
PosicionarAoLadoDosPopups Notas_Adesivas
End Sub


Private Sub cmdVendasConsRapida_Click()
Produtos_BuscaRapida.Show 1
End Sub

Private Sub cmdXML_Click()
Menu_Entrada_Estoque_Click
End Sub

Private Sub cmdCaixa_Click()
'Principal_Caixa.txtCodFunc.Text = txtCodFuncionario.Text
Principal_Caixa.Show 1
End Sub
Private Sub cmdContasApagar_Click()
   Menu_Fin_APagar_Click
End Sub
Private Sub cmdParcelas_Click()
Menu_Fin_Parcelas_Click
End Sub
Private Sub cmdLogon_Click()
   menulogoff_Click
End Sub
Private Sub MDIForm_Activate()
Habilitar_OS
Habilitar_Aluguel
End Sub
Sub ShowType(ByVal Ctrl As Object)
    'Use the TypeName function to display the class name as text.
    MsgBox (TypeName(Ctrl))
    'Use the TypeOf function to determine the object's type.
    If TypeOf Ctrl Is Button Then
        MsgBox ("The control is a button.")
    ElseIf TypeOf Ctrl Is CheckBox Then
        MsgBox ("The control is a check box.")
    Else
        MsgBox ("The object is some other type of control.")
    End If
End Sub

Private Sub MDIForm_Load()
Dim oCfg As ConfigItem
   
On Local Error Resume Next

If Screen.Height / Screen.TwipsPerPixelX = 768 Then
   Tela_Principal.Picture = LoadPicture(appPathApp & "Tela_Principal_1024x768.jpg")
End If

If Screen.Height / Screen.TwipsPerPixelX = 600 Then
   Tela_Principal.Picture = LoadPicture(appPathApp & "Tela_Principal_800x600.jpg")
End If

'ver a licensa de uso
'sSQL = "SELECT fantasia FROM empresa;"
'Set r = dbData.OpenRecordset(sSQL)

'If Not r.EOF Then
'   StatusBar1.Panels(1).Text = "Este programa está licenciado para " & r("fantasia") & ".  <Denuncia: (89) 9 8817-7036>"
'End If

'Licença online: verificação, avisos e bloqueio são feitos no login (LicencaOnline.bas).
StatusBar1.Panels(1).Text = LicTextoStatus()

Habilitar_OS
Conf_TipoEmpresa
StatusBar1.Panels(5).Text = Format(Date, "dd/mm/yy")

Set oCfg = sysConfig("TIPO_OS")
vTipoOS = oCfg.Value
Set oCfg = Nothing

Menu_PROD_Simples.Tag = 3

If vTipoOS = "Automóveis" Then
    MENU_SERV_Veiculos.Visible = True
    MENU_SERV_Acessorios.Visible = True
    MENU_SERV_Pneus.Visible = True
ElseIf vTipoOS = "Motocicletas" Then
    MENU_SERV_Veiculos.Visible = True
    MENU_SERV_Acessorios.Visible = True
    MENU_SERV_Pneus.Visible = True
ElseIf vTipoOS = "Motores" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf vTipoOS = "Gráfica Rápida" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf vTipoOS = "Informática" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf vTipoOS = "Celular" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf vTipoOS = "Climatização" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf vTipoOS = "Recapadora" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = True
ElseIf vTipoOS = "Comunicação Visual" Then
    MENU_SERV_Veiculos.Visible = False
    MENU_SERV_Acessorios.Visible = False
    MENU_SERV_Pneus.Visible = False
ElseIf vTipoOS = "Agrícola" Then
    MENU_SERV_Veiculos.Visible = True
    MENU_SERV_Acessorios.Visible = True
    MENU_SERV_Pneus.Visible = True
End If

If EhServidorLocal() Then
   RegistrarTarefaBackupNuvem
   RegistrarTarefaExportarXMLServidor
   RegistrarTarefaResumoFiscal
   RegistrarTarefaMonitorNFe
   RegistrarTarefaCobrancaZap
   VerificarAtualizacaoIBPT
   AtualizarAliquotasDaNuvem       'aliquotas CBS/IBS publicadas na nuvem (1 checagem por dia, silencioso): so o servidor baixa; ficam no banco para todos
End If

AplicarAliquotasReforma            'aplica as aliquotas CBS/IBS vigentes hoje (virada de vigencia, mesmo sem emitir nota)

End Sub

'Botao NFe da OS (OrdemServico, modNFeOS): o pedido da OS chega pelo NFe_OS.txt da pasta do sistema
'(gravado pela OS antes de abrir o OnlineCommerce.exe /nfeos) e a NF-e abre com o pedido convertido.
Private Sub tmrNFeOS_Timer()
Static bAbrindo As Boolean
Dim sArq As String, sLinha As String, sHora As String
Dim lPed As Long, lOS As Long
Dim f As Integer
Dim bNFeAberta As Boolean

sArq = appPathApp & "NFe_OS.txt"
If Dir$(sArq) = "" Then Exit Sub

'com outra tela modal aberta (Tela_Principal desabilitada) espera ela fechar; se a aberta e a propria NF-e, usa ela
bNFeAberta = Not (FormExists("NFe_Completa") Is Nothing)
If bNFeAberta Then
   If Not NFe_Completa.Enabled Then Exit Sub
ElseIf bAbrindo Or Not Me.Enabled Then
   Exit Sub
End If

On Error GoTo deuErro
f = FreeFile
Open sArq For Input As #f
Do While Not EOF(f)
   Line Input #f, sLinha
   sLinha = Trim$(sLinha)
   If LCase$(Left$(sLinha, 7)) = "pedido=" Then lPed = Val(Mid$(sLinha, 8))
   If LCase$(Left$(sLinha, 3)) = "os=" Then lOS = Val(Mid$(sLinha, 4))
   If LCase$(Left$(sLinha, 5)) = "hora=" Then sHora = Mid$(sLinha, 6)
Loop
Close #f
f = 0
Kill sArq

'pedido esquecido (o sistema ficou sem login muito tempo depois do clique na OS): ignora
If IsDate(sHora) Then
   If Abs(DateDiff("n", CDate(sHora), Now)) > 30 Then lPed = 0
End If
If lPed <= 0 Then Exit Sub

SetForegroundWindow Me.hwnd
If bNFeAberta Then
   SetForegroundWindow NFe_Completa.hwnd
   NFe_Completa.CarregarPedidoOS lPed, lOS
Else
   bAbrindo = True
   Load NFe_Completa
   NFe_Completa.PedidoOS = lPed
   NFe_Completa.OSdoPedido = lOS
   NFe_Completa.Show 1
   bAbrindo = False
End If
Exit Sub

deuErro:
If f <> 0 Then Close #f
bAbrindo = False
MsgBox "Erro ao abrir a NF-e da OS: " & Err.Description, vbExclamation, "Online Commerce"
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
Set Picture = Nothing
'EncerrarPrograma
KillProcess "OnlineCommerce"
End Sub

Private Sub MENU_ALU_Aluguel_Click()
Aluguel_Cadastro.Hide
Aluguel_Cadastro.txtCodFuncionario.Text = vCodFunc
Aluguel_Cadastro.Show 1
End Sub

Private Sub MENU_ALU_Cad_Equipamentos_Click()
Aluguel_Cadastro_Equipamentos.Show 1
End Sub

Private Sub Menu_CAD_Clientes_Click()
Clientes_Cadastro.Show 1
End Sub

Private Sub Menu_CAD_Empresa_Click()
Empresa_Cadastro.Show
End Sub

Private Sub Menu_CAD_Fornecedores_Click()
Fornecedor_Cadastro.Show 1
End Sub

Private Sub Menu_CAD_Funcionarios_Click()
   If Tela_Principal.txtNivel.Text <> "1" Then
      ShowMsg "Seu nível de acesso não permite a essa operação!", vbInformation
      Exit Sub
   End If
   
   Funcionario_Cadastro.Show 1
End Sub





Private Sub Menu_CAD_Parcelas_Click()

End Sub

Private Sub Menu_CAD_Setores_Click()
   Setor_Cadastro.Show 1
End Sub

Private Sub Menu_CAD_Transportadora_Click()
Transportadora.Show 1
End Sub

Private Sub Menu_CAD_Usuario_Click()
Usuario.Show 1
End Sub

Private Sub Menu_CONS_Comissoes_Click()
Funcionario_Comissao.Show 1
End Sub

Private Sub Menu_CONS_EntradaPorProdAgrupadas_Click()
Entrada_Consulta_PorProdutosAgrupadas.Show
End Sub

Private Sub Menu_CONS_SaidaPorProdAgrupadas_Click()
Saida_Consulta_PorProdutosAgrupadas.Show
End Sub

Private Sub Menu_CONS_EntradaPorProdutos_Click()
Entrada_Consulta_PorProdutos.Show
End Sub

Private Sub Menu_CONS_EntradavsSaida_Click()
Consulta_EntradavsSaida.Show
End Sub

Private Sub Menu_CONS_EstoqueMinimo_Click()
   Consulta_Estoque_Minimo.Show 1
End Sub

Private Sub Menu_CONS_Fluxo_Click()
'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
Load Fluxo_Caixa
Fluxo_Caixa.txtCodFuncionario.Text = Tela_Principal.txtCodFuncionario.Text
Fluxo_Caixa.Show
End Sub

Private Sub Menu_CONS_Lancamentos_Click()
Lanc_Caixa.Show
End Sub

Private Sub Menu_CONS_Parcelas_Click()
Parcelas_Consulta.Show 1
End Sub

Private Sub Menu_CONS_SaidasPorProdutos_Click()
Saida_Consulta_PorProdutos.Show
End Sub

Private Sub Menu_CONS_AjustesPorProdutos_Click()
Ajuste_Consulta_PorProdutos.Show
End Sub

Private Sub Menu_CONS_HistoricoProduto_Click()
Consulta_HistoricoProduto.Show
End Sub

Private Sub Menu_CONS_Vendas_Click()
Vendas_Consulta.Show 1
End Sub

Private Sub Menu_CONS_VendasLucro_Click()
Vendas_Consulta_Lucro.Show 1
'Vendas_Consulta_PorLucro.Show 1
End Sub

Private Sub Menu_CONS_VendasPorProdutos_Click()
Vendas_Consulta_PorProdutos.Show 1
End Sub

Private Sub Menu_CONS_VendasPorProdutosAgrupados_Click()
Vendas_Consulta_PorProdutosAgrupadas.Show
End Sub


Private Sub Menu_CONS_VendasRecebiveis_Click()
Vendas_Consulta_PorRecebiveis.Show 1
End Sub

Private Sub Menu_CONS_VendasServicos_Click()
'config_nome=ALUGUEL na tabela configuracao decide qual tela abrir -
'config_valor=1 usa a versao com coluna/total de Aluguel, senao a normal
Dim vConfAluguel As String
On Error Resume Next
vConfAluguel = sysConfig("ALUGUEL").Value
On Error GoTo 0

If vConfAluguel = "1" Then
    VendasAluguel_Consulta.Show 1
Else
    VendasServicos_Consulta.Show 1
End If
End Sub

Private Sub Menu_CONS_VendasServicosAgrupada_Click()
VendasServicos_ConsultaAgrupada.Show 1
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



Private Sub Menu_Entrada_Estoque_Click()
Entrada_Estoque.Show
End Sub

Private Sub Menu_Prod_AjusteReforma_Click()
Produtos_AjusteReforma.Show 1
End Sub

Private Sub Menu_Prod_VinculosXML_Click()
VinculoXMLProduto_Consulta.Show 1
End Sub

Private Sub Menu_Prod_EANCaixa_Click()
Produtos_EANCaixa.Show 1
End Sub

Private Sub Menu_FAT_Difal_Click()
frmDIFAL_Cadastro.Show 1
End Sub

Private Sub Menu_FAT_Inventario_Click()
Inventario_Cadastro.Show 1
End Sub

Private Sub Menu_FAT_MDFe_Click()
'mdfe.Show
End Sub

Private Sub Menu_FAT_NET_Click()
TesteConexaoInternet
End Sub

Private Sub Menu_FAT_NFeCompeta_Click()
NFe_Completa.Show 1
End Sub


Private Sub Menu_FAT_NFeOBS_Click()
NFe_Observacoes.Show 1
End Sub

Private Sub Menu_FAT_StatusWS_Click()
  ConsultaStatus 55
End Sub

Private Sub Menu_Fin_APagar_Click()
'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
Contas_Cadastro.Show 1
End Sub

Public Sub Menu_Fin_AReceber_Click()
Receber_Cadastro.Show 1
End Sub

Private Sub Menu_Fin_Cobranca_Click()
frmCobrancaEnvio.Show 1
End Sub

Private Sub Menu_Fin_Promocao_Click()
frmCampanhaZap.Show 1
End Sub

Public Sub Menu_Fin_Caixa_Click()
'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
Caixa_Controle_semOS.Show
End Sub

Public Sub Menu_Fin_Parcelas_Click()
   'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
'Parcelas.txtCodFuncionario.Text = txtCodFuncionario.Text
Parcelas.Hide
Parcelas.txtCodFuncionario.Text = vCodFunc
Parcelas.Show 1
End Sub

Private Sub Menu_Fin_Retirada_Click()
Caixa_Retirada.Hide
Caixa_Retirada.txtCodFunc.Text = vCodFunc
Caixa_Retirada.Show 1
End Sub

Public Sub Menu_Fin_Sangria_Click()
Caixa_Saida.Hide
Caixa_Saida.txtCodFunc.Text = vCodFunc
Caixa_Saida.Show 1
End Sub

Public Sub Menu_Fin_Suprimentos_Click()
Caixa_Suprimento.Show 1
End Sub

Private Sub Menu_FISCAL_Reforma_IBPT_Click()
frmImportarIBPT.Show 1
End Sub

Private Sub Menu_FISCAL_Reforma_IBPTNuvem_Click()
   ' baixa a tabela IBPT mais recente do Shared Drive "IBPT" e importa na hora (sem gate de data).
   ' frmImportarIBPT nunca aparece: o andamento vai todo pra frmIBPTProgresso (barra).
   If MsgBox("Baixar a tabela IBPT mais recente da nuvem e atualizar agora?", vbQuestion + vbYesNo, "Tabela IBPT") <> vbYes Then Exit Sub

   Dim sPastaDL As String, sArq As String, bOk As Boolean
   sPastaDL = appPathApp & "IBPT_Auto"
   On Error Resume Next
   MkDir sPastaDL
   On Error GoTo 0

   Me.MousePointer = 11
   frmIBPTProgresso.Iniciar "Baixando a tabela IBPT da nuvem..." & vbCrLf & _
      "Isso pode levar alguns minutos. N" & Chr(227) & "o feche o sistema."
   mensagemErro = ""
   sArq = GoogleBaixarArquivo(sPastaDL)

   If Trim(sArq) = "" Then
      Unload frmIBPTProgresso
      Me.MousePointer = 0
      MsgBox "N" & Chr(227) & "o foi poss" & Chr(237) & "vel baixar a tabela IBPT da nuvem." & _
             IIf(mensagemErro <> "", vbCrLf & vbCrLf & mensagemErro, ""), vbCritical, "Tabela IBPT"
      Exit Sub
   End If

   frmIBPTProgresso.DefinirMensagem "Importando a tabela IBPT..." & vbCrLf & _
      "Aguarde, n" & Chr(227) & "o feche o sistema."
   bOk = frmImportarIBPT.ImportarIBPTdeArquivo(sPastaDL & "\" & sArq, True, frmIBPTProgresso)
   Unload frmImportarIBPT
   Unload frmIBPTProgresso
   Me.MousePointer = 0

   On Error Resume Next
   Kill sPastaDL & "\" & sArq
   On Error GoTo 0

   If bOk Then
      MsgBox "Tabela IBPT atualizada com sucesso!", vbInformation, "Tabela IBPT"
   Else
      MsgBox "Falha ao importar a tabela IBPT." & _
             IIf(mensagemErro <> "", vbCrLf & vbCrLf & mensagemErro, ""), vbCritical, "Tabela IBPT"
   End If
End Sub

Private Sub Menu_FISCAL_Reforma_IBSAliq_Click()
frmIBS_Aliquotas.Show 1
End Sub

'Sistema > Verificar atualização: pergunta ao servidor de licenças; se o atualizador abrir, o sistema fecha.
Private Sub Menu_SIS_Atualizacao_Click()
If AtuVerificarAtualizacao(True) Then End
End Sub

Private Sub Menu_FISCAL_Reforma_AliqNuvem_Click()
Dim sMsg As String

Me.MousePointer = 11
sMsg = AtualizarAliquotasDaNuvem(True)
Me.MousePointer = 0
MsgBox sMsg, vbInformation, "Al" & Chr(237) & "quotas CBS/IBS"
End Sub

Private Sub Menu_FISCAL_Reforma_CBSAliq_Click()
frmCBS_Aliquotas.Show 1
End Sub

'Geracao manual do SPED Fiscal (EFD ICMS/IPI) e envio ao contador. So no servidor: e onde ficam o SpedGerador e a pasta
'ExportarXML\SPED com os arquivos do envio automatico.
Private Sub Menu_FAT_SPED_Fiscal_Click()
If Not EhServidorLocal() Then
   MsgBox "O SPED Fiscal é gerado somente no computador servidor." & vbCrLf & vbCrLf & "Abra o sistema no servidor para gerar ou enviar o arquivo ao contador.", vbInformation, "SPED Fiscal"
   Exit Sub
End If
frmSPED_Fiscal.Show 1
End Sub

'Regras de conversao do CFOP/CST da nota de entrada para o CFOP e o CST/CSOSN de venda (TbConversaoFiscal)
Private Sub Menu_FISCAL_ConversaoCFOP_Click()
frmConversaoFiscal.Show 1
End Sub

Private Sub Menu_FISCAL_Reforma_IBSCBS_Click()
frmIBSCBS_Cadastro.Show 1
End Sub

Private Sub Menu_FISCAL_Reforma_ISAliq_Click()
frmISClassTrib.Show 1
End Sub

Private Sub Menu_FISCAL_Reforma_NCM_Click()
frmNCM_Cadastro.Show 1
End Sub

Private Sub Menu_IMP_Aniversariantes_Click()
   Aniversariantes.Show 1
End Sub

Private Sub Menu_IMP_Carne_Click()
Carne.Show 1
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

Private Sub Menu_IMP_Etiquetas_Click()
Etiquetas_Impressao.Show 1
End Sub

Private Sub Menu_IMP_EtiquetasGondola_Click()
Etiquetas_Gondola.Show 1
End Sub

Private Sub Menu_IMP_Produtos_Click()
 Dim sSQL As String
 Dim r As ADODB.Recordset
 
 sSQL = "SELECT produtos.ref AS var_Ref, produtos.codigo AS varCodProd, produtos.cod_barra AS var_codbarra, produtos.descricao AS var_desc, " & _
         "produtos.fabricante AS var_fab, produtos.NCM AS var_NCM, produtos.CFOP AS var_CFOP, produtos.unid_medida AS var_med, produtos.quant_estoque AS var_quant, " & _
         "(SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) AS venda, ((SELECT TOP 1 Produtos_Precos.VALOR_VV FROM Produtos_Precos Where produtos_precos.COD_PRODUTO = produtos.codigo order by CODIGO desc) * produtos.quant_estoque) as var_Total " & _
         "FROM produtos " & _
         "WHERE (produtos.ativo = 1) " & _
         "ORDER BY produtos.descricao;"
 
 Set r = dbData.OpenRecordset(sSQL)
 
'Unload Me
Set Imp_ListaProdutos.Relatorio.Recordset = r
Imp_ListaProdutos.Relatorio.Ativar
Unload Imp_ListaProdutos

If Not r Is Nothing Then If r.State <> 0 Then r.Close
Set r = Nothing

Me.Show
End Sub

Private Sub Menu_IMP_RecAvulso_Click()
Recibos_Avulso.Hide
Recibos_Avulso.txtCodFunc.Text = vCodFunc
Recibos_Avulso.Show 1
End Sub

Private Sub Menu_IMP_Recibo_Click()
Recibo.Hide
Recibo.txtCodFunc.Text = vCodFunc
Recibo.Show 1
End Sub


Private Sub Menu_Prod_AjusteTributos_Click()
Produtos_AjusteTributos.Show 1
End Sub

Private Sub Menu_PROD_BuscaRapida_Click()
Produtos_BuscaRapida.Show 1
End Sub

Private Sub Menu_PROD_Cadastro_Click()
   'If Tela_Principal.txtNivel.Text <> "1" Then MsgBox "Seu nível de acesso não permite a essa operação!", vbInformation, "Aviso do Sistema": Exit Sub
   'Dim oCfg As ConfigItem
   'Dim iVal As Integer
   
   'Set oCfg = sysConfig("PRODUTO")  'Recupera a config desejada
   'iVal = CInt(oCfg.Value)          'Atribui o valor
   'Set oCfg = Nothing               'Destroi o objeto
   
  ' Select Case iVal
      'Case 1
         'Produtos_Cadastro_ComEntrada.Show 1
      'Case 2
         'Produtos_Cadastro_SemEntrada.Show 1
      'Case 3
         Produtos_Cadastro.Show 1
      'Case 4
         'Produtos_Cadastro_Sapataria.Show 1
  ' End Select
End Sub

Private Sub Menu_Prod_Cashback_Click()
Produtos_Cashback.Show 1
End Sub

Private Sub Menu_PROD_Categoria_Click()
Categorias_Cadastro.Show 1
End Sub

Private Sub Menu_PROD_Compra_Click()
   Produtos_Comprar.Show 1
End Sub

Private Sub Menu_PROD_Entrada_Click()
Produtos_Entrada.Show
End Sub

Private Sub Menu_Prod_NotasManifestadas_Click()
Notas_Destinadas_Consulta.Show 1
End Sub

Private Sub Menu_PROD_Saida_Click()
Produtos_Saida_Estoque.Show 1
End Sub

Private Sub Menu_PROD_Simples_Click()
Produtos_Estoque_Simples.Hide
Produtos_Estoque_Simples.lblCodUsuario.Caption = vCodFunc
Produtos_Estoque_Simples.Show 1
End Sub

Private Sub Menu_PROD_Contagem_Click()
Produtos_Contagem.Show 1
End Sub

Private Sub Menu_PROD_Tags_Click()
Tags_Cadastro.Show 1
End Sub

Private Sub MENU_SERV_Acessorios_Click()
'OS_Automoveis_Acessorios.Show 1
End Sub

Private Sub MENU_SERV_Consulta_Click()
   'Ordem_Servicos_Consulta.Show
End Sub

Private Sub MENU_SERV_OS_Click()
'Dim varTipoOS As String
'Set oCfg = sysConfig("TIPO_OS")
'varTipoOS = oCfg.Value

'If varTipoOS = "Automóveis" Then
   'OS_Recapadora.Show 1
'ElseIf varTipoOS = "Motocicletas" Then
'   OS_Recapadora.Show
'ElseIf varTipoOS = "Informática" Then
'   OS_Recapadora.Show
'ElseIf varTipoOS = "Motores" Then
'   OS_Recapadora.Show
'ElseIf varTipoOS = "Gráfica Rápida" Then
'   OS_Recapadora.Show
'ElseIf varTipoOS = "Recapadora" Then
 '  OS_Recapadora.Show
'End If

Set oCfg = Nothing
End Sub

Private Sub MENU_SERV_Pneus_Click()
'OS_Recapadora_Pneus.Show 1
End Sub

Private Sub MENU_SERV_Servicos_Click()
''Dim varTipoOS As String
''Set oCfg = sysConfig("TIPO_OS")
''varTipoOS = oCfg.Value
'If vTipoOS = "Automóveis" Then
'    OS_CAD_Servicos_Geral.Show 1
'ElseIf vTipoOS = "Motocicletas" Then
'    OS_CAD_Servicos_Geral.Show 1
'ElseIf vTipoOS = "Motores" Then
'    OS_CAD_Servicos_Geral.Show 1
'ElseIf vTipoOS = "Gráfica Rápida" Then
'    OS_CAD_Servicos_Geral.Show 1
'ElseIf vTipoOS = "Informática" Then
'    OS_CAD_Servicos_Geral.Show 1
'ElseIf vTipoOS = "Celular" Then
'    OS_CAD_Servicos_Geral.Show 1
'ElseIf vTipoOS = "Recapadora" Then
'    OS_CAD_Servicos_Recapadora.Show 1
'ElseIf vTipoOS = "Comunicação Visual" Then
'    OS_CAD_Servicos_Geral.Show 1
'ElseIf vTipoOS = "Agrícola" Then
'    OS_CAD_Servicos_Geral.Show 1
'End If

'Set oCfg = Nothing
End Sub

Private Sub MENU_SERV_Veiculos_Click()
   'OS_Carros_Cadastro.Show 1
End Sub

Private Sub Menu_SIS_Config_Click()
   Configuracao_Geral.Show 1
End Sub

Private Sub Menu_SIS_WhatsApp_Click()
   frmWhatsAppConfig.Show 1
End Sub


Private Sub Menu_SIS_Contador_Click()
Contador_Cadastro.Show 1
End Sub

Private Sub Menu_SIS_ExportarXML_Click()
Exportar_XML.Show 1
End Sub

'Antes de gerar um novo backup, preserva o arquivo final anterior (ex:
'cnpj.rar) renomeando para um nome com a data de modificacao dele, criando
'um historico local - sem mudar o nome final usado pelo upload pra nuvem
'(que continua buscando sempre o mesmo nome fixo, ja sem sufixo de data)
Private Sub RotacionarBackupAnterior(ByVal xCaminhoBK As String, ByVal nomeArquivoFinal As String)
Dim sExtensao As String
Dim sNomeBase As String
Dim sCaminhoCompleto As String
Dim sDataArquivo As String
Dim sNovoNome As String

sCaminhoCompleto = xCaminhoBK & "\" & nomeArquivoFinal
If Dir$(sCaminhoCompleto) = "" Then Exit Sub

sExtensao = Mid(nomeArquivoFinal, InStrRev(nomeArquivoFinal, ".") + 1)
sNomeBase = Left(nomeArquivoFinal, InStrRev(nomeArquivoFinal, ".") - 1)
sDataArquivo = Format(FileDateTime(sCaminhoCompleto), "yyyy-mm-dd")
sNovoNome = xCaminhoBK & "\" & sNomeBase & "_" & sDataArquivo & "." & sExtensao

'se ja existe um historico da mesma data (2o backup no mesmo dia), apaga
'o anterior antes de renomear, pra nao dar erro de "arquivo ja existe"
If Dir$(sNovoNome) <> "" Then Kill sNovoNome

Name sCaminhoCompleto As sNovoNome
End Sub

'Apaga do historico local os arquivos com mais de vDiasRetencao dias (so
'os que tem "_AAAA-MM-DD." no nome, gerados pela rotacao acima - nunca
'mexe no arquivo final ativo, tipo cnpj.rar, que nao tem esse sufixo)
Private Sub LimparBackupsAntigos(ByVal xCaminhoBK As String, ByVal vDiasRetencao As Integer)
Dim sArquivo As String
Dim colArquivos As New Collection
Dim i As Integer
Dim sCaminhoCompleto As String

sArquivo = Dir$(xCaminhoBK & "\*_????-??-??.*")
Do While sArquivo <> ""
   colArquivos.Add sArquivo
   sArquivo = Dir$()
Loop

For i = 1 To colArquivos.Count
   sCaminhoCompleto = xCaminhoBK & "\" & colArquivos(i)
   If DateDiff("d", FileDateTime(sCaminhoCompleto), Now) > vDiasRetencao Then
      On Error Resume Next
      Kill sCaminhoCompleto
      On Error GoTo 0
   End If
Next i
End Sub

Private Sub Menu_Sistema_Backup_Click()
Dim rEmpresa As ADODB.Recordset, xCaminhoBK As String
Dim NomeEmp As String, i As Integer, ComandoSQL As String, e As String, nomeArquivoBK As String

'parte de encontrar o caminho do sistema
sSQL = "SELECT DiretorioXML, razao, CNPJ FROM Empresa"
Set rEmpresa = dbData.OpenRecordset(sSQL)

If Not rEmpresa.EOF Then
    dirXML = IIf(Right(rEmpresa!DiretorioXML, 1) = "\", rEmpresa!DiretorioXML, rEmpresa!DiretorioXML & "\")
End If

xCaminhoBK = dirXML & "backup"

'cria a pasta caso não exista
If Not existe(xCaminhoBK) Then MkDir xCaminhoBK

If Not existe(xCaminhoBK) Then Exit Sub

'nome padronizado com a rotina automatica do fechamento de caixa (sempre
'cnpj.bak/cnpj.rar - o historico com data vem da rotacao abaixo, nao mais
'do proprio nome do arquivo ativo)
nomeArquivoBK = Retira(rEmpresa!cnpj, ".-/ ", UM_A_UM) & ".bak"
DoEvents

'preserva o backup .rar da execucao anterior com um nome datado (historico
'de 14 dias), antes de sobrescrever o arquivo final ativo
RotacionarBackupAnterior xCaminhoBK, Left(nomeArquivoBK, Len(nomeArquivoBK) - 4) & ".rar"
LimparBackupsAntigos xCaminhoBK, 14

If Dir$(xCaminhoBK & "\" & nomeArquivoBK) <> "" Then
   Kill xCaminhoBK & "\" & nomeArquivoBK
   Do While Dir$(xCaminhoBK & "\" & nomeArquivoBK) <> ""
      Sleep (200)
   Loop
End If

ComandoSQL = "EXEC BackupBD '" & xCaminhoBK & "'"
e$ = SQLExecuta(ComandoSQL)
If e$ <> "" Then
   MsgBox e$, vbCritical + vbOKOnly, "ERRO BACKUP"
   Exit Sub
End If

Do While Dir$(xCaminhoBK & "\" & nomeArquivoBK) = ""
   Sleep (200)
Loop


If Dir$(xCaminhoBK & "\" & nomeArquivoBK) <> "" Then
   iRetorno = CompactarBackup(nomeArquivoBK, xCaminhoBK)
   On Error Resume Next
   Sleep (1000)
   If iRetorno Then
      Kill xCaminhoBK & "\" & nomeArquivoBK
   End If
End If
End Sub

Private Function CompactarBackup(nomeArquivoBK As String, diretorioDestino As String) As Boolean
Dim FileZipName As String, PathToCompress As String, DestPath As String, FullPathZip As String
Dim NomeEmp As String, emailDestino As String, i As Integer, ComandoSQL As String
Dim rsEntradas As New ADODB.Recordset, rsNFe As New ADODB.Recordset, rsNFCe As New ADODB.Recordset
Dim xDiretorioDestino As String, xArquivoDestino As String

On Error GoTo deuErro

'INICIAR COMPACTAÇÃO
If IniciaComponenteCompactacao Then

   i = 0
   
   'Caminho para comprimir arquivo
   DestPath = diretorioDestino
   
   'nome do arquivo
   'NomeEmp = vRazao
   'NomeEmp = RemoveAcento(NomeEmp)
   'NomeEmp = Substitui(NomeEmp, ".,/", "", UM_A_UM)
   'NomeEmp = Substitui(NomeEmp, " ", "_", UM_A_UM)
   FileZipName = Left(nomeArquivoBK, Len(nomeArquivoBK) - 4) & ".rar"
   
   If Dir$(diretorioDestino & IIf(Right(diretorioDestino, 1) = "\", "", "\") & FileZipName) <> "" Then
      Kill diretorioDestino & IIf(Right(diretorioDestino, 1) = "\", "", "\") & FileZipName
      DoEvents
      Do While Dir$(diretorioDestino & IIf(Right(diretorioDestino, 1) = "\", "", "\") & FileZipName) <> ""
         Sleep (200)
      Loop
   End If
   
   'local de destino + ficheiro.rar
   'diretorioDestino = vCaminhoXML & "\backup"
   FullPathZip = Transforma(diretorioDestino & IIf(Right(diretorioDestino, 1) = "\", "", "\") & FileZipName)
   
   'DiretorioDestino = vCaminhoXML & "\nfe\arquivos\procNFe" & "\" & vAno & vMes
   'DiretorioOrigem = nomeArquivoBK  'vCaminhoXML & "\nfe\arquivos\procNFe" & "\" & vAno & vMesNum
     
   If Not existe(diretorioDestino & IIf(Right(diretorioDestino, 1) = "\", "", "\") & nomeArquivoBK) Then MsgBox "Não existe o arquivo de BACKUP informado!", vbInformation, "Aviso do Sistema": Exit Function
   
   PathToCompress = Transforma(diretorioDestino & IIf(Right(diretorioDestino, 1) = "\", "", "\") & nomeArquivoBK)
   
   'Chama o compressor que se encontra instalado para o efeito.
   If xWinRar <> "" Then
       Shell xWinRar & " a -ep1 " & FullPathZip & " " & PathToCompress, vbNormalFocus  ', vbHide
   Else
       Shell xWinZip & " -a -ep1 " & FullPathZip & " " & PathToCompress, vbNormalFocus ', vbHide
   End If
   
   DoEvents
   
   'Load frmECFMsg
   'frmECFMsg.SetaMensagem "Aguarde! Compactando BACKUP..."
  
   'entra em loop até a criação do arquivo
   Do While Dir$(diretorioDestino & IIf(Right(diretorioDestino, 1) = "\", "", "\") & FileZipName) = ""
       Sleep (200)
   Loop
   
   'Unload frmECFMsg
   
End If

CompactarBackup = True
Exit Function

deuErro:
  CompactarBackup = False
  ''If FormExists("frmECFMsg") Then Unload frmECFMsg
'lblAguarde.Visible = False
End Function

Private Sub Menu_Sistema_LimparTabelas_Click()
If StatusBar1.Panels(2).Text <> "PROGRAMADOR" Then MsgBox "Somento o programador por executar essa tarefa!", vbInformation, "Aviso do Sistema": Exit Sub

If ShowMsg("Deseja limpar todas as tabelas?", vbInformation + vbYesNo + vbDefaultButton2) = vbNo Then Exit Sub

dbData.Execute "DELETE FROM a_pagar ;"
dbData.Execute "DELETE FROM a_pagar_haver ;"
dbData.Execute "DELETE FROM a_receber ;"
dbData.Execute "DELETE FROM a_receber_haver ;"
dbData.Execute "DELETE FROM a_receber_itens ;"
dbData.Execute "DELETE FROM a_receber_parcelas ;"
dbData.Execute "DELETE FROM a_receber_produtos ;"
dbData.Execute "DELETE FROM a_receber_visitas ;"
dbData.Execute "DELETE FROM Aluguel_Cadastro ;"
dbData.Execute "DELETE FROM Aluguel_Cadastro_Equipamento ;"
dbData.Execute "DELETE FROM Aluguel_Cadastro_Itens ;"
dbData.Execute "DELETE FROM caixa_dia ;"
dbData.Execute "DELETE FROM caixa_entrada ;"
dbData.Execute "DELETE FROM caixa_retirada ;"
dbData.Execute "DELETE FROM caixa_saida ;"
dbData.Execute "DELETE FROM caixa_saldo ;"
dbData.Execute "DELETE FROM caixa_saldo_retirada ;"
dbData.Execute "DELETE FROM caixa_troco ;"
dbData.Execute "DELETE FROM carros ;"
dbData.Execute "DELETE FROM cheque ;"
'dbData.Execute "DELETE FROM Cidade ;"
dbData.Execute "DELETE FROM Cliente WHERE codigo >1;"
dbData.Execute "DELETE FROM compromissos ;"
'dbData.Execute "DELETE FROM configuracao ;"
dbData.Execute "DELETE FROM dtproperties ;"
dbData.Execute "DELETE FROM empresa ;"
dbData.Execute "DELETE FROM empresas_desbloueio ;"
dbData.Execute "DELETE FROM EntradaEstoque ;"
dbData.Execute "DELETE FROM EntradaEstoqueItens ;"
dbData.Execute "DELETE FROM entradas ;"
dbData.Execute "DELETE FROM fornecedor ;"
dbData.Execute "DELETE FROM func_permissao ;"
dbData.Execute "DELETE FROM funcionario WHERE codigo > 1;"
dbData.Execute "DELETE FROM licenca_pagamentos ;"
LicZerar   'licença online e chave desta instalação não vão para o cliente novo
dbData.Execute "DELETE FROM NaturezaOperacaoNF ;"
dbData.Execute "DELETE FROM NFeCartaCorrecao ;"
dbData.Execute "DELETE FROM NFeInutilizacao ;"
dbData.Execute "DELETE FROM NotaFiscal ;"
dbData.Execute "DELETE FROM NotaFiscalAutorizados ;"
dbData.Execute "DELETE FROM NotaFiscalItens ;"
dbData.Execute "DELETE FROM NotaFiscalItensArmamento ;"
dbData.Execute "DELETE FROM NotaFiscalItensCombustivel ;"
dbData.Execute "DELETE FROM NotaFiscalItensMedicamento ;"
dbData.Execute "DELETE FROM NotaFiscalItensVeiculos ;"
dbData.Execute "DELETE FROM NotaFiscalObservacoes ;"
dbData.Execute "DELETE FROM NotaFiscalParcelas ;"
dbData.Execute "DELETE FROM NotaFiscalRecibos ;"
dbData.Execute "DELETE FROM NotaFiscalReferenciada ;"
dbData.Execute "DELETE FROM ObservacoesNFe ;"
dbData.Execute "DELETE FROM OS_Pneus ;"
dbData.Execute "DELETE FROM OS_Servicos_Comunicacao ;"
dbData.Execute "DELETE FROM TbContabilista ;"
dbData.Execute "DELETE FROM TbInventarios ;"
dbData.Execute "DELETE FROM TbInventariosItens ;"
dbData.Execute "DELETE FROM OS ;"
dbData.Execute "DELETE FROM OS_Acessorios ;"
dbData.Execute "DELETE FROM OS_Acessorios_Auto ;"
dbData.Execute "DELETE FROM OS_Equipamento ;"
dbData.Execute "DELETE FROM OS_Equipamento_Auto ;"
'dbData.Execute "DELETE FROM OS_Fabricante_Caminhao ;"
'dbData.Execute "DELETE FROM OS_Fabricante_Moto ;"
'dbData.Execute "DELETE FROM OS_Fabricantes_Carro ;"
'dbData.Execute "DELETE FROM OS_Modelo_Caminhao ;"
'dbData.Execute "DELETE FROM OS_Modelo_Carro ;"
'dbData.Execute "DELETE FROM OS_Modelo_Moto ;"
dbData.Execute "DELETE FROM OS_Servicos ;"
dbData.Execute "DELETE FROM OS_Servicos_Auto ;"
dbData.Execute "DELETE FROM OS_Servicos_recapadora ;"
dbData.Execute "DELETE FROM OS_Situacao ;"
dbData.Execute "DELETE FROM OS_Situacao_Auto ;"
dbData.Execute "DELETE FROM parcelas ;"
dbData.Execute "DELETE FROM parcelas_haver ;"
dbData.Execute "DELETE FROM pedidos ;"
dbData.Execute "DELETE FROM pedidos_itens ;"
dbData.Execute "DELETE FROM Pedidos_Reabertura ;"
dbData.Execute "DELETE FROM Pedidos_Recebedor ;"
dbData.Execute "DELETE FROM produtos WHERE codigo > 1;"
dbData.Execute "DELETE FROM Produtos_Comp ;"
dbData.Execute "DELETE FROM produtos_composicao ;"
dbData.Execute "DELETE FROM produtos_comprar ;"
dbData.Execute "DELETE FROM produtos_entrada WHERE CODIGO > 1;"
dbData.Execute "DELETE FROM produtos_entrada_itens ;"
dbData.Execute "DELETE FROM Produtos_Gas ;"
dbData.Execute "DELETE FROM Produtos_Precos WHERE COD_PRODUTO > 1;"
dbData.Execute "DELETE FROM Produtos_Quant WHERE COD_PRODUTO > 1;"
dbData.Execute "DELETE FROM Produtos_Referencias ;"
dbData.Execute "DELETE FROM produtos_saida ;"
dbData.Execute "DELETE FROM ProdutosFornecedores ;"
dbData.Execute "DELETE FROM recados ;"
dbData.Execute "DELETE FROM setor WHERE COD_SETOR > 1;"
dbData.Execute "DELETE FROM TbNFCe ;"
dbData.Execute "DELETE FROM TbNFCe_Faturas ;"
dbData.Execute "DELETE FROM TbNFCe_Itens ;"
dbData.Execute "DELETE FROM TbNFCe_XML ;"
dbData.Execute "DELETE FROM telefone ;"
dbData.Execute "DELETE FROM Transportadora ;"
dbData.Execute "DELETE FROM Usuario WHERE codigo > 1;"
dbData.Execute "DELETE FROM Usuario_Acessos WHERE Cod_Usuario > 1;"
'dbData.Execute "DELETE FROM Usuario_permissoes ;"
End Sub



Private Sub menuajudaonline_Click()
   Copyright.Show 1
End Sub

Private Sub menulogoff_Click()
If Not EhServidorLocal() Then
   MsgBox "O backup na nuvem só pode ser enviado a partir do servidor." & vbCrLf & vbCrLf & "Esta máquina está configurada como terminal (ip=" & var_IP & ").", vbExclamation, "Backup Nuvem"
   Exit Sub
End If
'MsgBox "Timer ativo"
Dim DataHora As Date, xCaminhoBK As String
Dim nomeArquivoBK As String
Dim IniciouProcesso As Boolean

   'picAguarde.Visible = False
   DoEvents
   mensagemErro = ""
   iRetorno = False
   
   sSQL = "SELECT TOP 1 * FROM empresa ORDER BY fantasia;"
   Set r = dbData.OpenRecordset(sSQL)
        
   If Not r.EOF Then
      dirXML = IIf(Right(r!DiretorioXML, 1) = "\", r!DiretorioXML, r!DiretorioXML & "\")
   Else
      Exit Sub
   End If
        
   xCaminhoBK = dirXML & "backup"
      
   nomeArquivoBK = Retira(r!cnpj, ".-/ ", UM_A_UM) & ".rar"
        
   DataHora = Now
        
   If Not existe(xCaminhoBK & "\" & nomeArquivoBK) Then
      MsgBox "Nenhum backup local encontrado para enviar." & vbCrLf & vbCrLf & xCaminhoBK & "\" & nomeArquivoBK, vbExclamation, "Backup Nuvem"
      Exit Sub
   End If
        
   Me.MousePointer = 11
   iRetorno = GoogleEnviarArquivo(xCaminhoBK & "\" & nomeArquivoBK)
   DoEvents
   Me.MousePointer = 0
   If iRetorno Then
      sSQL = "UPDATE empresa SET BackupDataHora = " & FdthrSQL(DataHora)
      SQLExecuta sSQL
      MsgBox "Backup enviado para a nuvem com sucesso!", vbInformation, "Backup Nuvem"
   Else
      MsgBox "Falha ao enviar o backup para a nuvem." & IIf(mensagemErro <> "", vbCrLf & vbCrLf & mensagemErro, ""), vbCritical, "Backup Nuvem"
   End If
End Sub

Private Sub RegistrarTarefaBackupNuvem()
On Error Resume Next
Dim vShell As Object
Dim vExitCode As Long
Dim vComando As String

   Set vShell = CreateObject("WScript.Shell")

   'Verifica se a tarefa agendada ja existe
   vExitCode = vShell.Run("schtasks /Query /TN ""OnlineCommerce_BackupNuvem""", 0, True)

   If vExitCode <> 0 Then
      'Tarefa nao existe ainda, cria agendada para rodar todo dia as 13:00 (horario de menor movimento)
      vComando = "schtasks /Create /TN ""OnlineCommerce_BackupNuvem"" /TR ""C:\Windows\SysWOW64\wscript.exe \""" & appPathApp & "BackupNuvem.vbs\"""" /SC DAILY /ST 13:00 /F"
      vShell.Run vComando, 0, True
   End If
End Sub

Private Sub RegistrarTarefaExportarXMLServidor()
On Error Resume Next
Dim vShell As Object
Dim vExitCode As Long
Dim vComando As String

   Set vShell = CreateObject("WScript.Shell")

   'Verifica se a tarefa agendada ja existe
   vExitCode = vShell.Run("schtasks /Query /TN ""OnlineCommerce_ExportarXMLServidor""", 0, True)

   If vExitCode <> 0 Then
      'Tarefa nao existe ainda, cria agendada para rodar todo dia as 13:00 (horario de menor movimento)
      vComando = "schtasks /Create /TN ""OnlineCommerce_ExportarXMLServidor"" /TR ""C:\Windows\SysWOW64\wscript.exe \""" & appPathApp & "ExportarXMLServidor.vbs\"""" /SC DAILY /ST 13:00 /F"
      vShell.Run vComando, 0, True
   End If
End Sub

'Envio automatico do Resumo Fiscal (mes anterior) para a contabilidade: roda o proprio sistema com /resumofiscal.
'Duas tarefas: diaria 13:00 e ao fazer logon (pega o caso de maquina desligada no dia). O envio so ocorre a partir
'do dia 8 e uma unica vez por mes (marcador em RESUMOS) - ver ExecutarResumoFiscalAuto em modResumoFiscal.bas
Private Sub RegistrarTarefaResumoFiscal()
On Error Resume Next
Dim vShell As Object
Dim vExitCode As Long
Dim vComando As String
Dim vExe As String

   Set vShell = CreateObject("WScript.Shell")
   vExe = """\""" & appPathApp & appEXEName & "\"" /resumofiscal"""

   vExitCode = vShell.Run("schtasks /Query /TN ""OnlineCommerce_ResumoFiscal""", 0, True)
   If vExitCode <> 0 Then
      vComando = "schtasks /Create /TN ""OnlineCommerce_ResumoFiscal"" /TR " & vExe & " /SC DAILY /ST 13:00 /F"
      vShell.Run vComando, 0, True
   End If

   vExitCode = vShell.Run("schtasks /Query /TN ""OnlineCommerce_ResumoFiscal_Logon""", 0, True)
   If vExitCode <> 0 Then
      vComando = "schtasks /Create /TN ""OnlineCommerce_ResumoFiscal_Logon"" /TR " & vExe & " /SC ONLOGON /DELAY 0005:00 /F"
      vShell.Run vComando, 0, True
   End If
End Sub

'Monitor de notas destinadas (modMonitorNFe.bas): roda o proprio sistema com /monitornfe de hora em hora, so no servidor.
'Consulta a SEFAZ, grava as notas e envia a ciencia da operacao (MONITOR_NFE = 0 na configuracao desliga).
Private Sub RegistrarTarefaMonitorNFe()
On Error Resume Next
Dim vShell As Object
Dim vExitCode As Long
Dim vComando As String
Dim vExe As String

   Set vShell = CreateObject("WScript.Shell")
   vExe = """\""" & appPathApp & appEXEName & "\"" /monitornfe"""

   vExitCode = vShell.Run("schtasks /Query /TN ""OnlineCommerce_MonitorNFe""", 0, True)
   If vExitCode <> 0 Then
      vComando = "schtasks /Create /TN ""OnlineCommerce_MonitorNFe"" /TR " & vExe & " /SC HOURLY /F"
      vShell.Run vComando, 0, True
   End If
End Sub

'Cobranca automatica por WhatsApp (modCobranca.ExecutarCobrancaZapAuto): roda o proprio sistema com /cobrancazap a cada
'30 minutos, so no servidor. So envia com "Envio automatico" ligado na Regua, dentro do horario e dos dias configurados.
'Sem o recurso WHATSAPP na licenca a tarefa nem e criada (e e removida se existir).
Private Sub RegistrarTarefaCobrancaZap()
On Error Resume Next
Dim vShell As Object
Dim vExitCode As Long
Dim vComando As String
Dim vExe As String

   Set vShell = CreateObject("WScript.Shell")
   vExe = """\""" & appPathApp & appEXEName & "\"" /cobrancazap"""

   vExitCode = vShell.Run("schtasks /Query /TN ""OnlineCommerce_CobrancaZap""", 0, True)
   If LicTemWhatsApp() Then
      If vExitCode <> 0 Then
         vComando = "schtasks /Create /TN ""OnlineCommerce_CobrancaZap"" /TR " & vExe & " /SC MINUTE /MO 30 /F"
         vShell.Run vComando, 0, True
      End If
   ElseIf vExitCode = 0 Then
      'sem o WhatsApp no plano/adicionais da licença: não deixa a tarefa rodando à toa
      vShell.Run "schtasks /Delete /TN ""OnlineCommerce_CobrancaZap"" /F", 0, True
   End If
End Sub

Private Sub VerificarAtualizacaoIBPT()
   ' Etapa 2 da automacao da tabela IBPT: uma vez por mes (a partir do dia 30), so no servidor,
   ' baixa a versao mais recente do Shared Drive "IBPT" e importa se for mais nova que a instalada.
   ' Deduplicacao: empresa.IBPTUltimaImportacao guarda o AAAAMM da ultima checagem OK.
   ' Mostra frmIBPTProgresso (barra) durante o processo; SEM confirmacao e SEM MsgBox de fim
   ' (sucesso grava no banco, erro fica silencioso e retenta amanha).
   On Error Resume Next

   If Day(Now) < 30 Then Exit Sub

   Dim sMesAtual As String, sUltimo As String
   sMesAtual = Format(Now, "yyyymm")
   sUltimo = SQLExecutaRetorno("SELECT TOP 1 ISNULL(IBPTUltimaImportacao,'') r FROM empresa", "r", "")
   If sUltimo = sMesAtual Then Exit Sub

   Dim sPastaDL As String
   sPastaDL = appPathApp & "IBPT_Auto"
   MkDir sPastaDL   ' erro 75 se ja existe - ignorado pelo On Error Resume Next

   Me.MousePointer = 11
   frmIBPTProgresso.Iniciar "Atualizando a tabela IBPT automaticamente..." & vbCrLf & _
      "Aguarde, n" & Chr(227) & "o feche o sistema."

   Dim sArq As String
   mensagemErro = ""
   sArq = GoogleBaixarArquivo(sPastaDL)   ' pasta "IBPT" / shared drive 0AI0VAvFMSupDUk9PVA (defaults)
   If Trim(sArq) = "" Then
      Unload frmIBPTProgresso   ' sem internet / erro no Drive: tenta de novo amanha, sem gravar
      Me.MousePointer = 0
      Exit Sub
   End If

   frmIBPTProgresso.DefinirMensagem "Importando a tabela IBPT..." & vbCrLf & _
      "Aguarde, n" & Chr(227) & "o feche o sistema."

   Dim bOk As Boolean
   bOk = frmImportarIBPT.ImportarIBPTdeArquivo(sPastaDL & "\" & sArq, True, frmIBPTProgresso)
   Unload frmImportarIBPT
   Unload frmIBPTProgresso
   Me.MousePointer = 0

   If bOk Then
      SQLExecuta "UPDATE empresa SET IBPTUltimaImportacao = '" & sMesAtual & "'"
   End If

   Kill sPastaDL & "\" & sArq
End Sub

Private Sub menusair_Click()
   EncerrarPrograma
End Sub

Private Sub StatusBar1_PanelClick(ByVal Panel As MSComctlLib.Panel)
   Select Case Panel.Index
      Case 1
      Case 2
      Case 3
         Consulta_Estoque_Minimo.Show 1
      Case 4
      Case 5
   End Select
End Sub

Private Sub txtCodFuncionario_Change()
If txtCodFuncionario.Text = "" Then Exit Sub
vCodUsuario = txtCodFuncionario.Text

If vCodUsuario = False Then
    Menu_CAD_Usuario.Enabled = True
    Menu_CONS_Fluxo.Enabled = False
    Menu_CONS_Lancamentos.Enabled = False
    'Menu_PROD_Cadastro.Enabled = True
    Menu_PROD_Entrada.Enabled = False
    Menu_Entrada_Estoque.Enabled = False
    Menu_PROD_Saida.Enabled = False
    Menu_PROD_Cadastro.Enabled = False
    Menu_PROD_Simples.Enabled = False
    Menu_PROD_Contagem.Enabled = False
    Menu_CAD_Empresa.Enabled = False
    Menu_SIS_Config.Enabled = False
    Menu_SIS_WhatsApp.Enabled = False
    Menu_Fin_APagar.Enabled = False
    Menu_Sistema_LimparTabelas.Enabled = False
Else
    If LerPermissoesUsuario(vCodUsuario, 3) = True Then
         Menu_PROD_Simples.Enabled = True
         Menu_PROD_Contagem.Enabled = True
     Else
         Menu_PROD_Simples.Enabled = False
         Menu_PROD_Contagem.Enabled = False
    End If
    
    If LerPermissoesUsuario(vCodUsuario, 4) = True Then
         Menu_CAD_Usuario.Enabled = True
     Else
         Menu_CAD_Usuario.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 5) = True Then
         Menu_CONS_Fluxo.Enabled = True
     Else
         Menu_CONS_Fluxo.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 6) = True Then
         Menu_CONS_Lancamentos.Enabled = True
     Else
         Menu_CONS_Lancamentos.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 7) = True Then
         Menu_PROD_Entrada.Enabled = True
     Else
         Menu_PROD_Entrada.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 8) = True Then
         Menu_Entrada_Estoque.Enabled = True
     Else
         Menu_Entrada_Estoque.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 9) = True Then
         Menu_PROD_Saida.Enabled = True
     Else
         Menu_PROD_Saida.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 10) = True Then
         Menu_CAD_Empresa.Enabled = True
     Else
         Menu_CAD_Empresa.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 11) = True Then
         Menu_SIS_Config.Enabled = True
         Menu_SIS_WhatsApp.Enabled = True
     Else
         Menu_SIS_Config.Enabled = False
         Menu_SIS_WhatsApp.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 12) = True Then
         Menu_Fin_APagar.Enabled = True
         cmdContasApagar.Enabled = True
     Else
         Menu_Fin_APagar.Enabled = False
         cmdContasApagar.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 13) = True Then
         Menu_Fin_Parcelas.Enabled = True
         Menu_Fin_Cobranca.Enabled = True
         Menu_Fin_Promocao.Enabled = True
         'cmdContasApagar.Enabled = True
     Else
         Menu_Fin_Parcelas.Enabled = False
         Menu_Fin_Cobranca.Enabled = False
         Menu_Fin_Promocao.Enabled = False
         'cmdContasApagar.Enabled = False

    End If
    'Cobrança e promoções por WhatsApp: só com o recurso WHATSAPP marcado no painel de licenças
    If Not LicTemWhatsApp() Then
         Menu_Fin_Cobranca.Enabled = False
         Menu_Fin_Promocao.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 14) = True Then
         Menu_Fin_AReceber.Enabled = True
     Else
         Menu_Fin_AReceber.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 15) = True Then
         Menu_Fin_Sangria.Enabled = True
     Else
         Menu_Fin_Sangria.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 16) = True Then
         Menu_Fin_Retirada.Enabled = True
     Else
         Menu_Fin_Retirada.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 17) = True Then
         Menu_Fin_Suprimentos.Enabled = True
     Else
         Menu_Fin_Suprimentos.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 18) = True Then
         Menu_Fin_Caixa.Enabled = True
     Else
         Menu_Fin_Caixa.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 19) = True Then
         'Menu_CONS_Vendas.Enabled = True
     Else
         'Menu_CONS_Vendas.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 20) = True Then
         Menu_CONS_VendasPorProdutos.Enabled = True
     Else
         Menu_CONS_VendasPorProdutos.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 21) = True Then
         Menu_CONS_VendasPorProdutosAgrupados.Enabled = True
     Else
         Menu_CONS_VendasPorProdutosAgrupados.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 22) = True Then
         Menu_CONS_EntradaPorProdutos.Enabled = True
     Else
         Menu_CONS_EntradaPorProdutos.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 23) = True Then
         Menu_CONS_EntradaPorProdAgrupadas.Enabled = True
     Else
         Menu_CONS_EntradaPorProdAgrupadas.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 24) = True Then
         Menu_CONS_EntradavsSaida.Enabled = True
     Else
         Menu_CONS_EntradavsSaida.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 25) = True Then
         Menu_CONS_Comissoes.Enabled = True
     Else
         Menu_CONS_Comissoes.Enabled = False
    End If
    If LerPermissoesUsuario(vCodUsuario, 26) = True Then
         Menu_CONS_Parcelas.Enabled = True
     Else
         Menu_CONS_Parcelas.Enabled = False
    End If

    If LerPermissoesUsuario(vCodUsuario, 27) = True Then
         Menu_PROD_Cadastro.Enabled = True
     Else
         Menu_PROD_Cadastro.Enabled = False
    End If

    If LerPermissoesUsuario(vCodUsuario, 29) = True Then
         Menu_CONS_VendasRecebiveis = True
     Else
         Menu_CONS_VendasRecebiveis = False
    End If
    
    If LerPermissoesUsuario(vCodUsuario, 30) = True Then
         Menu_CONS_VendasLucro = True
     Else
         Menu_CONS_VendasLucro = False
    End If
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

